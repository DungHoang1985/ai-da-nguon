/** Soát bản in của một sheet Excel (3/12/2026, Chạy thật so sánh Miễn phí / Trả phí, `tasks/viec-le/tien-ich-khong-ai/so-sanh-tra-phi.md`).
 *  Model miễn phí làm đúng số liệu nhưng bản in hỏng ở năm chỗ mà mã tự thấy được; `excel_page_setup` gọi hàm này sau khi đặt thiết lập in,
 *  tự sửa chỗ an toàn (có Hoàn tác) và báo chỗ còn lại:
 *  1. Vùng in bỏ mất dòng tiêu đề ngay phía trên → mở vùng in lên tới dòng tiêu đề.
 *  2. Cột rộng quá mức so với chữ trong vùng in (Office.js `autofitColumns` tính cả CỘT, đo 3/12/2026: tiêu đề dài ở A1 kéo cột STT
 *     lên 493pt dù chỉ tự giãn A3:C5) → thu cột về vừa chữ.
 *  3. Chữ khó đọc trên nền (độ tương phản < 3:1), kể cả chữ trắng của kiểu Table Medium / Dark khi ô tiêu đề bị tô nền nhạt
 *     (`getCellProperties` đọc chữ đó là #000000, đo 3/12/2026; đặt màu chữ trực tiếp thì đè được kiểu Table) → đổi chữ sang đen / trắng.
 *  4. Định dạng số làm tròn khi in (75,25 hiện 75,3) → thêm chữ số thập phân cho định dạng đơn giản; định dạng khác thì báo.
 *  5. Còn chữ bảng mã cũ (TCVN3 / VNI) hoặc phông cũ (.VnTime…) → chỉ báo (đổi chữ là việc của `excel_text_tools`). */
import { decimalsOf, estimateWidth, formatDecimals } from "./exceldisplay";
import { guessLegacy, legacyFontEncoding } from "./vn/vnlegacy";

export interface PrintCell {
  text: string;
  value: any;
  format: string;
  font: { name: string; color: string; size: number; bold?: boolean };
  /** Màu nền tô trực tiếp, "" = không tô */
  fill: string;
  wrap?: boolean;
  /** Ô có công thức (kết quả công thức thường có nhiều chữ số thập phân, làm tròn khi hiện là chủ ý) */
  formula?: boolean;
}

export interface PrintTable {
  style: string;
  /** Hàng tiêu đề của bảng (chỉ số 0 trên sheet), -1 = bảng không có hàng tiêu đề */
  headerRow: number;
  /** Hàng đầu và số hàng của cả bảng (kể cả hàng tiêu đề) */
  row0: number;
  rows: number;
  col0: number;
  cols: number;
}

export interface PrintInput {
  /** Góc trên trái vùng in (chỉ số 0 trên sheet) */
  row0: number;
  col0: number;
  /** Ô của vùng in, theo hàng */
  cells: PrintCell[][];
  /** Độ rộng các cột của vùng in (pt) */
  widths: number[];
  /** Chữ của tối đa 5 hàng ngay trên vùng in, cùng các cột (hàng sát vùng in ở cuối mảng) */
  above: string[][];
  tables: PrintTable[];
}

export type PrintFix =
  | { kind: "print_area"; row0: number; note: string }
  | { kind: "col_width"; col: number; width: number; note: string }
  | { kind: "font_color"; cells: [number, number][]; color: string; note: string }
  | { kind: "number_format"; cells: [number, number][]; format: string; note: string };

export interface PrintCheck {
  fixes: PrintFix[];
  warnings: string[];
}

/** Địa chỉ A1 từ chỉ số 0 */
export function a1(row: number, col: number): string {
  let s = "";
  for (let c = col + 1; c > 0; c = Math.floor((c - 1) / 26)) s = String.fromCharCode(65 + ((c - 1) % 26)) + s;
  return s + (row + 1);
}

/** Độ sáng tương đối (WCAG) của màu "#RRGGBB"; màu không đọc được → null */
export function luminance(hex: string): number | null {
  const m = /^#?([0-9a-f]{6})$/i.exec(String(hex || "").trim());
  if (!m) return null;
  const ch = [0, 2, 4].map((i) => parseInt(m[1].slice(i, i + 2), 16) / 255).map((c) => (c <= 0.03928 ? c / 12.92 : ((c + 0.055) / 1.055) ** 2.4));
  return 0.2126 * ch[0] + 0.7152 * ch[1] + 0.0722 * ch[2];
}

export function contrast(a: string, b: string): number | null {
  const la = luminance(a);
  const lb = luminance(b);
  if (la === null || lb === null) return null;
  return (Math.max(la, lb) + 0.05) / (Math.min(la, lb) + 0.05);
}

/** Kiểu Table có chữ hàng tiêu đề màu trắng (nền tiêu đề đậm): Medium 1–28, Dark 1–11 của Excel */
export function tableHeaderIsWhite(style: string): boolean {
  return /^TableStyle(Medium|Dark)\d+$/i.test(String(style || ""));
}

/** Định dạng số đơn giản sửa được bằng cách thêm chữ số thập phân: "0", "0.0", "#,##0", "#,##0.00", kèm ";@" */
const SIMPLE_NUM = /^(#,##)?0(\.0+)?$/;

const NOTE_MAX = 8;
const list = (xs: string[]) => xs.slice(0, NOTE_MAX).join(", ") + (xs.length > NOTE_MAX ? ", …" : "");

/** Ngưỡng cột "rộng quá mức": rộng hơn 1,5 lần và hơn 40pt so với chữ dài nhất cần, và rộng hơn 80pt */
const WIDE_RATIO = 1.5;
const WIDE_EXTRA = 40;
const WIDE_MIN = 80;

/** Độ rộng cần (pt) cho chữ của một cột; 0 = cột không có chữ */
export function neededWidth(texts: string[], size = 11, bold = false): number {
  let need = 0;
  for (const t of texts) if (String(t ?? "").trim()) need = Math.max(need, estimateWidth(String(t), size) * (bold ? 1.08 : 1));
  return need;
}

/** Cột rộng quá mức so với chữ cần → độ rộng nên thu về; không quá mức → null. Dư 15% + 6pt vì ước theo hệ số chữ trung bình
 *  (chữ IN HOA tiếng Việt rộng hơn khoảng 20%; phản biện 3/12/2026) */
export function shrinkTo(width: number, need: number): number | null {
  if (need > 0 && width > WIDE_MIN && width > need * WIDE_RATIO && width > need + WIDE_EXTRA) return Math.round(Math.max(need * 1.15 + 6, 24) * 10) / 10;
  return null;
}

/** Số chữ số thập phân tối đa add-in tự thêm vào định dạng; nhiều hơn (kết quả chia, thuế…) thì chỉ báo */
const MAX_AUTO_DECIMALS = 2;

export function checkPrint(g: PrintInput): PrintCheck {
  const fixes: PrintFix[] = [];
  const warnings: string[] = [];
  const rows = g.cells.length;
  const cols = g.widths.length;
  const nonEmpty = (r: string[]) => r.some((t) => String(t ?? "").trim() !== "");

  // 1. Dòng tiêu đề nằm ngay trên vùng in (cách tối đa 2 hàng trống): mở vùng in lên tới dòng chữ cao nhất trong 5 hàng phía trên
  let top = -1;
  let gap = 0;
  for (let k = g.above.length - 1; k >= 0; k--) {
    if (nonEmpty(g.above[k])) {
      top = k;
      gap = 0;
    } else if (top < 0 && ++gap > 2) break;
  }
  if (top >= 0) {
    const row0 = g.row0 - (g.above.length - top);
    const title = g.above[top].find((t) => String(t ?? "").trim()) || "";
    // Chỉ tự mở khi mọi hàng có chữ ở phía trên đều giống dòng tiêu đề (đúng một ô có chữ); có hàng nhiều ô (một bảng khác) thì chỉ báo
    const titleLike = g.above.slice(top).every((r) => r.filter((t) => String(t ?? "").trim() !== "").length <= 1);
    if (titleLike)
      fixes.push({ kind: "print_area", row0, note: `vùng in bỏ mất dòng tiêu đề ở hàng ${row0 + 1} (“${String(title).slice(0, 60)}”): đã mở vùng in lên từ hàng ${row0 + 1}` });
    else warnings.push(`phía trên vùng in (từ hàng ${row0 + 1}) có dữ liệu không nằm trong vùng in; nếu đó là tiêu đề của bảng thì mở vùng in lên`);
  }

  // Hàng "tiêu đề tràn": chỉ một ô có chữ và chữ đó rộng hơn cột của nó (chữ tràn sang các ô bên) → không tính vào độ rộng cần
  const spill = new Set<number>();
  g.cells.forEach((r, i) => {
    const filled = r.map((c, j) => [c, j] as const).filter(([c]) => String(c.text ?? "").trim() !== "");
    if (filled.length === 1) {
      const [c, j] = filled[0];
      if (estimateWidth(c.text, c.font.size || 11) > g.widths[j]) spill.add(i);
    }
  });

  // 2. Cột rộng quá mức so với chữ trong vùng in
  // Bỏ qua cột có ô xuống dòng (độ rộng là chủ ý) và cột phần lớn để trống (cột "Ký tên", "Ghi chú" chừa chỗ viết tay)
  const dataRows = g.cells.filter((_, i) => !spill.has(i)).length;
  for (let j = 0; j < cols; j++) {
    let need = 0;
    let filled = 0;
    let wrapped = false;
    for (let i = 0; i < rows; i++) {
      if (spill.has(i)) continue;
      const c = g.cells[i][j];
      if (c.wrap) wrapped = true;
      const t = String(c.text ?? "");
      if (!t.trim()) continue;
      filled++;
      const w = estimateWidth(t, c.font.size || 11);
      // Chữ đậm rộng hơn khoảng 8%
      need = Math.max(need, c.font.bold ? w * 1.08 : w);
    }
    if (wrapped || filled * 2 < dataRows) continue;
    const w = g.widths[j];
    const width = shrinkTo(w, need);
    if (width !== null) {
      fixes.push({ kind: "col_width", col: g.col0 + j, width, note: `cột ${a1(0, g.col0 + j).replace(/\d+/, "")} rộng ${Math.round(w)}pt trong khi chữ trong vùng in chỉ cần ~${Math.round(need)}pt: đã thu về ${Math.round(width)}pt` });
    }
  }

  // 3. Tương phản chữ / nền
  const whiteHeader = (row: number, col: number) =>
    g.tables.some((t) => t.headerRow === row && col >= t.col0 && col < t.col0 + t.cols && tableHeaderIsWhite(t.style));
  const toBlack: [number, number][] = [];
  const toWhite: [number, number][] = [];
  const lowAddr: string[] = [];
  g.cells.forEach((r, i) =>
    r.forEach((c, j) => {
      if (!String(c.text ?? "").trim()) return;
      const row = g.row0 + i;
      const col = g.col0 + j;
      // Ô trong bảng (Table) không tô trực tiếp: nền do kiểu bảng tô (dải màu, tiêu đề đậm), Office.js không đọc được → bỏ qua
      if (!c.fill && g.tables.some((t) => row >= t.row0 && row < t.row0 + t.rows && col >= t.col0 && col < t.col0 + t.cols)) return;
      const bg = c.fill || "#FFFFFF";
      // Chữ của hàng tiêu đề kiểu Table đậm đọc ra #000000 nhưng in ra trắng; chỉ xét khi ô bị tô nền trực tiếp
      const fg = whiteHeader(row, col) && c.fill && /^#?000000$/i.test(c.font.color || "") ? "#FFFFFF" : c.font.color;
      const k = contrast(fg, bg);
      if (k === null || k >= 3) return;
      const lb = luminance(bg) ?? 1;
      (lb > 0.18 ? toBlack : toWhite).push([row, col]);
      lowAddr.push(a1(row, col));
    })
  );
  if (toBlack.length) fixes.push({ kind: "font_color", cells: toBlack, color: "#000000", note: `chữ khó đọc trên nền (tương phản dưới 3:1) ở ${list(toBlack.map(([r, c]) => a1(r, c)))}: đã đổi chữ sang màu đen` });
  if (toWhite.length) fixes.push({ kind: "font_color", cells: toWhite, color: "#FFFFFF", note: `chữ khó đọc trên nền đậm ở ${list(toWhite.map(([r, c]) => a1(r, c)))}: đã đổi chữ sang màu trắng` });

  // 4. Định dạng số làm tròn khi in
  const fixByFmt = new Map<string, [number, number][]>();
  const roundAddr: string[] = [];
  const otherRound: string[] = [];
  const roundWarn: string[] = [];
  g.cells.forEach((r, i) =>
    r.forEach((c, j) => {
      if (typeof c.value !== "number" || !isFinite(c.value)) return;
      const fd = formatDecimals(c.format);
      if (!fd || fd.percent) return;
      const need = Math.min(decimalsOf(c.value), 4);
      if (need <= fd.decimals) return;
      const addr = a1(g.row0 + i, g.col0 + j);
      const body = String(c.format).replace(/;@$/, "");
      // Ô công thức hoặc số nhiều chữ số thập phân (kết quả chia, thuế): làm tròn khi hiện có thể là chủ ý → chỉ báo
      if (c.formula || need > MAX_AUTO_DECIMALS) {
        roundWarn.push(addr);
        return;
      }
      if (!SIMPLE_NUM.test(body)) {
        otherRound.push(addr);
        return;
      }
      // Cả cột dùng cùng số chữ số thập phân lớn nhất cần có, để cột in thẳng hàng
      let colNeed = need;
      for (let k = 0; k < rows; k++) {
        const v = g.cells[k][j].value;
        if (typeof v === "number" && isFinite(v) && !g.cells[k][j].formula && g.cells[k][j].format === c.format) colNeed = Math.max(colNeed, Math.min(decimalsOf(v), MAX_AUTO_DECIMALS));
      }
      const fmt = body.replace(/\.0+$/, "") + "." + "0".repeat(colNeed);
      roundAddr.push(addr);
      const key = `${j}|${fmt}`;
      if (!fixByFmt.has(key)) fixByFmt.set(key, []);
      fixByFmt.get(key)!.push([g.row0 + i, g.col0 + j]);
    })
  );
  for (const [key, cells] of fixByFmt) {
    const fmt = key.slice(key.indexOf("|") + 1);
    fixes.push({ kind: "number_format", cells, format: fmt, note: `số bị làm tròn khi in ở ${list(cells.map(([r, c]) => a1(r, c)))}: đã đổi định dạng thành "${fmt}"` });
  }
  if (roundWarn.length) warnings.push(`số hiện ít chữ số thập phân hơn giá trị thật ở ${list(roundWarn)} (ô công thức hoặc nhiều chữ số lẻ, add-in không tự sửa): kiểm lại có cần hiện thêm chữ số không`);
  if (otherRound.length) warnings.push(`số bị làm tròn khi in ở ${list(otherRound)} (định dạng riêng, add-in không tự sửa): thêm chữ số thập phân vào định dạng`);

  // 5. Chữ bảng mã cũ, phông cũ
  const legacyText: string[] = [];
  const legacyFont: string[] = [];
  g.cells.forEach((r, i) =>
    r.forEach((c, j) => {
      const t = String(c.text ?? "");
      if (!t.trim() || typeof c.value === "number") return;
      const addr = a1(g.row0 + i, g.col0 + j);
      if (guessLegacy(t)) legacyText.push(addr);
      else if (legacyFontEncoding(c.font.name || "")) legacyFont.push(addr);
    })
  );
  if (legacyText.length)
    warnings.push(`còn chữ gõ bằng bảng mã cũ (TCVN3/VNI) ở ${list(legacyText)}: gọi excel_text_tools action "convert_legacy" cho các ô này rồi mới báo xong`);
  if (legacyFont.length) warnings.push(`ô dùng phông bảng mã cũ (.VnTime, VNI-…) ở ${list(legacyFont)}: chữ Unicode trong phông này in ra lỗi; đổi phông giống các ô còn lại`);

  return { fixes, warnings };
}

/** Câu nối vào kết quả `excel_page_setup` */
export function printCheckNote(c: PrintCheck): string {
  const parts = [...c.fixes.map((f) => f.note), ...c.warnings.map((w) => "CHÚ Ý: " + w)];
  return parts.length ? `Soát bản in: ${parts.join("; ")}.` : "Soát bản in: không thấy lỗi (vùng in có dòng tiêu đề, cột vừa chữ, chữ đọc được trên nền, số không bị làm tròn, không còn mã cũ).";
}
