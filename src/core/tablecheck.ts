/** Soát bảng dữ liệu Excel bằng mã, chỉ đọc (4/12/2026 — học từ Kutools: phép kiểm chạy bằng mã, AI chỉ đọc kết quả).
 *  Bắt lỗi nhập liệu làm SUM, lọc, sắp xếp, tra cứu sai mà mắt khó thấy:
 *  - number_as_text: số lưu dạng chữ ("150.000.000" gõ ở ô chữ) — SUM bỏ qua;
 *  - date_as_text: ngày dạng chữ lẫn trong cột ngày thật — sắp xếp, lọc sai;
 *  - text_in_numbers: chữ lẫn trong cột số ("5 tỷ", "chưa có") — SUM bỏ qua;
 *  - lost_leading_zero: mã có số 0 đầu (CCCD, mã số) bị Excel đổi thành số, mất số 0; số > 15 chữ số bị làm tròn;
 *  - spaces: dấu cách đầu / cuối / đôi, dấu cách không ngắt, ký tự ẩn, chữ Unicode tổ hợp — dò tìm, so trùng sai;
 *  - duplicate_row / duplicate_key: dòng trùng hết (bỏ cột STT), trùng mã (cột CCCD, MST, mã căn… hoặc cột chỉ định);
 *  - stt: số thứ tự lặp, nhảy, lùi;
 *  - number_format: định dạng số lệch trong một cột;
 *  - rounded_display: ô hiện số làm tròn khác giá trị thật (75,25 hiện 75);
 *  - name_variant: cùng một tên viết khác (hoa/thường, khoảng trắng, kiểu bỏ dấu hoà/hòa) — chỉ báo, KHÔNG gộp
 *    (tên khác chữ cái như "An" / "Ân" là hai người, không báo).
 *  Bỏ qua: dòng trống, dòng tổng ("Tổng", "Cộng"), ô lỗi công thức. Ưu tiên không báo nhầm. */
import { dateTextToSerial, isDateNumberFormat } from "./datetext";
import { decimalsOf, formatDecimals } from "./exceldisplay";
import { parseCellNumber } from "./vn/vnnumber";
import { retone } from "./vn/vntext";

export type TableIssueKind =
  | "number_as_text"
  | "date_as_text"
  | "text_in_numbers"
  | "lost_leading_zero"
  | "spaces"
  | "duplicate_row"
  | "duplicate_key"
  | "stt"
  | "number_format"
  | "rounded_display"
  | "name_variant";

export const TABLE_ISSUE_KINDS: TableIssueKind[] = [
  "number_as_text",
  "text_in_numbers",
  "date_as_text",
  "lost_leading_zero",
  "duplicate_key",
  "duplicate_row",
  "stt",
  "spaces",
  "name_variant",
  "number_format",
  "rounded_display",
];

export interface TableIssue {
  kind: TableIssueKind;
  /** Chữ cái cột ("D"); trống với dòng trùng */
  column: string;
  /** Ô đầu tiên (địa chỉ không kèm sheet) */
  cell: string;
  /** Tối đa MAX_CELLS ô */
  cells: string[];
  count: number;
  message: string;
}

export interface TableCheckInput {
  /** Giá trị thật (số, chữ, true/false) */
  values: any[][];
  /** Công thức; ô hằng là chính giá trị. Không có thì coi mọi ô là ô hằng */
  formulas?: any[][];
  /** Định dạng số từng ô */
  formats?: any[][];
  /** Ô trên trái của vùng (0-based) */
  origin: { row: number; col: number };
  /** true / false / undefined = tự đoán dòng tiêu đề */
  hasHeaders?: boolean;
  /** Cột so trùng mã (chỉ số trong vùng, 0-based); không có thì tự nhận theo tiêu đề (CCCD, MST, mã căn…) */
  keyColumns?: number[];
}

export interface TableCheckResult {
  /** Chỉ số dòng tiêu đề trong vùng (-1 = không có) */
  headerRow: number;
  columns: string[];
  rows: number;
  issues: TableIssue[];
  counts: Partial<Record<TableIssueKind, number>>;
}

export const MAX_CELLS = 8;
export const MAX_TABLE_ISSUES = 60;
/** Tỷ lệ tối thiểu để coi một cột là "cột số" / "cột ngày" / "cột chữ" */
const MAJORITY = 0.7;

const colLetters = (c: number): string => {
  let s = "";
  let n = c + 1;
  while (n > 0) {
    const m = (n - 1) % 26;
    s = String.fromCharCode(65 + m) + s;
    n = Math.floor((n - 1) / 26);
  }
  return s;
};

/** Bỏ dấu, chữ thường — để so tiêu đề */
export const foldVi = (s: string): string =>
  String(s ?? "")
    .normalize("NFD")
    .replace(/[\u0300-\u036f]/g, "")
    .replace(/đ/g, "d")
    .replace(/Đ/g, "D")
    .toLowerCase()
    .replace(/\s+/g, " ")
    .trim();

const isEmpty = (v: any) => v === "" || v === null || v === undefined;
const isFormula = (f: any) => typeof f === "string" && f.startsWith("=");
const isErrorText = (v: any) => typeof v === "string" && /^#(N\/A|DIV\/0!|VALUE!|REF!|NAME\?|NUM!|NULL!|SPILL!|CALC!|FIELD!|BLOCKED!|CONNECT!|BUSY!|UNKNOWN!|GETTING_DATA)$/.test(v);
/** Chữ giữ chỗ hay gặp trong cột số: không tính là lỗi */
const PLACEHOLDER = /^(?:[-–—x×\/.*]+|n\/?a|k|không|khong|ko|chưa có|chua co|trống|không có)$/i;
const TOTAL_ROW = /^(tong|cong|tong cong|cong don|luy ke|total|sub ?total|grand total)\b/;
const STT_HEADER = /^(stt|tt|so tt|so thu tu|no\.?)$/;
/** Tiêu đề cột mã riêng của từng người / căn / hợp đồng: so trùng, giữ số 0 đầu */
const ID_HEADER = /(cccd|cmnd|can cuoc|chung minh|ho chieu|passport|ma so thue|\bmst\b|ma can|ma ho|ma khach|ma kh\b|ma nv|ma nhan vien|ma hd|so hop dong|so hd\b|\bma\b)/;
/** Cột mã có thể trùng giữa các dòng (cả nhà một số điện thoại, một thửa nhiều hộ): chỉ giữ số 0 đầu, không so trùng */
const CODE_HEADER = /(dien thoai|\bsdt\b|\bdt\b|so tai khoan|\bstk\b|so thua|thua dat so|to ban do|so to\b|ma so\b|ma buu)/;
const ROMAN_OR_LETTER = /^(?:[IVXLC]+|[A-Z]|[a-zđ])[.)]?$/;
const INVISIBLE = /[\u00A0\u2007\u202F\u200B-\u200D\u2060\uFEFF]/;
// eslint-disable-next-line no-control-regex
const CONTROL = /[\u0000-\u0009\u000B-\u001F\u007F]/;

const isTextConst = (v: any, f: any) => typeof v === "string" && v !== "" && !isFormula(f) && !isErrorText(v);
const isNum = (v: any) => typeof v === "number" && Number.isFinite(v);

/** Khóa so tên: NFC, kiểu bỏ dấu mới, chữ thường, gộp khoảng trắng */
export const nameKey = (s: string): string => retone(String(s).normalize("NFC"), "new").toLowerCase().replace(/\s+/g, " ").trim();
const tidy = (s: string) => String(s).normalize("NFC").replace(/\s+/g, " ").trim();

/** Dòng tiêu đề trong 5 dòng đầu: dòng đầu tiên có ≥ 2 ô chữ (không phải số), không ô số nào, và có dòng dữ liệu bên dưới */
function findHeader(values: any[][], hasHeaders?: boolean): number {
  if (hasHeaders === false) return -1;
  const width = Math.max(0, ...values.map((r) => r.length));
  for (let r = 0; r < Math.min(5, values.length - 1); r++) {
    const row = values[r] || [];
    const filled = row.filter((v) => !isEmpty(v));
    if (!filled.length) continue;
    const textual = filled.every((v) => typeof v === "string" && parseCellNumber(v) === null && dateTextToSerial(v) === null);
    if (textual && filled.length >= Math.min(2, width)) return r;
    if (!textual) break;
  }
  return hasHeaders ? 0 : -1;
}

export function checkTable(input: TableCheckInput): TableCheckResult {
  const V = input.values || [];
  const F = input.formulas || V;
  const NF = input.formats || [];
  const width = Math.max(0, ...V.map((r) => r.length));
  const at = (r: number, c: number) => `${colLetters(input.origin.col + c)}${input.origin.row + r + 1}`;
  const header = findHeader(V, input.hasHeaders);
  const names = Array.from({ length: width }, (_, c) => (header >= 0 ? String(V[header]?.[c] ?? "").replace(/\s+/g, " ").trim() : ""));
  const label = (c: number) => `cột ${colLetters(input.origin.col + c)}${names[c] ? ` “${names[c].slice(0, 40)}”` : ""}`;
  const folded = names.map(foldVi);

  // Dòng dữ liệu: sau tiêu đề, bỏ dòng trống và dòng tổng
  const dataRows: number[] = [];
  for (let r = header + 1; r < V.length; r++) {
    const row = V[r] || [];
    if (row.every(isEmpty)) continue;
    const isTotal = row.some((v, c) => typeof v === "string" && !isFormula(F[r]?.[c]) && TOTAL_ROW.test(foldVi(v)));
    if (isTotal) continue;
    dataRows.push(r);
  }

  const issues: TableIssue[] = [];
  const push = (kind: TableIssueKind, column: number | null, cells: string[], message: string) => {
    if (!cells.length) return;
    issues.push({ kind, column: column === null ? "" : colLetters(input.origin.col + column), cell: cells[0], cells: cells.slice(0, MAX_CELLS), count: cells.length, message });
  };
  const more = (cells: string[]) => `${cells.slice(0, 5).join(", ")}${cells.length > 5 ? ` và ${cells.length - 5} ô khác` : ""}`;

  const sttCols = new Set<number>();
  const idCols = new Set<number>(input.keyColumns || []);
  const codeCols = new Set<number>();
  for (let c = 0; c < width; c++) {
    if (STT_HEADER.test(folded[c])) sttCols.add(c);
    else if (folded[c] && ID_HEADER.test(folded[c])) {
      codeCols.add(c);
      if (!input.keyColumns) idCols.add(c);
    } else if (folded[c] && CODE_HEADER.test(folded[c])) codeCols.add(c);
  }
  // Không có tiêu đề: cột đầu là STT khi ≥ 80% ô là số nguyên và ô đầu là 1
  if (header < 0 && width > 1 && dataRows.length >= 3) {
    const ints = dataRows.map((r) => V[r]?.[0]).filter((v) => isNum(v) && Number.isInteger(v));
    if (ints.length >= 0.8 * dataRows.length && ints[0] === 1) sttCols.add(0);
  }

  for (let c = 0; c < width; c++) {
    const cells = dataRows.map((r) => ({ r, v: V[r]?.[c], f: F[r]?.[c], nf: String(NF[r]?.[c] ?? ""), a: at(r, c) })).filter((x) => !isEmpty(x.v) && !isErrorText(x.v));
    if (!cells.length) continue;
    const nums = cells.filter((x) => isNum(x.v));
    const dates = nums.filter((x) => isDateNumberFormat(x.nf));
    const plainNums = nums.filter((x) => !isDateNumberFormat(x.nf));
    const texts = cells.filter((x) => isTextConst(x.v, x.f));
    const isId = codeCols.has(c);
    const isStt = sttCols.has(c);

    // Khoảng trắng, ký tự ẩn (mọi ô chữ hằng)
    const spaceCells: string[] = [];
    const kinds = new Set<string>();
    for (const x of texts) {
      const s = x.v as string;
      const k: string[] = [];
      if (/^\s|\s$/.test(s.replace(/\n/g, "x"))) k.push("dấu cách đầu/cuối");
      if (/\S {2,}\S/.test(s)) k.push("dấu cách đôi");
      if (INVISIBLE.test(s)) k.push("dấu cách không ngắt / ký tự ẩn");
      if (CONTROL.test(s)) k.push("ký tự điều khiển");
      if (s !== s.normalize("NFC")) k.push("chữ Unicode tổ hợp");
      if (k.length) {
        spaceCells.push(x.a);
        k.forEach((y) => kinds.add(y));
      }
    }
    push("spaces", c, spaceCells, `${label(c)}: ${spaceCells.length} ô có ${[...kinds].join(", ")} (${more(spaceCells)}) — tìm, lọc, so trùng sẽ lệch. Sửa: nút “Chuẩn hóa chữ” (excel_text_tools normalize).`);

    if (isStt) continue; // STT kiểm riêng bên dưới

    // Mã có số 0 đầu bị đổi thành số; số dài quá 15 chữ số bị làm tròn
    const zeroTexts = texts.filter((x) => /^0\d{5,}$/.test(String(x.v).trim()));
    if (isId || zeroTexts.length >= 3) {
      // Số điện thoại Việt Nam luôn bắt đầu bằng 0: ô số trong cột điện thoại là đã mất số 0. CCCD 12 chữ số bắt đầu "0xx" → còn 10–11 chữ số
      // (CMND cũ 9 chữ số là đúng, không báo).
      const phone = /dien thoai|\bsdt\b|\bdt\b/.test(folded[c]);
      const len = /cccd|can cuoc/.test(folded[c]) ? 12 : mode(zeroTexts.map((x) => String(x.v).trim().length).concat(texts.filter((x) => /^\d{6,}$/.test(String(x.v).trim())).map((x) => String(x.v).trim().length)));
      const short = (n: number) => (phone ? n >= 1e7 : !!len && String(n).length < len && String(n).length >= len - 2);
      const lost = nums.filter((x) => Number.isInteger(x.v) && x.v > 0 && !isDateNumberFormat(x.nf) && (short(x.v) || x.v >= 1e15));
      if (lost.length) {
        const big = lost.some((x) => x.v >= 1e15);
        push(
          "lost_leading_zero",
          c,
          lost.map((x) => x.a),
          `${label(c)}: ${lost.length} ô mã lưu dạng số${len ? ` (ngắn hơn ${len} chữ số: mất số 0 đầu)` : ""}${big ? "; số trên 15 chữ số đã bị Excel làm tròn" : ""} (${more(lost.map((x) => x.a))}). Sửa: định dạng ô là chữ (@) rồi gõ lại đủ số, đối chiếu giấy tờ gốc.`
        );
      }
    }
    if (isId) continue; // cột mã: chữ số là chủ ý, không báo "số dạng chữ"

    // Số dạng chữ
    const numericShare = (nums.length + 0.0001) / cells.length;
    const asText = texts.filter((x) => {
      const s = String(x.v);
      const p = parseCellNumber(s);
      if (!p) return false;
      return plainNums.length >= 0.3 * cells.length || /\d[.,]\d/.test(s);
    });
    if (asText.length && !(dates.length && !plainNums.length)) {
      push("number_as_text", c, asText.map((x) => x.a), `${label(c)}: ${asText.length} ô số lưu dạng chữ (${more(asText.map((x) => x.a))}, ví dụ “${String(asText[0].v).slice(0, 20)}”) — SUM, sắp xếp bỏ qua các ô này. Sửa: nút “Chữ số → số” (excel_text_tools text_to_number).`);
    }

    // Chữ lẫn trong cột số
    if (plainNums.length >= 3 && plainNums.length / cells.length >= MAJORITY) {
      const odd = texts.filter((x) => !parseCellNumber(String(x.v)) && dateTextToSerial(x.v) === null && !PLACEHOLDER.test(String(x.v).trim()));
      push("text_in_numbers", c, odd.map((x) => x.a), `${label(c)} là cột số nhưng có ${odd.length} ô chữ (${more(odd.map((x) => x.a))}, ví dụ “${String(odd[0]?.v ?? "").slice(0, 25)}”) — SUM bỏ qua. Xem lại: tách chữ sang cột Ghi chú, ô số chỉ để số.`);
    }

    // Ngày dạng chữ
    const dateTexts = texts.filter((x) => dateTextToSerial(String(x.v).trim()) !== null);
    if (dateTexts.length && (dates.length >= 1 || /\bngay\b|date/.test(folded[c]))) {
      push("date_as_text", c, dateTexts.map((x) => x.a), `${label(c)}: ${dateTexts.length} ô ngày lưu dạng chữ (${more(dateTexts.map((x) => x.a))}) — sắp xếp, lọc theo ngày, tính số ngày sẽ sai. Sửa: nút “Chữ → ngày dd/mm/yyyy” (excel_text_tools text_to_date).`);
    }

    // Định dạng số lệch trong cột (chỉ ô số không phải ngày, cột có ≥ 5 số)
    if (plainNums.length >= 5) {
      const groups = new Map<string, string[]>();
      for (const x of plainNums) {
        const k = x.nf || "General";
        groups.set(k, [...(groups.get(k) || []), x.a]);
      }
      if (groups.size > 1) {
        const sorted = [...groups.entries()].sort((a, b) => b[1].length - a[1].length);
        const [main, mainCells] = sorted[0];
        if (mainCells.length / plainNums.length >= MAJORITY) {
          const odd = sorted.slice(1).flatMap(([, cs]) => cs);
          const kindsOf = sorted.slice(1).map(([k]) => `“${k}”`).slice(0, 3).join(", ");
          push("number_format", c, odd, `${label(c)}: ${odd.length} ô định dạng số khác phần lớn cột (${kindsOf} thay vì “${main}”) (${more(odd)}) — bản in hiện lệch kiểu số.`);
        }
      }
    }

    // Ô hằng hiện số làm tròn khác giá trị thật
    const rounded = plainNums.filter((x) => {
      if (isFormula(x.f)) return false;
      const fd = formatDecimals(x.nf);
      if (!fd) return false;
      return decimalsOf(fd.percent ? x.v * 100 : x.v) > fd.decimals;
    });
    push("rounded_display", c, rounded.map((x) => x.a), `${label(c)}: ${rounded.length} ô số gõ tay hiện bị làm tròn (${more(rounded.map((x) => x.a))}, ví dụ giá trị ${rounded[0]?.v} hiện ít chữ số lẻ hơn) — bản in khác số thật. Sửa: tăng số chữ số thập phân của định dạng.`);

    // Cùng một tên viết khác nhau (cột chữ)
    if (texts.length >= 2 && texts.length / cells.length >= MAJORITY && numericShare < 0.3) {
      const groups = new Map<string, { raw: Map<string, string>; cells: string[] }>();
      for (const x of texts) {
        const s = String(x.v);
        if (!/\p{L}/u.test(s)) continue;
        const k = nameKey(s);
        const g = groups.get(k) || { raw: new Map(), cells: [] };
        const t = tidy(s);
        if (!g.raw.has(t)) g.raw.set(t, x.a);
        g.cells.push(x.a);
        groups.set(k, g);
      }
      for (const g of groups.values()) {
        if (g.raw.size < 2) continue;
        const shown = [...g.raw.entries()].slice(0, 3).map(([t, a]) => `“${t.slice(0, 40)}” (${a})`).join(" / ");
        push("name_variant", c, [...g.raw.values()], `${label(c)}: cùng một tên viết khác nhau ${shown} — lọc, đếm, tra cứu sẽ tách làm nhiều. Chỉ báo, không tự gộp: kiểm giấy tờ rồi sửa cho thống nhất.`);
      }
    }
  }

  // Số thứ tự
  for (const c of sttCols) {
    const bad: string[] = [];
    const notes: string[] = [];
    let prev: number | null = null;
    let afterMarker = true;
    for (const r of dataRows) {
      const v = V[r]?.[c];
      if (isEmpty(v)) continue;
      const n = isNum(v) ? v : typeof v === "string" && /^\d+$/.test(v.trim()) ? Number(v.trim()) : NaN;
      if (!Number.isInteger(n)) {
        if (typeof v === "string" && ROMAN_OR_LETTER.test(v.trim())) afterMarker = true;
        continue;
      }
      if (prev !== null) {
        if (n === prev) notes.push(`${at(r, c)}: số ${n} lặp lại`);
        else if (n === 1 && afterMarker) {
          /* đánh lại từ 1 sau dòng nhóm (I, II, A, B): đúng */
        } else if (n > prev + 1) notes.push(`${at(r, c)}: nhảy từ ${prev} lên ${n} (thiếu ${prev + 1 === n - 1 ? prev + 1 : `${prev + 1}–${n - 1}`})`);
        else if (n < prev) notes.push(`${at(r, c)}: lùi từ ${prev} về ${n}`);
        if (notes.length > bad.length) bad.push(at(r, c));
      }
      prev = n;
      afterMarker = false;
    }
    push("stt", c, bad, `${label(c)} (số thứ tự): ${notes.slice(0, 5).join("; ")}${notes.length > 5 ? `; và ${notes.length - 5} chỗ khác` : ""}.`);
  }

  // Dòng trùng hết (bỏ cột STT) và trùng mã
  const keyOf = (r: number, cols: number[]) =>
    cols
      .map((c) => {
        const v = V[r]?.[c];
        return typeof v === "string" ? tidy(v).toLowerCase() : isEmpty(v) ? "" : String(v);
      })
      .join("\u0001");
  const rowCols = Array.from({ length: width }, (_, c) => c).filter((c) => !sttCols.has(c));
  const seen = new Map<string, number>();
  const dupRows: { r: number; first: number }[] = [];
  for (const r of dataRows) {
    if (rowCols.filter((c) => !isEmpty(V[r]?.[c])).length < 2) continue;
    const k = keyOf(r, rowCols);
    if (seen.has(k)) dupRows.push({ r, first: seen.get(k)! });
    else seen.set(k, r);
  }
  if (dupRows.length) {
    const rowNo = (r: number) => input.origin.row + r + 1;
    const cells = dupRows.map((d) => at(d.r, 0));
    const list = dupRows.slice(0, 5).map((d) => `dòng ${rowNo(d.r)} trùng dòng ${rowNo(d.first)}`).join(", ");
    push("duplicate_row", null, cells, `${dupRows.length} dòng trùng hết nội dung${sttCols.size ? " (không tính cột STT)" : ""}: ${list}${dupRows.length > 5 ? `, và ${dupRows.length - 5} dòng khác` : ""}. Xóa: nút “Xóa dòng trùng” (excel_clean_data remove_duplicates) — xem kỹ trước khi xóa.`);
  }
  const dupRowSet = new Set(dupRows.map((d) => d.r));
  for (const c of idCols) {
    if (c >= width) continue;
    const seenK = new Map<string, number>();
    const hits: { r: number; first: number; v: string }[] = [];
    for (const r of dataRows) {
      const v = V[r]?.[c];
      if (isEmpty(v) || isErrorText(v) || dupRowSet.has(r)) continue;
      const k = typeof v === "string" ? v.replace(/\s+/g, "").toLowerCase() : String(v);
      if (!k || PLACEHOLDER.test(k)) continue;
      if (seenK.has(k)) hits.push({ r, first: seenK.get(k)!, v: String(v) });
      else seenK.set(k, r);
    }
    if (hits.length) {
      const list = hits.slice(0, 5).map((h) => `${at(h.r, c)} trùng ${at(h.first, c)} (“${h.v.slice(0, 25)}”)`).join(", ");
      push("duplicate_key", c, hits.map((h) => at(h.r, c)), `${label(c)}: ${hits.length} mã trùng mà dòng khác nhau — ${list}${hits.length > 5 ? `, và ${hits.length - 5} chỗ khác` : ""}. Xem lại: nhập trùng hay hai người / hai căn khác nhau bị gõ cùng mã.`);
    }
  }

  const order = (k: TableIssueKind) => TABLE_ISSUE_KINDS.indexOf(k);
  issues.sort((a, b) => order(a.kind) - order(b.kind));
  const counts: Partial<Record<TableIssueKind, number>> = {};
  for (const i of issues) counts[i.kind] = (counts[i.kind] || 0) + i.count;
  return { headerRow: header, columns: names, rows: dataRows.length, issues: issues.slice(0, MAX_TABLE_ISSUES), counts };
}

function mode(xs: number[]): number {
  if (!xs.length) return 0;
  const m = new Map<number, number>();
  xs.forEach((x) => m.set(x, (m.get(x) || 0) + 1));
  return [...m.entries()].sort((a, b) => b[1] - a[1] || b[0] - a[0])[0][0];
}

/** Tóm tắt một dòng cho người đọc */
export const TABLE_KIND_VI: Record<TableIssueKind, string> = {
  number_as_text: "số dạng chữ",
  text_in_numbers: "chữ lẫn trong cột số",
  date_as_text: "ngày dạng chữ",
  lost_leading_zero: "mã mất số 0 / bị làm tròn",
  duplicate_key: "mã trùng",
  duplicate_row: "dòng trùng",
  stt: "số thứ tự lệch",
  spaces: "khoảng trắng, ký tự ẩn",
  name_variant: "tên viết khác nhau",
  number_format: "định dạng số lệch",
  rounded_display: "số hiện bị làm tròn",
};

export function tableBrief(counts: Partial<Record<TableIssueKind, number>>): string {
  const parts = TABLE_ISSUE_KINDS.filter((k) => counts[k]).map((k) => `${TABLE_KIND_VI[k]}: ${counts[k]}`);
  return parts.length ? parts.join("; ") : "không thấy lỗi nhập liệu";
}
