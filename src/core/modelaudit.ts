/** Kiểm toán mô hình bảng tính bằng mã (Đợt 4), không tốn token: hằng số gõ cứng nằm giữa dãy công thức, công thức lệch so với
 *  hai bên, tỷ lệ gõ thẳng trong công thức, liên kết ra tệp ngoài. Hàm thuần: nhận lưới công thức kiểu R1C1 (cùng một công thức kéo
 *  sang ô khác thì chuỗi R1C1 giống hệt nhau) và trả "điểm cần xem". Ưu tiên không báo nhầm: chỉ xét ô nằm GIỮA dãy (đầu và cuối
 *  dãy thường là nhãn, số đầu vào hoặc dòng tổng). */
import { formulaRisksOf, stripStrings } from "./formularisk";
import { MODEL_CODES, withCodes } from "./findingcodes";

export type AuditKind = "hardcoded" | "inconsistent" | "embedded_rate" | "external_link" | "npv_year0";

export interface AuditFinding {
  kind: AuditKind;
  /** Mã trong sổ mã chung (findingcodes.ts) */
  code?: string;
  /** Ô đầu tiên của phát hiện, ví dụ "D6" */
  cell: string;
  /** Số ô cùng phát hiện (cùng một mẫu công thức) */
  count: number;
  /** Các ô (tối đa 12) */
  cells: string[];
  detail: string;
  /** Công thức gợi ý (npv_year0) */
  suggestion?: string;
  /** "possible" = chỉ nghi (npv_year0 đoán theo độ lớn, không có nhãn kỳ 0): hỏi lại người dùng, mức thấp hơn điểm đã chắc */
  level?: "possible";
}

export interface AuditInput {
  /** formulasR1C1 của vùng: chuỗi bắt đầu bằng "=" là công thức, số là hằng số, còn lại là chữ / trống */
  r1c1: any[][];
  /** formulas kiểu A1 (để hiện cho người đọc); thiếu thì dùng r1c1 */
  formulas?: any[][];
  /** Ô trên-trái của vùng: cột, hàng tính từ 0 */
  origin: { col: number; row: number };
  addr: (col: number, row: number) => string;
  /** Giá trị của vùng (cùng kích thước r1c1) — cần cho npv_year0; thiếu thì bỏ phép kiểm đó */
  values?: any[][];
  /** Tên sheet đang soát: tham chiếu "Sheet!B5:B15" cùng tên sheet này vẫn đọc được giá trị */
  sheet?: string;
}

export interface AuditResult {
  findings: AuditFinding[];
  counts: Record<AuditKind, number>;
  scanned: { cells: number; formulas: number; constants: number };
}

const isF = (v: any): v is string => typeof v === "string" && v.startsWith("=");
const isNum = (v: any) => typeof v === "number" && Number.isFinite(v);

/** Số gõ thẳng trong công thức đáng xem: số thập phân (0.05, 1.1) hoặc phần trăm (10%). Số nguyên (1, 12, 100, 365) bỏ qua vì
 *  thường là hằng số kỹ thuật (số tháng, làm tròn, chỉ số cột). Chuỗi và tên sheet trong nháy không tính. */
export function embeddedRates(formula: string): string[] {
  // Bỏ chuỗi, tên sheet trong nháy và phần trong ngoặc vuông (tên cột của bảng như [VAT 10%], [Phí bảo trì 2%])
  let code = stripStrings(String(formula ?? "")).replace(/'(?:[^']|'')*'(?=\s*!)/g, "S");
  for (let k = 0; k < 4 && /\[[^\[\]]*\]/.test(code); k++) code = code.replace(/\[[^\[\]]*\]/g, "T");
  const out: string[] = [];
  // Dấu phẩy là dấu ngăn tham số, không phải dấu thập phân: chỉ nhận số có dấu chấm, hoặc số kèm %
  const re = /(?<![\p{L}_$.\d])(\d+\.\d+%?|\d+%)(?![\d.]*[\p{L}_(!:])/gu;
  let m: RegExpExecArray | null;
  while ((m = re.exec(code))) out.push(m[1]);
  return [...new Set(out)];
}

export function auditModel(input: AuditInput): AuditResult {
  const g = input.r1c1 || [];
  const a1 = input.formulas || g;
  const rows = g.length;
  const cols = rows ? Math.max(...g.map((r) => (Array.isArray(r) ? r.length : 0))) : 0;
  const at = (i: number, j: number) => (i >= 0 && j >= 0 && i < rows && j < cols ? g[i]?.[j] : undefined);
  const name = (i: number, j: number) => input.addr(input.origin.col + j, input.origin.row + i);
  const show = (i: number, j: number) => {
    const f = String(a1[i]?.[j] ?? g[i]?.[j] ?? "");
    return f.length > 80 ? f.slice(0, 79) + "…" : f;
  };
  /** Ô (i, j) nằm kẹp giữa hai công thức cùng mẫu theo hàng / theo cột */
  const sandH = (i: number, j: number) => isF(at(i, j - 1)) && at(i, j - 1) === at(i, j + 1);
  const sandV = (i: number, j: number) => isF(at(i - 1, j)) && at(i - 1, j) === at(i + 1, j);
  /** Khung công thức: bỏ số (trong địa chỉ R1C1 và hằng số) để so hai công thức chỉ khác địa chỉ */
  // Chỉ bỏ số trong địa chỉ R1C1 (R5, C[-2]); hằng số giữ nguyên: "*1.05" ở năm cuối khác "*1.03" là chủ ý, không phải vùng hụt (soát mã 22/11)
  const skel = (f: string) => f.replace(/([RC])(\[-?\d+\]|\d+)/g, "$1#");
  const findings: AuditFinding[] = [];
  let formulas = 0;
  let constants = 0;
  const embedded = new Map<string, { cells: [number, number][]; rates: string[] }>();
  const external: [number, number][] = [];

  for (let i = 0; i < rows; i++) {
    for (let j = 0; j < cols; j++) {
      const v = at(i, j);
      const L = at(i, j - 1);
      const R = at(i, j + 1);
      const U = at(i - 1, j);
      const D = at(i + 1, j);
      if (isNum(v)) {
        constants++;
        // Hằng số nằm giữa hai công thức cùng mẫu (theo hàng hoặc theo cột): nhiều khả năng một ô công thức bị gõ đè.
        // Nhưng nếu ô liền kề theo chiều kia cũng là số nhập tay thì đây là cả một hàng / cột số liệu nhập (hàng "Số căn" giữa hai hàng
        // công thức, cột "Thực hiện" xen giữa các cột "Kế hoạch", hàng tiêu đề năm): không phải gõ đè — soát mã 16/11/2026, #13
        // Đợt 12 (bài X5): chỉ coi là cột / hàng nhập liệu khi ô số liền kề CŨNG nằm kẹp giữa hai công thức cùng mẫu như ô này.
        // Trước đây hễ ô trên hoặc dưới là số thì bỏ qua → bỏ sót F4 (38,4 giữa hàng Doanh thu) vì F5 thuộc hàng chi phí nhập tay.
        const h = sandH(i, j) && !(isNum(U) && sandH(i - 1, j)) && !(isNum(D) && sandH(i + 1, j));
        const vv = sandV(i, j) && !(isNum(L) && sandV(i, j - 1)) && !(isNum(R) && sandV(i, j + 1));
        if (h || vv) {
          const [pi, pj] = h ? [i, j - 1] : [i - 1, j];
          findings.push({
            kind: "hardcoded",
            cell: name(i, j),
            count: 1,
            cells: [name(i, j)],
            detail: `Ô ${name(i, j)} là số gõ cứng (${v}) nằm giữa dãy công thức theo ${h ? "hàng" : "cột"}; hai ô bên cạnh cùng công thức ${show(pi, pj)}`,
          });
        }
        continue;
      }
      if (!isF(v)) continue;
      formulas++;
      // Lệch so với hai bên: hai bên cùng mẫu, mẫu đó còn lặp thêm ít nhất một ô nữa (dãy thật), và ô này không khớp với dãy theo chiều kia
      const hRun = isF(L) && isF(R) && L === R && (at(i, j - 2) === L || at(i, j + 2) === R);
      const vRun = isF(U) && isF(D) && U === D && (at(i - 2, j) === U || at(i + 2, j) === D);
      const hOdd = hRun && v !== L;
      const vOdd = vRun && v !== U;
      const hMatch = v === L || v === R;
      const vMatch = v === U || v === D;
      // Đợt 12 (bài X5, K8 =SUM(C8:I8) thiếu cột J): ô CUỐI một dãy ≥ 3 ô cùng mẫu, cùng khung công thức nhưng khác địa chỉ
      // (vùng SUM hụt một ô, tham chiếu trượt). Khung khác (dòng tổng SUM sau dãy nhân) thì không báo — ưu tiên không báo nhầm.
      const endV = !vRun && isF(U) && v !== U && at(i - 2, j) === U && at(i - 3, j) === U && !isF(D) && skel(v) === skel(U);
      const endH = !hRun && isF(L) && v !== L && at(i, j - 2) === L && at(i, j - 3) === L && !isF(R) && skel(v) === skel(L);
      if ((endV && !hMatch) || (endH && !vMatch)) {
        const [pi, pj] = endV && !hMatch ? [i - 1, j] : [i, j - 1];
        findings.push({
          kind: "inconsistent",
          cell: name(i, j),
          count: 1,
          cells: [name(i, j)],
          detail: `Công thức cuối dãy ở ${name(i, j)} (${show(i, j)}) khác địa chỉ so với các ô cùng ${endV && !hMatch ? "cột" : "hàng"} phía trước (${show(pi, pj)}): vùng hoặc tham chiếu có thể bị hụt, trượt`,
        });
      }
      if ((hOdd && !vMatch) || (vOdd && !hMatch)) {
        const [pi, pj] = hOdd && !vMatch ? [i, j - 1] : [i - 1, j];
        findings.push({
          kind: "inconsistent",
          cell: name(i, j),
          count: 1,
          cells: [name(i, j)],
          detail: `Công thức ở ${name(i, j)} (${show(i, j)}) lệch so với các ô cùng ${hOdd && !vMatch ? "hàng" : "cột"} (ô bên cạnh: ${show(pi, pj)})`,
        });
      }
      const rates = embeddedRates(String(a1[i]?.[j] ?? v));
      if (rates.length) {
        const e = embedded.get(v) || { cells: [], rates };
        e.cells.push([i, j]);
        embedded.set(v, e);
      }
      if (formulaRisksOf(String(a1[i]?.[j] ?? v)).some((x) => x.what === "liên kết tệp ngoài")) external.push([i, j]);
    }
  }
  if (input.values && input.formulas) {
    for (let i = 0; i < rows; i++)
      for (let j = 0; j < cols; j++) {
        const f = a1[i]?.[j];
        if (!isF(f) || !/NPV/i.test(f)) continue;
        // Một ô có nhiều lời gọi NPV sai: gộp thành MỘT điểm, công thức gợi ý sửa tất cả (phản biện Gemini V7)
        const hs = npvYear0(f, { values: input.values, origin: input.origin, sheet: input.sheet, addr: input.addr });
        if (!hs.length) continue;
        const why = hs
          .map(
            (h) =>
              `${h.first} (${h.value}${
                h.label ? `, nhãn kỳ “${h.label}”` : h.calendar ? `, nhãn là năm dương lịch (“${h.calendar}”), không rõ kỳ 0 nhưng lớn hơn hẳn các kỳ sau` : ", không có nhãn kỳ nhưng lớn hơn hẳn các kỳ sau"
              })`
          )
          .join("; ");
        // Kiểm định ChatGPT: chỉ đoán theo độ lớn (không có nhãn kỳ 0) thì là câu hỏi, mức "possible" — thấp hơn điểm có nhãn kỳ 0
        const possible = hs.every((h) => h.possible);
        findings.push({
          kind: "npv_year0",
          cell: name(i, j),
          count: 1,
          cells: [name(i, j)],
          detail: possible
            ? `${name(i, j)} (${show(i, j)}): có thể dòng tiền đầu là khoản đầu tư năm 0 — kiểm tra lại (${why}). Nếu đúng thì NPV() đang chiết khấu cả khoản đó thêm một kỳ; nên viết ${hs[0].suggestion}. Nếu dòng đầu là cuối kỳ 1 thì công thức đúng. Dòng tiền không đều kỳ (theo ngày) thì dùng XNPV.`
            : `${name(i, j)} (${show(i, j)}): NPV() coi giá trị đầu tiên là cuối kỳ 1 nên khoản đầu tư năm 0 cũng bị chiết khấu thêm một kỳ — ${why}. Nên viết ${hs[0].suggestion}. Dòng tiền không đều kỳ (theo ngày) thì dùng XNPV.`,
          suggestion: hs[0].suggestion,
          ...(possible ? { level: "possible" as const } : {}),
        });
      }
  }
  for (const e of embedded.values()) {
    const [i, j] = e.cells[0];
    findings.push({
      kind: "embedded_rate",
      cell: name(i, j),
      count: e.cells.length,
      cells: e.cells.slice(0, 12).map(([x, y]) => name(x, y)),
      detail: `Tỷ lệ ${e.rates.join(", ")} gõ thẳng trong công thức ${show(i, j)}${e.cells.length > 1 ? ` (${e.cells.length} ô cùng mẫu)` : ""}: nên đưa ra một ô giả định riêng`,
    });
  }
  if (external.length) {
    const [i, j] = external[0];
    findings.push({
      kind: "external_link",
      cell: name(i, j),
      count: external.length,
      cells: external.slice(0, 12).map(([x, y]) => name(x, y)),
      detail: `Công thức lấy số từ tệp khác, ví dụ ${name(i, j)}: ${show(i, j)}`,
    });
  }
  const counts: Record<AuditKind, number> = { hardcoded: 0, inconsistent: 0, embedded_rate: 0, external_link: 0, npv_year0: 0 };
  for (const f of findings) counts[f.kind] += f.kind === "hardcoded" || f.kind === "inconsistent" || f.kind === "npv_year0" ? 1 : f.count;
  return { findings: withCodes(findings, MODEL_CODES), counts, scanned: { cells: rows * cols, formulas, constants } };
}

/** Một phát hiện trong kết quả công cụ excel_audit_model */
export interface ModelFindingOut {
  kind: AuditKind;
  /** Mã sổ mã chung (XM01–XM05) */
  code?: string;
  cell: string;
  count?: number;
  cells?: string[];
  detail: string;
  suggestion?: string;
  level?: "possible";
}

/** Phát hiện của auditModel → kết quả công cụ, tối đa `max` điểm (kiểm toán nhóm 2, 6/12/2026: lớp Office từng tự ánh xạ và bỏ mất
 *  `code`; đưa về hàm thuần để kiểm thử chặn). `pref` gắn tên sheet vào địa chỉ. `code` đặt ngay sau `kind`. */
export function modelFindingsOut(findings: AuditFinding[], pref: (cell: string) => string, max = 80): ModelFindingOut[] {
  return findings.slice(0, max).map((f) => ({
    kind: f.kind,
    code: f.code,
    cell: pref(f.cell),
    ...(f.count > 1 ? { count: f.count, cells: f.cells.map(pref) } : {}),
    detail: f.detail,
    ...(f.suggestion ? { suggestion: f.suggestion } : {}),
    ...(f.level ? { level: f.level } : {}),
  }));
}

/* ---------- NPV chiết khấu cả dòng tiền năm 0 (5/12/2026, kiểm định văn phòng Q4; sửa theo phản biện Gemini N7, N8, V7) ----------
 * Excel NPV(r, v1…vn) = Σ vk/(1+r)^k: giá trị ĐẦU TIÊN bị chia (1+r). Mô hình đặt khoản đầu tư năm 0 (số âm) làm ô đầu của vùng thì
 * NPV bị chiết khấu thêm một kỳ (đo trong Excel 5/12/2026: D3 = −1000 → =NPV(H1,D3:D6) ra −19,12, =D3+NPV(H1,D4:D6) ra −21,04).
 * Chỉ báo khi chắc:
 * (1) đúng một đối số dòng tiền là MỘT vùng liền một hàng hoặc một cột, ≥ 2 ô, đọc được giá trị (cùng sheet, so tên không phân biệt hoa thường);
 * (2) ô đầu là số âm;
 * (3) ngoài lời gọi NPV công thức KHÔNG có phép + - * / ^ nào (cộng hằng số, cộng ô, nhân (1+r), (1+r)^0,5, (1+r/2), *1,05… đều
 *     không báo: có thể là đã cộng năm 0 riêng hoặc quy ước đầu kỳ / giữa năm) và không nhắc ô nào khác ngoài lãi suất;
 * (4) nhãn kỳ: tìm một HÀNG phía trên (dòng tiền ngang) / một CỘT bên trái (dòng tiền dọc) có dãy số kỳ liền nhau chạy dọc theo đúng
 *     vùng ("Năm 0, Năm 1…", 0, 1, 2…, 2025, 2026…). Không lấy ô dữ liệu kề bên làm nhãn (hàng "Thuế TNDN" toàn 0 không phải dãy kỳ).
 *     Dãy bắt đầu từ kỳ 0 → báo; từ kỳ 1 trở lên → KHÔNG báo (dòng tiền âm cuối kỳ 1 chiết khấu một kỳ là đúng); năm dương lịch hoặc
 *     không có dãy → chỉ báo khi ô đầu âm, các ô sau đều ≥ 0 (có ô dương) và |ô đầu| ≥ 2 × ô lớn nhất phía sau. Không chắc thì không báo. */

const foldLabel = (s: string) =>
  String(s)
    .normalize("NFD")
    .replace(/[\u0300-\u036f]/g, "")
    .replace(/[đĐ]/g, "d")
    .toLowerCase()
    .replace(/\s+/g, " ")
    .trim();
const PERIOD_WORD = "(?:nam|ky|year|yr|period|thang|quy|month|quarter|t|y)";

/** Che chuỗi trong nháy kép bằng ký tự "x" (giữ nguyên độ dài để cắt theo vị trí trên công thức gốc) */
const maskStrings = (f: string) => f.replace(/"(?:[^"]|"")*"/g, (m) => '"' + "x".repeat(Math.max(0, m.length - 2)) + '"');

/** Các lời gọi NPV (không tính XNPV, tên tự đặt chứa NPV): vị trí và đối số (cắt từ công thức gốc) */
export function npvCalls(formula: string): { start: number; end: number; args: string[] }[] {
  const f = String(formula ?? "");
  const m = maskStrings(f).replace(/'(?:[^']|'')*'(?=\s*!)/g, (x) => "'" + "x".repeat(Math.max(0, x.length - 2)) + "'");
  const out: { start: number; end: number; args: string[] }[] = [];
  const re = /(?<![\p{L}\p{N}_.\\])NPV\s*\(/giu;
  let k: RegExpExecArray | null;
  while ((k = re.exec(m))) {
    const open = k.index + k[0].length - 1;
    let depth = 0;
    let brace = 0;
    let last = open + 1;
    const args: string[] = [];
    let end = -1;
    for (let p = open; p < m.length; p++) {
      const ch = m[p];
      if (ch === "{") brace++;
      else if (ch === "}") brace--;
      else if (ch === "(") depth++;
      else if (ch === ")") {
        depth--;
        if (depth === 0) {
          args.push(f.slice(last, p).trim());
          end = p + 1;
          break;
        }
      } else if (ch === "," && depth === 1 && brace === 0) {
        args.push(f.slice(last, p).trim());
        last = p + 1;
      }
    }
    if (end < 0) break;
    out.push({ start: k.index, end, args });
    re.lastIndex = end;
  }
  return out;
}

/** Tham chiếu và tên trong một đoạn công thức (bỏ chuỗi, bỏ "$", bỏ tên hàm, TRUE/FALSE), viết hoa để so */
function refsOf(code: string): string[] {
  const c = maskStrings(code).replace(/"x*"/g, '""').replace(/\$/g, "");
  const re = /(?<![\p{L}\p{N}_.\\])(?:'(?:[^']|'')*'|[\p{L}_\\][\p{L}\p{N}_.]*)(?:!(?:[\p{L}_][\p{L}\p{N}_.]*))?(?::[\p{L}_][\p{L}\p{N}_.]*)?(?![\p{L}\p{N}_.]*\s*\()/gu;
  const out: string[] = [];
  let m: RegExpExecArray | null;
  while ((m = re.exec(c))) {
    const t = m[0].toUpperCase();
    if (t === "TRUE" || t === "FALSE") continue;
    // "'Sheet'" không kèm "!" là chữ lạ, bỏ
    if (t.startsWith("'") && !t.includes("!")) continue;
    out.push(t);
  }
  return out;
}

const colNo = (letters: string) => [...letters.toUpperCase()].reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0) - 1;

/** "B5:B15", "$C$5:$L$5", "'Dòng tiền'!B5:B15" → vùng (0-based) và tên sheet nếu có */
/** Dấu $ của từng phần: ô đầu (cột, hàng) và ô cuối (cột, hàng) — gợi ý sửa giữ nguyên tham chiếu tuyệt đối / hỗn hợp (kiểm định ChatGPT) */
interface RefAbs {
  c1: boolean;
  r1: boolean;
  c2: boolean;
  r2: boolean;
}

function parseRangeRef(ref: string): { sheet?: string; prefix: string; r1: number; c1: number; r2: number; c2: number; abs: RefAbs } | null {
  const m = /^(?:('(?:[^']|'')*'|[\p{L}_][\p{L}\p{N}_.]*)!)?(\$?)([A-Za-z]{1,3})(\$?)(\d+)(?::(\$?)([A-Za-z]{1,3})(\$?)(\d+))?$/u.exec(String(ref).trim());
  if (!m) return null;
  const sheet = m[1] ? m[1].replace(/^'(.*)'$/, "$1").replace(/''/g, "'") : undefined;
  const r1 = Number(m[5]) - 1;
  const c1 = colNo(m[3]);
  const r2 = m[9] ? Number(m[9]) - 1 : r1;
  const c2 = m[7] ? colNo(m[7]) : c1;
  if (r2 < r1 || c2 < c1) return null;
  const abs: RefAbs = { c1: !!m[2], r1: !!m[4], c2: m[7] ? !!m[6] : !!m[2], r2: m[9] ? !!m[8] : !!m[4] };
  return { sheet, prefix: m[1] ? `${m[1]}!` : "", r1, c1, r2, c2, abs };
}

/** Địa chỉ một ô kèm $ theo cờ: addr(col,row) = "D5" → "$D$5" / "D$5" / "$D5" */
function withAbs(a: string, col: boolean, row: boolean): string {
  const m = /^([A-Za-z]+)(\d+)$/.exec(a);
  return m ? `${col ? "$" : ""}${m[1]}${row ? "$" : ""}${m[2]}` : a;
}

export interface NpvYear0Hit {
  /** Ô đầu của vùng dòng tiền (không kèm sheet) */
  first: string;
  value: number;
  /** Nhãn kỳ 0 của ô đầu (theo dãy kỳ), nếu có */
  label?: string;
  /** Nhãn của ô đầu khi dãy nhãn là năm dương lịch (2025, 2026…): không rõ kỳ 0, báo theo độ lớn */
  calendar?: string;
  vertical: boolean;
  /** Công thức gợi ý — sửa TẤT CẢ lời gọi NPV sai trong ô (cùng một chuỗi cho mọi điểm của ô) */
  suggestion: string;
  /** Không có nhãn kỳ 0 (đoán theo độ lớn): chỉ nghi, câu báo là câu hỏi */
  possible?: boolean;
}

/** Số kỳ của một nhãn: 0, 1, "Năm 0", "Kỳ 2", "Year 3", 2025 → số; không phải nhãn kỳ → null */
// Dựng một lần ở mức mô-đun (phản biện Gemini vòng 2: không dựng RegExp mỗi lần gọi)
const PERIOD_RE = new RegExp(`^${PERIOD_WORD}?\\s*(?:thu\\s*)?(\\d{1,4})$`);
export function periodOf(x: any): number | null {
  if (typeof x === "number") return Number.isInteger(x) && x >= 0 ? x : null;
  if (typeof x !== "string") return null;
  const m = PERIOD_RE.exec(foldLabel(x));
  return m ? Number(m[1]) : null;
}

/** Dãy nhãn kỳ của vùng dòng tiền: hàng gần nhất phía trên (ngang) / cột gần nhất bên trái (dọc), tối đa 40 hàng / cột, mà các ô
 *  dọc theo đúng vùng là số kỳ liền nhau tăng 1. Trả nhãn của ô đầu và số kỳ của nó; không có → null. */
function periodLabels(
  g: { r1: number; c1: number; r2: number; c2: number },
  vertical: boolean,
  valueAt: (r: number, c: number) => any
): { first: number; raw: any } | null {
  for (let k = 1; k <= 40; k++) {
    const cells: any[] = [];
    if (vertical) {
      if (g.c1 - k < 0) break;
      for (let r = g.r1; r <= g.r2; r++) cells.push(valueAt(r, g.c1 - k));
    } else {
      if (g.r1 - k < 0) break;
      for (let c = g.c1; c <= g.c2; c++) cells.push(valueAt(g.r1 - k, c));
    }
    if (cells.every((x) => x === undefined)) break; // ra ngoài vùng soát
    const ns = cells.map(periodOf);
    if (!ns.every((n, i) => n !== null && (i === 0 || n === (ns[i - 1] as number) + 1))) continue;
    // Kiểm định ChatGPT: dãy số trơn 1, 2, 3… có thể là cột STT. Số trơn (không có chữ Năm / Kỳ / Y… dính kèm) chỉ là nhãn kỳ khi bắt
    // đầu từ 0, là năm dương lịch, hoặc ô tiêu đề của hàng / cột đó (tối đa 3 ô phía trước dãy) có chữ Năm, Kỳ, Tháng, Quý, Year…
    const plain = cells.every((x) => typeof x === "number" || /^\s*\d+\s*$/.test(String(x)));
    const first = ns[0] as number;
    if (plain && first !== 0 && first < 1900) {
      let titled = false;
      for (let d = 1; d <= 3 && !titled; d++) {
        const h = vertical ? valueAt(g.r1 - d, g.c1 - k) : valueAt(g.r1 - k, g.c1 - d);
        if (typeof h === "string" && PERIOD_TITLE.test(foldLabel(h))) titled = true;
      }
      if (!titled) continue;
    }
    return { first, raw: cells[0] };
  }
  return null;
}

/** Chữ ở ô tiêu đề cho biết dãy số là kỳ (đã bỏ dấu) */
const PERIOD_TITLE = /\b(nam|ky|year|yr|period|thang|quy|month|quarter)\b/;

const sameSheet = (a: string, b: string) => a.normalize("NFC").toLocaleLowerCase() === b.normalize("NFC").toLocaleLowerCase();

/** Lời gọi NPV chiết khấu cả dòng tiền năm 0 trong một công thức A1 (xem điều kiện ở đầu mục). */
export function npvYear0(
  formula: string,
  ctx: { values: any[][]; origin: { col: number; row: number }; sheet?: string; addr: (col: number, row: number) => string }
): NpvYear0Hit[] {
  const f = String(formula ?? "");
  const calls = npvCalls(f);
  if (!calls.length) return [];
  // Phần công thức ngoài mọi lời gọi NPV
  let rest = "";
  let p = 0;
  for (const c of calls) {
    rest += f.slice(p, c.start) + " 0 ";
    p = c.end;
  }
  rest += f.slice(p);
  const restBody = rest.replace(/^\s*=/, "");
  // N8: có phép cộng, trừ, nhân, chia, lũy thừa ngoài NPV (kể cả hằng số, (1+r)^0,5, *1,05) → không chắc, không báo
  if (/[-+*/^]/.test(maskStrings(restBody))) return [];
  const restRefs = refsOf(restBody);
  const valueAt = (r: number, c: number) => ctx.values[r - ctx.origin.row]?.[c - ctx.origin.col];
  const found: { call: { start: number; end: number }; fixed: string; hit: Omit<NpvYear0Hit, "suggestion"> }[] = [];
  for (const call of calls) {
    if (call.args.length !== 2) continue;
    const rate = call.args[0];
    const rateRefs = refsOf(rate);
    if (!restRefs.every((r) => rateRefs.includes(r))) continue; // nhắc ô khác ngoài NPV (không chắc)
    const g = parseRangeRef(call.args[1]);
    if (!g) continue;
    if (g.sheet !== undefined && (!ctx.sheet || !sameSheet(g.sheet, ctx.sheet))) continue;
    const vertical = g.c1 === g.c2 && g.r2 > g.r1;
    const horizontal = g.r1 === g.r2 && g.c2 > g.c1;
    if (!vertical && !horizontal) continue;
    const v = valueAt(g.r1, g.c1);
    if (!(typeof v === "number" && Number.isFinite(v) && v < 0)) continue;
    const lab = periodLabels(g, vertical, valueAt);
    let label: string | undefined;
    let calendar: string | undefined;
    if (lab && lab.first === 0) label = String(lab.raw);
    else if (lab && lab.first < 1900) continue; // dãy kỳ bắt đầu từ kỳ 1 trở lên: chiết khấu đúng
    else {
      // Năm dương lịch hoặc không có dãy kỳ: chỉ báo khi ô đầu rõ là khoản đầu tư lớn, các kỳ sau đều không âm
      const others: any[] = [];
      for (let r = g.r1; r <= g.r2; r++) for (let c = g.c1; c <= g.c2; c++) if (r !== g.r1 || c !== g.c1) others.push(valueAt(r, c));
      if (!others.every((x) => typeof x === "number" && Number.isFinite(x) && x >= 0)) continue;
      const max = Math.max(...(others as number[]));
      if (!(max > 0 && -v >= 2 * max)) continue;
      if (lab) calendar = String(lab.raw);
    }
    const first = ctx.addr(g.c1, g.r1);
    // Giữ dấu $ của từng phần (=NPV($H$1,$D$4:$D$9) → =$D$4+NPV($H$1,$D$5:$D$9)): ô mới đầu phần còn lại lấy cờ của ô đầu cũ
    const A = g.abs;
    const firstRef = withAbs(first, A.c1, A.r1);
    const startRest = vertical ? withAbs(ctx.addr(g.c1, g.r1 + 1), A.c1, A.r1) : withAbs(ctx.addr(g.c1 + 1, g.r1), A.c1, A.r1);
    const end = withAbs(ctx.addr(g.c2, g.r2), A.c2, A.r2);
    const twoCells = vertical ? g.r1 + 1 === g.r2 : g.c1 + 1 === g.c2;
    const restRange = twoCells ? end : `${startRest}:${end}`;
    const possible = label === undefined;
    found.push({
      call,
      fixed: `${g.prefix}${firstRef}+NPV(${rate},${g.prefix}${restRange})`,
      hit: { first, value: v, ...(label !== undefined ? { label } : {}), ...(calendar !== undefined ? { calendar } : {}), vertical, ...(possible ? { possible } : {}) },
    });
  }
  if (!found.length) return [];
  // Gợi ý sửa mọi lời gọi sai của ô, thay từ phải sang trái để vị trí không lệch
  const whole = calls.length === 1 && f.slice(0, calls[0].start).trim() === "=" && f.slice(calls[0].end).trim() === "";
  let suggestion = f;
  for (const x of [...found].sort((a, b) => b.call.start - a.call.start))
    suggestion = whole ? `=${x.fixed}` : suggestion.slice(0, x.call.start) + `(${x.fixed})` + suggestion.slice(x.call.end);
  return found.map((x) => ({ ...x.hit, suggestion }));
}
