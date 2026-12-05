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
 *  - merged_cells: ô trộn trong thân bảng (dưới dòng tiêu đề) — sắp xếp, lọc, dán, SUM sai; chỉ báo (5/12/2026);
 *  - merged_header: ô trộn ngang một hàng ở dòng tên bảng / tiêu đề — sửa được bằng "Căn giữa qua vùng chọn" (excel_format_range center_across).
 *  - not_frozen: bảng dài (> 30 dòng dữ liệu) chưa cố định dòng tiêu đề, hoặc cố định lệch dòng tiêu đề — chỉ báo (5/12/2026, nhóm 2);
 *  - clipped_text: ô chữ dài hơn cột, không xuống dòng, ô bên cạnh có dữ liệu nên chữ bị cắt khi xem và in — chỉ báo (ước lượng).
 *  Bỏ qua: dòng trống, dòng tổng ("Tổng", "Cộng"), ô lỗi công thức. Ưu tiên không báo nhầm. */
import { dateTextToSerial, isDateNumberFormat } from "./datetext";
import { areaAddress, isOneRowMerge, MergeArea } from "./mergedcells";
import { decimalsOf, estimateWidth, formatDecimals } from "./exceldisplay";
import { parseCellNumber } from "./vn/vnnumber";
import { retone } from "./vn/vntext";
import { TABLE_CODES, withCodes } from "./findingcodes";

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
  | "name_variant"
  | "merged_cells"
  | "merged_header"
  | "not_frozen"
  | "clipped_text";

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
  "merged_cells",
  "merged_header",
  "clipped_text",
  "not_frozen",
];

export interface TableIssue {
  kind: TableIssueKind;
  /** Mã trong sổ mã chung (findingcodes.ts) */
  code?: string;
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
  /** Vùng trộn giao với vùng soát (hàng, cột tuyệt đối 0-based — `src/core/mergedcells.ts`); không có thì không xét ô trộn */
  merges?: MergeArea[];
  /** Số hàng đang cố định ở đầu sheet (`frozenRowsOf`): 0 = không cố định hàng; undefined = không đọc được → không xét */
  frozenRows?: number;
  /** Chữ hiển thị, độ rộng cột (pt) và định dạng từng ô để tìm chữ bị cắt; không có thì không xét */
  display?: { text: string[][]; widths: number[]; cells: DisplayCell[][] };
}

/** Định dạng một ô cần cho phép kiểm chữ bị cắt (đọc bằng `getCellProperties`) */
export interface DisplayCell {
  wrap?: boolean;
  shrink?: boolean;
  /** Cỡ chữ (pt) */
  size?: number;
  /** horizontalAlignment: General, Left, Center, Right, CenterAcrossSelection, Fill, Justify, Distributed */
  align?: string;
  /** textOrientation (độ, CellPropertiesFormat ExcelApi 1.9): -90..90, 180 = chữ dọc; khác 0 thì không xét chữ bị cắt
   *  (kiểm toán nhóm 2, 6/12/2026). Không đọc được → coi như 0 (chữ ngang). */
  orientation?: number;
}

/** Bảng dài hơn chừng này dòng dữ liệu mà chưa cố định dòng tiêu đề thì báo (ước lượng: quá một màn hình) */
export const FREEZE_MIN_ROWS = 30;
/** Dòng tiêu đề nằm từ hàng này trở xuống thì không gợi ý cố định (vùng cố định chiếm gần hết màn hình) */
export const FREEZE_MAX_HEADER_ROW = 15;
/** Chữ được dài hơn cột chừng này ký tự (× 0,55 cỡ chữ) mới tính là bị cắt */
export const CLIP_SLACK_CHARS = 3;

/** Số hàng đang cố định từ địa chỉ `freezePanes.getLocationOrNullObject()` (đo 5/12/2026): null (chưa cố định) → 0;
 *  freezeRows(1) → "'S'!1:1" → 1; freezeColumns(2) → "'S'!A:B" → 0; dạng vùng freezeAt(A1:B3) → "'S'!A1:B3" → 3;
 *  MỘT ô freezeAt(B3) → "'S'!B3" → 3: đo bằng COM ActiveWindow (kiểm toán nhóm 2, Gemini N5, 6/12/2026) khung cố định chứa CHÍNH hàng
 *  của ô (B3: SplitRow 1, ScrollRow 4 — chỉ hàng 3 đứng yên, hàng 1–2 cuộn khuất; A1 → hàng 1). Bản cũ trừ 1 nên báo nhầm "chưa cố định".
 *  Hàm trả HÀNG CUỐI của vùng cố định (so với dòng tiêu đề); undefined hoặc đọc không ra → undefined (không xét). */
export function frozenRowsOf(address: string | null | undefined): number | undefined {
  if (address === null) return 0;
  if (typeof address !== "string") return undefined;
  const a = address.slice(address.lastIndexOf("!") + 1).replace(/\$/g, "").trim();
  let m = /^(\d+):(\d+)$/.exec(a);
  if (m) return Number(m[2]);
  if (/^[A-Za-z]{1,3}(:[A-Za-z]{1,3})?$/.test(a)) return 0;
  m = /^[A-Za-z]{1,3}(\d+)$/.exec(a);
  if (m) return Number(m[1]);
  m = /^[A-Za-z]{1,3}\d+:[A-Za-z]{1,3}(\d+)$/.exec(a);
  if (m) return Number(m[1]);
  return undefined;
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
/** Nhãn dòng tổng (đã bỏ dấu): chỉ khi đứng một mình, kèm dấu hai chấm, hoặc kèm số nhóm ("Cộng I", "Tổng cộng:").
 *  "Công ty CP…", "Tổng công ty…", "Cộng đồng dân cư…" KHÔNG phải dòng tổng (phản biện 4/12 #1). */
const TOTAL_ROW = /^(?:tong cong|tong so|cong don|luy ke|grand total|sub ?total|total|tong|cong)(?:\s*[:(-].*|\s+(?:[ivxlc]+|[a-d]|\d+|cac|chung|so)\.?)?$/;
const STT_HEADER = /^(stt|tt|so tt|so thu tu|no\.?)$/;
/** Tiêu đề cột mã riêng của từng người / căn: so trùng, giữ số 0 đầu. Bỏ cột "Ngày cấp CCCD", "Nơi cấp CCCD" (phản biện #2) */
const ID_HEADER = /(cccd|cmnd|can cuoc|chung minh|ho chieu|passport|ma so thue|\bmst\b|ma can|ma khach|ma kh\b|ma nv|ma nhan vien)/;
const NOT_ID_HEADER = /(ngay|noi cap|\bnoi\b|cap ngay|\bcap\b)/;
/** Cột mã có thể trùng giữa các dòng (cả nhà một số điện thoại, một hộ nhiều người, một hợp đồng nhiều người mua, một thửa nhiều hộ):
 *  chỉ giữ số 0 đầu, không so trùng. Không nhận "DT" (thường là diện tích, doanh thu — phản biện #3); "ĐT" có Đ xét ở isPhoneHeader */
const CODE_HEADER = /(dien thoai|\bsdt\b|so tai khoan|\bstk\b|so thua|thua dat so|to ban do|so to\b|ma so\b|ma buu|ma ho|ma hd|so hop dong|so hd\b|\bma\b)/;
/** Cột số điện thoại: "Điện thoại", "SĐT", "ĐT" (chữ Đ), không nhận "DT" */
const isPhoneHeader = (raw: string, folded: string) => /dien thoai|\bsdt\b/.test(folded) || /(^|[^\p{L}])đt([^\p{L}]|$)/u.test(raw.toLowerCase());
/** Tiêu đề cột tên người (soát tên viết khác nhau chỉ ở các cột này — phản biện #13) */
const NAME_HEADER = /(ho ten|ho va ten|\bten\b|ben mua|ben ban|chu ho|chu so huu|nguoi|khach hang|dai dien|hoc vien|nhan vien)/;
/** Chữ hay gặp ở dòng tiêu đề, để phân biệt tiêu đề với dòng dữ liệu toàn chữ */
const HEADER_WORD = /\b(stt|tt|ho|ten|ngay|so|ma|dia chi|ghi chu|dien tich|gia|tien|tong|loai|noi dung|don vi|thua|can|cccd|cmnd|nam|thang|ty le|trang thai|hang muc|chi tieu|ket qua)\b/;
const INVISIBLE = /[\u00A0\u2007\u202F\u200B-\u200D\u2060\uFEFF]/;
// eslint-disable-next-line no-control-regex
const CONTROL = /[\u0000-\u0009\u000B-\u001F\u007F]/;

const isTextConst = (v: any, f: any) => typeof v === "string" && v !== "" && !isFormula(f) && !isErrorText(v);
const isNum = (v: any) => typeof v === "number" && Number.isFinite(v);

/** Khóa so tên: NFC, kiểu bỏ dấu mới, chữ thường, gộp khoảng trắng */
export const nameKey = (s: string): string => retone(String(s).normalize("NFC"), "new").toLowerCase().replace(/\s+/g, " ").trim();
const tidy = (s: string) => String(s).normalize("NFC").replace(/\s+/g, " ").trim();

/** Chữ trông như số: kiểu Việt, kiểu Anh "1,500.50", phần trăm "5%", số âm kế toán "(1.000)" (phản biện #12) */
export function numberText(s: string): boolean {
  const t = String(s).trim().replace(/%$/, "").replace(/^\((.+)\)$/, "$1");
  return parseCellNumber(t) !== null || parseCellNumber(t, "dot") !== null;
}

const isWordText = (v: any) => typeof v === "string" && v.trim() !== "" && parseCellNumber(v) === null && dateTextToSerial(v) === null;
const isYear = (v: any) => (isNum(v) && Number.isInteger(v) && v >= 1900 && v <= 2100) || (typeof v === "string" && /^\s*(19|20)\d\d\s*$/.test(v));

/** Dòng tiêu đề trong 5 dòng đầu: dòng đầu tiên mà mọi ô là chữ (năm như "2024" cũng được khi có ô chữ — phản biện #7), có ≥ 2 ô.
 *  Không có chữ quen của tiêu đề (Họ tên, Ngày, Số…) thì dòng đó không được trùng giá trị với dòng bên dưới cùng cột — bảng không tiêu đề,
 *  toàn chữ, không bị nuốt dòng đầu (phản biện #10). */
function findHeader(values: any[][], hasHeaders?: boolean): number {
  if (hasHeaders === false) return -1;
  const width = Math.max(0, ...values.map((r) => r.length));
  for (let r = 0; r < Math.min(5, values.length - 1); r++) {
    const row = values[r] || [];
    const filled = row.filter((v) => !isEmpty(v));
    if (!filled.length) continue;
    const words = filled.filter(isWordText);
    const textual = words.length >= 1 && filled.every((v) => isWordText(v) || isYear(v));
    if (!textual) break;
    if (filled.length < Math.min(2, width)) continue; // dòng tên bảng
    if (hasHeaders) return r;
    const known = words.some((v) => HEADER_WORD.test(foldVi(v)));
    const repeats = values.slice(r + 1, r + 30).some((b) => row.some((v, c) => !isEmpty(v) && tidyKey(b?.[c]) === tidyKey(v)));
    if (known || !repeats) return r;
    break;
  }
  return hasHeaders ? 0 : -1;
}
const tidyKey = (v: any) => (typeof v === "string" ? v.replace(/\s+/g, " ").trim().toLowerCase() : String(v ?? ""));

/** Các dòng tiêu đề phụ ngay dưới tiêu đề (phản biện #6): dòng tiêu đề hai tầng (ô trộn phía trên để trống, dòng dưới toàn chữ),
 *  dòng đánh số cột "(1) (2) (3)" hay "1 2 3 4" của biểu mẫu. Trả chỉ số dòng dữ liệu đầu tiên. */
function headerEnd(values: any[][], header: number): number {
  let r = header + 1;
  for (let k = 0; k < 3 && r < values.length; k++, r++) {
    const row = values[r] || [];
    const idx = row.map((v, c) => (isEmpty(v) ? -1 : c)).filter((c) => c >= 0);
    if (!idx.length) break;
    const nums = idx.map((c) => {
      const v = row[c];
      const m = typeof v === "string" ? /^\s*\(?\s*(\d{1,2})\s*\)?\s*$/.exec(v) : null;
      return isNum(v) && Number.isInteger(v) ? v : m ? Number(m[1]) : NaN;
    });
    const numbering = idx.length >= 3 && nums.every((n, i) => n === nums[0] + i);
    const above = values[r - 1] || [];
    // Tiêu đề hai tầng: dòng toàn chữ nằm dưới ô trống của dòng trên (phần ô trộn "Diện tích" trải ngang)
    const subHeader = idx.every((c) => isWordText(row[c])) && idx.some((c) => isEmpty(above[c]));
    if (!(numbering || subHeader)) break;
  }
  return r;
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

  const start = header >= 0 ? headerEnd(V, header) : 0;

  // Dòng dữ liệu: sau tiêu đề, bỏ dòng trống và dòng tổng. Dòng tổng: ô chữ ĐẦU TIÊN của dòng (trong 3 cột đầu) là nhãn tổng
  // và cột đầu không phải số thứ tự (phản biện #1). breaks = dòng ngắt nhóm, cho STT được đánh lại từ 1 (phản biện #5).
  const dataRows: number[] = [];
  const breaks = new Set<number>();
  /** Dòng tổng ("Tổng", "Cộng", "Tổng cộng"): ô trộn ở đây không báo (phản biện Gemini V5) */
  const totalRows = new Set<number>();
  for (let r = start; r < V.length; r++) {
    const row = V[r] || [];
    if (row.every(isEmpty)) {
      breaks.add(r);
      continue;
    }
    const first = row.findIndex((v) => !isEmpty(v));
    const firstText = row.findIndex((v, c) => typeof v === "string" && v.trim() !== "" && !isFormula(F[r]?.[c]));
    const sttLike = isNum(row[0]) || (typeof row[0] === "string" && /^\s*\d+\s*$/.test(row[0]));
    if (firstText >= 0 && firstText <= first + 2 && firstText < 3 && !sttLike && TOTAL_ROW.test(foldVi(row[firstText]))) {
      breaks.add(r);
      totalRows.add(r);
      continue;
    }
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
    else if (folded[c] && ID_HEADER.test(folded[c]) && !NOT_ID_HEADER.test(folded[c])) {
      codeCols.add(c);
      if (!input.keyColumns) idCols.add(c);
    } else if (folded[c] && !NOT_ID_HEADER.test(folded[c]) && (CODE_HEADER.test(folded[c]) || isPhoneHeader(names[c], folded[c]))) codeCols.add(c);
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
      const phone = isPhoneHeader(names[c], folded[c]);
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
    // Cột mà phần lớn ô là chữ số và có ô viết kiểu số tiền ("120,5", "1.050") thì mọi ô chữ số đều là số dạng chữ (cả "98")
    const numTexts = texts.filter((x) => numberText(String(x.v)));
    const amountCol = numTexts.length >= MAJORITY * cells.length && numTexts.some((x) => /\d[.,]\d/.test(String(x.v)));
    const asText = texts.filter((x) => {
      const s = String(x.v);
      if (!numberText(s)) return false;
      return amountCol || plainNums.length >= 0.3 * cells.length || /\d[.,]\d|%\s*$|^\s*\(/.test(s);
    });
    if (asText.length && !(dates.length && !plainNums.length)) {
      push("number_as_text", c, asText.map((x) => x.a), `${label(c)}: ${asText.length} ô số lưu dạng chữ (${more(asText.map((x) => x.a))}, ví dụ “${String(asText[0].v).slice(0, 20)}”) — SUM, sắp xếp bỏ qua các ô này. Sửa: nút “Chữ số → số” (excel_text_tools text_to_number).`);
    }

    // Chữ lẫn trong cột số
    if (plainNums.length >= 3 && plainNums.length / cells.length >= MAJORITY) {
      const odd = texts.filter((x) => !numberText(String(x.v)) && dateTextToSerial(x.v) === null && !PLACEHOLDER.test(String(x.v).trim()));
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
        const g = groups.get(k);
        if (g) g.push(x.a);
        else groups.set(k, [x.a]); // không chép lại mảng mỗi lần thêm (phản biện #11: 60.000 ô mất 9,7 giây)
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
    // Chỉ cột tên người (theo tiêu đề) hoặc bảng không tiêu đề; bỏ mã ngắn ≤ 4 ký tự như "ONT/ont" (phản biện #13)
    if ((!names[c] || NAME_HEADER.test(folded[c])) && texts.length >= 2 && texts.length / cells.length >= MAJORITY && numericShare < 0.3) {
      const groups = new Map<string, { raw: Map<string, string>; cells: string[] }>();
      for (const x of texts) {
        const s = String(x.v);
        if (!/\p{L}/u.test(s) || tidy(s).length <= 4) continue;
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
    for (let r = start; r < V.length; r++) {
      if (breaks.has(r)) {
        afterMarker = true;
        continue;
      }
      const v = V[r]?.[c];
      if (isEmpty(v)) {
        // STT trống ở dòng chỉ có chữ (tiêu đề nhóm "I. Đất ở" nằm ở cột khác) → ngắt nhóm; dòng nối của ô trộn (có số) thì không
        if ((V[r] || []).every((x) => isEmpty(x) || isWordText(x))) afterMarker = true;
        continue;
      }
      const n = isNum(v) ? v : typeof v === "string" && /^\d+$/.test(v.trim()) ? Number(v.trim()) : NaN;
      if (!Number.isInteger(n)) {
        afterMarker = true; // dòng nhóm "I", "A", "Phần B", "1.1"… cho đánh lại từ 1
        continue;
      }
      if (prev !== null) {
        if (n === 1 && afterMarker) {
          /* đánh lại từ 1 sau dòng nhóm, dòng cộng nhóm, dòng trống: đúng (xét trước "lặp lại" — phản biện #4) */
        } else if (n === prev) notes.push(`${at(r, c)}: số ${n} lặp lại`);
        else if (n > prev + 1) notes.push(`${at(r, c)}: nhảy từ ${prev} lên ${n} (thiếu ${prev + 1 === n - 1 ? prev + 1 : `${prev + 1}–${n - 1}`})`);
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
  // Phản biện #8: dòng nối của ô trộn (ô đầu để trống, ví dụ dòng loại đất thứ hai của cùng một hộ) không so trùng;
  // cùng nội dung ở hai nhóm khác nhau (I, II) không phải trùng.
  let section = 0;
  const sectionOf = new Map<number, number>();
  for (let r = start; r < V.length; r++) {
    const sv = sttCols.size ? V[r]?.[[...sttCols][0]] : undefined;
    if (breaks.has(r) || (typeof sv === "string" && sv.trim() && !/^\s*\d+\s*$/.test(sv)) || (isNum(sv) && !Number.isInteger(sv))) section++;
    sectionOf.set(r, section);
  }
  for (const r of dataRows) {
    if (rowCols.filter((c) => !isEmpty(V[r]?.[c])).length < 2) continue;
    if (isEmpty(V[r]?.[rowCols[0]])) continue;
    const k = `${sectionOf.get(r)}\u0001${keyOf(r, rowCols)}`;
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
      if (typeof v === "string" && PLACEHOLDER.test(v.trim())) continue; // xét trước khi bỏ dấu cách: "Chưa có" (phản biện #9)
      const k = typeof v === "string" ? v.replace(/\s+/g, "").toLowerCase() : String(v);
      if (!k) continue;
      if (seenK.has(k)) hits.push({ r, first: seenK.get(k)!, v: String(v) });
      else seenK.set(k, r);
    }
    if (hits.length) {
      const list = hits.slice(0, 5).map((h) => `${at(h.r, c)} trùng ${at(h.first, c)} (“${h.v.slice(0, 25)}”)`).join(", ");
      push("duplicate_key", c, hits.map((h) => at(h.r, c)), `${label(c)}: ${hits.length} mã trùng mà dòng khác nhau — ${list}${hits.length > 5 ? `, và ${hits.length - 5} chỗ khác` : ""}. Xem lại: nhập trùng hay hai người / hai căn khác nhau bị gõ cùng mã.`);
    }
  }

  // Ô trộn (5/12/2026, Q5): vùng trộn chạm tới dòng dữ liệu đầu tiên trở xuống là "trong thân bảng" — chỉ báo; vùng trộn ngang một hàng
  // nằm hẳn ở các dòng tên bảng / tiêu đề thì sửa được (bỏ trộn, Căn giữa qua vùng chọn: giữ nguyên hình thức). Không có tiêu đề thì
  // các dòng đầu chỉ có một ô (tên bảng) vẫn tính là phần tiêu đề.
  // Mép dưới phần tiêu đề (dòng đầu của thân bảng). Không có tiêu đề thì các dòng đầu chỉ có một ô (tên bảng) vẫn tính là phần tiêu đề.
  let top = start;
  if (header < 0) {
    top = 0;
    while (top < V.length && (V[top] || []).filter((v) => !isEmpty(v)).length <= 1 && !(V[top] || []).every(isEmpty)) top++;
  }
  // Phản biện Gemini V5: vùng trộn dọc bắt đầu ở dòng tiêu đề (tiêu đề hai tầng, STT A1:A2) là một phần tiêu đề, không phải thân bảng
  // → nới phần tiêu đề xuống hết vùng trộn đó. Kiểm toán nhóm 2, 6/12/2026: vùng trộn bắt đầu trong phần tiêu đề ĐÃ NỚI cũng là tiêu đề
  // (A1:A2 rồi B2:B3: tiêu đề ba tầng), duyệt theo hàng đến khi ổn định; trần tổng: phần tiêu đề dài thêm tối đa 3 dòng so với mép GỐC
  // (initTop), nên chuỗi vùng trộn nối đuôi dài (A1:A3, B3:B5, C5:C7) vẫn không kéo top xuống thân bảng (phản biện Gemini vòng 2).
  const headFrom = header >= 0 ? header : 0;
  const initTop = top;
  const vMerges = (input.merges || [])
    .filter((m) => m.rows >= 2)
    .map((m) => ({ r0: m.row - input.origin.row, r1: m.row - input.origin.row + m.rows - 1 }))
    .sort((a, b) => a.r0 - b.r0 || a.r1 - b.r1);
  for (let grown = true; grown; ) {
    grown = false;
    for (const { r0, r1 } of vMerges)
      if (r0 >= headFrom && r0 < top && r1 >= top && r1 - initTop < 3) {
        top = r1 + 1;
        grown = true;
      }
  }

  if (input.merges?.length) {
    const body: MergeArea[] = [];
    const head: MergeArea[] = [];
    for (const m of input.merges) {
      const r0 = m.row - input.origin.row;
      const r1 = r0 + m.rows - 1;
      const c0 = m.col - input.origin.col;
      if (r1 < 0 || r0 >= V.length || c0 + m.cols - 1 < 0 || c0 >= width) continue; // ngoài vùng soát
      if (Array.from({ length: m.rows }, (_, k) => r0 + k).every((r) => totalRows.has(r))) continue; // ô trộn ở dòng tổng
      if (r1 >= top) body.push(m);
      else if (isOneRowMerge(m)) head.push(m);
    }
    const tl = (m: MergeArea) => `${colLetters(m.col)}${m.row + 1}`;
    const list = (ms: MergeArea[]) => `${ms.slice(0, 5).map(areaAddress).join(", ")}${ms.length > 5 ? ` và ${ms.length - 5} vùng khác` : ""}`;
    const block = body.filter((m) => m.rows >= 2);
    const flat = body.filter((m) => m.rows < 2);
    const why = "sắp xếp, lọc, dán và SUM / đếm theo dòng sẽ sai hoặc bị Excel từ chối (chỉ ô đầu của vùng trộn có giá trị)";
    if (block.length)
      issues.push({
        kind: "merged_cells",
        column: colLetters(block[0].col),
        cell: tl(block[0]),
        cells: block.slice(0, MAX_CELLS).map(areaAddress),
        count: block.length,
        message: `${block.length} vùng trộn dọc / khối trong thân bảng (${list(block)}) — ${why}. Chỉ báo, KHÔNG tự sửa: bỏ trộn rồi chép giá trị xuống các ô sẽ làm SUM cộng trùng; muốn bỏ trộn thì để giá trị ở ô đầu và thêm cột nhóm nếu cần.`,
      });
    if (flat.length)
      issues.push({
        kind: "merged_cells",
        column: colLetters(flat[0].col),
        cell: tl(flat[0]),
        cells: flat.slice(0, MAX_CELLS).map(areaAddress),
        count: flat.length,
        message: `${flat.length} vùng trộn ngang trong thân bảng (${list(flat)}, thường là dòng tên nhóm) — ${why}. Nếu cần: bỏ trộn, Căn giữa qua vùng chọn (excel_format_range center_across) giữ nguyên hình thức.`,
      });
    if (head.length)
      issues.push({
        kind: "merged_header",
        column: colLetters(head[0].col),
        cell: tl(head[0]),
        cells: head.slice(0, MAX_CELLS).map(areaAddress),
        count: head.length,
        message: `${head.length} ô trộn ngang ở dòng tên bảng / tiêu đề (${list(head)}) — chọn cột, chép, dán, chèn cột bị vướng. Sửa giữ nguyên hình thức: excel_format_range center_across (bỏ trộn, Căn giữa qua vùng chọn, có Hoàn tác).`,
      });
  }

  // Chữ bị cắt (5/12/2026, nhóm 2 — chỉ báo, ước lượng theo cỡ chữ): ô chữ (không phải số) từ dòng tiêu đề trở xuống, không xuống
  // dòng, không co chữ, không nằm trong vùng trộn, chữ dài hơn cột quá CLIP_SLACK_CHARS ký tự, và ô phía chữ tràn sang có dữ liệu
  // (General / Left: ô bên phải; Right: ô bên trái; Center: một trong hai). Ô sát mép vùng soát (không biết ô bên cạnh) bỏ qua.
  // Kiểm toán nhóm 2, 6/12/2026: ô xoay chữ (textOrientation khác 0, kể cả chữ dọc 180) không xét; căn giữa: một bên có dữ liệu là bị cắt
  // bên đó (chữ căn giữa tràn cả hai bên), kể cả khi bên kia là mép vùng soát.
  if (input.display) {
    const D = input.display;
    // Kiểm toán nhóm 2, 6/12/2026: dựng một lần tập ô thuộc vùng trộn (cắt theo vùng soát) để tra O(1), thay cho duyệt mọi vùng trộn từng ô
    const mergedCells = new Set<number>();
    for (const m of input.merges || []) {
      const rA = Math.max(0, m.row - input.origin.row);
      const rB = Math.min(V.length - 1, m.row - input.origin.row + m.rows - 1);
      const cA = Math.max(0, m.col - input.origin.col);
      const cB = Math.min(width - 1, m.col - input.origin.col + m.cols - 1);
      for (let r = rA; r <= rB; r++) for (let c = cA; c <= cB; c++) mergedCells.add(r * width + c);
    }
    const inMerge = (r: number, c: number) => mergedCells.has(r * width + c);
    const filled = (r: number, c: number) => !isEmpty(V[r]?.[c]) || isFormula(F[r]?.[c]) || inMerge(r, c);
    const clipped: string[] = [];
    for (let r = headFrom; r < V.length; r++) {
      for (let c = 0; c < width; c++) {
        const v = V[r]?.[c];
        if (typeof v !== "string" || !v.trim()) continue;
        const p = D.cells[r]?.[c] || {};
        const w = D.widths[c];
        if (p.wrap || p.shrink || !(w > 0) || inMerge(r, c)) continue;
        if (typeof p.orientation === "number" && p.orientation !== 0) continue; // chữ xoay / chữ dọc: bề ngang không theo độ dài chữ
        const size = p.size || 11;
        const text = String(D.text[r]?.[c] ?? v);
        if (estimateWidth(text, size) <= w + CLIP_SLACK_CHARS * 0.55 * size) continue;
        const al = String(p.align || "General").toLowerCase();
        const left = c > 0 ? filled(r, c - 1) : null;
        const right = c < width - 1 ? filled(r, c + 1) : null;
        let cut: boolean | null;
        if (al === "general" || al === "left") cut = right;
        else if (al === "right") cut = left;
        else if (al === "center") cut = left === true || right === true;
        else cut = false; // Căn giữa qua vùng chọn, Fill, Justify, Distributed: không xét
        if (cut) clipped.push(at(r, c));
      }
    }
    if (clipped.length)
      issues.push({
        kind: "clipped_text",
        column: clipped[0].replace(/\d+$/, ""),
        cell: clipped[0],
        cells: clipped.slice(0, MAX_CELLS),
        count: clipped.length,
        message: `${clipped.length} ô chữ dài hơn cột mà ô bên cạnh có dữ liệu nên chữ bị cắt khi xem và in (${more(clipped)}; ước lượng theo cỡ chữ). Chỉ báo: nếu cần thì bật xuống dòng (excel_format_range wrap_text) hoặc nới cột.`,
      });
  }

  // Bảng dài chưa cố định dòng tiêu đề (5/12/2026, nhóm 2 — chỉ báo). Cố định đúng là hàng cuối của vùng cố định nằm trong phần tiêu đề.
  if (input.frozenRows !== undefined && header >= 0 && dataRows.length > FREEZE_MIN_ROWS) {
    const hRow = input.origin.row + header; // chỉ số 0 trên sheet
    const hEnd = input.origin.row + top - 1;
    const fr = input.frozenRows;
    if (hRow < FREEZE_MAX_HEADER_ROW && !(fr - 1 >= hRow && fr - 1 <= hEnd)) {
      const cell = at(header, 0);
      const now = fr > 0 ? `đang cố định ${fr} hàng đầu, ${fr - 1 < hRow ? "chưa tới" : "quá"} dòng tiêu đề` : "chưa cố định dòng tiêu đề";
      issues.push({
        kind: "not_frozen",
        column: "",
        cell,
        cells: [cell],
        count: 1,
        message: `Bảng có ${dataRows.length} dòng dữ liệu nhưng ${now} (hàng ${hRow + 1}${hEnd > hRow ? `–${hEnd + 1}` : ""}): cuộn xuống sẽ mất tên cột. Chỉ báo: nếu cần thì cố định ${hEnd + 1} hàng đầu (excel_sheet freeze_rows, count ${hEnd + 1}).`,
      });
    }
  }

  const order = (k: TableIssueKind) => TABLE_ISSUE_KINDS.indexOf(k);
  issues.sort((a, b) => order(a.kind) - order(b.kind));
  const counts: Partial<Record<TableIssueKind, number>> = {};
  for (const i of issues) counts[i.kind] = (counts[i.kind] || 0) + i.count;
  return { headerRow: header, columns: names, rows: dataRows.length, issues: withCodes(issues.slice(0, MAX_TABLE_ISSUES), TABLE_CODES), counts };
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
  merged_cells: "ô trộn trong thân bảng",
  merged_header: "ô trộn ở tiêu đề (sửa được)",
  clipped_text: "chữ bị cắt (ô bên cạnh có dữ liệu)",
  not_frozen: "bảng dài chưa cố định dòng tiêu đề",
};

/** Một phát hiện trong kết quả công cụ excel_check_table */
export interface TableFindingOut {
  kind: TableIssueKind;
  /** Mã sổ mã chung (XB01–XB15) */
  code?: string;
  cell: string;
  count: number;
  cells?: string[];
  message: string;
}

/** Phát hiện của checkTable → kết quả công cụ (kiểm toán nhóm 2, 6/12/2026: lớp Office từng tự ánh xạ và bỏ mất `code`; đưa về hàm thuần
 *  để kiểm thử chặn). `pref` gắn tên sheet vào địa chỉ. `code` đặt ngay sau `kind`. */
export function tableFindingsOut(issues: TableIssue[], pref: (cell: string) => string): TableFindingOut[] {
  return issues.map((i) => ({ kind: i.kind, code: i.code, cell: pref(i.cell), count: i.count, ...(i.count > 1 ? { cells: i.cells.map(pref) } : {}), message: i.message }));
}

export function tableBrief(counts: Partial<Record<TableIssueKind, number>>): string {
  const parts = TABLE_ISSUE_KINDS.filter((k) => counts[k]).map((k) => `${TABLE_KIND_VI[k]}: ${counts[k]}`);
  return parts.length ? parts.join("; ") : "không thấy lỗi nhập liệu";
}
