/** Bảng và ảnh rộng hơn vùng trình bày; bảng dài chưa lặp hàng tiêu đề (đợt kiểm định văn phòng, 5/12/2026). Hàm thuần: lớp Office
 *  (src/office/wordObjects.ts) đọc số đo rồi gọi `objectWarnings` (báo, word_check_page_format) và `fitPlan` (sửa, word_set_page_format
 *  fit_objects). Kiểm thử: test/unit/pageobjects.test.ts.
 *  - Vùng trình bày = khổ giấy − lề trái − lề phải của CHÍNH phần (section) chứa bảng / ảnh, không lấy số cố định 160 / 165 mm.
 *  - Bề rộng bảng = tổng `cell.columnWidth` của một hàng (lấy hàng rộng nhất). `table.width` của Word là bề rộng ưa thích (tblW), đo
 *    5/12/2026 thấy cũ: 700 pt trong khi các ô cộng lại 467,5 pt — không dùng.
 *  - Bảng không viền (khối tiêu đề, khối ký của văn bản hành chính) là bảng trình bày: không xét.
 *  - Bảng lồng trong bảng, ảnh trong ô bảng: không xét (bề rộng phụ thuộc ô chứa nó). Ảnh nổi (không cùng dòng chữ): không xét. */
import { ptToMm } from "./pageformat";

/** Sai số cho phép (điểm) */
export const WIDTH_TOL_PT = 2;
/** Bảng dữ liệu từ chừng này hàng trở lên mà chưa lặp hàng tiêu đề thì cảnh báo (bảng dễ sang trang) */
export const LONG_TABLE_ROWS = 10;

export interface PageObj {
  kind: "table" | "picture";
  /** Thứ tự bảng / ảnh trong văn bản (từ 1) */
  n: number;
  /** Đoạn chứa (đoạn đầu của bảng), nếu biết */
  p?: number;
  /** Bề rộng hiện tại (điểm) */
  width: number;
  /** Bề rộng vùng trình bày của phần chứa nó (điểm) */
  content: number;
  rows?: number;
  /** Số hàng LẶP LẠI ở đầu mỗi trang, đếm <w:tblHeader/> trong OOXML của bảng (`tableHeaderXml`); -1 = không đọc được (không báo).
   *  KHÔNG lấy `table.headerRowCount`: đo 5/12/2026 thấy nó theo kiểu dáng "hàng đầu" (tblLook firstRow) của kiểu bảng — bảng mới
   *  chèn đọc ra 1 dù không lặp hàng tiêu đề. */
  headerRows?: number;
  /** Kiểu dáng "hàng đầu" của kiểu bảng (tblLook firstRow) đang bật; null = không rõ */
  firstRowLook?: boolean | null;
  borderless?: boolean;
  nested?: boolean;
  inCell?: boolean;
}

export interface ObjWarning {
  element: string;
  actual: string;
  expected: string;
  p: number;
  what: "table_width" | "picture_width" | "table_header";
}

const mm = (pt: number) => `${String(ptToMm(pt)).replace(".", ",")} mm`;
const checked = (o: PageObj) => !o.nested && !o.inCell && !(o.kind === "table" && o.borderless) && o.content > 0;
export const tooWide = (o: PageObj) => checked(o) && o.width > o.content + WIDTH_TOL_PT;
export const needsHeader = (o: PageObj) => o.kind === "table" && checked(o) && (o.rows ?? 0) >= LONG_TABLE_ROWS && (o.headerRows ?? 0) === 0;

export function objectWarnings(objs: PageObj[]): ObjWarning[] {
  const out: ObjWarning[] = [];
  for (const o of objs) {
    const name = o.kind === "table" ? `Bảng ${o.n}` : `Ảnh ${o.n}`;
    if (tooWide(o))
      out.push({ what: o.kind === "table" ? "table_width" : "picture_width", element: name, actual: `rộng ${mm(o.width)}`, expected: `không quá vùng trình bày ${mm(o.content)}`, p: o.p ?? -1 });
    if (needsHeader(o)) out.push({ what: "table_header", element: name, actual: `${o.rows} hàng, chưa lặp hàng tiêu đề`, expected: "lặp hàng tiêu đề ở đầu mỗi trang (bảng dài dễ sang trang)", p: o.p ?? -1 });
  }
  return out;
}

export interface FitStep {
  /** Vị trí trong danh sách đầu vào */
  k: number;
  /** Hệ số thu nhỏ (< 1) cho bề rộng; không có = giữ */
  scale?: number;
  /** Đặt 1 hàng tiêu đề lặp lại */
  header?: boolean;
}

/** Việc cần làm để vừa vùng trình bày: thu ảnh (giữ tỷ lệ) và các ô bảng theo cùng một hệ số; đặt hàng tiêu đề cho bảng dài */
export function fitPlan(objs: PageObj[]): FitStep[] {
  const out: FitStep[] = [];
  objs.forEach((o, k) => {
    const s: FitStep = { k };
    if (tooWide(o)) s.scale = Math.floor((o.content / o.width) * 10000) / 10000;
    if (needsHeader(o)) s.header = true;
    if (s.scale !== undefined || s.header) out.push(s);
  });
  return out;
}

/** Hàng tiêu đề trong OOXML của MỘT bảng (`table.getRange().getOoxml()`), chỉ xét bảng ngoài cùng (bỏ bảng lồng trong ô):
 *  `repeat` = số hàng đánh dấu lặp lại ở đầu trang (<w:tblHeader/>, bỏ bản w:val="0" / "false" / "off");
 *  `firstRowLook` = kiểu dáng "hàng đầu" (tblLook: w:firstRow, hoặc bit 0x0020 của w:val dạng cũ); null = không có tblLook. */
export function tableHeaderXml(xml: string): { repeat: number; firstRowLook: boolean | null } {
  const b0 = xml.indexOf("<w:body>");
  const b1 = xml.indexOf("</w:body>");
  const body = b0 >= 0 && b1 > b0 ? xml.slice(b0, b1) : xml;
  // Giữ phần ở độ sâu 1 (trong bảng đầu tiên, ngoài các bảng lồng)
  let depth = 0;
  let last = 0;
  let own = "";
  let started = false;
  const re = /<w:tbl[\s>]|<\/w:tbl>/g;
  for (let m = re.exec(body); m; m = re.exec(body)) {
    const open = m[0] !== "</w:tbl>";
    if (depth === 1) own += body.slice(last, m.index);
    if (open) {
      depth++;
      if (depth === 1) started = true;
    } else depth--;
    last = m.index + m[0].length;
    if (started && depth === 0) break;
  }
  if (!started) own = body;
  const off = /w:val="(0|false|off)"/;
  const repeat = (own.match(/<w:tblHeader\b[^>]*>/g) || []).filter((t) => !off.test(t)).length;
  const look = own.match(/<w:tblLook\b[^>]*>/);
  let firstRowLook: boolean | null = null;
  if (look) {
    const fr = look[0].match(/w:firstRow="([^"]*)"/);
    const val = look[0].match(/w:val="([0-9A-Fa-f]+)"/);
    if (fr) firstRowLook = fr[1] === "1" || fr[1] === "true" || fr[1] === "on";
    else if (val) firstRowLook = (parseInt(val[1], 16) & 0x20) !== 0;
  }
  return { repeat, firstRowLook };
}

/** Hoàn tác phần hàng tiêu đề sau fit_objects: `headerRowCount = 0` của Office.js xóa <w:tblHeader/> VÀ tắt kiểu dáng "hàng đầu"
 *  (mất tô màu hàng tiêu đề, đo 5/12/2026). Chỉ đặt 0 khi trước đó kiểu dáng này vốn tắt; còn lại giữ lặp hàng tiêu đề. */
export const headerUndo = (firstRowLookBefore: boolean | null | undefined): "off" | "keep" => (firstRowLookBefore === false ? "off" : "keep");
