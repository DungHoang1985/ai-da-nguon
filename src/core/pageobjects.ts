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
  headerRows?: number;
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
