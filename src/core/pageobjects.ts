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
  /** Có ô không đọc được bề rộng (0, NaN): bề rộng chỉ là phần đo được — không kết luận vừa, không tự thu (ChatGPT rà 5/12/2026) */
  partial?: boolean;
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
    if (needsHeader(o)) out.push({ what: "table_header", element: name, actual: `${o.rows} hàng, chưa lặp hàng tiêu đề`, expected: "nên lặp hàng tiêu đề ở đầu mỗi trang nếu hàng đầu là tiêu đề (bảng dài dễ sang trang)", p: o.p ?? -1 });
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
    // Ảnh trong đoạn thụt lề bất thường (chỗ còn < 1 inch): không thu theo chỗ đó (bề rộng ≤ 0 làm hỏng cả lượt ghi) — Gemini rà vòng 2
    // Bảng không đo đủ bề rộng ô: không biết thu bao nhiêu cho vừa → không thu (ChatGPT rà 5/12/2026)
    if (tooWide(o) && !oddIndent(o) && okWidth(o.width) && !o.partial) s.scale = Math.floor((o.content / o.width) * 10000) / 10000;
    if (needsHeader(o)) s.header = true;
    if (s.scale !== undefined || s.header) out.push(s);
  });
  return out;
}

/** Hàng tiêu đề trong OOXML của MỘT bảng (`table.getRange().getOoxml()`), chỉ xét bảng ngoài cùng (bỏ bảng lồng trong ô):
 *  `repeat` = số hàng lặp lại ở đầu trang: các hàng liền nhau từ hàng 1 có <w:tblHeader/> (bỏ bản w:val="0" / "false" / "off");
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
  // Chỉ đếm các hàng tiêu đề LIỀN NHAU TỪ HÀNG 1 (Word chỉ lặp những hàng này); <w:tblHeader/> ở hàng giữa bảng không tính (ChatGPT rà)
  let repeat = 0;
  for (const tr of own.split(/<w:tr[\s>]/).slice(1)) {
    if (!(tr.match(/<w:tblHeader\b[^>]*>/g) || []).some((t) => !off.test(t))) break;
    repeat++;
  }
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

/** Bảng dài: chỉ đọc bề rộng ô của chừng này hàng đầu để biết bề rộng bảng (cột thường đều nhau; đỡ một lượt đọc rất lớn) — V4 */
export const ROW_SAMPLE = 50;

/** Bề rộng ô dùng được: số hữu hạn, dương (ô gộp, ô lạ có thể trả 0 / NaN) */
export const okWidth = (w: unknown): w is number => typeof w === "number" && Number.isFinite(w) && w > 0;

/** Bề rộng bảng = tổng bề rộng ô (bỏ ô không dùng được) của hàng rộng nhất */
export const rowsWidth = (rows: number[][]): number => Math.max(0, ...rows.map((r) => r.filter(okWidth).reduce((a, b) => a + b, 0)));

/** Chỗ cho ảnh cùng dòng chữ: vùng trình bày trừ thụt lề trái, phải của đoạn chứa nó và thụt dòng đầu (nếu dương) */
export const pictureRoom = (content: number, left?: number, right?: number, first?: number): number =>
  content - Math.max(0, okNum(left)) - Math.max(0, okNum(right)) - Math.max(0, okNum(first));
const okNum = (v: unknown) => (typeof v === "number" && Number.isFinite(v) ? v : 0);

/** Hoàn tác một bước fit_objects: ghi lại bề rộng ô chỉ khi đã thu; tắt lặp hàng tiêu đề chỉ khi bước này BẬT nó và kiểu dáng
 *  "hàng đầu" vốn tắt (N5: chỉ thu bề rộng thì không đụng hàng tiêu đề) */
export const fitUndoPlan = (s: FitStep, o: PageObj): { cells: boolean; headerOff: boolean } => ({
  cells: s.scale !== undefined,
  headerOff: s.header === true && headerUndo(o.firstRowLook) === "off",
});

/** Hoàn tác từng đối tượng một, độc lập: một đối tượng lỗi (đoạn chứa đã bị xóa) không chặn các đối tượng sau; trả tên các đối tượng
 *  không trả lại được (N6) */
export async function restoreEach<T extends { name: string }>(items: T[], one: (x: T) => Promise<void>): Promise<string[]> {
  const failed: string[] = [];
  for (const x of items) {
    try {
      await one(x);
    } catch {
      failed.push(x.name);
    }
  }
  return failed;
}

/** Chỗ cho ảnh tối thiểu (điểm, 1 inch): ít hơn là đoạn chứa ảnh thụt lề bất thường → không tự thu */
export const MIN_PIC_ROOM = 72;
export const oddIndent = (o: PageObj) => o.kind === "picture" && o.content < MIN_PIC_ROOM;

/** Hệ số thu sau khi đọc đủ mọi hàng của bảng dài (lúc kiểm chỉ đo ROW_SAMPLE hàng đầu): hàng rộng hơn ở phía dưới thì thu thêm */
export function fullScale(scale: number, content: number, fullWidth: number): number {
  if (!okWidth(fullWidth) || !(content > 0) || fullWidth <= content) return scale;
  return Math.min(scale, Math.floor((content / fullWidth) * 10000) / 10000);
}

/** Nạp theo lô: gọi `queue` cho từng phần tử, cứ `per` phần tử thì `flush` (ctx.sync) một lần, cuối cùng flush phần còn lại */
export async function inChunks<T, R>(items: T[], queue: (x: T) => R, flush: () => Promise<void>, per = 600): Promise<R[]> {
  const out: R[] = [];
  for (let k = 0; k < items.length; k++) {
    out.push(queue(items[k]));
    if ((k + 1) % per === 0) await flush();
  }
  if (items.length % per !== 0) await flush();
  return out;
}

/** Có ô không đọc được bề rộng (một ô lạ là cả bảng "không đo đủ") */
export const rowsPartial = (rows: unknown[][]): boolean => rows.some((r) => r.some((w) => !okWidth(w)));

/** Ghi chú khi KIỂM bảng không đo đủ (ChatGPT rà 5/12/2026): bảng chưa tràn theo phần đo được thì chưa kết luận vừa (bảng đã tràn
 *  theo phần đo được thì chắc chắn tràn — bề rộng ô đều dương — nên đã có cảnh báo, không nêu lại) */
export function unmeasuredNote(objs: PageObj[]): string {
  const ns = objs.filter((o) => o.kind === "table" && o.partial && !o.nested && !o.borderless && !tooWide(o)).map((o) => o.n);
  return ns.length ? `Bảng ${ns.join(", ")}: có ô không đọc được bề rộng (không đo đủ) — chưa kết luận bảng vừa vùng trình bày.` : "";
}

/** Ghi chú khi SỬA: bảng tràn mà không đo đủ bề rộng ô thì không thu (không biết thu bao nhiêu cho vừa) */
export const unmeasuredFixNote = (tables: number[]): string =>
  tables.length ? `Không thu bảng ${tables.join(", ")}: có ô không đọc được bề rộng (không đo đủ), không biết thu bao nhiêu cho vừa — xem lại tay.` : "";

/** Lời Hoàn tác khi giữ lặp hàng tiêu đề (bật lặp mà kiểu dáng "hàng đầu" vốn bật hoặc không rõ) */
export const keepHeaderNote = (tables: number[]): string =>
  tables.length
    ? `Hoàn tác trả bề rộng; hàng tiêu đề lặp của bảng ${tables.join(", ")} vẫn giữ vì Office.js không tắt riêng được (muốn bỏ: Bố trí bảng > Lặp lại Hàng Tiêu đề).`
    : "";

/** Số đối tượng fit_objects đã chỉnh: một bảng vừa thu bề rộng vừa bật lặp hàng tiêu đề là MỘT đối tượng (kiểm toán nhóm 2,
 *  6/12/2026, Gemini/ChatGPT: trước đây đếm theo số dòng mô tả nên đếm trùng) */
export const fitChangedCount = (done: readonly { name: string }[]): number => new Set(done.map((d) => d.name)).size;

/** Bề rộng bảng TRƯỚC khi thu để báo (kiểm toán nhóm 2, 6/12/2026, Gemini/ChatGPT): đã đọc đủ mọi hàng thì lấy hàng rộng nhất của cả
 *  bảng (`rowsWidth`), không thì bề rộng đo trên mẫu ROW_SAMPLE hàng đầu */
export const tableWidthBefore = (sample: number, full?: number[][]): number => {
  const w = full ? rowsWidth(full) : 0;
  return okWidth(w) ? w : sample;
};

/** Lời lỗi khi thu bảng, ảnh hỏng giữa lượt (kiểm toán nhóm 2, 6/12/2026, Gemini/ChatGPT): ngoài cảnh báo phụ, nhắc bảng đã bật lặp
 *  hàng tiêu đề mà Hoàn tác GIỮ (Office.js không tắt riêng được) — phần trả lại khi lỗi không đụng tới nên có thể vẫn bật */
export function fitErrorMessage(err: unknown, warns: readonly string[], keepHeader: readonly number[]): string {
  const more = [...new Set(warns)].join(" ");
  const keep = keepHeader.length
    ? ` Bảng ${keepHeader.join(", ")}: đã bật lặp hàng tiêu đề, có thể không được trả lại (Office.js không tắt riêng được) — muốn bỏ: Bố trí bảng > Lặp lại Hàng Tiêu đề.`
    : "";
  return `${(err as Error)?.message || err}${more ? ` ${more}` : ""}${keep}`;
}

/** Bước Hoàn tác của fit_objects. Không có gì để trả (chỉ bật lặp hàng tiêu đề mà giữ) thì null (Gemini rà vòng 2). Có thì trả từng
 *  đối tượng độc lập, lỗi thì nêu tên; thành công thì trả lời nhắn (giữ hàng tiêu đề; cảnh báo phụ như không bật lại được Theo dõi
 *  thay đổi) để khung hiện cùng "Đã hoàn tác" (ChatGPT rà 5/12/2026). `warns` do `restore` điền thêm trong lúc chạy. */
export function fitUndo<T extends { name: string }>(olds: T[], restore: (x: T) => Promise<void>, keep: number[], warns: string[] = []): (() => Promise<string | void>) | null {
  if (!olds.length) return null;
  return async () => {
    const failed = await restoreEach(olds, restore);
    const extra = [...new Set(warns)].join(" ");
    if (failed.length) throw new Error(`Không trả lại được ${failed.join(", ")} (đoạn chứa đã bị xóa hoặc đổi); các bảng, ảnh khác đã trả lại.${extra ? ` ${extra}` : ""}`);
    return [keepHeaderNote(keep), extra].filter(Boolean).join(" ") || undefined;
  };
}

/** Chạy `fn` rồi LUÔN chạy `after` (bật lại Theo dõi thay đổi). `after` lỗi thì không che lỗi / kết quả của `fn`, báo qua `warn`
 *  (ChatGPT rà 5/12/2026: trước đây lỗi trong finally nuốt lỗi gốc và không ai biết Theo dõi thay đổi còn tắt) */
export async function runThenRestore<T>(fn: () => Promise<T>, after: () => Promise<void>, warn: (m: string) => void): Promise<T> {
  try {
    return await fn();
  } finally {
    try {
      await after();
    } catch (e) {
      warn(`Không bật lại được Theo dõi thay đổi (${(e as Error)?.message || e}): vào thẻ Review bật lại.`);
    }
  }
}

/** Ghi thay đổi; lỗi giữa chừng (lượt ghi của Word không nguyên khối: phần trước chỗ lỗi có thể đã ghi) thì trả lại MỌI đối tượng đã
 *  chụp số đo cũ, rồi báo cái nào đã trả, cái nào không (ChatGPT rà 5/12/2026) */
export async function applyOrRollback<T extends { name: string }>(apply: () => Promise<void>, olds: T[], restore: (x: T) => Promise<void>): Promise<void> {
  try {
    await apply();
  } catch (e) {
    const failed = await restoreEach(olds, restore);
    const back = olds.map((x) => x.name).filter((n) => !failed.includes(n));
    throw new Error(
      `Thu bảng, ảnh lỗi giữa chừng (${(e as Error)?.message || e}). ${back.length ? `Đã trả lại ${back.join(", ")}` : "Chưa có đối tượng nào để trả lại"}` +
        `${failed.length ? `; KHÔNG trả lại được ${failed.join(", ")} — xem lại tay` : ""}.`
    );
  }
}

/** Kết quả word_set_page_format (thể thức trang và / hoặc fit_objects). Một bước lỗi (thu bảng, ảnh) sau khi bước kia đã đổi văn bản:
 *  KHÔNG báo ok, nêu rõ phần đã làm và phần lỗi; bước đã làm vẫn Hoàn tác được (ChatGPT rà 5/12/2026). */
export function setPageResult(o: {
  onlyFit: boolean;
  page: { note: string; changed: boolean };
  fit: { note: string; changed: number } | null;
  fitError?: string;
}): { ok: boolean; changed: boolean; brief: string; message: string; partial?: boolean } {
  const { onlyFit, page: pg, fit: fo, fitError } = o;
  const changed = pg.changed || !!fo?.changed;
  const pageBrief = pg.changed ? "đã đặt lại thể thức trang" : onlyFit ? "" : "thể thức trang đã đúng từ trước";
  const pageMsg = onlyFit ? "" : `Thể thức trang: ${pg.note} `;
  if (fitError)
    return {
      ok: false,
      ...(changed ? { partial: true } : {}),
      changed,
      brief: [pageBrief, "thu bảng, ảnh LỖI"].filter(Boolean).join("; "),
      message: `${pageMsg}Thu bảng, ảnh LỖI: ${fitError}${pg.changed ? " Thể thức trang ĐÃ đổi — nút Hoàn tác của khung trả lại được." : ""}`.trim(),
    };
  return {
    ok: true,
    changed,
    brief: [pageBrief, fo ? (fo.changed ? `đã chỉnh ${fo.changed} bảng/ảnh` : "không có bảng, ảnh cần chỉnh") : ""].filter(Boolean).join("; "),
    message: `${pageMsg}${fo ? `${fo.note} ` : ""}${changed ? "Thay đổi này không ghi thành sửa đổi được theo dõi; hoàn tác bằng nút Hoàn tác của khung." : ""}`.trim(),
  };
}
