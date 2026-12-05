/** Cấu trúc văn bản Word (đợt kiểm định văn phòng nhóm 2, 5/12/2026) — CHỈ BÁO, không tự sửa, ưu tiên không báo nhầm. Hàm thuần;
 *  lớp Office (wordReview.ts) đọc đoạn, trường mục lục, đầu / chân trang rồi gọi các hàm ở đây. Kiểm thử: test/unit/docstructure.test.ts.
 *  - Tiêu đề nhảy cấp: Heading N rồi ngay sau là Heading N+2 trở xuống (theo outlineLevel: Word trả SỐ, Heading 1 = 1, thân = 10 —
 *    thăm dò 5/12/2026). Bỏ tiêu đề đầu tiên của văn bản, tiêu đề trong bảng, đoạn rỗng, đoạn đã xóa.
 *  - Mục lục lệch tiêu đề: so chữ từng mục của trường TOC (bỏ số trang sau dấu tab) với chữ tiêu đề (NFC, gộp khoảng trắng, không
 *    phân biệt hoa thường; có thể kèm số tự đánh "1.", "Chương I"). KHÔNG so số trang (Office.js không biết trang thật).
 *  - Thiếu số trang: không đầu / chân trang nào có trường PAGE (hay NUMPAGES) mà văn bản dài hơn một trang. */
import type { Issue } from "./consistency";
import { OutlineItem, ParaRow, clauseAt, clauseLabel } from "./outline";

const clean = (s: string) => String(s ?? "").replace(/[\x01\x02\x13\x14\x15]/g, "");
const short = (s: string, n = 60) => (s.length > n ? s.slice(0, n - 1) + "…" : s);
const levelOf = (r: ParaRow) => (typeof r.outlineLevel === "number" && r.outlineLevel >= 1 && r.outlineLevel <= 9 ? r.outlineLevel : 0);
const clauseOf = (outline: OutlineItem[], i: number) => clauseLabel(outline, clauseAt(outline, i)) || "";

/** Tiêu đề nhảy cấp: Heading N → Heading N+2 trở xuống. Mỗi chỗ nhảy một điểm (kind "numbering": thuộc phép soát đánh số). */
export function headingJumps(rows: ParaRow[], outline: OutlineItem[] = []): Issue[] {
  const out: Issue[] = [];
  let prev = 0;
  for (const r of rows) {
    const lv = levelOf(r);
    if (!lv || r.inTable || r.deleted || !clean(r.text).trim()) continue;
    if (prev && lv > prev + 1)
      out.push({
        kind: "numbering",
        rule: "heading_jump",
        p: r.i,
        clause: clauseOf(outline, r.i),
        message: `Tiêu đề nhảy cấp: “${short(clean(r.text).trim())}” là cấp ${lv} ngay sau tiêu đề cấp ${prev} — nên là cấp ${prev + 1} (hoặc thêm tiêu đề cấp ${prev + 1} ở giữa).`,
      });
    prev = lv;
  }
  return out;
}

/** Các cấp mục lục lấy theo outline: \o "1-3" → [1, 3]; \o không kèm khoảng → [1, 9]; không có \o (chỉ \t kiểu riêng) → null */
export function tocLevels(code: string): [number, number] | null {
  const c = clean(code);
  if (!/\\o\b/i.test(c)) return null;
  const m = /\\o\s*"?\s*(\d)\s*-\s*(\d)\s*"?/i.exec(c);
  return m ? [Number(m[1]), Number(m[2])] : [1, 9];
}

/** Trường là mục lục: mã bắt đầu bằng "TOC" (không lẫn "TOA", "TC") */
export const isTocCode = (code: string) => /^\s*TOC(?=\s|\\|$)/i.test(clean(code));

/** Chữ so sánh: NFC, bỏ ký tự trường, tab / xuống dòng mềm thành dấu cách, gộp khoảng trắng, chữ thường, bỏ dấu câu cuối */
export const tocNorm = (s: string) =>
  clean(s)
    .normalize("NFC")
    .replace(/[\t\x0B\r\n]+/g, " ")
    .replace(/\s+/g, " ")
    .trim()
    .toLocaleLowerCase("vi")
    .replace(/[\s.:;,]+$/, "");

/** Bỏ số trang ở cuối mục: sau dấu tab (mục lục của Word luôn có tab trước số trang, dấu chấm dẫn là kiểu tab), hoặc sau ≥ 3 dấu chấm */
export function tocEntryText(s: string): string {
  const t = clean(s).replace(/[\r\n]+$/, "");
  const tab = t.lastIndexOf("\t");
  if (tab >= 0 && /^\s*([0-9]+|[ivxlcdm]+)\s*$/i.test(t.slice(tab + 1))) return t.slice(0, tab);
  return t.replace(/[ .…·_]{3,}\s*([0-9]+|[ivxlcdm]+)\s*$/i, "");
}

/** Bỏ số đầu tiêu đề ("1.", "1.2.", "I.", "a)", "Chương I", "Mục 2:", "Điều 5.", "Phần II -") để so khi một bên có số tự đánh */
export const stripLabel = (s: string) =>
  s
    .replace(/^(chương|mục|phần|điều|phụ lục|tiểu mục)\s+[0-9ivxlcdm]+\s*[.:)\-–]?\s*/iu, "")
    .replace(/^([0-9]+(\.[0-9]+)*|[ivxlcdm]+|[a-zđ])\s*[.)]\s*/iu, "")
    .trim();

/** Mục lục không có mục nào ("No table of contents entries found." / bản tiếng Việt) */
const TOC_EMPTY = /no table of contents entries|không tìm thấy mục nhập|không tìm thấy mục nào/i;

export interface TocInput {
  code: string;
  /** Các đoạn trong kết quả của trường mục lục: chỉ số đoạn trong thân văn bản (-1 nếu không định vị được) và chữ */
  entries: { i: number; text: string }[];
}

const variants = (r: ParaRow) => {
  const t = tocNorm(r.text);
  const out = new Set([t, stripLabel(t)]);
  if (r.listString) out.add(tocNorm(`${r.listString} ${r.text}`));
  return out;
};
const TOC_TITLE = new Set(["mục lục", "table of contents", "contents", "nội dung"]);

/** Mục lục lệch tiêu đề: mục không khớp tiêu đề nào; tiêu đề trong các cấp mục lục lấy mà không có trong mục lục.
 *  Mỗi loại một điểm (kind "reference": mục lục là dẫn chiếu tới tiêu đề), kèm các đoạn khác ở `also`. */
export function checkToc(toc: TocInput, rows: ParaRow[], outline: OutlineItem[] = []): Issue[] {
  const fix = "cập nhật mục lục (References → Update Table)";
  const entryRows = new Set(toc.entries.map((e) => e.i).filter((i) => i >= 0));
  const whole = toc.entries.map((e) => clean(e.text)).join(" ");
  const entries = TOC_EMPTY.test(whole) ? [] : toc.entries.map((e) => ({ ...e, t: tocNorm(tocEntryText(e.text)) })).filter((e) => e.t);
  const heads = rows.filter((r) => levelOf(r) && !r.deleted && !entryRows.has(r.i) && tocNorm(r.text) && !TOC_TITLE.has(tocNorm(r.text)));
  const headSet = new Set<string>();
  heads.forEach((r) => variants(r).forEach((v) => v && headSet.add(v)));
  const entrySet = new Set<string>();
  entries.forEach((e) => [e.t, stripLabel(e.t)].forEach((v) => v && entrySet.add(v)));
  const out: Issue[] = [];
  const orphan = entries.filter((e) => !headSet.has(e.t) && !headSet.has(stripLabel(e.t)));
  if (orphan.length) {
    const at = orphan.find((e) => e.i >= 0)?.i ?? toc.entries.find((e) => e.i >= 0)?.i ?? -1;
    out.push({
      kind: "reference",
      rule: "toc_orphan",
      p: at,
      clause: at >= 0 ? clauseOf(outline, at) : "",
      message: `Mục lục có ${orphan.length} mục không khớp tiêu đề nào trong văn bản (ví dụ “${short(tocEntryText(orphan[0].text).trim())}”): tiêu đề đã đổi chữ hoặc bị xóa — ${fix}.`,
      ...(orphan.length > 1 ? { also: orphan.slice(1, 12).map((e) => e.i).filter((i) => i >= 0) } : {}),
      count: orphan.length,
    });
  }
  const lv = tocLevels(toc.code);
  if (lv) {
    const missing = heads.filter((r) => levelOf(r) >= lv[0] && levelOf(r) <= lv[1] && ![...variants(r)].some((v) => v && entrySet.has(v)));
    if (missing.length)
      out.push({
        kind: "reference",
        rule: "toc_missing",
        p: missing[0].i,
        clause: clauseOf(outline, missing[0].i),
        message: `${missing.length} tiêu đề cấp ${lv[0]}–${lv[1]} chưa có trong mục lục (ví dụ “${short(clean(missing[0].text).trim())}”) — ${fix}.`,
        ...(missing.length > 1 ? { also: missing.slice(1, 12).map((r) => r.i) } : {}),
        count: missing.length,
      });
  }
  return out;
}

/** Trường đánh số trang: PAGE (số trang) hoặc NUMPAGES ("Trang X / Y"); không lẫn PAGEREF (dẫn chiếu tới trang của bookmark) */
export const isPageFieldCode = (code: string) => /^\s*(PAGE|NUMPAGES)(?=\s|\\|$)/i.test(clean(code));

/** Văn bản dài hơn chừng này đoạn có chữ thì coi là nhiều trang khi không đọc được số trang */
export const MULTI_PAGE_PARAS = 40;

/** Quy định số trang của NĐ30 — toàn văn trong kho tri thức (ngoài kho mã): van-ban-phap-luat/lien-linh-vuc/1-qppl/30-2020-ND-CP/nd-30-2020-toan-van.md
 *  dòng 611 (Phụ lục I, mục II, khoản 7: "Số trang văn bản: Được đánh từ số 1, bằng chữ số Ả Rập, cỡ chữ 13 đến 14, kiểu chữ đứng,
 *  được đặt canh giữa theo chiều ngang trong phần lề trên của văn bản, không hiển thị số trang thứ nhất."); dòng 795: số trang của
 *  Phụ lục đánh riêng theo từng Phụ lục. */
export const ND30_PAGE_RULE = "NĐ30 (Phụ lục I, mục II.7): số trang bằng chữ số Ả Rập, cỡ 13–14, chữ đứng, canh giữa trong lề trên, không hiện ở trang thứ nhất";

/** Loại cảnh báo số trang (mã phát hiện WT01, WT02) */
export type PageNumberKind = "page_number_missing" | "page_number_footer";

export interface PageNumberInput {
  /** Trường số trang ở đâu: "header" (có ở đầu trang), "footer" (chỉ ở chân trang), "none", "unknown" (không đọc được, hoặc đầu /
   *  chân trang có hình, hộp chữ — số trang có thể nằm trong đó) */
  found: "header" | "footer" | "none" | "unknown";
  /** Số trang Word cho biết (WordApiDesktop 1.2); không có thì ước lượng theo số đoạn */
  pages?: number;
  /** Số đoạn có chữ */
  paragraphs: number;
  /** Văn bản hành chính (đã nhận ra theo NĐ30) */
  nd30: boolean;
}

/** Cảnh báo số trang (chỉ báo). null = không báo. */
export function pageNumberWarning(o: PageNumberInput): { kind: PageNumberKind; element: string; actual: string; expected: string } | null {
  if (o.found === "unknown" || o.found === "header") return null;
  if (o.found === "footer") return o.nd30 ? { kind: "page_number_footer", element: "Số trang", actual: "số trang đặt ở chân trang", expected: ND30_PAGE_RULE } : null;
  const known = typeof o.pages === "number" && o.pages > 0;
  const multi = known ? (o.pages as number) > 1 : o.paragraphs > MULTI_PAGE_PARAS;
  if (!multi) return null;
  return {
    kind: "page_number_missing",
    element: "Số trang",
    actual: `văn bản nhiều trang (${known ? `${o.pages} trang` : `ước ${o.paragraphs} đoạn`}) chưa có số trang`,
    expected: o.nd30 ? ND30_PAGE_RULE : "chèn số trang (Insert → Page Number)",
  };
}
