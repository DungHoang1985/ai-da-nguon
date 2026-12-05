/* global Word */
/** Bảng và ảnh so với vùng trình bày (đợt kiểm định văn phòng, 5/12/2026): đọc số đo cho word_check_page_format (chỉ báo) và thu
 *  nhỏ cho word_set_page_format fit_objects (ghi ngoài Track Changes như thể thức trang, Hoàn tác trả đúng số đo cũ theo định danh
 *  đoạn). Quyết định nằm ở lõi `src/core/pageobjects.ts`.
 *  Đã đo trong Word 5/12/2026: `table.width` là bề rộng ưa thích (tblW) và có thể cũ — bề rộng thật lấy tổng `cell.columnWidth` của hàng;
 *  `inlinePicture.width` ghi được và giữ tỷ lệ khi `lockAspectRatio`; không có API cho "không ngắt hàng qua trang" (cantSplit);
 *  ảnh nổi không nằm trong `body.inlinePictures`.
 *  Hàng tiêu đề (lead đo trong Word 5/12/2026): ĐỌC `headerRowCount` / `isHeader` theo kiểu dáng "hàng đầu" của kiểu bảng (tblLook
 *  firstRow) — bảng mới `insertTable` đọc ra 1 dù OOXML không có <w:tblHeader/> → "có lặp hàng tiêu đề không" đếm <w:tblHeader trong
 *  `getOoxml()` (chỉ bảng ứng viên). GHI `headerRowCount = 1` sinh <w:tblHeader/> ở hàng 1 (2 → hai hàng), kiểu dáng giữ nguyên;
 *  GHI 0 xóa <w:tblHeader/> VÀ tắt kiểu dáng firstRow (mất tô màu hàng đầu) → không có cách "giữ kiểu dáng, tắt lặp" qua Office.js.
 *  CHƯA kiểm trong Office (lead kiểm sau): ghi `cell.columnWidth` có làm bảng hẹp lại khi dàn trang không; `Range.sections` trả đúng
 *  phần chứa đối tượng; `table.getBorder(...).type` phản ánh viền do kiểu bảng (Table Grid) đặt. */
import { FitStep, LONG_TABLE_ROWS, PageObj, fitPlan, headerUndo, tableHeaderXml } from "../core/pageobjects";
import { ptToMm } from "../core/pageformat";

type UndoStep = () => Promise<void>;
type Supports = (v: string, set?: string) => boolean;

const BORDERS = ["Top", "Bottom", "Left", "Right", "InsideHorizontal", "InsideVertical"] as const;
const MAX_TABLES = 60;
const MAX_PICTURES = 120;

export interface ReadObjects {
  objs: PageObj[];
  /** Cách tìm lại từng đối tượng khi Hoàn tác: định danh đoạn (đoạn đầu của bảng / đoạn chứa ảnh) và thứ tự ảnh trong đoạn */
  refs: { id?: string; pic?: number }[];
  tables: Word.Table[];
  pictures: Word.InlinePicture[];
  /** Bề rộng từng ô theo hàng (chỉ bảng) */
  cells: (number[][] | null)[];
  /** Số ảnh nổi (không xét); -1 = không đếm được */
  floating: number;
  note?: string;
}

/** Đọc bảng (cấp ngoài cùng) và ảnh cùng dòng chữ của thân văn bản, kèm bề rộng vùng trình bày của phần chứa từng cái.
 *  `paraIndex`: định danh đoạn → số đoạn (để báo [¶i]). */
export async function readObjects(ctx: Word.RequestContext, supports: Supports, paraIndex?: Map<string, number>): Promise<ReadObjects> {
  const empty: ReadObjects = { objs: [], refs: [], tables: [], pictures: [], cells: [], floating: -1 };
  if (!supports("1.3", "WordApiDesktop") || !supports("1.3")) return { ...empty, note: "Word trên máy này không cho đọc vùng trình bày của từng phần (cần WordApiDesktop 1.3): chưa kiểm bảng, ảnh tràn lề." };
  const ids = supports("1.6");
  const body = ctx.document.body;
  const tc = body.tables;
  tc.load("items/rowCount,items/headerRowCount,items/nestingLevel");
  const pc = body.inlinePictures;
  pc.load("items/width,items/height,items/lockAspectRatio");
  let shapes: any = null;
  try {
    if (supports("1.2", "WordApiDesktop")) {
      shapes = (body as any).shapes;
      shapes.load("items");
    }
  } catch {
    shapes = null;
  }
  await ctx.sync().catch(async () => {
    // Đếm ảnh nổi lỗi thì bỏ phần đó, đọc lại phần chính
    shapes = null;
    tc.load("items/rowCount,items/headerRowCount,items/nestingLevel");
    pc.load("items/width,items/height,items/lockAspectRatio");
    await ctx.sync();
  });
  const tables = tc.items.filter((t) => t.nestingLevel === 1).slice(0, MAX_TABLES);
  const pictures = pc.items.slice(0, MAX_PICTURES);
  const tInfo = tables.map((t) => {
    const r = t.getRange("Whole");
    const first = r.paragraphs.getFirst();
    first.load(ids ? "uniqueLocalId" : "text");
    const setup = r.sections.getFirst().pageSetup;
    setup.load("pageWidth,leftMargin,rightMargin");
    const borders = BORDERS.map((b) => {
      const x = t.getBorder(b as any);
      x.load("type");
      return x;
    });
    const rows = t.rows;
    rows.load("items");
    return { first, setup, borders, rows };
  });
  const pInfo = pictures.map((pic) => {
    const para = pic.paragraph;
    para.load(ids ? "tableNestingLevel,uniqueLocalId" : "tableNestingLevel");
    const setup = para.getRange("Whole").sections.getFirst().pageSetup;
    setup.load("pageWidth,leftMargin,rightMargin");
    return { para, setup };
  });
  await ctx.sync();
  const cellCols = tInfo.map((x) =>
    x.rows.items.map((row) => {
      const c = row.cells;
      c.load("items/columnWidth");
      return c;
    })
  );
  await ctx.sync();
  // Bảng ứng viên thiếu hàng tiêu đề (có viền, đủ dài): đọc OOXML để đếm <w:tblHeader/> — một lần sync; lỗi thì coi như không rõ
  const borderless = tInfo.map((x) => x.borders.every((b) => String(b.type) === "None"));
  const xmls = tables.map((t, k) => (!borderless[k] && t.rowCount >= LONG_TABLE_ROWS ? t.getRange("Whole").getOoxml() : null));
  let xmlOk = true;
  if (xmls.some(Boolean)) await ctx.sync().catch(() => (xmlOk = false));
  const content = (s: Word.PageSetup) => s.pageWidth - s.leftMargin - s.rightMargin;
  const objs: PageObj[] = [];
  const refs: ReadObjects["refs"] = [];
  const cells: ReadObjects["cells"] = [];
  tables.forEach((t, k) => {
    const x = tInfo[k];
    const widths = cellCols[k].map((c) => c.items.map((cell) => cell.columnWidth));
    const width = Math.max(0, ...widths.map((r) => r.reduce((a, b) => a + b, 0)));
    const id = ids ? x.first.uniqueLocalId : undefined;
    const xml = xmls[k];
    const hx = xml && xmlOk ? tableHeaderXml(xml.value) : null;
    // Không đọc OOXML (bảng không phải ứng viên, hoặc lỗi) → -1: không báo thiếu hàng tiêu đề
    const head = hx ? { headerRows: hx.repeat, firstRowLook: hx.firstRowLook } : { headerRows: -1 };
    objs.push({ kind: "table", n: k + 1, width, content: content(x.setup), rows: t.rowCount, ...head, borderless: borderless[k], ...(id && paraIndex?.has(id) ? { p: paraIndex.get(id) } : {}) });
    refs.push({ id });
    cells.push(widths);
  });
  const seen = new Map<string, number>();
  pictures.forEach((pic, k) => {
    const x = pInfo[k];
    const id = ids ? x.para.uniqueLocalId : undefined;
    const nth = id ? seen.get(id) || 0 : 0;
    if (id) seen.set(id, nth + 1);
    objs.push({ kind: "picture", n: k + 1, width: pic.width, content: content(x.setup), inCell: x.para.tableNestingLevel > 0, ...(id && paraIndex?.has(id) ? { p: paraIndex.get(id) } : {}) });
    refs.push({ id, pic: nth });
    cells.push(null);
  });
  const floating = shapes ? shapes.items.length : -1;
  return { objs, refs, tables, pictures, cells, floating };
}

/** Theo dõi thay đổi tắt trong lúc chạy `fn` (định dạng bề rộng không phải nội dung để duyệt; Hoàn tác bằng số đo cũ) */
async function untracked<T>(ctx: Word.RequestContext, fn: () => Promise<T>): Promise<T> {
  ctx.document.load("changeTrackingMode");
  await ctx.sync();
  const mode = ctx.document.changeTrackingMode;
  if (mode !== "Off") {
    ctx.document.changeTrackingMode = "Off" as any;
    await ctx.sync();
  }
  try {
    return await fn();
  } finally {
    if (mode !== "Off") {
      ctx.document.changeTrackingMode = mode;
      await ctx.sync();
    }
  }
}

/** Thu bảng, ảnh tràn lề về vừa vùng trình bày; đặt lặp hàng tiêu đề cho bảng dữ liệu dài. Trả mô tả và bước Hoàn tác.
 *  `range` (không công bố cho model): chỉ xét đối tượng có đoạn nằm trong [from, to] — để Tự kiểm tra chỉ đụng vùng thử. */
export async function fitObjects(ctx: Word.RequestContext, supports: Supports, range?: { from?: number; to?: number }): Promise<{ note: string; undo: UndoStep | null; changed: number }> {
  if (!supports("1.6")) return { note: "Chưa thu bảng, ảnh: cần WordApi 1.6 để Hoàn tác theo định danh đoạn.", undo: null, changed: 0 };
  const lo = Number.isFinite(Number(range?.from)) && range?.from !== undefined && range?.from !== null ? Number(range.from) : -Infinity;
  const hi = Number.isFinite(Number(range?.to)) && range?.to !== undefined && range?.to !== null ? Number(range.to) : Infinity;
  let index: Map<string, number> | undefined;
  if (lo > -Infinity || hi < Infinity) {
    const ps = ctx.document.body.paragraphs;
    ps.load("items/uniqueLocalId");
    await ctx.sync();
    index = new Map(ps.items.map((p, i) => [p.uniqueLocalId, i] as [string, number]));
  }
  const r = await readObjects(ctx, supports, index);
  if (r.note) return { note: r.note, undo: null, changed: 0 };
  const inRange = (k: number) => !index || (r.objs[k].p !== undefined && (r.objs[k].p as number) >= lo && (r.objs[k].p as number) <= hi);
  const plan: FitStep[] = fitPlan(r.objs).filter((s) => r.refs[s.k].id && inRange(s.k));
  if (!plan.length) return { note: "Không có bảng, ảnh nào rộng quá vùng trình bày hay bảng dài thiếu hàng tiêu đề.", undo: null, changed: 0 };
  type Old = { k: number; id: string; pic?: number; w?: number; h?: number; cells?: number[][]; headerOff?: boolean; table?: boolean };
  const olds: Old[] = [];
  const done: string[] = [];
  /** Bảng mà Hoàn tác sẽ GIỮ lặp hàng tiêu đề (Office.js không tắt riêng được) */
  const keepHeader: number[] = [];
  await untracked(ctx, async () => {
    for (const s of plan) {
      const o = r.objs[s.k];
      const ref = r.refs[s.k];
      if (o.kind === "picture") {
        const pic = r.pictures[o.n - 1];
        olds.push({ k: s.k, id: ref.id as string, pic: ref.pic, w: pic.width, h: pic.height });
        const w = o.content;
        if (!pic.lockAspectRatio) pic.height = pic.height * (w / pic.width);
        pic.width = w;
        done.push(`ảnh ${o.n}: ${ptToMm(o.width)} → ${ptToMm(w)} mm`);
      } else {
        const t = r.tables[o.n - 1];
        const widths = r.cells[s.k] as number[][];
        // Ô chỉ ghi lại khi có thu nhỏ: chỉ đặt hàng tiêu đề thì Hoàn tác không ghi lại bề rộng ô (tránh đổi kiểu bề rộng ưa thích)
        const headerOff = s.header ? headerUndo(o.firstRowLook) === "off" : false;
        olds.push({ k: s.k, id: ref.id as string, ...(s.scale !== undefined ? { cells: widths } : {}), headerOff, table: true });
        if (s.scale !== undefined) {
          t.rows.items.forEach((row, ri) => row.cells.items.forEach((cell, ci) => (cell.columnWidth = widths[ri][ci] * (s.scale as number))));
          done.push(`bảng ${o.n}: ${ptToMm(o.width)} → ${ptToMm(o.width * s.scale)} mm`);
        }
        if (s.header) {
          // headerRowCount đọc ra theo kiểu dáng "hàng đầu" (thường 1): giữ số đó nếu lớn hơn, tối thiểu 1 hàng lặp
          t.headerRowCount = Math.max(1, Number(t.headerRowCount) || 0);
          done.push(`bảng ${o.n}: lặp hàng tiêu đề`);
          if (!headerOff) keepHeader.push(o.n);
        }
      }
    }
    await ctx.sync();
  });
  const undo: UndoStep = () =>
    Word.run(async (c2) =>
      untracked(c2, async () => {
        const ps = olds.map((x) => {
          const p = c2.document.getParagraphByUniqueLocalId(x.id);
          p.load("isNullObject");
          return p;
        });
        await c2.sync();
        const picsOf = ps.map((p, n) => {
          if ((p as any).isNullObject || olds[n].pic === undefined) return null;
          const c = p.inlinePictures;
          c.load("items");
          return c;
        });
        const tabOf = ps.map((p, n) => {
          if ((p as any).isNullObject || !olds[n].table) return null;
          const t = p.parentTableOrNullObject;
          t.load("isNullObject");
          t.rows.load("items");
          return t;
        });
        await c2.sync();
        const cellsOf = tabOf.map((t) =>
          t && !(t as any).isNullObject
            ? t.rows.items.map((row) => {
                const c = row.cells;
                c.load("items");
                return c;
              })
            : null
        );
        await c2.sync();
        olds.forEach((x, n) => {
          const pics = picsOf[n];
          if (pics && x.pic !== undefined && pics.items[x.pic]) {
            pics.items[x.pic].width = x.w as number;
            pics.items[x.pic].height = x.h as number;
          }
          const t = tabOf[n];
          const cs = cellsOf[n];
          if (t && !(t as any).isNullObject && x.table) {
            if (cs && x.cells) cs.forEach((c, ri) => c.items.forEach((cell, ci) => x.cells?.[ri]?.[ci] !== undefined && (cell.columnWidth = x.cells[ri][ci])));
            // Chỉ tắt lặp khi kiểu dáng "hàng đầu" vốn tắt (đặt 0 là đúng y cũ); còn lại giữ, xem ghi chú lúc sửa
            if (x.headerOff) t.headerRowCount = 0;
          }
        });
        await c2.sync();
      })
    );
  const keepNote = keepHeader.length
    ? ` Hoàn tác trả lại bề rộng nhưng giữ lặp hàng tiêu đề của bảng ${keepHeader.join(", ")}: Office.js không tắt riêng được (tắt sẽ xóa luôn tô màu hàng tiêu đề); muốn bỏ thì vào Bố trí bảng > Lặp lại Hàng Tiêu đề.`
    : "";
  return { note: `Thu vừa vùng trình bày: ${done.join("; ")}.${keepNote}`, undo, changed: plan.length };
}
