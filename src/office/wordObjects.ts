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
 *  CHƯA kiểm trong Office: `table.width` / gridCol sau khi ghi `cell.columnWidth`; bảng lồng ở ô (0,0); tìm đoạn đã xóa theo định
 *  danh; outlineLevel; ảnh không khóa tỷ lệ — bài thăm dò kiem-thu/cdp-bai/tham-do-word-bang-anh-hoan-tac.js (Gemini rà 5/12/2026).
 *  Mã đã phòng cả hai phía: Hoàn tác từng đối tượng trong Word.run riêng (đoạn mất thì nêu tên, cái khác vẫn trả); đi lên bảng cấp 1. */
import { FitStep, LONG_TABLE_ROWS, PageObj, ROW_SAMPLE, fitPlan, fitUndoPlan, okWidth, pictureRoom, restoreEach, rowsWidth, tableHeaderXml } from "../core/pageobjects";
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
  /** Ô theo hàng (chỉ bảng; bảng dài chỉ ROW_SAMPLE hàng đầu) — proxy để đọc bề rộng */
  cellCols: (Word.TableCellCollection[] | null)[];
  /** Bề rộng từng ô theo hàng đã đọc (chỉ bảng) */
  cells: (number[][] | null)[];
  /** Số ảnh nổi (không xét); -1 = không đếm được */
  floating: number;
  /** Không kiểm được (thiếu API) */
  note?: string;
  /** Kiểm được nhưng có giới hạn: chạm trần số bảng / ảnh, bảng dài chỉ đo hàng đầu */
  limits: string[];
}

/** Đọc bảng (cấp ngoài cùng) và ảnh cùng dòng chữ của thân văn bản, kèm bề rộng vùng trình bày của phần chứa từng cái.
 *  `paraIndex`: định danh đoạn → số đoạn (để báo [¶i]). */
export async function readObjects(ctx: Word.RequestContext, supports: Supports, paraIndex?: Map<string, number>): Promise<ReadObjects> {
  const empty: ReadObjects = { objs: [], refs: [], tables: [], pictures: [], cellCols: [], cells: [], floating: -1, limits: [] };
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
  const top = tc.items.filter((t) => t.nestingLevel === 1);
  const tables = top.slice(0, MAX_TABLES);
  const pictures = pc.items.slice(0, MAX_PICTURES);
  const limits: string[] = [];
  if (top.length > MAX_TABLES) limits.push(`Chỉ kiểm ${MAX_TABLES} trong ${top.length} bảng đầu.`);
  if (pc.items.length > MAX_PICTURES) limits.push(`Chỉ kiểm ${MAX_PICTURES} trong ${pc.items.length} ảnh đầu.`);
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
    para.load(`tableNestingLevel,leftIndent,rightIndent,firstLineIndent${ids ? ",uniqueLocalId" : ""}`);
    const setup = para.getRange("Whole").sections.getFirst().pageSetup;
    setup.load("pageWidth,leftMargin,rightMargin");
    return { para, setup };
  });
  await ctx.sync();
  // Bề rộng ô: bảng dài chỉ đọc ROW_SAMPLE hàng đầu; gom nhiều bảng vào một lượt đọc, mỗi lượt tối đa ~600 hàng (V4)
  const cellCols: Word.TableCellCollection[][] = [];
  let queued = 0;
  for (const x of tInfo) {
    const rs = x.rows.items.slice(0, ROW_SAMPLE).map((row) => {
      const c = row.cells;
      c.load("items/columnWidth");
      return c;
    });
    cellCols.push(rs);
    queued += rs.length;
    if (queued >= 600) {
      await ctx.sync();
      queued = 0;
    }
  }
  if (queued) await ctx.sync();
  const sampled = tables.map((t, k) => (t.rowCount > ROW_SAMPLE ? k + 1 : 0)).filter(Boolean);
  if (sampled.length) limits.push(`Bảng ${sampled.slice(0, 8).join(", ")}${sampled.length > 8 ? ", …" : ""} dài hơn ${ROW_SAMPLE} hàng: bề rộng đo trên ${ROW_SAMPLE} hàng đầu.`);
  // Bảng ứng viên thiếu hàng tiêu đề (có viền, đủ dài): đọc OOXML để đếm <w:tblHeader/> — một lần sync; lỗi thì coi như không rõ
  const borderless = tInfo.map((x) => x.borders.every((b) => String(b.type) === "None"));
  const xmls = tables.map((t, k) => (!borderless[k] && t.rowCount >= LONG_TABLE_ROWS ? t.getRange("Whole").getOoxml() : null));
  let xmlOk = true;
  if (xmls.some(Boolean)) await ctx.sync().catch(() => (xmlOk = false));
  const content = (s: Word.PageSetup) => s.pageWidth - s.leftMargin - s.rightMargin;
  const objs: PageObj[] = [];
  const refs: ReadObjects["refs"] = [];
  const cells: ReadObjects["cells"] = [];
  const cols: ReadObjects["cellCols"] = [];
  tables.forEach((t, k) => {
    const x = tInfo[k];
    const widths = cellCols[k].map((c) => c.items.map((cell) => cell.columnWidth));
    const id = ids ? x.first.uniqueLocalId : undefined;
    const xml = xmls[k];
    const hx = xml && xmlOk ? tableHeaderXml(xml.value) : null;
    // Không đọc OOXML (bảng không phải ứng viên, hoặc lỗi) → -1: không báo thiếu hàng tiêu đề
    const head = hx ? { headerRows: hx.repeat, firstRowLook: hx.firstRowLook } : { headerRows: -1 };
    objs.push({ kind: "table", n: k + 1, width: rowsWidth(widths), content: content(x.setup), rows: t.rowCount, ...head, borderless: borderless[k], ...(id && paraIndex?.has(id) ? { p: paraIndex.get(id) } : {}) });
    refs.push({ id });
    cells.push(widths);
    cols.push(cellCols[k]);
  });
  const seen = new Map<string, number>();
  pictures.forEach((pic, k) => {
    const x = pInfo[k];
    const id = ids ? x.para.uniqueLocalId : undefined;
    const nth = id ? seen.get(id) || 0 : 0;
    if (id) seen.set(id, nth + 1);
    // Ảnh cùng dòng chữ nằm trong lề của đoạn: trừ thụt lề trái, phải, thụt dòng đầu (V4)
    const room = pictureRoom(content(x.setup), x.para.leftIndent, x.para.rightIndent, x.para.firstLineIndent);
    objs.push({ kind: "picture", n: k + 1, width: pic.width, content: room, inCell: x.para.tableNestingLevel > 0, ...(id && paraIndex?.has(id) ? { p: paraIndex.get(id) } : {}) });
    refs.push({ id, pic: nth });
    cells.push(null);
    cols.push(null);
  });
  const floating = shapes ? shapes.items.length : -1;
  return { objs, refs, tables, pictures, cellCols: cols, cells, floating, limits };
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

/** Số đo cũ của một đối tượng để Hoàn tác */
interface Old {
  name: string;
  id: string;
  pic?: number;
  w?: number;
  h?: number;
  /** Ảnh khóa tỷ lệ: Hoàn tác chỉ ghi bề rộng (chiều cao tự theo) */
  lock?: boolean;
  cells?: number[][];
  headerOff?: boolean;
  table?: boolean;
}

/** Trả lại MỘT đối tượng (gọi trong Word.run riêng: một đối tượng mất không làm hỏng cả lượt Hoàn tác — N6) */
async function restoreOne(c2: Word.RequestContext, x: Old): Promise<void> {
  const p = c2.document.getParagraphByUniqueLocalId(x.id);
  p.load("uniqueLocalId");
  await c2.sync();
  if (x.pic !== undefined) {
    const pics = p.inlinePictures;
    pics.load("items");
    await c2.sync();
    const pic = pics.items[x.pic];
    if (!pic) throw new Error("không thấy ảnh trong đoạn");
    if (okWidth(x.w)) pic.width = x.w;
    if (!x.lock && okWidth(x.h)) pic.height = x.h;
    await c2.sync();
    return;
  }
  let t = p.parentTableOrNullObject;
  t.load("isNullObject,nestingLevel");
  await c2.sync();
  if (t.isNullObject) throw new Error("không thấy bảng");
  // Đoạn đầu có thể nằm trong bảng lồng ở ô (0,0): đi lên tới bảng cấp 1 (N6)
  for (let guard = 0; t.nestingLevel > 1 && guard < 8; guard++) {
    const up = t.parentTableOrNullObject;
    up.load("isNullObject,nestingLevel");
    await c2.sync();
    if (up.isNullObject) break;
    t = up;
  }
  if (x.cells) {
    t.rows.load("items");
    await c2.sync();
    const cs = t.rows.items.map((row) => {
      const c = row.cells;
      c.load("items");
      return c;
    });
    await c2.sync();
    cs.forEach((c, ri) =>
      c.items.forEach((cell, ci) => {
        const w = x.cells?.[ri]?.[ci];
        if (okWidth(w)) cell.columnWidth = w;
      })
    );
  }
  if (x.headerOff) t.headerRowCount = 0;
  await c2.sync();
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
  const limitNote = r.limits.length ? ` ${r.limits.join(" ")}` : "";
  const inRange = (k: number) => !index || (r.objs[k].p !== undefined && (r.objs[k].p as number) >= lo && (r.objs[k].p as number) <= hi);
  const plan: FitStep[] = fitPlan(r.objs).filter((s) => r.refs[s.k].id && inRange(s.k));
  if (!plan.length) return { note: `Không có bảng, ảnh nào rộng quá vùng trình bày hay bảng dài thiếu hàng tiêu đề.${limitNote}`, undo: null, changed: 0 };
  // Bảng cần thu: đọc bề rộng ô của MỌI hàng (lúc kiểm chỉ đọc ROW_SAMPLE hàng đầu)
  const full = new Map<number, Word.TableCellCollection[]>();
  const toScale = plan.filter((s) => s.scale !== undefined && r.objs[s.k].kind === "table");
  for (const s of toScale) {
    const t = r.tables[r.objs[s.k].n - 1];
    full.set(
      s.k,
      t.rows.items.map((row) => {
        const c = row.cells;
        c.load("items/columnWidth");
        return c;
      })
    );
  }
  if (toScale.length) await ctx.sync();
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
        olds.push({ name: `ảnh ${o.n}`, id: ref.id as string, pic: ref.pic, w: pic.width, h: pic.height, lock: pic.lockAspectRatio === true });
        const w = o.content;
        if (!pic.lockAspectRatio) pic.height = pic.height * (w / pic.width);
        pic.width = w;
        done.push(`ảnh ${o.n}: ${ptToMm(o.width)} → ${ptToMm(w)} mm`);
      } else {
        const t = r.tables[o.n - 1];
        const u = fitUndoPlan(s, o);
        const cs = full.get(s.k);
        const widths = cs ? cs.map((c) => c.items.map((cell) => cell.columnWidth)) : undefined;
        olds.push({ name: `bảng ${o.n}`, id: ref.id as string, ...(u.cells && widths ? { cells: widths } : {}), headerOff: u.headerOff, table: true });
        if (s.scale !== undefined && cs) {
          cs.forEach((c) => c.items.forEach((cell) => okWidth(cell.columnWidth) && (cell.columnWidth = cell.columnWidth * (s.scale as number))));
          done.push(`bảng ${o.n}: ${ptToMm(o.width)} → ${ptToMm(o.width * s.scale)} mm`);
        }
        if (s.header) {
          // headerRowCount đọc ra theo kiểu dáng "hàng đầu" (thường 1): giữ số đó nếu lớn hơn, tối thiểu 1 hàng lặp
          t.headerRowCount = Math.max(1, Number(t.headerRowCount) || 0);
          done.push(`bảng ${o.n}: lặp hàng tiêu đề`);
          if (!u.headerOff) keepHeader.push(o.n);
        }
      }
    }
    await ctx.sync();
  });
  // Hoàn tác từng đối tượng trong lượt riêng; đối tượng nào không trả được thì nêu tên, các đối tượng khác vẫn trả (N6)
  const undo: UndoStep = async () => {
    const failed = await restoreEach(olds, (x) => Word.run((c2) => untracked(c2, () => restoreOne(c2, x))));
    if (failed.length) throw new Error(`Không trả lại được ${failed.join(", ")} (đoạn chứa đã bị xóa hoặc đổi); các bảng, ảnh khác đã trả lại.`);
  };
  const keepNote = keepHeader.length
    ? ` Hoàn tác trả lại bề rộng nhưng giữ lặp hàng tiêu đề của bảng ${keepHeader.join(", ")}: Office.js không tắt riêng được (tắt sẽ xóa luôn tô màu hàng tiêu đề); muốn bỏ thì vào Bố trí bảng > Lặp lại Hàng Tiêu đề.`
    : "";
  return { note: `Thu vừa vùng trình bày: ${done.join("; ")}.${keepNote}${limitNote}`, undo, changed: plan.length };
}
