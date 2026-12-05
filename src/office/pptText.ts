/* global PowerPoint */
/** Tiện ích chữ tiếng Việt cho PowerPoint chạy bằng mã, không cần AI (5/12/2026): chuẩn hóa chữ, đổi kiểu chữ, chuyển mã TCVN3/VNI
 *  → Unicode, đổi kiểu bỏ dấu, soát và sửa chính tả. Một công cụ `ppt_text_tools` cho cả trang Tiện ích lẫn AI.
 *  Phần thuần (kế hoạch thay khúc, chữ mới) ở src/core/ppttext.ts; ghi chú thăm dò ở đầu tệp đó.
 *  - Chỉ thay các khúc khác đi (`getSubstring`), giữ định dạng chữ quanh đó; sau khi ghi trả lại phông cũ của từng dòng
 *    (PowerPoint tự đổi cả dòng sang Times New Roman khi ghi chữ có “ư”, xem restoreFont ở pptCore.ts).
 *  - Hình trong nhóm, ô bảng có một khúc định dạng: có xử lý. Ô bảng nhiều khúc định dạng: bỏ qua và báo.
 *  - Hoàn tác theo chữ: chữ hiện tại còn y như lúc ghi thì thay ngược lại; đã bị sửa sau đó thì để nguyên và báo. */
import { ToolSpec, UndoEntry } from "../core/agent/types";
import { PptTextAction, checkPptTextArgs, planTextEdits, spellIssuesOf, transformPptText } from "../core/ppttext";
import { legacyFontEncoding, unicodeFontFor } from "../core/vn/vnlegacy";
import { TEXT_TYPES, currentSlideId, supports } from "./pptCore";
import { truncate } from "./util";

export const PPT_TEXT_TOOL = "ppt_text_tools";
const MAX_ISSUES = 200;

export const PPT_TEXT_SPECS: ToolSpec[] = [
  {
    name: PPT_TEXT_TOOL,
    description:
      "Vietnamese text utilities run by code (do not retype text yourself): normalize (spaces, punctuation, quotes → “ ”, Unicode), change_case, convert_legacy (TCVN3/VNI → Unicode), retone, spell_check (list only), spell_fix (certain fixes only). Shapes, groups, table cells; keeps formatting. preview=true: count + samples.",
    parameters: {
      type: "object",
      properties: {
        action: { type: "string", enum: ["normalize", "change_case", "convert_legacy", "retone", "spell_check", "spell_fix"] },
        scope: { type: "string", enum: ["selection", "document"], description: "Default: selection for change_case, else document." },
        case: { type: "string", enum: ["upper", "lower", "sentence", "title"] },
        style: { type: "string", enum: ["old", "new"], description: "retone: old = hoà, new = hòa." },
        encoding: { type: "string", enum: ["tcvn3", "vni"] },
        preview: { type: "boolean" },
      },
      required: ["action"],
    },
    write: true,
  },
];

/** Đường tới một hình: [id nhóm, id hình] hoặc [id hình] */
type Path = string[];

/** Một chỗ có chữ sẽ xử lý */
interface Item {
  slideId: string;
  slide: number;
  path: Path;
  name: string;
  /** Ô bảng: hàng, cột (đánh từ 0) */
  cell?: [number, number];
  text: string;
  /** Phông của cả hình / ô (rỗng: lẫn nhiều phông hoặc không đọc được) */
  font: string;
  /** Phần được chọn trong chữ của hình (chỉ khi chọn chữ trong MỘT hình) */
  part?: [number, number];
  shape?: PowerPoint.Shape;
  tc?: PowerPoint.TableCell;
  /** Ô bảng nhiều khúc định dạng: không ghi */
  multi?: boolean;
}

const where = (x: Item) => `slide ${x.slide} «${x.name}»${x.cell ? ` ô (${x.cell[0] + 1},${x.cell[1] + 1})` : ""}`;

/** Dòng của chữ (tách theo xuống đoạn và xuống dòng mềm): vị trí và độ dài */
function linesOf(text: string): { at: number; len: number }[] {
  const out: { at: number; len: number }[] = [];
  const re = /\r\n|\r|\n|\v/g;
  let p = 0;
  for (let m = re.exec(text); m; m = re.exec(text)) {
    out.push({ at: p, len: m.index - p });
    p = m.index + m[0].length;
  }
  out.push({ at: p, len: text.length - p });
  return out;
}

async function getShape(ctx: PowerPoint.RequestContext, slideId: string, path: Path): Promise<PowerPoint.Shape> {
  const slide = ctx.presentation.slides.getItem(currentSlideId(slideId));
  let shape = slide.shapes.getItem(path[0]);
  for (let k = 1; k < path.length; k++) shape = shape.group.shapes.getItem(path[k]);
  shape.load("id");
  await ctx.sync();
  return shape;
}

/** Đọc các chỗ có chữ trong phạm vi */
async function collect(ctx: PowerPoint.RequestContext, scope: "selection" | "document") {
  const slides = ctx.presentation.slides;
  slides.load("items/id");
  await ctx.sync();
  const order = new Map(slides.items.map((s, k) => [s.id, k + 1] as [string, number]));
  let picked: PowerPoint.Slide[] = slides.items;
  let wanted: Set<string> | null = null;
  let selText: { text: string; start: number; length: number } | null = null;
  if (scope === "selection") {
    const shapes = ctx.presentation.getSelectedShapes();
    shapes.load("items/id");
    const sl = ctx.presentation.getSelectedSlides();
    sl.load("items/id");
    await ctx.sync();
    if (!shapes.items.length) throw new Error("Chưa chọn hình nào: chọn khung chữ, bảng (hoặc bôi đen chữ trong một khung) rồi bấm lại, hoặc dùng phạm vi cả bài.");
    wanted = new Set(shapes.items.map((s) => s.id));
    // Hình chỉ chọn được trên một slide; id hình lặp lại giữa các slide nên chỉ xét slide đang chọn đầu tiên (soát mã #9)
    picked = sl.items.slice(0, 1);
    try {
      const tr = ctx.presentation.getSelectedTextRange();
      tr.load("text,start,length");
      await ctx.sync();
      if (tr.text && tr.length > 0) selText = { text: tr.text, start: tr.start, length: tr.length };
    } catch {
      selText = null;
    }
  }
  const items: Item[] = [];
  const tables: { slideId: string; slide: number; path: Path; name: string; shape: PowerPoint.Shape }[] = [];
  const texty: { slideId: string; slide: number; path: Path; name: string; shape: PowerPoint.Shape }[] = [];
  for (const slide of picked) {
    const n = order.get(slide.id) || 0;
    const shapes = slide.shapes;
    shapes.load("items/id,items/name,items/type");
    await ctx.sync();
    const take = (id: string) => !wanted || wanted.has(id);
    for (const s of shapes.items) {
      const t = String(s.type);
      if (TEXT_TYPES.has(t)) take(s.id) && texty.push({ slideId: slide.id, slide: n, path: [s.id], name: s.name, shape: s });
      else if (t === "Table" && supports("1.8")) take(s.id) && tables.push({ slideId: slide.id, slide: n, path: [s.id], name: s.name, shape: s });
      else if (t === "Group" && supports("1.8")) {
        const kids = s.group.shapes;
        kids.load("items/id,items/name,items/type");
        await ctx.sync();
        // Chọn cả nhóm → mọi hình trong nhóm; chọn một hình bên trong nhóm → chỉ hình đó (soát mã #9)
        for (const c of kids.items.filter((k) => take(s.id) || take(k.id))) {
          if (TEXT_TYPES.has(String(c.type))) texty.push({ slideId: slide.id, slide: n, path: [s.id, c.id], name: `${s.name} › ${c.name}`, shape: c });
          else if (String(c.type) === "Table") tables.push({ slideId: slide.id, slide: n, path: [s.id, c.id], name: `${s.name} › ${c.name}`, shape: c });
        }
      }
    }
  }
  // Chữ và phông của các khung chữ: nạp gộp; hình nào không có khung chữ thì đọc riêng từng hình
  const read = async (x: (typeof texty)[number]) => {
    const tr = x.shape.textFrame.textRange;
    tr.load("text");
    tr.font.load("name");
    return tr;
  };
  let trs: PowerPoint.TextRange[] = [];
  try {
    trs = await Promise.all(texty.map(read));
    await ctx.sync();
  } catch {
    trs = [];
  }
  for (let k = 0; k < texty.length; k++) {
    const x = texty[k];
    let tr = trs[k];
    if (!trs.length) {
      try {
        tr = await read(x);
        await ctx.sync();
      } catch {
        continue;
      }
    }
    const text = String(tr.text || "");
    if (!text) continue;
    const item: Item = { slideId: x.slideId, slide: x.slide, path: x.path, name: x.name, text, font: String(tr.font.name || ""), shape: x.shape };
    items.push(item);
  }
  // Ô bảng
  for (const t of tables) {
    const tb = t.shape.getTable();
    tb.load("rowCount,columnCount");
    await ctx.sync();
    const cells: { r: number; c: number; cell: PowerPoint.TableCell }[] = [];
    for (let r = 0; r < tb.rowCount; r++)
      for (let c = 0; c < tb.columnCount; c++) {
        const cell = tb.getCellOrNullObject(r, c);
        cell.load("text,textRuns");
        cell.font.load("name,bold,italic,color,size,underline");
        cells.push({ r, c, cell });
      }
    await ctx.sync();
    for (const { r, c, cell } of cells) {
      if (cell.isNullObject || !cell.text) continue;
      const runs = (cell.textRuns || []).filter((x: any) => x?.text);
      const item: Item = { slideId: t.slideId, slide: t.slide, path: t.path, name: t.name, cell: [r, c], text: String(cell.text), font: String(cell.font.name || ""), tc: cell };
      // Ô lẫn kiểu chữ (đo 5/12/2026): textRuns ≥ 2 khúc, và thuộc tính khác nhau giữa các khúc đọc ra null (tên phông null thì không
      // tính: ô theo phông chủ đề có lúc cũng đọc ra null)
      const f = cell.font;
      if (runs.length > 1 || [f.bold, f.italic, f.color, f.size, f.underline].some((v) => v === null)) item.multi = true;
      items.push(item);
    }
  }
  // Bôi đen chữ trong MỘT khung: chỉ xử lý phần đó. Chọn nhiều hình thì PowerPoint vẫn trả "chữ đang chọn" là cả chữ của một
  // khung (đo 5/12/2026: chọn khung chữ + bảng → getSelectedTextRange = cả khung) — không được coi là bôi đen, kẻo bỏ mất bảng.
  if (selText && items.length && wanted && wanted.size === 1) {
    const own = items.filter((x) => x.text.slice(selText!.start, selText!.start + selText!.length) === selText!.text);
    if (own.length === 1) {
      // Bôi đen trọn chữ của khung / ô thì như chọn cả khung
      if (!(selText.start === 0 && selText.length >= own[0].text.length)) own[0].part = [selText.start, selText.start + selText.length];
      return { items: own };
    }
    // Không định vị chắc được phần bôi đen trong một khung chữ: từ chối, không nới ra cả khung (soát mã #3). Bảng (cả bảng được
    // chọn, chữ chọn trùng ở nhiều ô) thì xử lý cả bảng như khi chọn hình.
    if (items.every((x) => !x.cell)) throw new Error("Không định vị chắc được phần chữ đang bôi đen: chọn cả khung chữ (bấm vào viền khung) rồi làm lại.");
  }
  return { items };
}

export async function executePptText(name: string, a: any, log: UndoEntry[]): Promise<any> {
  if (name !== PPT_TEXT_TOOL) throw new Error(`Không có công cụ ${name}`);
  const action: PptTextAction = checkPptTextArgs(a);
  const scope: "selection" | "document" = a?.scope === "selection" || a?.scope === "document" ? a.scope : action === "change_case" ? "selection" : "document";
  const preview = a?.preview === true;
  return PowerPoint.run(async (ctx) => {
    const { items } = await collect(ctx, scope);
    if (action === "spell_check") {
      const issues: any[] = [];
      for (const x of items) {
        for (const i of spellIssuesOf(x.text)) {
          if (x.part && (i.index < x.part[0] || i.index + i.length > x.part[1])) continue;
          if (issues.length >= MAX_ISSUES) break;
          issues.push({ slide: x.slide, where: where(x), word: i.word, suggest: i.suggest, reason: i.reason, text: `“${i.word}”${i.suggest ? ` → “${i.suggest}”` : ""} (${i.reason}) …${truncate(x.text.slice(Math.max(0, i.index - 20), i.index + i.length + 20), 60)}…` });
        }
      }
      return { ok: true, found: issues.length, issues, message: issues.length ? `Thấy ${issues.length} chỗ nghi sai chính tả${issues.length >= MAX_ISSUES ? " (dừng ở 200)" : ""}; ${issues.filter((i) => i.suggest).length} chỗ có gợi ý chắc chắn.` : `Không thấy lỗi chính tả trong ${items.length} khung chữ, ô bảng.` };
    }
    // Phông từng dòng của các khung chữ (một lần sync): để chuyển mã theo phông của chính dòng đó (soát mã #6) và trả phông sau khi ghi
    const lineRanges = items.map((x) => {
      if (!x.shape) return null;
      const tr = x.shape.textFrame.textRange;
      return linesOf(x.text).map((l) => {
        if (!l.len) return null;
        const r = tr.getSubstring(l.at, l.len);
        r.font.load("name");
        return r;
      });
    });
    await ctx.sync();
    const fontsOf = new Map(items.map((x, k) => [x, lineRanges[k] ? lineRanges[k]!.map((r) => (r ? String(r.font.name || "") : "")) : null] as [Item, string[] | null]));
    const opts = { case: a.case, style: a.style, encoding: a.encoding, quotes: a.quotes };
    // Chữ mới của từng chỗ
    const plan: { x: Item; N: string }[] = [];
    const skipped: string[] = [];
    for (const x of items) {
      let N: string;
      const lf = fontsOf.get(x);
      if (action === "convert_legacy" && lf) {
        // Chuyển mã từng dòng theo phông của dòng (.VnTimeH là chữ hoa); dòng lẫn phông thì theo phông cả khung
        const ls = linesOf(x.text);
        N = "";
        ls.forEach((l, i) => {
          const s = x.text.slice(l.at, l.at + l.len);
          N += (transformPptText(action, opts, s, lf[i] || x.font) ?? s) + x.text.slice(l.at + l.len, i + 1 < ls.length ? ls[i + 1].at : x.text.length);
        });
      } else if (action !== "convert_legacy" && x.part) {
        // Phần bôi đen: giữ khoảng trắng hai đầu của phần đó (bôi đen “nhà ” rồi chuẩn hóa không được dính chữ sau — soát mã #2)
        const frag = x.text.slice(x.part[0], x.part[1]);
        let t = transformPptText(action, opts, frag, x.font) ?? frag;
        const lead = /^[ \t]*/.exec(frag)![0];
        const trail = /[ \t]*$/.exec(frag)![0];
        if (frag.trim() && !t.startsWith(lead)) t = lead + t.replace(/^[ \t]+/, "");
        if (frag.trim() && !t.endsWith(trail)) t = t.replace(/[ \t]+$/, "") + trail;
        N = x.text.slice(0, x.part[0]) + t + x.text.slice(x.part[1]);
      } else N = transformPptText(action, opts, x.text, x.font) ?? x.text;
      if (N === x.text) continue;
      if (x.multi) {
        skipped.push(where(x));
        continue;
      }
      plan.push({ x, N });
    }
    const skippedNote = skipped.length ? `; bỏ qua ${skipped.length} ô bảng có nhiều kiểu chữ trong ô (ghi lại sẽ mất định dạng, sửa tay): ${skipped.slice(0, 8).join("; ")}${skipped.length > 8 ? " …" : ""}` : "";
    const samples = plan.slice(0, 6).map((p) => `${where(p.x)}: “${truncate(p.x.text, 120)}” → “${truncate(p.N, 120)}”`);
    if (preview) {
      return { ok: true, would_change: plan.length, samples, message: plan.length ? `Sẽ đổi ${plan.length} khung chữ, ô bảng${skippedNote}.` : `Không có chỗ nào cần đổi${skippedNote}.` };
    }
    if (!plan.length) return { ok: true, changed: 0, message: `Không có chỗ nào cần đổi${skippedNote}.` };
    // Phông Unicode cho chữ vừa chuyển mã: phông gặp nhiều nhất trong bài không phải phông cũ
    const target = action === "convert_legacy" ? unicodeFontFor(items.map((x) => x.font)) : "";
    const done: { x: Item; N: string; fonts: string[] | null; cellFont: string }[] = [];
    for (const { x, N } of plan) {
      if (x.tc) {
        x.tc.text = N;
        if (action === "convert_legacy" && legacyFontEncoding(x.font)) x.tc.font.name = target;
        done.push({ x, N, fonts: null, cellFont: x.font });
        continue;
      }
      const tr = x.shape!.textFrame.textRange;
      for (const e of planTextEdits(x.text, N)) {
        if (!e.len) tr.text = N;
        else tr.getSubstring(e.at, e.len).text = e.text;
      }
      done.push({ x, N, fonts: fontsOf.get(x) ?? null, cellFont: "" });
    }
    const label = { normalize: "Chuẩn hóa chữ", change_case: "Đổi kiểu chữ", convert_legacy: "Chuyển mã sang Unicode", retone: "Đổi kiểu bỏ dấu", spell_fix: "Sửa chính tả", spell_check: "" }[action];
    try {
      await ctx.sync();
    } catch (e) {
      // Ghi hỏng giữa chừng: phần đã ghi vẫn phải Hoàn tác được (soát mã #8) — chỗ chưa ghi thì Hoàn tác thấy chữ khác và để nguyên
      log.push(undoEntry(`${label}: ${done.length} khung chữ, ô bảng (ghi dở)`, done));
      throw e;
    }
    log.push(undoEntry(`${label}: ${done.length} khung chữ, ô bảng`, done));
    // Phông sau khi ghi, CHỈ ở dòng có đổi chữ (dòng không đổi giữ nguyên, kể cả đang theo phông chủ đề — soát mã #10):
    // chuyển mã → phông Unicode; thao tác khác → phông cũ của dòng (PowerPoint đổi cả dòng sang Times New Roman khi ghi “ư”)
    for (const d of done) {
      if (!d.fonts || !d.x.shape) continue;
      const lines = linesOf(d.N);
      const olds = linesOf(d.x.text);
      if (lines.length !== d.fonts.length || olds.length !== lines.length) continue;
      const tr = d.x.shape.textFrame.textRange;
      // Cả khung đang một phông cũ: đổi phông cả khung (đặt theo từng dòng thì dấu cuối đoạn vẫn giữ .VnTime, phông cả khung đọc ra
      // "lẫn" — đo trong PowerPoint 5/12/2026)
      if (action === "convert_legacy" && legacyFontEncoding(d.x.font)) {
        tr.font.name = target;
        continue;
      }
      lines.forEach((l, i) => {
        const old = d.fonts![i];
        const changed = d.N.slice(l.at, l.at + l.len) !== d.x.text.slice(olds[i].at, olds[i].at + olds[i].len);
        if (!l.len || !changed) return;
        // Chuyển mã: dòng đã đổi chữ là dòng mã cũ → phông Unicode, kể cả khi phông của dòng đọc ra "lẫn" (soát mã #6)
        if (action === "convert_legacy") tr.getSubstring(l.at, l.len).font.name = target;
        else if (old) tr.getSubstring(l.at, l.len).font.name = old;
      });
    }
    await ctx.sync();
    const slidesTouched = [...new Set(done.map((d) => d.x.slide))].sort((p, q) => p - q);
    const grow = action === "change_case" && a.case === "upper" ? " Chữ in hoa rộng hơn: xem lại chữ có tràn khung không." : "";
    return { ok: true, changed: done.length, samples, message: `${label}: đã sửa ${done.length} khung chữ, ô bảng ở slide ${slidesTouched.join(", ")}${target ? ` (phông ${target})` : ""}${skippedNote}.${grow}` };
  });
}

/** Hoàn tác: khung / ô còn đúng chữ đã ghi thì thay ngược về chữ cũ, trả phông cũ từng dòng; đã bị sửa sau đó thì để nguyên và báo */
function undoEntry(label: string, done: { x: Item; N: string; fonts: string[] | null; cellFont: string }[]): UndoEntry {
  const saved = done.map((d) => ({ slideId: d.x.slideId, slide: d.x.slide, path: d.x.path, name: d.x.name, cell: d.x.cell, before: d.x.text, after: d.N, fonts: d.fonts, cellFont: d.cellFont, shapeFont: d.x.cell || !legacyFontEncoding(d.x.font) ? "" : d.x.font }));
  return {
    label,
    undo: () =>
      PowerPoint.run(async (ctx) => {
        const changed: string[] = [];
        for (const s of saved.slice().reverse()) {
          const w = `slide ${s.slide} «${s.name}»`;
          let shape: PowerPoint.Shape;
          try {
            shape = await getShape(ctx, s.slideId, s.path);
          } catch {
            changed.push(`${w} (không còn)`);
            continue;
          }
          if (s.cell) {
            const cell = shape.getTable().getCellOrNullObject(s.cell[0], s.cell[1]);
            cell.load("text");
            await ctx.sync();
            if (cell.isNullObject || cell.text !== s.after) {
              changed.push(w);
              continue;
            }
            cell.text = s.before;
            if (s.cellFont) cell.font.name = s.cellFont;
            await ctx.sync();
            continue;
          }
          const tr = shape.textFrame.textRange;
          tr.load("text");
          await ctx.sync();
          if (tr.text !== s.after) {
            changed.push(w);
            continue;
          }
          for (const e of planTextEdits(s.after, s.before)) {
            if (!e.len) tr.text = s.before;
            else tr.getSubstring(e.at, e.len).text = e.text;
          }
          await ctx.sync();
          const lines = linesOf(s.before);
          // Khung từng là một phông mã cũ (.VnTime) đã đổi cả khung khi chuyển mã: trả phông cho cả khung (kể cả dấu cuối đoạn)
          if (s.shapeFont) {
            tr.font.name = s.shapeFont;
            await ctx.sync();
          } else if (s.fonts && lines.length === s.fonts.length) {
            // Chỉ dòng có đổi chữ (dòng khác giữ nguyên, kể cả đang theo phông chủ đề)
            const news = linesOf(s.after);
            lines.forEach((l, i) => {
              const changed = news.length !== lines.length || s.before.slice(l.at, l.at + l.len) !== s.after.slice(news[i].at, news[i].at + news[i].len);
              if (l.len && s.fonts![i] && changed) tr.getSubstring(l.at, l.len).font.name = s.fonts![i];
            });
            await ctx.sync();
          }
        }
        if (changed.length) throw new Error(`${changed.length} chỗ đã bị sửa sau đó nên để nguyên: ${changed.slice(0, 6).join("; ")}${changed.length > 6 ? " …" : ""}`);
      }),
  };
}
