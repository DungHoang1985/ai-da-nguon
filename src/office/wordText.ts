/* global Word */
/** Tiện ích chữ tiếng Việt cho Word chạy bằng mã, không cần AI (2/12/2026, `tasks/viec-le/tien-ich-khong-ai/ke-hoach.md`):
 *  chuẩn hóa văn bản, đổi kiểu chữ, chuyển mã TCVN3/VNI → Unicode, đổi kiểu bỏ dấu, soát và sửa chính tả, đọc số thành chữ,
 *  chèn dòng địa danh, ngày tháng theo NĐ30, dấu cách không ngắt giữa số – đơn vị và nhãn – số (nonbreak, 5/12/2026). Một công cụ `word_text_tools` (tham số action) cho cả trang Tiện ích lẫn AI.
 *  Quy tắc (docs/quy-tac/word.md, phản biện kế hoạch #4, #5): đọc văn bản MỘT lần, tính chữ mới bằng hàm thuần, chỉ ghi đoạn khác đi,
 *  sửa đúng phần khác (planParagraphEdit + applyPlan, giữ định dạng), luôn Track Changes; bỏ qua đoạn có sửa đổi chờ duyệt, chú thích,
 *  trường (field) và liệt kê số đoạn bị bỏ. Hoàn tác do lớp wordTools.ts (từ chối đúng các sửa đổi mới) + restoreText dự phòng. */
import { ToolSpec } from "../core/agent/types";
import { planParagraphEdit } from "../core/worddiff";
import { CaseMode, NormalizeOptions, changeCase, normalizeText, retone } from "../core/vn/vntext";
import { LegacyEncoding, isUpperVariantFont, legacyFontEncoding, legacyToUnicode, resolveLegacyEncoding } from "../core/vn/vnlegacy";
import { numberToWords } from "../core/vn/vnnumber";
import { SpellIssue, spellCheck } from "../core/vn/vnspell";
import { ndDate } from "../core/adminDoc";
import { applyStyleFixes, checkNumberStyle } from "../core/numstyle";
import { applyNonBreak, markNonBreak } from "../core/vn/nonbreak";
import { NOTE_MARK, Row, applyPlan, loadRows, restoreText, supports, tracked, withNoteSpans } from "./wordCore";
import type { Undo } from "./wordCore";
import { truncate } from "./util";

export const WORD_TEXT_TOOL = "word_text_tools";
const ACTIONS = ["normalize", "change_case", "convert_legacy", "retone", "spell_check", "spell_fix", "number_to_words", "insert_date_line", "nonbreak"] as const;
/** Thao tác chỉ trang Tiện ích gọi, KHÔNG nằm trong enum của công cụ (giữ mô tả công cụ và bộ nhớ đệm lời nhắc):
 *  number_style = sửa chắc chắn các số viết lệch kiểu đa số (src/core/numstyle.ts) */
const INTERNAL_ACTIONS = ["number_style"] as const;
type Action = (typeof ACTIONS)[number] | (typeof INTERNAL_ACTIONS)[number];
/** Thao tác sửa chữ theo đoạn (đi qua cùng một đường ghi hàng loạt) */
const BULK = new Set<Action>(["normalize", "change_case", "convert_legacy", "retone", "spell_fix", "number_style", "nonbreak"]);
/** Nhiều hơn chừng này đoạn sẽ đổi thì hỏi trước (lệnh của AI khi bật hỏi rủi ro; nút bấm luôn hỏi) */
const MANY_PARAS = 20;
/** compareLocationWith: phần chữ của đoạn nằm trọn trong vùng chọn */
const INSIDE = new Set(["Equal", "Inside", "InsideStart", "InsideEnd"]);
const MAX_ISSUES = 200;

export const WORD_TEXT_SPECS: ToolSpec[] = [
  {
    name: WORD_TEXT_TOOL,
    description:
      "Vietnamese text utilities run by code (never retype text yourself): normalize (spaces, punctuation, quotes → “ ”, Unicode), change_case, convert_legacy (TCVN3/VNI → Unicode, Times New Roman), retone, spell_check (list only), spell_fix (certain fixes only), number_to_words (selection or `number`; insert=true adds “(Bằng chữ: …)”), insert_date_line (NĐ30 “<place>, ngày … tháng … năm …” at cursor; replaces selection), nonbreak (no-break space: 100 tỷ, Điều 5). Tracked; skips paragraphs with revisions, notes, fields. preview=true: count + samples, no writing.",
    parameters: {
      type: "object",
      properties: {
        action: { type: "string", enum: [...ACTIONS] },
        scope: { type: "string", enum: ["selection", "document"], description: "Default: selection for change_case, number_to_words; else document." },
        case: { type: "string", enum: ["upper", "lower", "sentence", "title"] },
        style: { type: "string", enum: ["old", "new"], description: "retone: old = hoà, new = hòa." },
        encoding: { type: "string", enum: ["tcvn3", "vni"], description: "convert_legacy; default: by font, then by text." },
        preview: { type: "boolean" },
        number: { type: "string", description: "number_to_words without selection." },
        insert: { type: "boolean" },
        unit: { type: "string", description: "number_to_words, default 'đồng'." },
        place: { type: "string", description: "insert_date_line, e.g. 'Hà Nội'." },
        date: { type: "string", description: "insert_date_line, dd/mm/yyyy; default today." },
        quotes: { type: "boolean", description: "normalize: \" → “ ”. Default true." },
        ellipsis: { type: "boolean", description: "normalize: ... → …" },
      },
      required: ["action"],
    },
    write: true,
  },
];

function checkArgs(a: any): Action {
  const action = String(a?.action || "") as Action;
  if (!ACTIONS.includes(action as any) && !INTERNAL_ACTIONS.includes(action as any)) throw new Error(`action không hỗ trợ: ${a?.action ?? "(trống)"}.`);
  if (action === "change_case" && !["upper", "lower", "sentence", "title"].includes(String(a.case))) throw new Error("change_case cần case: upper, lower, sentence hoặc title.");
  if (action === "retone" && !["old", "new"].includes(String(a.style))) throw new Error("retone cần style: old (hoà) hoặc new (hòa).");
  return action;
}

const scopeOf = (action: Action, a: any): "selection" | "document" =>
  a?.scope === "selection" || a?.scope === "document" ? a.scope : action === "change_case" || action === "number_to_words" ? "selection" : "document";

/** Một đoạn sẽ xử lý: phần [from, to) của chữ hiện tại (cả đoạn khi phạm vi là cả văn bản) */
interface Target {
  row: Row;
  p: Word.Paragraph;
  from: number;
  to: number;
  font: string;
}

/** Các đoạn trong phạm vi. Vùng chọn cắt ngang đoạn: định vị phần được chọn trong chữ của đoạn (đầu / cuối / chỗ duy nhất). */
async function collect(ctx: Word.RequestContext, scope: "selection" | "document") {
  const loaded = await loadRows(ctx);
  const { rows, paras } = loaded;
  paras.load("items/font/name");
  const out: Target[] = [];
  const unsure: number[] = [];
  if (scope === "document") {
    await ctx.sync();
    rows.forEach((r, k) => !r.deleted && r.text && out.push({ row: r, p: paras.items[k], from: 0, to: r.text.length, font: String(paras.items[k].font.name || "") }));
    return { loaded, out, unsure };
  }
  const sel = ctx.document.getSelection();
  sel.load("isEmpty,text");
  const ps = sel.paragraphs;
  ps.load("items/uniqueLocalId");
  await ctx.sync();
  if (sel.isEmpty) throw new Error("Chưa chọn chữ nào: bôi đen phần cần xử lý (hoặc dùng scope=document).");
  const parts = ps.items.map((p) => {
    const x = p.getRange("Whole").intersectWithOrNullObject(sel);
    x.load("text");
    return x;
  });
  // Đoạn nằm trọn trong vùng chọn = lấy cả đoạn, không cần so chữ. getReviewedText("Current") của Range vẫn lẫn chữ đã xóa
  // khi chỗ xóa nằm ngay đầu đoạn (đo trong Word 2/12/2026), Range không có getText() → so chữ sẽ trượt
  const where = ps.items.map((p) => p.getRange("Content").compareLocationWith(sel));
  await ctx.sync();
  // Range.text lẫn chữ đã xóa có theo dõi (như paragraph.text): văn bản có sửa đổi thì lấy bản hiện tại để so với row.text
  // (soát mã 2/12/2026 #5 — không thì đoạn chờ duyệt rơi vào "không định vị được" và soát chính tả bỏ sót im lặng)
  const current = loaded.hasChanges && supports("1.4") ? parts.map((x) => (x.isNullObject ? null : x.getReviewedText("Current"))) : null;
  if (current) await ctx.sync();
  const byId = new Map(rows.map((r, k) => [r.id, k] as [string | undefined, number]));
  ps.items.forEach((sp, k) => {
    const idx = byId.get(sp.uniqueLocalId);
    if (idx === undefined) return;
    const row = rows[idx];
    if (row.deleted || !row.text) return;
    // Phần giao rỗng (bôi đen từ cuối dòng trước sang: chỉ có dấu xuống dòng) = đoạn KHÔNG được chọn (soát mã #4)
    if (parts[k].isNullObject) return;
    const C = row.text;
    if (INSIDE.has(String(where[k].value))) {
      out.push({ row, p: paras.items[idx], from: 0, to: C.length, font: String(paras.items[idx].font.name || "") });
      return;
    }
    const t = String((current?.[k]?.value ?? parts[k].text) || "").replace(/[\r\n\u0007]+$/, "");
    if (!t) return;
    let from = -1;
    if (t === C) from = 0;
    else if (ps.items.length > 1 && k === 0 && C.endsWith(t)) from = C.length - t.length;
    else if (ps.items.length > 1 && k === ps.items.length - 1 && C.startsWith(t)) from = 0;
    else {
      const at = C.indexOf(t);
      if (at >= 0 && C.indexOf(t, at + 1) < 0) from = at;
    }
    if (from < 0) {
      unsure.push(row.i);
      return;
    }
    const len = !t ? C.length : t.length;
    out.push({ row, p: paras.items[idx], from, to: from + len, font: String(paras.items[idx].font.name || "") });
  });
  return { loaded, out, unsure };
}

/** Chữ mới của phần được chọn; null = không đổi */
function transform(action: Action, a: any, s: string, font: string, fixes?: SpellIssue[]): string | null {
  let n = s;
  if (action === "normalize") {
    const o: NormalizeOptions = { quotes: a.quotes !== false, spacing: true, ellipsis: a.ellipsis === true };
    n = normalizeText(s, o);
  } else if (action === "change_case") n = changeCase(s, a.case as CaseMode);
  else if (action === "nonbreak") n = applyNonBreak(s);
  else if (action === "retone") n = retone(s, a.style);
  else if (action === "convert_legacy") {
    const enc: LegacyEncoding | null = resolveLegacyEncoding(a.encoding, font, s);
    if (!enc) return null;
    n = legacyToUnicode(s, enc, isUpperVariantFont(font));
  } else if (action === "spell_fix") {
    const sure = (fixes ?? spellCheck(s)).filter((x) => x.suggest).sort((x, y) => y.index - x.index);
    for (const x of sure) n = n.slice(0, x.index) + x.suggest + n.slice(x.index + x.length);
  }
  return n === s ? null : n;
}

/** Thứ tự chỗ khớp của `word` (khớp nguyên từ) tính tới vị trí `at` trong đoạn — để "Đi tới" / "Sửa" đúng chỗ */
function occurrenceOf(text: string, word: string, at: number): number {
  let n = 0;
  const re = new RegExp(`(?<![\\p{L}\\p{M}\\p{N}])${word.replace(/[.*+?^${}()|[\]\\]/g, "\\$&")}(?![\\p{L}\\p{M}\\p{N}])`, "gu");
  for (const m of text.matchAll(re)) {
    if ((m.index ?? 0) >= at) break;
    n++;
  }
  return n + 1;
}

/** Bước Hoàn tác: trả phông cũ cho các đoạn (tìm theo định danh), không theo dõi; đoạn không còn thì bỏ qua */
const restoreFonts = (list: { id: string; font: string }[]) => () =>
  Word.run(async (ctx) => {
    ctx.document.load("changeTrackingMode");
    await ctx.sync();
    const mode = ctx.document.changeTrackingMode;
    ctx.document.changeTrackingMode = "Off" as any;
    try {
      const ps = list.map((x) => ({ p: ctx.document.getParagraphByUniqueLocalId(x.id), font: x.font }));
      ps.forEach((x) => x.p.load("isNullObject"));
      await ctx.sync().catch(() => undefined);
      for (const x of ps) if (!(x.p as any).isNullObject) x.p.font.name = x.font;
      await ctx.sync();
    } finally {
      ctx.document.changeTrackingMode = mode;
      await ctx.sync();
    }
  });

export function createWordTextTools() {
  const names = new Set(WORD_TEXT_SPECS.map((s) => s.name));

  /** Đặt định dạng của phần vừa chèn khi Theo dõi thay đổi đang TẮT (quy tắc Word: tránh một loạt sửa đổi "Formatted") */
  async function formatUntracked(ctx: Word.RequestContext, fn: () => void) {
    ctx.document.load("changeTrackingMode");
    await ctx.sync();
    const mode = ctx.document.changeTrackingMode;
    ctx.document.changeTrackingMode = "Off" as any;
    fn();
    await ctx.sync();
    ctx.document.changeTrackingMode = mode;
    await ctx.sync();
  }

  async function bulk(action: Action, a: any, u: Undo): Promise<any> {
    const scope = action === "number_style" ? "document" : scopeOf(action, a);
    const preview = a.preview === true;
    return Word.run(async (ctx) => {
      const { loaded, out, unsure } = await collect(ctx, scope);
      const planned: { t: Target; N: string }[] = [];
      // Chuyển mã làm trên CẢ đoạn: phông là của cả đoạn, đổi phông mà chỉ chuyển phần chọn thì phần còn lại thành chữ hỏng (soát mã #6)
      const whole = action === "convert_legacy";
      // Kiểu viết số: bỏ phiếu trên CẢ văn bản rồi mới sửa từng đoạn (chỉ chỗ có đơn vị đi kèm, giữ nguyên giá trị)
      const styleFixes = action === "number_style" ? checkNumberStyle(out.map((t) => t.row)).fixes : [];
      for (const t of out) {
        const C = t.row.text;
        if (action === "number_style") {
          const mine = styleFixes.filter((f) => f.p === t.row.i);
          const N = mine.length ? applyStyleFixes(C, mine) : C;
          if (N !== C) planned.push({ t, N });
          continue;
        }
        const from = whole ? 0 : t.from;
        const to = whole ? C.length : t.to;
        const np = transform(action, a, C.slice(from, to), t.font);
        if (np === null) continue;
        planned.push({ t, N: C.slice(0, from) + np + C.slice(to) });
      }
      // Đoạn có chú thích, trường hoặc sửa đổi chờ duyệt: bỏ qua (phản biện #5)
      const skipped: { i: number; why: string }[] = [];
      const fieldsOf = supports("1.4") ? planned.map((x) => {
        const f = x.t.p.fields;
        f.load("items");
        return f;
      }) : null;
      // Sửa đổi chờ duyệt của mọi đoạn định ghi: nạp gộp trong MỘT lần sync (soát mã #15 — trước đây mỗi đoạn một lần)
      const pendingOf = loaded.hasChanges
        ? planned.map((x) => {
            const tc = x.t.p.getTrackedChanges();
            tc.load("items/type");
            return tc;
          })
        : null;
      if (fieldsOf || pendingOf) await ctx.sync();
      const ok: typeof planned = [];
      for (let k = 0; k < planned.length; k++) {
        const x = planned[k];
        if (x.t.row.markup.includes(NOTE_MARK)) skipped.push({ i: x.t.row.i, why: "có chú thích" });
        else if (fieldsOf && fieldsOf[k].items.length) skipped.push({ i: x.t.row.i, why: "có trường (mục lục, số trang, tham chiếu)" });
        else if (pendingOf && (x.t.row.markup !== x.t.row.text || pendingOf[k].items.length > 0)) skipped.push({ i: x.t.row.i, why: "đang có sửa đổi chờ duyệt" });
        else ok.push(x);
      }
      // nonbreak: U+00A0 không nhìn thấy → đánh dấu "␣" trong ví dụ (chỉ để đọc; chữ ghi vào văn bản là U+00A0)
      const shown = (v: string) => (action === "nonbreak" ? markNonBreak(v) : v);
      const sample = ok.slice(0, 6).map((x) => ({ index: x.t.row.i, before: truncate(shown(x.t.row.text), 160), after: truncate(shown(x.N), 160) }));
      const skippedNote = skipped.length ? `; bỏ qua ${skipped.length} đoạn (${[...new Set(skipped.map((s) => s.why))].join(", ")}): ${skipped.slice(0, 12).map((s) => `[¶${s.i}]`).join(" ")}${skipped.length > 12 ? " …" : ""}` : "";
      const unsureNote = unsure.length ? `; không định vị chắc được phần chọn trong ${unsure.length} đoạn (chọn cả đoạn rồi làm lại): ${unsure.slice(0, 8).map((i) => `[¶${i}]`).join(" ")}` : "";
      if (preview || !ok.length) {
        return {
          ok: true,
          preview: true,
          would_change: ok.length,
          skipped: skipped.length,
          samples: sample,
          ...(action === "nonbreak" && sample.length ? { mark: "␣ = U+00A0" } : {}),
          message: `${ok.length ? `Sẽ sửa ${ok.length} đoạn` : "Không có đoạn nào cần sửa"}${scope === "selection" ? " trong vùng chọn" : ""}${skippedNote}${unsureNote}.`,
        };
      }
      return tracked(ctx, async () => {
        const failed: number[] = [];
        let done = 0;
        for (const x of ok) {
          const M = x.t.row.markup;
          const plan = planParagraphEdit(M, x.t.row.text, x.N, withNoteSpans(M));
          if (typeof plan === "string") {
            failed.push(x.t.row.i);
            continue;
          }
          try {
            await applyPlan(ctx, x.t.p, plan);
            if (x.t.row.id) {
              u.touched.push(x.t.row.id);
              u.inverse.push(restoreText(x.t.row.id, x.t.row.text));
            }
            done++;
          } catch {
            failed.push(x.t.row.i);
          }
        }
        // Chuyển mã: đổi phông của đoạn đã chuyển sang Times New Roman (định dạng không theo dõi). Hoàn tác: sau khi từ chối sửa đổi
        // (chữ cũ quay lại) thì trả phông cũ theo định danh đoạn (soát mã #7). Đoạn lẫn nhiều phông: không biết phông cũ → báo rõ.
        let mixedFonts = 0;
        if (action === "convert_legacy" && done) {
          const conv = ok.filter((x) => !failed.includes(x.t.row.i) && (legacyFontEncoding(x.t.font) || !x.t.font));
          if (conv.length) {
            await formatUntracked(ctx, () => conv.forEach((x) => (x.t.p.font.name = "Times New Roman")));
            const back = conv.filter((x) => x.t.font && x.t.row.id).map((x) => ({ id: x.t.row.id as string, font: x.t.font }));
            mixedFonts = conv.length - back.length;
            if (back.length) u.after = [...(u.after || []), restoreFonts(back)];
          }
        }
        const label: Record<string, string> = { normalize: "Chuẩn hóa", change_case: "Đổi kiểu chữ", convert_legacy: "Chuyển mã sang Unicode", retone: "Đổi kiểu bỏ dấu", spell_fix: "Sửa chính tả", number_style: "Thống nhất kiểu viết số", nonbreak: "Dấu cách không ngắt (số – đơn vị, nhãn – số)" };
        return {
          ok: failed.length === 0,
          changed: done,
          samples: sample,
          message: `${label[action]}: đã sửa ${done} đoạn (ghi bằng Theo dõi thay đổi)${failed.length ? `; KHÔNG sửa được ${failed.length} đoạn: ${failed.slice(0, 10).map((i) => `[¶${i}]`).join(" ")}` : ""}${skippedNote}${unsureNote}${action === "convert_legacy" ? `. Phông đã đổi sang Times New Roman (Hoàn tác trả cả chữ lẫn phông cũ${mixedFonts ? `, trừ ${mixedFonts} đoạn lẫn nhiều phông: phông giữ Times New Roman` : ""})` : ""}${whole && scope === "selection" ? ". Chuyển mã làm trên cả đoạn có phần được chọn" : ""}.`,
        };
      });
    });
  }

  async function spellList(a: any): Promise<any> {
    const scope = a?.scope === "selection" ? "selection" : "document";
    return Word.run(async (ctx) => {
      const { out, unsure } = await collect(ctx, scope);
      const issues: any[] = [];
      let total = 0;
      const counts = { invalid: 0, common: 0, foreign: 0 };
      for (const t of out) {
        const text = t.row.text;
        for (const x of spellCheck(text.slice(t.from, t.to))) {
          total++;
          counts[x.kind]++;
          if (issues.length >= MAX_ISSUES) continue;
          const at = t.from + x.index;
          issues.push({
            index: t.row.i,
            word: x.word,
            kind: x.kind,
            reason: x.reason,
            ...(x.suggest ? { suggest: x.suggest } : {}),
            occurrence: occurrenceOf(text, x.word, at),
            expect: text.slice(0, 30),
            context: truncate(text.slice(Math.max(0, at - 30), at + x.length + 30), 90),
          });
        }
      }
      return {
        ok: true,
        total,
        counts,
        fixable: issues.filter((x) => x.suggest).length,
        issues,
        // Đoạn không định vị được phần chọn: CHƯA soát — báo rõ, không im lặng nói "không thấy lỗi" (soát mã #5)
        ...(unsure.length ? { not_checked: unsure } : {}),
        message:
          (total
            ? `${total} chỗ nghi sai (sai luật chính tả ${counts.invalid}, lỗi hay gặp ${counts.common}, từ ngoại ${counts.foreign})${total > issues.length ? `; liệt kê ${issues.length} chỗ đầu` : ""}. Sửa chỗ có gợi ý bằng action=spell_fix.`
            : "Không thấy lỗi chính tả theo luật âm tiết và danh sách lỗi hay gặp.") +
          (unsure.length ? ` CHƯA soát ${unsure.length} đoạn (không định vị chắc được phần chọn — chọn cả đoạn rồi soát lại): ${unsure.slice(0, 8).map((i) => `[¶${i}]`).join(" ")}.` : ""),
      };
    });
  }

  async function numberWords(a: any): Promise<any> {
    const unit = a.unit === undefined ? "đồng" : String(a.unit);
    if (a.number !== undefined && a.number !== null && String(a.number).trim() && a.insert !== true) {
      return { ok: true, words: numberToWords(String(a.number), { unit }) };
    }
    return Word.run(async (ctx) => {
      const sel = ctx.document.getSelection();
      sel.load("text,isEmpty");
      await ctx.sync();
      const raw = String(a.number ?? "").trim() || sel.text.trim().replace(/\s*(đồng|đ|vnđ|vnd)\.?$/i, "");
      if (!raw) throw new Error("Chưa chọn số: bôi đen con số cần đọc (ví dụ 1.250.000).");
      const words = numberToWords(raw, { unit });
      if (a.insert !== true) return { ok: true, words };
      const text = ` (Bằng chữ: ${words})`;
      return tracked(ctx, async () => {
        sel.insertText(text, sel.isEmpty ? "Replace" : "After");
        await ctx.sync();
        return { ok: true, words, message: `Đã chèn “${text.trim()}” sau số đang chọn` };
      });
    });
  }

  async function dateLine(a: any): Promise<any> {
    const place = String(a.place ?? "").trim().replace(/,$/, "");
    if (!place) throw new Error("Thiếu place: địa danh (ví dụ 'Hà Nội').");
    const d = new Date();
    const m = String(a.date ?? "").match(/^(\d{1,2})[/.-](\d{1,2})[/.-](\d{4})$/);
    if (a.date && !m) throw new Error("date phải dạng dd/mm/yyyy.");
    if (m) {
      const dd = Number(m[1]);
      const mm = Number(m[2]);
      const yy = Number(m[3]);
      const real = new Date(yy, mm - 1, dd);
      if (real.getFullYear() !== yy || real.getMonth() !== mm - 1 || real.getDate() !== dd) throw new Error(`Ngày ${a.date} không có thật.`);
    }
    const text = `${place}, ${m ? ndDate(m[1], m[2], m[3]) : ndDate(d.getDate(), d.getMonth() + 1, d.getFullYear())}`;
    return Word.run(async (ctx) =>
      tracked(ctx, async () => {
        const sel = ctx.document.getSelection();
        const r = sel.insertText(text, "Replace");
        await ctx.sync();
        // NĐ30: địa danh, ngày tháng in nghiêng
        await formatUntracked(ctx, () => (r.font.italic = true));
        return { ok: true, text, message: `Đã chèn “${text}” (chữ nghiêng)` };
      })
    );
  }

  async function run(name: string, a: any, u: Undo): Promise<any> {
    void name;
    const action = checkArgs(a);
    if (BULK.has(action)) return bulk(action, a, u);
    if (action === "spell_check") return spellList(a);
    if (action === "number_to_words") return numberWords(a);
    return dateLine(a);
  }

  /** Hỏi trước: sửa nhiều đoạn trong cả văn bản */
  async function risk(a: any): Promise<string | null> {
    let action: Action;
    try {
      action = checkArgs(a);
    } catch {
      return null;
    }
    if (action === "insert_date_line") {
      // Dòng ngày tháng THAY chữ đang chọn: có chữ đang chọn thì hỏi trước (soát mã #10)
      const t = await Word.run(async (ctx) => {
        const sel = ctx.document.getSelection();
        sel.load("text,isEmpty");
        await ctx.sync();
        return sel.isEmpty ? "" : String(sel.text || "").replace(/[\r\u0007]+$/, "");
      }).catch(() => "");
      return t.trim() ? `Dòng ngày tháng sẽ THAY chữ đang chọn: “${truncate(t, 80)}” (xóa có theo dõi). Muốn chèn thêm thì đặt con trỏ vào chỗ trống, không bôi đen.` : null;
    }
    if (!BULK.has(action) || a.preview === true) return null;
    const r = await bulk(action, { ...a, preview: true }, { extra: [], inverse: [], fallback: [], touched: [], after: [] });
    return r.would_change > MANY_PARAS ? `Sửa ${r.would_change} đoạn${scopeOf(action, a) === "document" ? " trong toàn văn bản" : ""} (ghi bằng Theo dõi thay đổi, có Hoàn tác). Ví dụ [¶${r.samples[0]?.index}]: “${truncate(r.samples[0]?.before, 60)}” → “${truncate(r.samples[0]?.after, 60)}”.` : null;
  }

  return { has: (n: string) => names.has(n), run, risk: { [WORD_TEXT_TOOL]: risk } as Record<string, (a: any) => Promise<string | null>> };
}

/** Chọn đúng chỗ thứ `occurrence` của `word` trong đoạn `index` để người dùng thấy (nút "Đi tới" của danh sách chính tả) */
export async function selectWordAt(index: number, word: string, occurrence: number): Promise<boolean> {
  return Word.run(async (ctx) => {
    const ps = ctx.document.body.paragraphs;
    ps.load("items");
    await ctx.sync();
    const p = ps.items[index];
    if (!p) return false;
    const hits = p.search(word, { matchCase: true, matchWholeWord: true });
    hits.load("items");
    await ctx.sync();
    const h = hits.items[Math.max(0, occurrence - 1)] || hits.items[0];
    if (!h) return false;
    h.select();
    await ctx.sync();
    return true;
  });
}
