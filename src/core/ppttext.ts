/** Tiện ích chữ tiếng Việt cho PowerPoint chạy bằng mã, không cần AI (5/12/2026): phần thuần, không cần Office — kiểm thử bằng npm test
 *  (test/unit/ppttext.test.ts). Lớp Office ở src/office/pptText.ts.
 *
 *  Thăm dò trong PowerPoint 5/12/2026 (PowerPointApi 1.4–1.10):
 *  - `textRange.getSubstring(at, len).text = x` thay đúng khúc đó; chữ quanh đó giữ định dạng (đậm, màu), chữ mới nhận định dạng
 *    của khúc bị thay. Nên mỗi hình chỉ sửa các khúc khác đi (theo từ, `diffWords`), làm từ phải sang trái để vị trí không xô.
 *  - Ô bảng không có `textFrame`, chỉ có `text` và `textRuns`; `textRuns` đọc ra mất cờ đậm (ghi đậm rồi đọc lại = null) nên ghi lại
 *    các khúc có thể làm mất định dạng: ô có MỘT khúc định dạng thì ghi `text`, ô nhiều khúc thì bỏ qua và báo. */
import { diffWords, tokenize } from "./worddiff";
import { CaseMode, NormalizeOptions, changeCase, normalizeText, retone } from "./vn/vntext";
import { LegacyEncoding, isUpperVariantFont, legacyToUnicode, resolveLegacyEncoding } from "./vn/vnlegacy";
import { SpellIssue, spellCheck } from "./vn/vnspell";

export const PPT_TEXT_ACTIONS = ["normalize", "change_case", "convert_legacy", "retone", "spell_check", "spell_fix"] as const;
export type PptTextAction = (typeof PPT_TEXT_ACTIONS)[number];

/** Một lần thay: `len` ký tự từ vị trí `at` của chữ CŨ thành `text` */
export interface TextEdit {
  at: number;
  len: number;
  text: string;
}

/** Các lần thay trong MỘT dòng (không chứa dấu xuống dòng), vị trí cộng thêm `base`.
 *  Khối khác nhau gồm cùng số từ ở hai bên (IN HOA, đổi dấu, chuyển mã): thay TỪNG TỪ, để định dạng riêng của từng từ (đậm, màu)
 *  không bị một lần ghi cả khối xóa mất (soát mã 5/12/2026 #1: diffWords gộp các chỗ đổi chỉ cách nhau khoảng trắng).
 *  Chèn thuần thì nuốt nguyên TỪ đứng trước (đầu dòng: từ đứng sau) rồi viết lại nó — không nuốt nửa cặp surrogate (#7). */
function lineEdits(a: string, b: string, base: number): TextEdit[] {
  const out: TextEdit[] = [];
  const toks = tokenize(a);
  const starts: number[] = [];
  toks.reduce((p, t) => (starts.push(p), p + t.length), 0);
  for (const h of diffWords(a, b)) {
    const ta = tokenize(h.del);
    const tb = tokenize(h.ins);
    if (ta.length && ta.length === tb.length) {
      let pos = h.at;
      ta.forEach((t, k) => {
        if (t !== tb[k]) out.push({ at: base + pos, len: t.length, text: tb[k] });
        pos += t.length;
      });
    } else if (h.del.length) out.push({ at: base + h.at, len: h.del.length, text: h.ins });
    else if (h.at > 0) {
      const k = starts.findIndex((s, i) => s + toks[i].length === h.at);
      out.push({ at: base + starts[k], len: toks[k].length, text: toks[k] + h.ins });
    } else out.push({ at: base, len: toks[0].length, text: h.ins + toks[0] });
  }
  return out;
}

/** Tách theo dấu xuống đoạn / xuống dòng mềm: các dòng, dấu ngăn, vị trí đầu mỗi dòng */
function splitLines(s: string): { lines: string[]; seps: string[]; starts: number[] } {
  const lines: string[] = [];
  const seps: string[] = [];
  const starts: number[] = [];
  const re = /\r\n|\r|\n|\v/g;
  let p = 0;
  for (let m = re.exec(s); m; m = re.exec(s)) {
    starts.push(p);
    lines.push(s.slice(p, m.index));
    seps.push(m[0]);
    p = m.index + m[0].length;
  }
  starts.push(p);
  lines.push(s.slice(p));
  return { lines, seps, starts };
}

/** Kế hoạch sửa chữ cũ thành chữ mới bằng các lần thay khúc nhỏ, xếp từ PHẢI sang TRÁI (áp lần lượt thì vị trí không xô).
 *  Làm theo từng dòng: không lần thay nào vắt qua dấu xuống đoạn / xuống dòng (giữ thụt lề, cấp đầu dòng của đoạn).
 *  Lần thay nào cũng thay ít nhất một ký tự (PowerPoint không có chỗ chèn rỗng chắc chắn). Chữ cũ rỗng: một lần thay rỗng → cả chữ mới. */
export function planTextEdits(oldText: string, newText: string): TextEdit[] {
  if (oldText === newText) return [];
  if (!oldText.length) return [{ at: 0, len: 0, text: newText }];
  const A = splitLines(oldText);
  const B = splitLines(newText);
  let edits: TextEdit[] = [];
  if (A.lines.length === B.lines.length && A.seps.every((s, i) => s === B.seps[i])) {
    A.lines.forEach((a, i) => {
      const b = B.lines[i];
      if (a === b) return;
      if (a.length) edits.push(...lineEdits(a, b, A.starts[i]));
      // Dòng cũ rỗng thành có chữ (hiếm): viết lại dấu ngăn liền trước (hoặc liền sau, với dòng đầu)
      else if (i > 0) edits.push({ at: A.starts[i] - A.seps[i - 1].length, len: A.seps[i - 1].length, text: A.seps[i - 1] + b });
      else edits.push({ at: 0, len: A.seps[0].length, text: b + A.seps[0] });
    });
  } else edits = lineEdits(oldText, newText, 0);
  // Hai lần thay chồng nhau (chèn nuốt từ đứng trước mà từ đó cũng vừa bị thay) thì gộp
  edits.sort((x, y) => x.at - y.at);
  const merged: TextEdit[] = [];
  for (const e of edits) {
    const last = merged[merged.length - 1];
    if (last && e.at < last.at + last.len) {
      const end = Math.max(last.at + last.len, e.at + e.len);
      // Ghép: phần mới của lần trước + phần mới của lần sau, bỏ phần chồng của chữ cũ
      last.text = last.text + e.text.slice(last.at + last.len - e.at);
      last.len = end - last.at;
    } else merged.push({ ...e });
  }
  return merged.reverse();
}

/** Áp kế hoạch lên chuỗi (để kiểm: áp lên chữ cũ phải ra đúng chữ mới) */
export function applyTextEdits(text: string, edits: TextEdit[]): string {
  let t = text;
  for (const e of edits) t = t.slice(0, e.at) + e.text + t.slice(e.at + e.len);
  return t;
}

/** Tách chữ của một hình thành các đoạn, giữ nguyên dấu xuống đoạn (\r, \n, \r\n) ở mảng riêng */
function splitParas(s: string): { parts: string[]; seps: string[] } {
  const parts: string[] = [];
  const seps: string[] = [];
  const re = /\r\n|\r|\n/g;
  let last = 0;
  for (let m = re.exec(s); m; m = re.exec(s)) {
    parts.push(s.slice(last, m.index));
    seps.push(m[0]);
    last = m.index + m[0].length;
  }
  parts.push(s.slice(last));
  return { parts, seps };
}

export interface PptTextOptions {
  case?: CaseMode;
  style?: "old" | "new";
  encoding?: string;
  quotes?: boolean;
  ellipsis?: boolean;
}

/** Chữ mới của cả hình (từng đoạn một, dấu xuống đoạn giữ nguyên); null = không đổi.
 *  `font`: phông của cả hình (rỗng nếu lẫn nhiều phông) — để nhận chữ TCVN3/VNI theo phông. */
export function transformPptText(action: PptTextAction, o: PptTextOptions, text: string, font = ""): string | null {
  if (action === "spell_check") return null;
  const { parts, seps } = splitParas(text);
  const out = parts.map((s) => {
    if (!s) return s;
    if (action === "normalize") {
      const n: NormalizeOptions = { quotes: o.quotes !== false, spacing: true, ellipsis: o.ellipsis === true };
      return normalizeText(s, n);
    }
    if (action === "change_case") return changeCase(s, o.case as CaseMode);
    if (action === "retone") return retone(s, o.style as "old" | "new");
    if (action === "convert_legacy") {
      const enc: LegacyEncoding | null = resolveLegacyEncoding(o.encoding, font, s);
      return enc ? legacyToUnicode(s, enc, isUpperVariantFont(font)) : s;
    }
    // spell_fix: chỉ các lỗi có gợi ý chắc chắn
    let n = s;
    const sure = spellCheck(s)
      .filter((x) => x.suggest)
      .sort((x, y) => y.index - x.index);
    for (const x of sure) n = n.slice(0, x.index) + x.suggest + n.slice(x.index + x.length);
    return n;
  });
  const n = out.map((p, k) => p + (seps[k] ?? "")).join("");
  return n === text ? null : n;
}

/** Lỗi chính tả của chữ một hình, vị trí tính trên cả chữ của hình */
export function spellIssuesOf(text: string): SpellIssue[] {
  const { parts, seps } = splitParas(text);
  const out: SpellIssue[] = [];
  let base = 0;
  parts.forEach((s, k) => {
    for (const x of spellCheck(s)) out.push({ ...x, index: x.index + base });
    base += s.length + (seps[k]?.length ?? 0);
  });
  return out;
}

/** Kiểm tham số; trả thao tác hợp lệ hoặc ném lỗi bằng tiếng Việt */
export function checkPptTextArgs(a: any): PptTextAction {
  const action = String(a?.action || "") as PptTextAction;
  if (!PPT_TEXT_ACTIONS.includes(action)) throw new Error(`action không hỗ trợ: ${a?.action ?? "(trống)"}.`);
  if (action === "change_case" && !["upper", "lower", "sentence", "title"].includes(String(a.case))) throw new Error("change_case cần case: upper, lower, sentence hoặc title.");
  if (action === "retone" && !["old", "new"].includes(String(a.style))) throw new Error("retone cần style: old (hoà) hoặc new (hòa).");
  return action;
}
