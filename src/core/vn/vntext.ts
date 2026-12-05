/** Tiện ích chữ tiếng Việt không cần AI, không phụ thuộc Office (hàm thuần, kiểm thử ở test/unit/vntext.test.ts):
 *  - toNFC: Unicode tổ hợp → dựng sẵn.
 *  - normalizeText: chuẩn hóa MỘT đoạn Word (khoảng trắng, dấu câu, ngoặc kép), idempotent.
 *  - changeCase: đổi hoa / thường / đầu câu / đầu từ đúng tiếng Việt.
 *  - retone: đặt dấu thanh kiểu cũ (hoà, khoẻ, thuỷ) hay kiểu mới (hòa, khỏe, thủy) cho vần oa, oe, uy.
 *  Lưu ý: tsconfig nhắm es6 nên KHÔNG dùng \p{…}, lookbehind hay cờ s trong biểu thức chính quy; nhận diện chữ cái bằng so hoa/thường. */

import { NBSP, nonBreakPositions } from "./nonbreak";

/** Đổi chuỗi sang dạng dựng sẵn (NFC): "á" → "á". */
export function toNFC(s: string): string {
  return s.normalize("NFC");
}

export interface NormalizeOptions {
  /** Ngoặc kép thẳng " → “ ” (mặc định true) */
  quotes?: boolean;
  /** Khoảng trắng quanh dấu câu (mặc định true) */
  spacing?: boolean;
  /** "..." → "…" (mặc định false) */
  ellipsis?: boolean;
}

// ---------- nhận diện ký tự (không dùng \p{L} vì đích es6) ----------

/** Chữ cái = ký tự có dạng hoa khác dạng thường (đủ cho Latin và tiếng Việt dựng sẵn). */
const isLetter = (c: string | undefined): boolean => !!c && c.toLowerCase() !== c.toUpperCase();
const isLower = (c: string | undefined): boolean => isLetter(c) && c === c!.toLowerCase();
const isUpper = (c: string | undefined): boolean => isLetter(c) && c === c!.toUpperCase();
const isDigit = (c: string | undefined): boolean => !!c && c >= "0" && c <= "9";
/** Dấu phụ tổ hợp (U+0300–U+036F): coi như một phần của chữ cái đứng trước */
const isCombining = (c: string | undefined): boolean => !!c && c >= "̀" && c <= "ͯ";
const isSpace = (c: string | undefined): boolean => !!c && /\s/.test(c);

// ---------- normalizeText ----------

/** Ký tự rác bỏ hẳn: khoảng trắng độ rộng 0, BOM, word joiner */
const JUNK_RE = /[​﻿⁠]/g;
/** Khoảng trắng không ngắt và các khoảng trắng hẹp → dấu cách thường */
const NBSP_RE = /[\u00A0\u202F\u2007]/g;

/** Địa chỉ web, email, đường dẫn: che lại trước khi sửa dấu câu để không đụng vào bên trong.
 *  Đường dẫn Unix chỉ nhận khi các đoạn là chữ Latin/số (nên "và/hoặc" không bị coi là đường dẫn). */
const PROTECT_RE =
  /(?:https?:\/\/|ftp:\/\/|www\.)[^\s"“”<>]+|[A-Za-z0-9._%+-]+@[A-Za-z0-9-]+(?:\.[A-Za-z0-9-]+)+|[A-Za-z]:\\[^\s"“”<>]*|\\\\[^\s"“”<>]+|(?:\.{0,2}\/)?[A-Za-z0-9_.-]+(?:\/[A-Za-z0-9_.-]+)+\/?/g;
/** Vùng riêng (Private Use Area) dùng làm ký hiệu giữ chỗ cho đoạn bị che */
const PUA_BASE = 0xe000;
const PUA_RE = /[-]/;

/** Bỏ dấu câu dính ở cuối địa chỉ (".", ",", ")" không cân…) ra khỏi phần được che. */
function trimTokenTail(tok: string): string {
  let t = tok;
  for (;;) {
    const last = t[t.length - 1];
    if (".,;:!?…'\"".includes(last)) t = t.slice(0, -1);
    else if (last === ")" && t.split("(").length < t.split(")").length) t = t.slice(0, -1);
    else if (last === "]" && t.split("[").length < t.split("]").length) t = t.slice(0, -1);
    else break;
    if (!t) return tok;
  }
  return t;
}

/** Che các đoạn cần giữ nguyên; trả chuỗi đã che và danh sách để mở lại. Chuỗi đã có ký tự vùng riêng thì không che (tránh nhầm). */
function maskProtected(s: string): { text: string; tokens: string[] } {
  const tokens: string[] = [];
  if (PUA_RE.test(s)) return { text: s, tokens };
  const text = s.replace(PROTECT_RE, (m) => {
    const core = trimTokenTail(m);
    if (tokens.length >= 6000) return m;
    tokens.push(core);
    return String.fromCharCode(PUA_BASE + tokens.length - 1) + m.slice(core.length);
  });
  return { text, tokens };
}

function unmask(s: string, tokens: string[]): string {
  if (!tokens.length) return s;
  let out = "";
  for (const c of s) {
    const k = c.charCodeAt(0) - PUA_BASE;
    out += k >= 0 && k < tokens.length && c.length === 1 ? tokens[k] : c;
  }
  return out;
}

/** "..." đúng ba chấm (không phải chuỗi chấm dài hơn) → "…" */
function fixEllipsis(s: string): string {
  return s.replace(/(^|[^.])\.\.\.(?!\.)/g, "$1…");
}

/** Sửa khoảng trắng của MỘT dòng (đoạn đã tách theo \v). Dấu cách / tab ở đầu dòng giữ nguyên (người ta dùng để căn). */
function fixSpacingLine(line: string): string {
  const lead = /^[ \t]*/.exec(line)![0];
  let b = line.slice(lead.length);
  b = b.replace(/ {2,}/g, " ");
  // bỏ dấu cách trước , . ; : ! ? ) ] } …
  b = b.replace(/ +([,.;:!?)\]}…])/g, "$1");
  // bỏ dấu cách sau ( [ {
  b = b.replace(/([(\[{]) +/g, "$1");
  // thêm dấu cách sau , ; khi ngay sau là chữ cái; sau . ! ? : khi trước là chữ thường và sau là chữ HOA
  let out = "";
  for (let i = 0; i < b.length; i++) {
    const c = b[i];
    const n = b[i + 1];
    out += c;
    if ((c === "," || c === ";") && isLetter(n)) out += " ";
    else if ((c === "." || c === "!" || c === "?" || c === ":") && isLower(b[i - 1]) && isUpper(n)) {
      // "Tp.HCM", "ĐH.KHTN": sau dấu chấm là chữ viết tắt toàn hoa → coi là viết tắt, không tách
      if (c === "." && isUpper(b[i + 2])) continue;
      out += " ";
    }
  }
  return lead + out.replace(/ +$/, "");
}

const QUOTE_OPENERS = "([{“‘«„";
const QUOTE_CLOSE_NEXT = ",.;:!?)]}…";

/** Ngoặc kép thẳng → “ ”: mở khi ở đầu chuỗi, sau khoảng trắng (kể cả \t, \v), sau ( [ { hoặc sau dấu mở khác; còn lại là đóng.
 *  Ngoại lệ ghép đôi: vị trí "mở" nhưng đang có ngoặc mở chưa đóng và ngay sau là khoảng trắng / cuối / dấu câu → là dấu đóng. */
function fixQuotes(s: string): string {
  let out = "";
  let pending = 0;
  for (let i = 0; i < s.length; i++) {
    const c = s[i];
    if (c !== '"') {
      out += c;
      continue;
    }
    const prev = out[out.length - 1];
    const next = s[i + 1];
    let open = prev === undefined || isSpace(prev) || QUOTE_OPENERS.includes(prev);
    if (open && pending > 0 && (next === undefined || isSpace(next) || QUOTE_CLOSE_NEXT.includes(next))) open = false;
    if (open) {
      out += "“";
      pending++;
    } else {
      out += "”";
      if (pending > 0) pending--;
    }
  }
  return out;
}

/** Chuẩn hóa MỘT đoạn văn (không chứa xuống dòng \r \n; \t và \v ngắt dòng mềm được giữ nguyên).
 *  Thứ tự luật: NFC → bỏ ký tự rác, khoảng trắng không ngắt → dấu cách (trừ chỗ số – đơn vị, nhãn – số: giữ U+00A0) → (tùy chọn) "..." → "…" → khoảng trắng quanh dấu câu
 *  (giữ dấu cách đầu dòng, bỏ dấu cách cuối dòng) → ngoặc kép. Địa chỉ web, email, đường dẫn được che lại, không bị sửa.
 *  Idempotent: normalizeText(normalizeText(x)) === normalizeText(x). */
export function normalizeText(s: string, o: NormalizeOptions = {}): string {
  const quotes = o.quotes !== false;
  const spacing = o.spacing !== false;
  const ellipsis = o.ellipsis === true;
  let t = toNFC(s).replace(JUNK_RE, "");
  // Khoảng trắng không ngắt: GIỮ (dạng U+00A0) ở chỗ bảng dùng chung nói phải không ngắt (số – đơn vị, nhãn – số: nonbreak.ts),
  // còn lại thành dấu cách thường như trước
  const keep = nonBreakPositions(t);
  t = t.replace(NBSP_RE, (_m: string, at: number) => (keep.has(at) ? NBSP : " "));
  const { text, tokens } = maskProtected(t);
  t = text;
  if (ellipsis) t = fixEllipsis(t);
  if (spacing) t = t.split("\v").map(fixSpacingLine).join("\v");
  if (quotes) t = fixQuotes(t);
  return unmask(t, tokens);
}

// ---------- changeCase ----------

export type CaseMode = "upper" | "lower" | "sentence" | "title";

const up = (c: string): string => c.toLocaleUpperCase("vi");
const low = (c: string): string => c.toLocaleLowerCase("vi");

/** Đổi hoa / thường đúng tiếng Việt. Với chữ tiếng Việt dựng sẵn độ dài chuỗi không đổi.
 *  "sentence": thường hết, viết hoa chữ cái đầu chuỗi và chữ cái đầu sau . ! ? + khoảng trắng (có thể có ngoặc đóng xen giữa);
 *  không biết danh từ riêng hay chữ viết tắt ("v.v. và" → "v.v. Và") — giới hạn đã biết của cách làm theo dấu câu.
 *  "title": viết hoa chữ cái đầu mỗi từ, còn lại thường. */
export function changeCase(s: string, mode: CaseMode): string {
  if (mode === "upper") return up(s);
  if (mode === "lower") return low(s);
  const src = Array.from(s);
  let out = "";
  if (mode === "title") {
    for (let i = 0; i < src.length; i++) {
      const c = src[i];
      if (!isLetter(c)) {
        out += c;
        continue;
      }
      const p = src[i - 1];
      const inWord =
        isLetter(p) || isDigit(p) || isCombining(p) || ((p === "'" || p === "’") && (isLetter(src[i - 2]) || isCombining(src[i - 2])));
      out += inWord ? low(c) : up(c);
    }
    return out;
  }
  // sentence
  let capNext = true; // đang chờ chữ cái đầu câu
  let endPunct = false; // vừa gặp . ! ? (có thể kèm ngoặc đóng), chờ khoảng trắng
  for (const c of src) {
    if (isLetter(c)) {
      out += capNext ? up(c) : low(c);
      capNext = false;
      endPunct = false;
      continue;
    }
    out += c;
    if (isDigit(c)) {
      capNext = false;
      endPunct = false;
    } else if (c === "." || c === "!" || c === "?") endPunct = true;
    else if (isSpace(c)) {
      if (endPunct) capNext = true;
      endPunct = false;
    } else if (!"\"'”’“‘)]}»(«[{".includes(c) && !isCombining(c)) {
      endPunct = false;
    }
  }
  return out;
}

// ---------- retone ----------

export type ToneStyle = "old" | "new";

/** Dấu thanh tổ hợp: huyền, sắc, ngã, hỏi, nặng */
const TONE_MARKS = "̣̀́̃̉";

/** Tách một ký tự dựng sẵn thành chữ gốc (còn mũ, trăng, móc; giữ hoa/thường) và dấu thanh (chuỗi rỗng nếu không có). */
function splitTone(c: string): { base: string; tone: string } {
  const d = c.normalize("NFD");
  let base = "";
  let tone = "";
  for (const m of d) {
    if (TONE_MARKS.includes(m)) tone = m;
    else base += m;
  }
  return { base: base.normalize("NFC"), tone };
}

/** Âm tiết mở có vần oa / oe / uy (không có âm cuối). Không nhận "qu" (quý, quà: u thuộc phụ âm đầu) và không nhận "gi". */
const OPEN_OA_OE_UY = /^(ngh|ng|gh|kh|nh|ph|th|tr|ch|[bcdđghklmnprstvx])?(oa|oe|uy)$/;

function retoneWord(word: string, style: ToneStyle): string {
  const w = toNFC(word);
  const chars = Array.from(w);
  const parts = chars.map(splitTone);
  const toned = parts.filter((p) => p.tone);
  if (toned.length !== 1) return word;
  const bare = low(parts.map((p) => p.base).join(""));
  if (!OPEN_OA_OE_UY.test(bare)) return word;
  const n = chars.length;
  const target = style === "old" ? n - 1 : n - 2; // kiểu cũ: dấu trên a/e/y (hoà); kiểu mới: dấu trên o/u (hòa)
  const tone = toned[0].tone;
  if (parts[target].tone) return word; // đã đúng kiểu
  const rebuilt = parts.map((p, i) => (i === target ? (p.base + tone).normalize("NFC") : p.base));
  return rebuilt.join("");
}

/** Đặt dấu thanh kiểu cũ ("old": hoà, khoẻ, thuỷ) hay kiểu mới ("new": hòa, khỏe, thủy) cho vần oa, oe, uy ở âm tiết mở.
 *  Chỉ áp cho âm tiết hợp lệ; "quý", "quà", vần có âm cuối (hoàn, khoét, huýt) và vần ba nguyên âm (ngoài, khuya) giữ nguyên.
 *  Giữ chữ hoa/thường. Từ ở dạng tổ hợp (NFD) được xét theo dạng dựng sẵn; từ không đổi thì giữ nguyên nguyên văn. */
export function retone(s: string, style: ToneStyle): string {
  let out = "";
  let word = "";
  const flush = () => {
    if (word) out += retoneWord(word, style);
    word = "";
  };
  for (const c of s) {
    if (isLetter(c) || (word && isCombining(c))) word += c;
    else {
      flush();
      out += c;
    }
  }
  flush();
  return out;
}
