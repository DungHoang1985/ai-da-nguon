/** Dấu cách không ngắt (U+00A0) giữa số và đơn vị ("100 tỷ đồng", "500 m²"), giữa nhãn và số ("Điều 5", "ngày 05 tháng 12 năm 2026")
 *  để Word không đẩy con số xuống dòng một mình (đợt kiểm định văn phòng, 5/12/2026). Hàm thuần, kiểm thử ở test/unit/nonbreak.test.ts.
 *  MỘT bảng dùng chung cho cả báo (word_check_consistency), sửa (word_text_tools action=nonbreak) và chuẩn hóa (normalize giữ U+00A0
 *  đúng chỗ). Chỉ nối từng cặp: "100 tỷ đồng" → nối "100" với "tỷ", không nối "tỷ" với "đồng".
 *  Không đụng: dải số "2024-2030", "5 - 10"; dãy số dài (điện thoại, mã số thuế, CCCD, tài khoản: ≥ 9 chữ số liền hoặc nhóm số cách nhau
 *  bằng dấu cách); số hiệu văn bản "15/2023/NĐ-CP", ngày viết số "05/12/2026", giờ "10:30"; địa chỉ web, email. Trường (field) do lớp
 *  Office bỏ qua. Không có "%" (tiếng Việt viết "25%"; khoảng trắng trước % do numstyle.ts xét theo đa số).
 *  Lưu ý ký tự: KHÔNG viết U+00A0 thật trong mã (công cụ sửa tệp hay đổi chuỗi thoát thành ký tự thật — docs/bai-hoc.md).
 *  Đầu vào là chữ DỰNG SẴN (NFC): vị trí trả về là vị trí trong chính chuỗi đưa vào nên không tự chuẩn hóa. Chữ tổ hợp (NFD, gõ Unikey
 *  "Unicode tổ hợp") thì nhãn có dấu ("Điều", "Phụ lục") không khớp → BỎ SÓT, không sửa sai; normalizeText đổi NFC trước khi gọi,
 *  countMissingNonBreak cũng KHÔNG đổi NFC để số báo khớp số sửa (Gemini rà vòng 2); nonBreakReport nhắc chuẩn hóa khi gặp chữ tổ hợp.
 *  Tốc độ (5/12/2026): biểu thức tìm nhãn, đơn vị dựng một lần khi nạp mô-đun; ~200.000 ký tự dưới 500 ms (kiểm thử). */

/** Dấu cách không ngắt */
export const NBSP = String.fromCharCode(160);
/** Các khoảng trắng không ngắt khác (hẹp, rộng bằng chữ số): coi như đã nối */
const NARROW = String.fromCharCode(0x202f);
const FIGURE = String.fromCharCode(0x2007);
const isJoinSpace = (c: string | undefined) => c === " " || c === NBSP || c === NARROW || c === FIGURE;
const isNbLike = (c: string | undefined) => c === NBSP || c === NARROW || c === FIGURE;

/** Đơn vị đứng SAU số. `ci` = không phân biệt hoa thường (chữ); còn lại so đúng kiểu chữ (ký hiệu: MW ≠ mW) */
export const UNITS_AFTER: readonly { unit: string; ci?: boolean }[] = [
  ...["đồng", "đ", "vnđ", "vnd", "usd", "eur", "tỷ", "tỉ", "triệu", "nghìn", "ngàn", "tấn", "lít", "ha", "héc-ta", "mét"].map((unit) => ({ unit, ci: true })),
  // ml: không phân biệt hoa thường (ml, mL). KHÔNG thêm "l" trơn (dễ báo nhầm) — ChatGPT rà 5/12/2026
  ...["ml"].map((unit) => ({ unit, ci: true })),
  ...["m²", "m2", "m³", "m3", "km²", "km2", "cm²", "cm2", "mm²", "mm2", "km/h", "km", "cm", "mm", "m", "kg", "°C", "MW", "kW", "kWh", "MWh", "GW", "GWh", "kV"].map((unit) => ({ unit })),
];

/** Nhãn đứng TRƯỚC số (so không phân biệt hoa thường: "Điều 5", "điều 5", "NĂM 2026") */
export const LABELS_BEFORE: readonly string[] = ["Điều", "Khoản", "Điểm", "Chương", "Tiểu mục", "Mục", "Phần", "Phụ lục", "Ngày", "Tháng", "Năm", "Lô", "Thửa", "Tờ"];
/** Nhãn đi được với số La Mã ("Chương II", "Phụ lục I") */
const ROMAN_LABELS = new Set(["chương", "tiểu mục", "mục", "phần", "phụ lục"]);

/** Ký tự chữ / số / dấu kết hợp — ranh giới từ */
const WORDCH = "[\\p{L}\\p{N}_\\p{M}]";
const escRe = (x: string) => x.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
const byLenDesc = (a: string, b: string) => b.length - a.length;
const SPACES = `[ ${NBSP}${NARROW}${FIGURE}]`;
/** Đơn vị (dựng sẵn một lần): khớp tại đúng vị trí (cờ y), sau đơn vị không dính chữ, số */
const UNIT_CI_RE = new RegExp(`(?:${UNITS_AFTER.filter((u) => u.ci).map((u) => escRe(u.unit)).sort(byLenDesc).join("|")})(?!${WORDCH})`, "iuy");
const UNIT_CS_RE = new RegExp(`(?:${UNITS_AFTER.filter((u) => !u.ci).map((u) => escRe(u.unit)).sort(byLenDesc).join("|")})(?!${WORDCH})`, "uy");
/** Nhãn đứng trước khoảng trắng; trước nhãn không dính chữ, số. Nhãn nhiều tiếng chấp nhận U+00A0 ở giữa */
const LABEL_RE = new RegExp(`(?<!${WORDCH})(${LABELS_BEFORE.slice().sort(byLenDesc).map((L) => escRe(L).replace(/ /g, SPACES)).join("|")})(?=${SPACES})`, "giu");
const SPACES_G = new RegExp(SPACES, "g");
const NUM_START = /^\d+(?:[.,]\d+)*/;
const ROMAN_START = /^[IVXLC]+/;
const LETTER_START = /^[a-zđ]/;
/** Sau số La Mã / chữ cái là gạch nối rồi số La Mã / chữ cái khác: dải ("Chương I - III", "điểm a - c") → không nối.
 *  Gạch nối rồi tên ("Chương I - Quy định chung") vẫn nối. */
const ROMAN_RANGE = new RegExp(`^\\s?[-–—]\\s?[IVXLC]+(?!${WORDCH})`, "u");
const LETTER_RANGE = new RegExp(`^\\s?[-–—]\\s?[a-zđ](?!${WORDCH})`, "u");

export interface NbSpot {
  /** Vị trí khoảng trắng cần là U+00A0 */
  at: number;
  kind: "unit" | "label";
  /** Đã là khoảng trắng không ngắt */
  ok: boolean;
  /** Cặp chữ hai bên, để báo ("100 tỷ", "Điều 5") */
  pair: string;
  /** Số khoảng trắng liền nhau ở chỗ này ("100  tỷ" = 2): sửa thay CẢ dải bằng một U+00A0 (ChatGPT rà 5/12/2026) */
  len: number;
}

/** Độ dài dải khoảng trắng (dấu cách, U+00A0, hẹp, rộng bằng chữ số) bắt đầu tại `k` */
const runAt = (t: string, k: number) => {
  let j = k;
  while (j < t.length && isJoinSpace(t[j])) j++;
  return j - k;
};
/** Hậu tố một chữ sau số của nhãn: "Điều 5a", "khoản 2a", "điểm 3b"; cả chữ in hoa "Điều 5A", "Phụ lục 1A" (kiểm toán nhóm 2,
 *  6/12/2026, Gemini/ChatGPT). Sau đó không dính chữ, số, gạch chéo — mã "15/2023/NĐ-CP" vẫn bị loại ở plainNumber */
const SUFFIX_RE = /^[a-zđA-ZĐ](?![\p{L}\p{N}\p{M}_/\\])/u;

const LETTER_OR_DIGIT = /[\p{L}\p{N}]/u;
const isWordChar = (c: string | undefined) => !!c && (LETTER_OR_DIGIT.test(c) || c === "_" || /\p{M}/u.test(c));
const DASH = /[-–—]/;

/** Địa chỉ web, email: không xét số nằm trong đó */
const PROTECT_RE = /(?:https?:\/\/|ftp:\/\/|www\.)[^\s"“”<>]+|[A-Za-z0-9._%+-]+@[A-Za-z0-9-]+(?:\.[A-Za-z0-9-]+)+/g;

function protectedSpans(s: string): [number, number][] {
  const out: [number, number][] = [];
  for (const m of s.matchAll(PROTECT_RE)) out.push([m.index as number, (m.index as number) + m[0].length]);
  return out;
}
const inSpans = (spans: [number, number][], a: number, b: number) => spans.some(([x, y]) => a < y && b > x);

/** Số [s, e) có phải là "con số" được nối không (không phải một phần của số hiệu, dải số, dãy số dài, giờ, ngày viết số) */
function plainNumber(t: string, start: number, e: number, tok: string): boolean {
  const before = t.slice(Math.max(0, start - 3), start);
  const after = t.slice(e, e + 4);
  const c0 = t[start - 1];
  const c1 = t[e];
  // Dính chữ, số, gạch chéo, gạch nối, @, #, + ở trước: "A5", "15/2023", "2024-2030" (số sau), "+84"
  if (isWordChar(c0) || (c0 && "/\\.,@#+".includes(c0)) || DASH.test(c0 || "")) return false;
  // Dính chữ, số, gạch chéo ở sau: "15/2023/NĐ-CP", "05/12/2026", "12a"
  if (isWordChar(c1) || (c1 && "/\\@_".includes(c1))) return false;
  // Giờ, tỷ lệ: "10:30", "1:500"
  if (/^[:]\d/.test(after)) return false;
  // Dải số: "2024-2030", "5 - 10", "- 5"
  if (/^\s?[-–—]\s?\d/.test(after) || /[-–—]\s?$/.test(before)) return false;
  // Dãy chữ số dài (điện thoại, MST, CCCD, tài khoản) hoặc nhóm số cách nhau bằng dấu cách ("0912 345 678")
  if (/^\d+$/.test(tok) && tok.length >= 9) return false;
  if (/\d[ \t]$/.test(t.slice(Math.max(0, start - 2), start)) || /^[ \t]\d/.test(after)) return false;
  return true;
}

/** Đơn vị bắt đầu tại vị trí `k` (đã kiểm ranh giới sau đơn vị); null nếu không có */
function unitAt(t: string, k: number): string | null {
  for (const re of [UNIT_CI_RE, UNIT_CS_RE]) {
    re.lastIndex = k;
    const m = re.exec(t);
    if (m) return m[0];
  }
  return null;
}

/** Mọi chỗ nên là dấu cách không ngắt trong một đoạn (kể cả chỗ đã đúng, ok = true), theo thứ tự vị trí */
export function nonBreakSpots(text: string): NbSpot[] {
  const t = String(text ?? "");
  const spans = protectedSpans(t);
  const out = new Map<number, NbSpot>();
  // Nhiều khoảng trắng liền nhau ("100  tỷ", "Điều  5"): một chỗ, đúng khi chỉ là MỘT khoảng trắng không ngắt
  const add = (at: number, len: number, kind: NbSpot["kind"], pair: string) => {
    if (!out.has(at)) out.set(at, { at, len, kind, ok: len === 1 && isNbLike(t[at]), pair });
  };
  // 1. Số rồi đơn vị
  for (const m of t.matchAll(/\d+(?:[.,]\d+)*/g)) {
    const s = m.index as number;
    const e = s + m[0].length;
    if (inSpans(spans, s, e)) continue;
    const len = runAt(t, e);
    if (!len) continue;
    const u = unitAt(t, e + len);
    if (!u || !plainNumber(t, s, e, m[0])) continue;
    add(e, len, "unit", `${m[0]} ${u}`);
  }
  // 2. Nhãn rồi số (số Ả Rập; số La Mã sau Chương, Mục, Phần, Phụ lục; một chữ cái sau "điểm")
  for (const lm of t.matchAll(LABEL_RE)) {
    const k = (lm.index as number) + lm[0].length;
    const len = runAt(t, k);
    const b = k + len;
    if (b >= t.length) continue;
    const label = lm[1].replace(SPACES_G, " ").toLocaleLowerCase("vi");
    const rest = t.slice(b, b + 40);
    let tok = "";
    const num = NUM_START.exec(rest);
    if (num) {
      tok = num[0];
      // "Điều 5a", "khoản 2a": số kèm một chữ thường (ChatGPT rà 5/12/2026)
      const suf = /^\d+$/.test(tok) ? SUFFIX_RE.exec(rest.slice(tok.length)) : null;
      if (suf) tok += suf[0];
      if (!plainNumber(t, b, b + tok.length, tok)) continue;
    } else {
      const roman = ROMAN_LABELS.has(label) ? ROMAN_START.exec(rest) : null;
      const letter = label === "điểm" ? LETTER_START.exec(rest) : null;
      const m = roman || letter;
      if (!m) continue;
      tok = m[0];
      const c1 = t[b + tok.length];
      if (isWordChar(c1) || (c1 && "/\\".includes(c1))) continue;
      const after = t.slice(b + tok.length, b + 11 + tok.length);
      if ((roman ? ROMAN_RANGE : LETTER_RANGE).test(after)) continue;
    }
    if (inSpans(spans, k - 1, b + tok.length)) continue;
    add(k, len, "label", `${t.slice(k - label.length, k)} ${tok}`);
  }
  return [...out.values()].sort((a, b) => a.at - b.at);
}

/** Chỗ còn thiếu dấu cách không ngắt (đang là dấu cách thường) */
export function missingNonBreak(text: string): NbSpot[] {
  return nonBreakSpots(text).filter((x) => !x.ok);
}

/** Thay dấu cách thường bằng U+00A0 ở mọi chỗ còn thiếu; giữ nguyên phần còn lại */
export function applyNonBreak(text: string): string {
  const miss = missingNonBreak(text);
  if (!miss.length) return text;
  // Thay cả dải khoảng trắng bằng MỘT U+00A0 (ghép từng khúc một lượt: văn bản dài không chậm)
  const parts: string[] = [];
  let from = 0;
  for (const x of miss) {
    parts.push(text.slice(from, x.at), NBSP);
    from = x.at + x.len;
  }
  parts.push(text.slice(from));
  return parts.join("");
}

const MARK_RE = new RegExp(`[${NBSP}${NARROW}${FIGURE}]`, "g");
/** Dấu hiển thị cho U+00A0 trong ví dụ xem trước (ký tự thật không nhìn thấy) */
export const NBSP_MARK = "␣";
/** Đánh dấu mọi khoảng trắng không ngắt (U+00A0, hẹp, rộng bằng chữ số) bằng "␣" — CHỈ để hiển thị, không ghi vào văn bản */
export const markNonBreak = (s: string) => String(s ?? "").replace(MARK_RE, NBSP_MARK);

/** Vị trí các khoảng trắng (kể cả đang là U+00A0) mà bảng nói phải không ngắt — normalize dùng để GIỮ U+00A0 ở đó */
export function nonBreakPositions(text: string): Set<number> {
  return new Set(nonBreakSpots(text).flatMap((x) => Array.from({ length: x.len }, (_, j) => x.at + j)));
}

/** Điều kiện kèm gợi ý sửa dấu cách không ngắt (báo của word_check_consistency) */
export const NONBREAK_ONLY_IF =
  "Run the fix (nonbreak or normalize) only if the user asked to format/tidy the document. Every changed spot or paragraph becomes a tracked change; when the task is a content edit or says not to change anything else, only mention it.";

/** Đếm chỗ thiếu trong nhiều đoạn, kèm vài ví dụ (báo của word_check_consistency) */
export function countMissingNonBreak(rows: { i: number; text: string }[], maxExamples = 3): { missing: number; paragraphs: number; examples: { i: number; pair: string }[] } {
  let missing = 0;
  let paragraphs = 0;
  const examples: { i: number; pair: string }[] = [];
  for (const r of rows) {
    // KHÔNG đổi NFC: đếm đúng những chỗ action=nonbreak sẽ sửa (chữ tổ hợp thì cả hai cùng bỏ sót; báo kèm lời nhắc chuẩn hóa)
    const m = missingNonBreak(String(r.text ?? ""));
    if (!m.length) continue;
    missing += m.length;
    paragraphs++;
    for (const x of m) if (examples.length < maxExamples) examples.push({ i: r.i, pair: x.pair });
  }
  return { missing, paragraphs, examples };
}

/** Phần báo của word_check_consistency: brief và trường `nonbreak` theo CÙNG một điều kiện — có chỗ thiếu và soát toàn bộ (không
 *  nêu `checks`; nêu checks là chỉ muốn các loại đó). Gemini rà 5/12/2026 (V8). */
export function nonBreakReport(
  rows: { i: number; text: string }[],
  checksAsked: boolean
): { suffix: string; field?: { missing: number; paragraphs: number; examples: { i: number; pair: string }[]; fix: string; only_if: string; note?: string } } {
  if (checksAsked) return { suffix: "" };
  const nb = countMissingNonBreak(rows);
  // Chữ tổ hợp (NFD): nhãn có dấu không khớp nên cả báo lẫn sửa đều bỏ sót — nhắc chuẩn hóa trước
  const nfd = rows.some((r) => String(r.text ?? "") !== String(r.text ?? "").normalize("NFC"));
  const note = "văn bản dạng Unicode tổ hợp; nếu người dùng muốn chỉnh trình bày thì chạy chuẩn hóa (word_text_tools action=normalize) trước rồi mới nối dấu cách không ngắt";
  if (!nb.missing && !nfd) return { suffix: "" };
  // So sánh bài khó 6/12/2026 (W9): model miễn phí thấy "30 chỗ thiếu" liền tự sửa hết dù việc giao là sửa nội dung, "không sửa chỗ khác"
  // → ~40 sửa đổi có theo dõi vô hình. Gợi ý sửa phải kèm điều kiện: chỉ khi người dùng muốn chỉnh trình bày.
  const fix = nb.missing === 0 && nfd ? "word_text_tools action=normalize (preview=true first)" : "word_text_tools action=nonbreak (preview=true first)";
  return {
    suffix: nb.missing ? `; ${nb.missing} chỗ thiếu dấu cách không ngắt (số – đơn vị, nhãn – số; chỉ sửa khi người dùng muốn chỉnh trình bày)${nfd ? ` — ${note}` : ""}` : `; ${note}`,
    // Chỉ có chữ tổ hợp, không thiếu chỗ nào (đếm trên chữ tổ hợp bỏ sót): việc cần làm là chuẩn hóa (kiểm toán nhóm 2, 6/12/2026)
    field: {
      missing: nb.missing,
      paragraphs: nb.paragraphs,
      examples: nb.examples,
      fix,
      only_if: NONBREAK_ONLY_IF,
      ...(nfd ? { note } : {}),
    },
  };
}
