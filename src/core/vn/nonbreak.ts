/** Dấu cách không ngắt (U+00A0) giữa số và đơn vị ("100 tỷ đồng", "500 m²"), giữa nhãn và số ("Điều 5", "ngày 05 tháng 12 năm 2026")
 *  để Word không đẩy con số xuống dòng một mình (đợt kiểm định văn phòng, 5/12/2026). Hàm thuần, kiểm thử ở test/unit/nonbreak.test.ts.
 *  MỘT bảng dùng chung cho cả báo (word_check_consistency), sửa (word_text_tools action=nonbreak) và chuẩn hóa (normalize giữ U+00A0
 *  đúng chỗ). Chỉ nối từng cặp: "100 tỷ đồng" → nối "100" với "tỷ", không nối "tỷ" với "đồng".
 *  Không đụng: dải số "2024-2030", "5 - 10"; dãy số dài (điện thoại, mã số thuế, CCCD, tài khoản: ≥ 9 chữ số liền hoặc nhóm số cách nhau
 *  bằng dấu cách); số hiệu văn bản "15/2023/NĐ-CP", ngày viết số "05/12/2026", giờ "10:30"; địa chỉ web, email. Trường (field) do lớp
 *  Office bỏ qua. Không có "%" (tiếng Việt viết "25%"; khoảng trắng trước % do numstyle.ts xét theo đa số).
 *  Lưu ý ký tự: KHÔNG viết U+00A0 thật trong mã (công cụ sửa tệp hay đổi chuỗi thoát thành ký tự thật — docs/bai-hoc.md). */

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
  ...["m²", "m2", "m³", "m3", "km²", "km2", "km", "cm", "mm", "m", "kg", "MW", "kW", "kWh", "MWh", "GW", "GWh", "kV"].map((unit) => ({ unit })),
];

/** Nhãn đứng TRƯỚC số (so không phân biệt hoa thường: "Điều 5", "điều 5", "NĂM 2026") */
export const LABELS_BEFORE: readonly string[] = ["Điều", "Khoản", "Điểm", "Chương", "Tiểu mục", "Mục", "Phần", "Phụ lục", "Ngày", "Tháng", "Năm", "Lô", "Thửa", "Tờ"];
/** Nhãn đi được với số La Mã ("Chương II", "Phụ lục I") */
const ROMAN_LABELS = new Set(["chương", "tiểu mục", "mục", "phần", "phụ lục"]);

export interface NbSpot {
  /** Vị trí khoảng trắng cần là U+00A0 */
  at: number;
  kind: "unit" | "label";
  /** Đã là khoảng trắng không ngắt */
  ok: boolean;
  /** Cặp chữ hai bên, để báo ("100 tỷ", "Điều 5") */
  pair: string;
}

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
  for (const u of UNITS_AFTER) {
    const w = t.slice(k, k + u.unit.length);
    const same = u.ci ? w.toLocaleLowerCase("vi") === u.unit.toLocaleLowerCase("vi") : w === u.unit;
    if (!same) continue;
    const next = t[k + u.unit.length];
    if (isWordChar(next)) continue;
    return w;
  }
  return null;
}

/** Nhãn kết thúc ngay trước vị trí `k` (k là chỗ khoảng trắng); null nếu không có */
function labelBefore(t: string, k: number): string | null {
  for (const L of LABELS_BEFORE) {
    const a = k - L.length;
    if (a < 0) continue;
    const w = t.slice(a, k);
    if (w.toLocaleLowerCase("vi") !== L.toLocaleLowerCase("vi")) continue;
    // Nhãn nhiều tiếng ("Phụ lục"): khoảng trắng bên trong có thể là U+00A0
    if (isWordChar(t[a - 1])) continue;
    return L.toLocaleLowerCase("vi");
  }
  // "Phụ lục", "Tiểu mục" gõ với U+00A0 ở giữa
  for (const L of LABELS_BEFORE.filter((x) => x.includes(" "))) {
    const a = k - L.length;
    if (a < 0) continue;
    const w = t.slice(a, k).replace(new RegExp(`[${NBSP}${NARROW}${FIGURE}]`, "g"), " ");
    if (w.toLocaleLowerCase("vi") === L.toLocaleLowerCase("vi") && !isWordChar(t[a - 1])) return L.toLocaleLowerCase("vi");
  }
  return null;
}

/** Mọi chỗ nên là dấu cách không ngắt trong một đoạn (kể cả chỗ đã đúng, ok = true), theo thứ tự vị trí */
export function nonBreakSpots(text: string): NbSpot[] {
  const t = String(text ?? "");
  const spans = protectedSpans(t);
  const out = new Map<number, NbSpot>();
  const add = (at: number, kind: NbSpot["kind"], pair: string) => {
    if (!out.has(at)) out.set(at, { at, kind, ok: isNbLike(t[at]), pair });
  };
  // 1. Số rồi đơn vị
  for (const m of t.matchAll(/\d+(?:[.,]\d+)*/g)) {
    const s = m.index as number;
    const e = s + m[0].length;
    if (inSpans(spans, s, e)) continue;
    if (!isJoinSpace(t[e])) continue;
    const u = unitAt(t, e + 1);
    if (!u || !plainNumber(t, s, e, m[0])) continue;
    add(e, "unit", `${m[0]} ${u}`);
  }
  // 2. Nhãn rồi số (số Ả Rập; số La Mã sau Chương, Mục, Phần, Phụ lục; một chữ cái sau "điểm")
  for (let k = 1; k < t.length - 1; k++) {
    if (!isJoinSpace(t[k]) || isJoinSpace(t[k - 1])) continue;
    const label = labelBefore(t, k);
    if (!label) continue;
    const rest = t.slice(k + 1);
    let tok = "";
    const num = /^\d+(?:[.,]\d+)*/.exec(rest);
    if (num) {
      tok = num[0];
      if (!plainNumber(t, k + 1, k + 1 + tok.length, tok)) continue;
    } else {
      const roman = ROMAN_LABELS.has(label) ? /^[IVXLC]+/.exec(rest) : null;
      const letter = label === "điểm" ? /^[a-zđ]/.exec(rest) : null;
      const m = roman || letter;
      if (!m) continue;
      tok = m[0];
      const c1 = t[k + 1 + tok.length];
      if (isWordChar(c1) || (c1 && "/\\".includes(c1)) || /^\s?[-–—]\s?[\p{L}\p{N}]/u.test(t.slice(k + 1 + tok.length, k + 5 + tok.length))) continue;
    }
    if (inSpans(spans, k - 1, k + 1 + tok.length)) continue;
    add(k, "label", `${t.slice(k - label.length, k)} ${tok}`);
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
  const a = text.split("");
  for (const x of miss) a[x.at] = NBSP;
  return a.join("");
}

/** Vị trí các khoảng trắng (kể cả đang là U+00A0) mà bảng nói phải không ngắt — normalize dùng để GIỮ U+00A0 ở đó */
export function nonBreakPositions(text: string): Set<number> {
  return new Set(nonBreakSpots(text).map((x) => x.at));
}

/** Đếm chỗ thiếu trong nhiều đoạn, kèm vài ví dụ (báo của word_check_consistency) */
export function countMissingNonBreak(rows: { i: number; text: string }[], maxExamples = 3): { missing: number; paragraphs: number; examples: { i: number; pair: string }[] } {
  let missing = 0;
  let paragraphs = 0;
  const examples: { i: number; pair: string }[] = [];
  for (const r of rows) {
    const m = missingNonBreak(r.text);
    if (!m.length) continue;
    missing += m.length;
    paragraphs++;
    for (const x of m) if (examples.length < maxExamples) examples.push({ i: r.i, pair: x.pair });
  }
  return { missing, paragraphs, examples };
}
