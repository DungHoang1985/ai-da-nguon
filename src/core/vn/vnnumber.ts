/**
 * Đọc số thành chữ tiếng Việt (số tiền, số lượng trong hợp đồng, hóa đơn).
 * Hàm thuần, không phụ thuộc Office. Xử lý bằng chuỗi chữ số nên không mất chính xác với số lớn (nghìn tỷ, triệu tỷ, tỷ tỷ…).
 *
 * Quy tắc đọc:
 * - "linh" cho hàng chục bằng 0 (105 = một trăm linh năm), "mười" (10–19) / "mươi" (20–99).
 * - "mốt" khi hàng chục ≥ 2 (21 = hai mươi mốt; 11 = mười một; 101 = một trăm linh một).
 * - "lăm" khi hàng chục ≥ 1 (15 = mười lăm, 25 = hai mươi lăm; 105 = một trăm linh năm).
 * - "bốn" cho 4 ở mọi vị trí (24 = hai mươi bốn).
 * - Nhóm 3 chữ số: nghìn, triệu, tỷ; trên tỷ đọc lồng: nghìn tỷ, triệu tỷ, tỷ tỷ.
 * - Nhóm bằng 0 bỏ qua; nhóm đứng sau một nhóm khác mà nhỏ hơn 100 đọc đủ "không trăm" (1.005.000 = một triệu không trăm linh năm nghìn).
 * - Thập phân: "phẩy" + phần sau dấu phẩy (bỏ số 0 cuối, số 0 đầu đọc "không": 3,05 = ba phẩy không năm).
 */

export interface NumberWordsOptions {
  /** Đơn vị đọc sau số, ví dụ "đồng"; mặc định không có */
  unit?: string;
  /** Viết hoa chữ đầu, mặc định true */
  capitalize?: boolean;
}

const DIGITS = ["không", "một", "hai", "ba", "bốn", "năm", "sáu", "bảy", "tám", "chín"];
/** Đơn vị của nhóm 3 chữ số trong một khối 9 chữ số (tính từ phải sang) */
const GROUP_UNITS = ["", "nghìn", "triệu"];

/** Đọc một nhóm 3 chữ số. full = true: nhóm không đứng đầu, đọc đủ "không trăm", "linh". Nhóm = 0 trả mảng rỗng. */
function readTriple(h: number, t: number, u: number, full: boolean): string[] {
  if (h === 0 && t === 0 && u === 0) return [];
  const w: string[] = [];
  const saidHundred = h > 0 || full;
  if (saidHundred) w.push(DIGITS[h], "trăm");
  if (t === 0) {
    if (u > 0) {
      if (saidHundred) w.push("linh");
      w.push(DIGITS[u]);
    }
  } else if (t === 1) {
    w.push("mười");
    if (u === 5) w.push("lăm");
    else if (u > 0) w.push(DIGITS[u]);
  } else {
    w.push(DIGITS[t], "mươi");
    if (u === 1) w.push("mốt");
    else if (u === 5) w.push("lăm");
    else if (u > 0) w.push(DIGITS[u]);
  }
  return w;
}

/** Đọc một khối tối đa 9 chữ số (dưới một tỷ). leading = khối đứng đầu cả số (nhóm khác 0 đầu tiên không cần "không trăm"). */
function readBelowBillion(digits: string, leading: boolean): string[] {
  const padded = digits.padStart(9, "0");
  const w: string[] = [];
  let started = !leading;
  for (let g = 0; g < 3; g++) {
    const h = +padded[g * 3];
    const t = +padded[g * 3 + 1];
    const u = +padded[g * 3 + 2];
    if (h === 0 && t === 0 && u === 0) continue;
    w.push(...readTriple(h, t, u, started));
    const unit = GROUP_UNITS[2 - g];
    if (unit) w.push(unit);
    started = true;
  }
  return w;
}

/** Đọc chuỗi chữ số nguyên (đã bỏ số 0 đầu, khác "0"); trên 9 chữ số tách khối tỷ và đọc lồng. */
function readInteger(digits: string, leading = true): string[] {
  if (digits.length <= 9) return readBelowBillion(digits, leading);
  const high = digits.slice(0, digits.length - 9).replace(/^0+/, "");
  const low = digits.slice(digits.length - 9);
  const w = high ? [...readInteger(high, leading), "tỷ"] : [];
  if (/[1-9]/.test(low)) w.push(...readBelowBillion(low, !high && leading));
  return w;
}

/** Số JS → chuỗi thập phân đầy đủ (không dạng mũ 1e+21, 1e-7) */
function numberToPlain(n: number): string {
  if (!isFinite(n)) throw new RangeError(`Không đọc được số: ${n}`);
  const s = String(n);
  const m = /^(-?)(\d+)(?:\.(\d+))?e([+-]\d+)$/i.exec(s);
  if (!m) return s;
  const sign = m[1];
  const intPart = m[2];
  const frac = m[3] || "";
  const exp = +m[4];
  const all = intPart + frac;
  const point = intPart.length + exp; // vị trí dấu thập phân trong chuỗi all
  if (point >= all.length) return sign + all + "0".repeat(point - all.length);
  if (point <= 0) return sign + "0." + "0".repeat(-point) + all;
  return sign + all.slice(0, point) + "." + all.slice(point);
}

/**
 * Chuẩn hóa chuỗi số kiểu Việt hoặc Mỹ về dạng chữ số thuần: dấu "-" (nếu âm), phần nguyên, "." + phần thập phân (nếu có).
 * "1.250.000" → "1250000" · "1.250.000,5" → "1250000.5" · "1,250,000.5" → "1250000.5" · "1,5" → "1.5" · "-3" → "-3".
 * Một dấu duy nhất đứng trước đúng 3 chữ số ("1.250", "450,000") là dấu nghìn (cùng cách hiểu với parseFigure của consistency.ts).
 * Khoảng trắng, khoảng trắng không ngắt giữa các nhóm được bỏ. Không đọc được → null.
 */
export function parseAmountString(s: string): string | null {
  if (typeof s !== "string") return null;
  let t = s.normalize("NFC").trim().replace(/[\s   ]+/g, "");
  let sign = "";
  if (/^[-−–+]/.test(t)) {
    if (t[0] !== "+") sign = "-";
    t = t.slice(1);
  }
  if (!/^[\d.,]+$/.test(t) || !/^\d/.test(t)) return null;
  let intPart: string;
  let frac = "";
  const lastDot = t.lastIndexOf(".");
  const lastComma = t.lastIndexOf(",");
  const grouped = (x: string, sep: string) => new RegExp(`^\\d{1,3}(?:\\${sep}\\d{3})+$`).test(x);
  if (lastDot >= 0 && lastComma >= 0) {
    // Có cả hai: dấu đứng sau cùng là dấu thập phân, dấu còn lại là dấu nghìn
    const decSep = lastDot > lastComma ? "." : ",";
    const grpSep = decSep === "." ? "," : ".";
    const at = t.lastIndexOf(decSep);
    const head = t.slice(0, at);
    frac = t.slice(at + 1);
    if (!/^\d+$/.test(frac) || !grouped(head, grpSep)) return null;
    intPart = head.split(grpSep).join("");
  } else if (lastDot >= 0 || lastComma >= 0) {
    const sep = lastDot >= 0 ? "." : ",";
    const parts = t.split(sep);
    if (parts.length > 2) {
      if (!grouped(t, sep)) return null;
      intPart = parts.join("");
    } else if (grouped(t, sep) && !/^0/.test(t)) {
      intPart = parts.join(""); // "1.250", "450,000": dấu nghìn
    } else {
      if (!/^\d+$/.test(parts[0]) || !/^\d+$/.test(parts[1])) return null;
      intPart = parts[0];
      frac = parts[1];
    }
  } else {
    intPart = t;
  }
  intPart = intPart.replace(/^0+(?=\d)/, "");
  frac = frac.replace(/0+$/, "");
  const out = intPart + (frac ? "." + frac : "");
  return (sign && /[1-9]/.test(out) ? "-" : "") + out;
}

/**
 * Đọc số thành chữ: 1250000 → "Một triệu hai trăm năm mươi nghìn"; với unit "đồng" thêm " đồng" ở cuối.
 * Nhận số JS hoặc chuỗi ("1.250.000", "1.250.000,5", "1250000", "-3"). Chuỗi không đọc được → ném Error.
 * Số JS chỉ chính xác tới 2^53; số lớn hơn nên truyền dạng chuỗi.
 */
export function numberToWords(input: number | string, o: NumberWordsOptions = {}): string {
  const norm = typeof input === "number" ? parseAmountString(numberToPlain(input)) : parseAmountString(input);
  if (norm === null) throw new Error(`Không đọc được số: "${String(input)}"`);
  const negative = norm.startsWith("-");
  const [intRaw, frac = ""] = (negative ? norm.slice(1) : norm).split(".");
  const words: string[] = [];
  if (negative) words.push("âm");
  const intDigits = intRaw.replace(/^0+/, "");
  if (intDigits) words.push(...readInteger(intDigits));
  else words.push("không");
  if (frac) {
    words.push("phẩy");
    const lead = /^0*/.exec(frac)![0].length;
    for (let i = 0; i < lead; i++) words.push("không");
    const rest = frac.slice(lead);
    if (rest) words.push(...readInteger(rest));
  }
  if (o.unit && o.unit.trim()) words.push(o.unit.trim());
  let text = words.join(" ");
  if (o.capitalize !== false) text = text.charAt(0).toUpperCase() + text.slice(1);
  return text;
}

/**
 * Chữ số trong ô → số thật cho tiện ích Excel `text_to_number` (2/12/2026, Chạy thật bảng bồi thường: AI phải tự ghi lại từng ô).
 * decimal "comma" (mặc định, kiểu Việt): "." chỉ là dấu nghìn (đúng nhóm 3 chữ số), "," là dấu thập phân — "1.050" → 1050, "75,25" → 75.25.
 * decimal "dot" thì ngược lại. Bỏ khoảng trắng, đuôi tiền tệ (đ, đồng, VNĐ, VND). Không đổi (null) khi: không phải số đúng kiểu,
 * phần nguyên có số 0 đầu ("001080012345" là mã số, đổi là mất số 0), quá 15 chữ số (Excel làm tròn).
 * Trả kèm số chữ số thập phân để đặt định dạng hiển thị không làm tròn.
 */
export function parseCellNumber(s: string, decimal: "comma" | "dot" = "comma"): { value: number; decimals: number } | null {
  if (typeof s !== "string") return null;
  let t = s.normalize("NFC").replace(/[\s   ]+/g, "").replace(/(?:đồng|đ|vnđ|vnd)$/iu, "");
  let sign = 1;
  if (/^[-−–]/.test(t)) {
    sign = -1;
    t = t.slice(1);
  } else if (t.startsWith("+")) t = t.slice(1);
  const dec = decimal === "dot" ? "." : ",";
  const grp = decimal === "dot" ? "," : ".";
  const e = (c: string) => "\\" + c;
  const m = new RegExp(String.raw`^(\d{1,3}(?:${e(grp)}\d{3})+|\d+)(?:${e(dec)}(\d+))?$`).exec(t);
  if (!m) return null;
  const intPart = m[1].split(grp).join("");
  const frac = m[2] || "";
  if (/^0\d/.test(intPart)) return null;
  if ((intPart.replace(/^0+/, "") + frac).length > 15) return null;
  const value = sign * Number(intPart + (frac ? "." + frac : ""));
  return Number.isFinite(value) ? { value: value === 0 ? 0 : value, decimals: frac.replace(/0+$/, "").length } : null;
}
