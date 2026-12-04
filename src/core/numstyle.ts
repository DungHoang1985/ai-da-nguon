/** Kiểu viết số chiếm đa số (hàm thuần, không gọi model) — kế hoạch tasks/viec-le/soat-nhat-quan-mo-rong/ke-hoach.md mục A
 *  và phần "Sửa theo phản biện ngoài". Hai trục phiếu:
 *  - dấu phân cách: kiểu Việt "1.000.000,5" · kiểu Anh "1,000,000.5" · khoảng trắng "1 000 000";
 *  - dấu %: liền "12%" hay cách "12 %".
 *  Phiếu chỉ lấy từ số KHÔNG mơ hồ và KHÔNG bị bảo vệ (số hiệu, điện thoại, tài khoản, CCCD, số thửa, tọa độ, tỷ lệ bản đồ…).
 *  Bỏ phiếu theo nhóm ngôn ngữ của đoạn (hợp đồng song ngữ: mỗi ngôn ngữ một nhóm). Mỗi bảng (dãy đoạn liền nhau trong bảng)
 *  góp tối đa 3 phiếu. Báo khi đa số ≥ 70% và ≥ 5 phiếu. Sửa tự động CHỈ cho số có đơn vị tiền / đo lường đi kèm, đổi đồng bộ
 *  dấu nghìn và dấu thập phân, và chỉ khi đọc lại ra đúng giá trị cũ. */
import { OutlineItem, ParaRow, buildOutline, clauseAt, clauseLabel } from "./outline";
import { isVietSyllable } from "./textcheck";

export type SepStyle = "vn" | "en" | "space";
export type PctStyle = "tight" | "spaced";

export interface NumHit {
  at: number;
  raw: string;
  axis: "sep" | "pct";
  /** Kiểu của số; null = mơ hồ ("1,500", "1.500"), không bỏ phiếu */
  style: SepStyle | PctStyle | null;
  /** Có đơn vị tiền / đo lường đi kèm: được phép tự sửa */
  unit: boolean;
  /** Số mơ hồ một nhóm ba chữ số đi với đơn vị buộc số nguyên ("1,500 đồng") */
  intUnit?: boolean;
}

export interface StyleIssue {
  p: number;
  clause: string;
  message: string;
  excerpt?: string;
  also?: number[];
  count?: number;
}

export interface StyleFix {
  p: number;
  at: number;
  len: number;
  /** Chữ lúc soát (chỉ sửa khi chỗ đó còn đúng như vậy) */
  from: string;
  to: string;
}

export const MIN_VOTES = 5;
export const MAJORITY = 0.7;
export const TABLE_VOTE_CAP = 3;

const SEP_LABEL: Record<SepStyle, string> = { vn: "1.000.000,5 (chấm ngăn nghìn)", en: "1,000,000.5 (phẩy ngăn nghìn)", space: "1 000 000 (khoảng trắng ngăn nghìn)" };
const PCT_LABEL: Record<PctStyle, string> = { tight: "12% (liền)", spaced: "12 % (cách)" };

const UNIT_AFTER =
  /^\s?(?:%|‰|(?:đồng|đ|vnđ|vnd|usd|eur|triệu|tỷ|tỉ|nghìn|ngàn|m²|m2|m³|m3|m|km|ha|kg|tấn|lít|người|căn|lô|thửa|phòng|tầng|suất|cổ phần|cổ phiếu)(?![\p{L}]))/iu;
const INT_UNIT_AFTER = /^\s?(?:đồng|đ|vnđ|vnd|căn|người|lô|thửa|phòng|suất|cổ phần|cổ phiếu)(?![\p{L}])/iu;
/** Đứng sau các chữ này là số định danh, không phải số lượng (kiểm 40 ký tự trước số) */
const PROTECT_BEFORE =
  /(?<![\p{L}])(?:điều|khoản|điểm|tiểu mục|mục|phụ lục|bảng|hình|phiên bản|version|v|thửa(?: đất)?(?: số)?|tờ(?: bản đồ)?(?: số)?|số hiệu|số seri|serial|mã(?: số)?(?: hồ sơ)?|tài khoản(?: số)?|stk|số tk|cccd|cmnd|căn cước(?: công dân)?|hộ chiếu|định danh|mst|mã số thuế|điện thoại|đt|tel|fax|hotline|di động|zalo|gcn(?: số)?|giấy chứng nhận(?: số)?|vào sổ(?: số)?|x|y|tọa độ|toạ độ|lúc|giờ|vào lúc|tỷ lệ|tỉ lệ|số nhà|số)\s*(?:số|no\.?)?\s*[:.=]?\s*$/iu;

/** Tìm các số đáng xét trong một đoạn */
export function scanNumbers(text: string): NumHit[] {
  const out: NumHit[] = [];
  // Đoạn có tọa độ / mốc: mọi số trong đoạn là số đo đạc hoặc mã, không soát
  if (/(?<![\p{L}])(?:tọa độ|toạ độ|mốc|vn-?2000|wgs\s?84)(?![\p{L}])|(?<![\p{L}])[XY]\s*=/iu.test(text)) return [];
  const re = /(?<![\p{L}\p{N}.,/:\-_@#+])(\d{1,3}(?:[.,  ]\d{3})+(?:[.,]\d+)?|\d+[.,]\d+|\d+)(\s?%)?(?![\p{L}\p{N}_@]|[.,/:\-]\d)/gu;
  for (const m of text.matchAll(re)) {
    const raw = m[1];
    const at = m.index as number;
    const before = text.slice(Math.max(0, at - 40), at);
    const after = text.slice(at + raw.length);
    if (PROTECT_BEFORE.test(before)) continue;
    if (/\+\d{1,3}[\s.\-]?$/.test(before)) continue; // số điện thoại quốc tế "+84 903 123 456"
    if (/^0\d/.test(raw)) continue; // điện thoại, tài khoản, CCCD, mã: bắt đầu bằng 0
    if (/\S@|https?:|www\./i.test(text.slice(Math.max(0, at - 30), at + raw.length + 30))) continue;
    if (/^\s?[:/]\s?\d/.test(after) || /\d\s?[:/]\s?$/.test(before)) continue; // tỷ lệ 1:500, phân số, số nhà 12/3
    const unit = UNIT_AFTER.test(after);
    // Trục %: "12%" / "12 %"
    if (m[2]) {
      out.push({ at, raw: raw + m[2], axis: "pct", style: m[2].startsWith(" ") || m[2].startsWith(" ") ? "spaced" : "tight", unit: true });
    }
    const style = sepStyle(raw, unit);
    if (style === undefined) continue; // số không có dấu ngăn: không thuộc trục phân cách
    out.push({ at, raw, axis: "sep", style, unit, ...(style === null && INT_UNIT_AFTER.test(after) ? { intUnit: true } : {}) });
  }
  return out;
}

/** Kiểu phân cách của một số; null = mơ hồ; undefined = không có dấu ngăn hoặc không hợp lệ (bỏ qua) */
export function sepStyle(raw: string, unit: boolean): SepStyle | null | undefined {
  if (/^\d+$/.test(raw)) return undefined;
  const seps = raw.replace(/\d/g, "");
  if (/[  ]/.test(seps)) {
    // "1 000 000" hoặc "1 000 000,5"
    // Cần ≥ 2 nhóm ("1 000 000"): "5 100" có thể là hai số đứng cạnh nhau ("khoản 5 100 triệu")
    if (/^\d{1,3}(?:[  ]\d{3}){2,}(?:[.,]\d+)?$/.test(raw)) return "space";
    return undefined;
  }
  const dots = (seps.match(/\./g) || []).length;
  const commas = (seps.match(/,/g) || []).length;
  if (dots && commas) {
    if (/^\d{1,3}(?:\.\d{3})+,\d+$/.test(raw)) return "vn";
    if (/^\d{1,3}(?:,\d{3})+\.\d+$/.test(raw)) return "en";
    return undefined; // lẫn dấu không theo kiểu nào ("1.234,567.8"): không đụng
  }
  const n = dots + commas;
  const ch = dots ? "." : ",";
  if (n >= 2) {
    if (new RegExp(`^\\d{1,3}(?:\\${ch}\\d{3})+$`).test(raw)) return ch === "." ? "vn" : "en";
    return undefined;
  }
  // Một dấu: "1.500" / "1,500" mơ hồ; "12,75" / "0,5" là thập phân — chỉ tính phiếu khi có đơn vị đi kèm
  const [int, frac] = raw.split(ch);
  if (frac === undefined) return undefined;
  if (frac.length === 3) return null;
  // Phần nguyên ≥ 4 chữ số không ngăn nghìn ("1188123.45" — tọa độ, mã): không phải cách viết số tiền / đo lường
  if (int.length >= 4) return undefined;
  if (!unit) return undefined;
  return ch === "," ? "vn" : "en";
}

/** Đổi một số sang kiểu khác, giữ nguyên giá trị; null nếu không đổi được an toàn */
export function convertNumber(raw: string, to: SepStyle): string | null {
  const from = sepStyle(raw, true);
  if (!from || from === to) return null;
  const v = valueOf(raw, from);
  if (v === null) return null;
  const [int, frac] = splitDecimal(raw, from);
  const digits = int.replace(/[^\d]/g, "");
  const thousand = to === "vn" ? "." : to === "en" ? "," : " ";
  const dec = to === "en" ? "." : ",";
  const grouped = digits.replace(/\B(?=(\d{3})+(?!\d))/g, thousand);
  const out = frac ? grouped + dec + frac : grouped;
  return valueOf(out, to) === v ? out : null;
}

function splitDecimal(raw: string, style: SepStyle): [string, string] {
  const dec = style === "en" ? "." : ",";
  const k = raw.lastIndexOf(dec);
  // Kiểu khoảng trắng: thập phân là dấu phẩy hoặc chấm cuối cùng
  if (style === "space") {
    const j = Math.max(raw.lastIndexOf(","), raw.lastIndexOf("."));
    return j >= 0 ? [raw.slice(0, j), raw.slice(j + 1)] : [raw, ""];
  }
  if (k < 0) return [raw, ""];
  const fracPart = raw.slice(k + 1);
  // "1.000.000" kiểu Việt: dấu "," không có → không có phần thập phân
  return [raw.slice(0, k), fracPart];
}

/** Giá trị của số theo kiểu đã biết */
export function valueOf(raw: string, style: SepStyle): number | null {
  let s = raw;
  if (style === "vn") s = s.replace(/\./g, "").replace(",", ".");
  else if (style === "en") s = s.replace(/,/g, "");
  else s = s.replace(/[  ]/g, "").replace(",", ".");
  return /^\d+(?:\.\d+)?$/.test(s) ? Number(s) : null;
}

const EN_FUNCTION = new Set("the of and is are to in by with for this that be at on as or shall will an its from per which".split(" "));

/** Ngôn ngữ của đoạn: "vi", "en", hoặc "" (quá ít chữ để biết — ô chỉ có số) */
export function paragraphLanguage(text: string): "vi" | "en" | "" {
  const words = (text.match(/\p{L}{2,}/gu) || []).map((w) => w.toLowerCase());
  if (words.length < 4) return "";
  // Chỉ đếm chữ viết thường: tên riêng, địa chỉ tiếng Việt viết hoa ("Phường Thảo Điền") trong câu tiếng Anh không làm đoạn thành tiếng Việt
  const lower = (text.match(/\p{L}{2,}/gu) || []).filter((w) => w === w.toLowerCase());
  const vi = lower.filter((w) => isVietSyllable(w) && /[^a-z]/.test(w)).length;
  const en = lower.filter((w) => EN_FUNCTION.has(w)).length;
  if (en >= 2 && en >= vi) return "en";
  const plainVi = lower.filter((w) => isVietSyllable(w)).length;
  // Chữ có dấu là dấu hiệu chắc nhất; không dấu thì dựa vào tỉ lệ âm tiết
  if (lower.length && (vi / lower.length >= 0.2 || plainVi / lower.length >= 0.8)) return "vi";
  return lower.length ? "en" : "";
}

interface Vote {
  p: number;
  hit: NumHit;
  text: string;
}

export interface NumberStyleResult {
  issues: StyleIssue[];
  fixes: StyleFix[];
  /** Kiểu đa số theo từng nhóm ngôn ngữ (để báo người dùng phép soát dựa vào đâu) */
  majority: { lang: string; axis: string; style: string; votes: number; share: number }[];
}

export function checkNumberStyle(rows: ParaRow[], outline: OutlineItem[] = buildOutline(rows)): NumberStyleResult {
  const live = rows.filter((r) => !r.deleted && r.text && r.text.trim() && !/^(toc|mục lục)\s*\d/i.test((r.style || "").trim()));
  // Ngôn ngữ của đoạn; đoạn quá ít chữ (ô chỉ có số) lấy ngôn ngữ chính của văn bản
  const langOf = new Map<number, string>();
  const tally: Record<string, number> = {};
  for (const r of live) {
    const l = paragraphLanguage(r.text);
    if (l) {
      langOf.set(r.i, l);
      tally[l] = (tally[l] || 0) + 1;
    }
  }
  const main = (tally.en || 0) > (tally.vi || 0) ? "en" : "vi";
  const groups = new Map<string, Vote[]>();
  let tableRun = -1;
  let tableVotes = 0;
  let prevI = -2;
  for (const r of live) {
    const lang = langOf.get(r.i) || main;
    if (r.inTable) {
      if (prevI !== r.i - 1 || tableRun < 0) {
        tableRun = r.i;
        tableVotes = 0;
      }
    } else tableRun = -1;
    prevI = r.i;
    for (const h0 of scanNumbers(r.text)) {
      // Ô bảng quá ít chữ để biết ngôn ngữ (cột tiếng Anh của bảng song ngữ?): vẫn soát, không tự sửa
      const hit = r.inTable && !langOf.has(r.i) ? { ...h0, unit: false } : h0;
      const key = `${lang}|${hit.axis}`;
      const list = groups.get(key) || [];
      if (hit.style && r.inTable) {
        if (tableVotes >= TABLE_VOTE_CAP) {
          list.push({ p: r.i, hit: { ...hit, style: null, unit: hit.unit }, text: r.text }); // vẫn soát, không bỏ phiếu
          groups.set(key, list);
          // Giữ lại kiểu thật để còn báo / sửa nếu lệch đa số
          (list[list.length - 1] as any).real = hit.style;
          continue;
        }
        tableVotes++;
      }
      list.push({ p: r.i, hit, text: r.text });
      groups.set(key, list);
    }
  }

  const clauseOf = (p: number) => clauseLabel(outline, clauseAt(outline, p));
  const issues: StyleIssue[] = [];
  const fixes: StyleFix[] = [];
  const majority: NumberStyleResult["majority"] = [];
  for (const [key, votes] of groups) {
    const [lang, axis] = key.split("|");
    const counts = new Map<string, number>();
    for (const v of votes) if (v.hit.style) counts.set(v.hit.style, (counts.get(v.hit.style) || 0) + 1);
    const total = [...counts.values()].reduce((a, b) => a + b, 0);
    if (total < MIN_VOTES) continue;
    const [top, n] = [...counts.entries()].sort((a, b) => b[1] - a[1])[0];
    const share = n / total;
    if (share < MAJORITY) continue;
    majority.push({ lang, axis, style: top, votes: total, share: Math.round(share * 100) / 100 });
    const styleOf = (v: Vote) => v.hit.style || (v as any).real || null;
    const off = votes.filter((v) => styleOf(v) && styleOf(v) !== top);
    const langNote = groups.has(`${lang === "vi" ? "en" : "vi"}|${axis}`) ? ` (phần ${lang === "vi" ? "tiếng Việt" : "tiếng nước ngoài"})` : "";
    const byStyle = new Map<string, Vote[]>();
    for (const v of off) byStyle.set(styleOf(v), [...(byStyle.get(styleOf(v)) || []), v]);
    for (const [st, list] of byStyle) {
      const ps = [...new Set(list.map((v) => v.p))];
      const label = axis === "sep" ? SEP_LABEL : PCT_LABEL;
      const fixable = list.filter((v) => v.hit.unit);
      issues.push({
        p: ps[0],
        clause: clauseOf(ps[0]),
        message:
          `Kiểu viết số không thống nhất${langNote}: văn bản viết ${(label as any)[top]} ở ${n} chỗ; ${list.length} chỗ viết ${(label as any)[st]}: ` +
          ps.slice(0, 12).map((p) => `¶${p}`).join(", ") +
          (ps.length > 12 ? " …" : "") +
          (fixable.length ? `. Sửa được chắc chắn ${fixable.length} chỗ (có đơn vị đi kèm).` : ". Không có chỗ nào đủ chắc để tự sửa (thiếu đơn vị đi kèm)."),
        excerpt: around(list[0].text, list[0].hit.at, list[0].hit.raw.length),
        ...(ps.length > 1 ? { also: ps.slice(1, 12) } : {}),
        count: list.length,
      });
      for (const v of fixable) {
        const to = axis === "sep" ? convertNumber(v.hit.raw, top as SepStyle) : top === "tight" ? v.hit.raw.replace(/[  ]%$/, "%") : v.hit.raw.replace(/%$/, " %");
        if (to && to !== v.hit.raw) fixes.push({ p: v.p, at: v.hit.at, len: v.hit.raw.length, from: v.hit.raw, to });
      }
    }
    // Số mơ hồ "1,500 đồng" trong phần viết kiểu Việt: đáng ngờ (kiểu Việt đọc là 1,5 đồng)
    if (axis === "sep") {
      const amb = votes.filter((v) => v.hit.style === null && v.hit.intUnit && ((top === "vn" && v.hit.raw.includes(",")) || (top === "en" && v.hit.raw.includes("."))));
      if (amb.length) {
        const ps = [...new Set(amb.map((v) => v.p))];
        issues.push({
          p: ps[0],
          clause: clauseOf(ps[0]),
          message: `Số dễ đọc nhầm: “${amb[0].hit.raw}” đi với đơn vị tính nguyên nhưng văn bản dùng ${SEP_LABEL[top as SepStyle]} — theo kiểu đó số này là số lẻ. Kiểm lại ${amb.length} chỗ: ${ps.slice(0, 12).map((p) => `¶${p}`).join(", ")}. Không tự sửa.`,
          excerpt: around(amb[0].text, amb[0].hit.at, amb[0].hit.raw.length),
          count: amb.length,
        });
      }
    }
  }
  issues.sort((a, b) => a.p - b.p);
  // Một số vừa lệch dấu phân cách vừa lệch dấu % ("1,234.5 %"): gộp hai chỗ sửa thành một, không để chỗ sau đè chỗ trước
  const merged: StyleFix[] = [];
  for (const f of fixes) {
    const twin = merged.find((g) => g.p === f.p && g.at === f.at);
    if (!twin) {
      merged.push(f);
      continue;
    }
    const [pct, sep] = twin.from.endsWith("%") ? [twin, f] : [f, twin];
    const tail = pct.to.slice(sep.from.length); // "%" hoặc " %"
    Object.assign(twin, { len: pct.len, from: pct.from, to: sep.to + tail });
  }
  merged.sort((a, b) => a.p - b.p || b.at - a.at);
  return { issues, fixes: merged, majority };
}

/** Áp các chỗ sửa của MỘT đoạn (đã lọc theo p) vào chữ của đoạn; chữ ở chỗ sửa phải còn đúng như lúc soát */
export function applyStyleFixes(text: string, fixes: StyleFix[]): string {
  let s = text;
  for (const f of fixes.slice().sort((a, b) => b.at - a.at)) {
    if (s.slice(f.at, f.at + f.len) !== f.from) continue; // chữ đã khác lúc soát: không đụng
    s = s.slice(0, f.at) + f.to + s.slice(f.at + f.len);
  }
  return s;
}

function around(text: string, at: number, len: number, pad = 40): string {
  const s = Math.max(0, at - pad);
  const e = Math.min(text.length, at + len + pad);
  return (s > 0 ? "…" : "") + text.slice(s, e) + (e < text.length ? "…" : "");
}
