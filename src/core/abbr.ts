/** Soát chữ viết tắt (hàm thuần, không gọi model): dùng trước khi giải nghĩa, giải nghĩa hai lần khác nhau, chưa giải nghĩa.
 *  Kế hoạch: tasks/viec-le/soat-nhat-quan-mo-rong/ke-hoach.md mục B2 và phần "Sửa theo phản biện ngoài".
 *  Chỉ báo, không sửa. Danh sách miễn nằm trong mã này, KHÔNG đưa vào lời nhắc của model. */
import { OutlineItem, ParaRow, buildOutline, clauseAt, clauseLabel } from "./outline";
import { isVietSyllable } from "./textcheck";

export interface AbbrIssue {
  p: number;
  clause: string;
  message: string;
  excerpt?: string;
  also?: number[];
  count?: number;
}

/** Chữ viết tắt phổ biến, không cần giải nghĩa trong văn bản pháp lý – bất động sản Việt Nam */
export const ABBR_EXEMPT = new Set(
  (
    "VND VNĐ USD EUR VAT GTGT UBND HĐND CCCD CMND MST TP HCM TPHCM HN TNHH CP JSC LLC LTD CO PCCC BQL BQT ISO TCVN QCVN GCN QSDĐ GCNQSDĐ " +
    "BĐS NĐ QH TT TTLT QĐ NQ BXD BTC BTNMT BNNMT BKHĐT BTP BCT NHNN VPĐKĐĐ ĐKKD ĐKDN GPXD BLDS BLTTDS BLLĐ BLHS VN SXKD KCN KĐT KDC " +
    "THCS THPT ĐH CĐ PGS TS THS KS CN GS ThS NXB STT ĐVT KT TM TL TUQ PCT CT GĐ PGĐ TGĐ HĐQT HĐTV ĐHĐCĐ BKS UBMTTQ MTTQ " +
    "CNTT PDF URL HTTP HTTPS WWW OK ID SMS ATM PIN OTP FAQ AI GPS VR AR CAD BIM GIS WGS VN2000 KTXH NSNN KBNN CQĐT MĐXD HSMT HSDT HSYC " +
    // 4/12/2026: cơ quan nhà nước viết tắt quen dùng (Sở TN&MT, Sở KH&ĐT…)
    "TNMT TN&MT STNMT KH&ĐT KHĐT SKHĐT GTVT SGTVT NN&PTNT NNPTNT LĐTBXH VHTTDL TT&TT TTTT SXD STC BCA BQP CA VKSND TAND THADS CCTHADS VPCC CCV CNVPĐKĐĐ " +
    // Chữ tiếng Anh viết hoa nhấn mạnh trong hợp đồng song ngữ (không phải viết tắt)
    "SHALL MUST NOT AND OR THE ANY ALL NO WILL MAY NOTE NOTICE PROVIDED EXCEPT WITHOUT LIMITATION IMPORTANT WARNING HEREBY HEREIN AGREEMENT CONTRACT " +
    "PARTY PARTIES BUYER SELLER LESSOR LESSEE WHEREAS NOW THEREFORE WITNESS WHEREOF ONLY NEITHER NOR IF ARTICLE CLAUSE SECTION APPENDIX ANNEX"
  ).split(/\s+/)
);
/** Trần độ dài một chữ viết tắt (dài hơn là chữ in hoa nhấn mạnh, không phải viết tắt) */
export const ABBR_MAX_LEN = 10;
export const MAX_UNDEFINED_LISTED = 30;

const clean = (s: string) =>
  String(s ?? "")
    .replace(/[\u0001\u0002]/g, "")
    .replace(/ /g, " ");
/** Bỏ dấu tiếng Việt, đ → d, viết hoa */
export const fold = (s: string) =>
  s
    .normalize("NFD")
    .replace(/[̀-ͯ]/g, "")
    .replace(/[đĐ]/g, "d")
    .toUpperCase();

const TOKEN = /(?<![\p{L}\p{N}])\p{Lu}[\p{Lu}\p{N}&]*(?![\p{L}\p{N}])/gu;
const ROMAN = /^[IVXLCDM]+$/;
const isAllCapsPara = (s: string) => {
  const letters = s.replace(/[^\p{L}]/gu, "");
  return letters.length >= 4 && letters === letters.toUpperCase();
};
const NAME_TAIL = /^\s*(?:jsc|corp|corporation|co\.?,?\s*ltd|ltd|llc|inc|group|holdings?)(?![\p{L}])/iu;
const STOP = new Set(["VA", "AND", "OF", "THE", "FOR", "CUA", "&"]);

function around(text: string, at: number, len: number, pad = 40): string {
  const s = Math.max(0, at - pad);
  const e = Math.min(text.length, at + len + pad);
  return (s > 0 ? "…" : "") + text.slice(s, e) + (e < text.length ? "…" : "");
}

/** Tìm cụm từ liền nhau có chữ cái đầu (bỏ dấu, có hoặc không tính từ nối) khớp chữ viết tắt.
 *  where = "before": cụm nằm bất kỳ đâu trong vế câu trước ngoặc, lấy cụm gần ngoặc nhất ("Hai bên ký Hợp đồng mua bán căn hộ (HĐMB)")
 *  where = "after": cụm bắt đầu ở từ đầu tiên ("UBND (Ủy ban nhân dân …)"). Trả cụm từ gốc, null nếu không khớp. */
function matchPhrase(abbr: string, words: string[], where: "before" | "after"): string | null {
  const want = fold(abbr).replace(/[^A-Z]/g, "");
  if (want.length < 2) return null;
  const key = words.map((w) => fold(w).replace(/[^A-Z0-9&]/g, ""));
  const starts = where === "after" ? [0] : Array.from({ length: words.length }, (_, k) => words.length - 1 - k);
  for (const skipStop of [false, true]) {
    for (const s0 of starts) {
      let got = "";
      let e = s0;
      for (; e < words.length && got.length < want.length; e++) {
        if (!key[e]) continue;
        if (skipStop && STOP.has(key[e])) continue;
        got += key[e][0];
      }
      if (got === want) return words.slice(s0, e).join(" ");
    }
  }
  return null;
}

interface Def {
  p: number;
  /** Nghĩa đầy đủ (để so hai lần giải nghĩa); rỗng nếu không lấy được */
  long: string;
  /** Giải nghĩa nằm trong lời văn (không phải bảng giải thích, dòng "GCN: …") — chỉ loại này mới tính "dùng trước khi giải nghĩa" */
  inline: boolean;
}

export function checkAbbreviations(rows: ParaRow[], outline: OutlineItem[] = buildOutline(rows), extraExempt: string[] = []): AbbrIssue[] {
  const exempt = new Set([...ABBR_EXEMPT, ...extraExempt.map((x) => x.toUpperCase())]);
  const live = rows.filter((r) => !r.deleted && r.text && r.text.trim() && !/^(toc|mục lục)\s*\d/i.test((r.style || "").trim()));
  const defs = new Map<string, Def[]>();
  const uses = new Map<string, { ps: number[]; at: number; text: string; first: number }>();
  const addDef = (abbr: string, p: number, long: string, inline: boolean) => {
    const list = defs.get(abbr) || [];
    list.push({ p, long: long.replace(/\s+/g, " ").trim(), inline });
    defs.set(abbr, list);
  };
  const isCandidate = (tok: string) => {
    const letters = tok.replace(/[^\p{Lu}]/gu, "");
    if (letters.length < 2 || tok.length > ABBR_MAX_LEN) return false;
    if (ROMAN.test(tok)) return false;
    if (isVietSyllable(tok)) return false;
    return true;
  };

  // 1. Tìm giải nghĩa
  for (const r of live) {
    const text = clean(r.text);
    // a) "Ủy ban nhân dân (UBND)" · "(sau đây gọi tắt là “GCN”)" · "(viết tắt: GCN)"
    for (const m of text.matchAll(/\(([^()]{1,120})\)/g)) {
      const inner = m[1];
      const at = m.index as number;
      const called = inner.match(/^\s*(?:sau đây\s+)?(?:được\s+)?(?:gọi tắt là|viết tắt là|viết tắt|gọi là|gọi chung là)\s*:?\s*[“"«]?\s*(\p{Lu}[\p{Lu}\p{N}&]+)/u);
      if (called) {
        addDef(called[1], r.i, "", true);
        continue;
      }
      const bare = inner.trim().replace(/^[“"«]|[”"»]$/g, "");
      if (/^\p{Lu}[\p{Lu}\p{N}&]+$/u.test(bare)) {
        const before = text.slice(Math.max(0, at - 160), at).split(/[,.;:()]/).pop() || "";
        const words = before.trim().split(/\s+/).filter(Boolean);
        const long = matchPhrase(bare, words, "before");
        if (long) addDef(bare, r.i, long, true);
        continue;
      }
      // b) "UBND (Ủy ban nhân dân)"
      const prev = text.slice(0, at).match(/(\p{Lu}[\p{Lu}\p{N}&]+)\s*$/u);
      const longAfter = prev ? matchPhrase(prev[1], inner.trim().split(/\s+/), "after") : null;
      if (prev && longAfter) addDef(prev[1], r.i, longAfter, true);
      // c) "(“Giấy Chứng Nhận” hoặc “GCN”)"
      for (const q of inner.matchAll(/[“"«]\s*(\p{Lu}[\p{Lu}\p{N}&]+)\s*[”"»]/gu)) addDef(q[1], r.i, "", true);
    }
    // c') “GCN” là … / “GCN” có nghĩa là …
    for (const q of text.matchAll(/[“"«]\s*(\p{Lu}[\p{Lu}\p{N}&]+)\s*[”"»]\s*(?:là|có nghĩa là|được hiểu là|means)/gu)) addDef(q[1], r.i, "", true);
    // d) Dòng "GCN: …" / "GCN là …" (có thể sau ký hiệu liệt kê)
    const line = text.match(/^\s*(?:[-–•+*]|\d{1,3}[.)]|[a-zđ][.)])?\s*[“"]?(\p{Lu}[\p{Lu}\p{N}&]+)[”"]?\s*(?::|là|-|–)\s+\S/u);
    if (line) addDef(line[1], r.i, "", false);
    // e) Bảng giải thích từ ngữ: ô chỉ chứa đúng chữ viết tắt
    if (r.inTable && /^\s*\p{Lu}[\p{Lu}\p{N}&]+\s*$/u.test(text)) addDef(text.trim(), r.i, "", false);
  }

  // 2. Các chỗ dùng
  for (const r of live) {
    const text = clean(r.text);
    if (isAllCapsPara(text)) continue; // tiêu đề, dòng viết hoa toàn bộ
    for (const m of text.matchAll(TOKEN)) {
      const tok = m[0];
      const at = m.index as number;
      if (!isCandidate(tok) || exempt.has(tok)) continue;
      const before = text.slice(Math.max(0, at - 1), at);
      const after = text.slice(at + tok.length, at + tok.length + 1);
      if (/[/\-–.]/.test(before) || /[/\-–]/.test(after)) continue; // số hiệu văn bản "99/2022/NĐ-CP", "01/2026/HĐMB-ABC", mã "A.B"
      if (/^\.\d/.test(text.slice(at + tok.length))) continue;
      if (nameContext(text, at) || NAME_TAIL.test(text.slice(at + tok.length))) continue; // tên doanh nghiệp
      const u = uses.get(tok);
      if (u) {
        if (!u.ps.includes(r.i)) u.ps.push(r.i);
      } else uses.set(tok, { ps: [r.i], at, text, first: r.i });
    }
  }

  const clauseOf = (p: number) => clauseLabel(outline, clauseAt(outline, p));
  const out: AbbrIssue[] = [];
  const undefinedList: { tok: string; ps: number[] }[] = [];
  for (const [tok, u] of uses) {
    const d = defs.get(tok);
    if (!d || !d.length) {
      undefinedList.push({ tok, ps: u.ps });
      continue;
    }
    const firstInline = d.filter((x) => x.inline).sort((a, b) => a.p - b.p)[0];
    const anyDef = d.slice().sort((a, b) => a.p - b.p)[0];
    if (firstInline && anyDef === firstInline && u.first < firstInline.p) {
      out.push({
        p: u.first,
        clause: clauseOf(u.first),
        message: `Chữ viết tắt “${tok}” được dùng ở [¶${u.first}] trước khi giải nghĩa ở [¶${firstInline.p}].`,
        excerpt: around(u.text, u.at, tok.length),
      });
    }
    const longs = [...new Set(d.filter((x) => x.long).map((x) => fold(x.long)))];
    if (longs.length > 1) {
      const shown = d.filter((x) => x.long);
      out.push({
        p: shown[1].p,
        clause: clauseOf(shown[1].p),
        message: `Chữ viết tắt “${tok}” được giải nghĩa khác nhau: “${shown[0].long}” [¶${shown[0].p}] và “${shown[1].long}” [¶${shown[1].p}].`,
        also: [shown[0].p],
      });
    }
  }
  if (undefinedList.length) {
    undefinedList.sort((a, b) => b.ps.length - a.ps.length || a.ps[0] - b.ps[0]);
    const listed = undefinedList.slice(0, MAX_UNDEFINED_LISTED);
    const p = Math.min(...listed.map((x) => x.ps[0]));
    out.push({
      p,
      clause: clauseOf(p),
      message:
        `Chữ viết tắt chưa thấy giải nghĩa trong văn bản (${undefinedList.length}): ` +
        listed.map((x) => `${x.tok} (${x.ps.length} đoạn, đầu tiên ¶${x.ps[0]})`).join("; ") +
        (undefinedList.length > listed.length ? `; và ${undefinedList.length - listed.length} chữ khác` : "") +
        ". Có thể là chữ quen dùng trong ngành — người đọc quyết định.",
      count: undefinedList.length,
    });
  }
  out.sort((a, b) => a.p - b.p);
  return out;
}

/** Chữ viết tắt nằm trong tên doanh nghiệp: trong vòng 6 từ sau "Công ty …", chưa gặp dấu câu */
function nameContext(text: string, at: number): boolean {
  const before = text.slice(Math.max(0, at - 90), at);
  const m = before.match(/(?:công ty|cty|tập đoàn|ngân hàng|tổng công ty|chi nhánh|company|bank)(?![\p{L}])([^,.;:()“”"]*)$/iu);
  if (!m) return false;
  return m[1].trim().split(/\s+/).filter(Boolean).length <= 6;
}
