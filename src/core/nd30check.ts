/** Kiểm các thành phần thể thức NĐ30/2020 (Phụ lục I) trên văn bản ĐÃ CÓ — chỉ báo, mọi điểm là CẢNH BÁO (đợt kiểm định văn phòng,
 *  5/12/2026). Hàm thuần: lớp Office (wordReview.ts, word_check_page_format) đọc chữ và định dạng từng đoạn rồi gọi `checkNd30`.
 *  Nguồn số đo: toàn văn NĐ30 Phụ lục I mục II (Quốc hiệu 12–13 đậm in hoa; Tiêu ngữ 13–14 đậm, lớn hơn Quốc hiệu 1 cỡ — chú thích 1;
 *  tên cơ quan in hoa 12–13, cơ quan ban hành đậm; "Số:" cỡ 13, số < 10 thêm 0; ngày < 10 và tháng 1, 2 thêm 0, địa danh ngày tháng
 *  nghiêng; tên loại in hoa đậm 13–14, trích yếu đậm; công văn V/v cỡ 12–13 đứng; căn cứ nghiêng, ";" cuối dòng, dòng cuối "."; nội
 *  dung canh đều, lùi đầu dòng 1 cm hoặc 1,27 cm, cách đoạn ≥ 6 pt, giãn dòng từ dòng đơn tới 1,5 dòng; Nơi nhận nhãn cỡ 12 đậm nghiêng,
 *  danh sách cỡ 11 đứng, "-" đầu dòng, ";" cuối dòng, dòng cuối "Lưu: VT, …" kết bằng "."; quyền hạn, chức vụ người ký in hoa đậm; họ
 *  tên người ký đậm, chữ thường).
 *  Ưu tiên KHÔNG báo nhầm: chỉ xét đoạn nhận ra chắc chắn; thuộc tính đọc ra null (đoạn lẫn nhiều kiểu) thì bỏ qua; không đo độ dài
 *  đường kẻ; Quốc hiệu một dòng chỉ là ƯỚC LƯỢNG. Kiểm thử: test/unit/nd30check.test.ts. */
import { estimateWidthMm, ndDate } from "./adminDoc";
import { RE, TITLE_OF, isCaps, isPersonName, isQuocHieu, isSignNote, isTieuNgu, key } from "./adminReformat";
import { PT_PER_MM } from "./pageformat";

/** Một đoạn của văn bản như Word trả về (điểm). Thuộc tính null = đoạn lẫn nhiều kiểu; undefined = không đọc được. */
export interface NdPara {
  i: number;
  text: string;
  bold?: boolean | null;
  italic?: boolean | null;
  size?: number | null;
  allCaps?: boolean | null;
  align?: string;
  firstIndent?: number;
  leftIndent?: number;
  spaceAfter?: number;
  spaceBefore?: number;
  lineSpacing?: number;
  inTable?: boolean;
  isList?: boolean;
  /** Đoạn kiểu tiêu đề (outlineLevel 1–9) */
  heading?: boolean;
  /** Bề rộng chỗ đặt đoạn (ô bảng hoặc vùng trình bày), điểm — chỉ cần cho dòng Quốc hiệu */
  availPt?: number;
  /** Ô bảng chứa đoạn (hàng, cột từ 0) — chỉ cần cho phần đầu văn bản tới dòng Quốc hiệu; không có = không đọc được */
  cell?: { row: number; col: number };
}

/** Thành phần NĐ30 mà phép kiểm báo được: khóa ASCII (loại, gắn mã phát hiện WT trong findingcodes.ts) → tên hiển thị. Thêm thành
 *  phần mới: thêm ở đây, TypeScript buộc thêm mã ở findingcodes.ts. */
export const ND30_ELEMENTS = {
  quoc_hieu: "Quốc hiệu",
  tieu_ngu: "Tiêu ngữ",
  co_quan_chu_quan: "Tên cơ quan chủ quản",
  co_quan_ban_hanh: "Tên cơ quan ban hành",
  so_ky_hieu: "Số, ký hiệu",
  dia_danh_ngay: "Địa danh, ngày tháng",
  ten_loai: "Tên loại",
  trich_yeu: "Trích yếu",
  trich_yeu_cong_van: "Trích yếu công văn",
  can_cu: "Căn cứ",
  noi_nhan: "Nơi nhận",
  noi_nhan_nhan: "Nơi nhận (nhãn)",
  noi_nhan_danh_sach: "Nơi nhận (danh sách)",
  quyen_han_ky: "Quyền hạn ký",
  chuc_vu_ky: "Chức vụ người ký",
  ho_ten_ky: "Họ tên người ký",
  noi_dung_canh_le: "Nội dung (canh lề)",
  noi_dung_lui_dau_dong: "Nội dung (lùi đầu dòng)",
  noi_dung_cach_doan: "Nội dung (cách đoạn)",
  noi_dung_gian_dong: "Nội dung (giãn dòng)",
  tieu_de_hoa_moi_chu: "Tiêu đề viết hoa mọi chữ đầu",
} as const;
export type Nd30Kind = keyof typeof ND30_ELEMENTS;
export type Nd30Element = (typeof ND30_ELEMENTS)[Nd30Kind];
const KIND_OF = new Map((Object.keys(ND30_ELEMENTS) as Nd30Kind[]).map((k) => [ND30_ELEMENTS[k], k] as [Nd30Element, Nd30Kind]));

export interface NdWarning {
  /** Loại (khóa của ND30_ELEMENTS) — để gắn mã phát hiện */
  kind: Nd30Kind;
  /** Thành phần: "Quốc hiệu", "Số, ký hiệu", "Nội dung (canh lề)"… */
  element: Nd30Element;
  actual: string;
  expected: string;
  /** Đoạn đầu tiên */
  p: number;
  also?: number[];
  /** Chỉ là ước lượng (Quốc hiệu một dòng) */
  estimate?: boolean;
}

export const QUOC_HIEU = "CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM";
export const TIEU_NGU = "Độc lập - Tự do - Hạnh phúc";
/** Lùi đầu dòng chấp nhận (điểm): 1 cm = 28,35; 1,27 cm = 36 — nới hai đầu */
export const INDENT_OK: [number, number] = [26.5, 37.5];
/** Giãn dòng (điểm, Word: 12 = dòng đơn, 18 = 1,5 dòng). Không đọc được kiểu giãn (Exactly / Multiple) nên chỉ báo khi chắc chắn
 *  ngoài khoảng: dưới dòng đơn, hoặc từ 2 dòng trở lên. 18,5–23,5 có thể là "Exactly" hợp lệ → không báo. */
export const LINE_MIN = 11.5;
export const LINE_DOUBLE = 23.5;
export const PARA_GAP_MIN = 5.9;
/** Đoạn nội dung "thường" phải dài ít nhất chừng này ký tự (dòng ngắn như "Trân trọng./." không xét) */
export const BODY_MIN_CHARS = 40;

const up = (s: string) => s.toLocaleUpperCase("vi-VN");
const clean = (s: string) => String(s ?? "").replace(/[\x01\x02]/g, "");
const linesOf = (s: string) =>
  clean(s)
    .split(/[\x0B\n\r]+/)
    .map((x) => x.replace(/\s+/g, " ").trim())
    .filter(Boolean);
const words = (s: string) => s.split(/\s+/).filter(Boolean).length;
const isUpperPara = (p: NdPara, t: string) => p.allCaps === true || t === up(t);
const sz = (n: number) => String(n).replace(".", ",");
const range = (lo: number, hi: number) => (lo === hi ? `cỡ ${sz(lo)}` : `cỡ ${sz(lo)}–${sz(hi)}`);
const outOf = (v: number | null | undefined, lo: number, hi: number) => typeof v === "number" && v > 0 && (v < lo - 0.05 || v > hi + 0.05);
const short = (s: string, n = 50) => (s.length > n ? s.slice(0, n - 1) + "…" : s);

const QH_A = "cong hoa xa hoi chu nghia";
/** Dòng thứ j của đoạn là "CỘNG HÒA XÃ HỘI CHỦ NGHĨA" và dòng sau (xuống dòng mềm Shift+Enter) là "VIỆT NAM" */
const qhSoft = (l: string[], j: number) => key(l[j]) === QH_A && j + 1 < l.length && key(l[j + 1]) === "viet nam";

/** Có dòng Quốc hiệu ở phần đầu văn bản (15 đoạn có chữ đầu tiên): một dòng, ngắt bằng Shift+Enter, hoặc ngắt thành hai đoạn */
export function hasQuocHieuTop(paras: { text: string }[], within = 15): boolean {
  const ne = paras.map((p) => linesOf(p.text)).filter((l) => l.length);
  return ne
    .slice(0, within)
    .some((l, k) => l.some((x, j) => isQuocHieu(x) || qhSoft(l, j)) || (key(l[l.length - 1]) === QH_A && key((ne[k + 1] || [""])[0]) === "viet nam"));
}

/** Tên loại văn bản hành chính theo NĐ30 Điều 7 (khóa không dấu) — có một dòng in hoa như vậy ở phần đầu thì tự kiểm thể thức */
/** Đủ 29 loại văn bản hành chính của Điều 7 NĐ30 — toàn văn trong kho tri thức (ngoài kho mã) van-ban-phap-luat/lien-linh-vuc/1-qppl/30-2020-ND-CP/
 *  nd-30-2020-toan-van.md dòng 121–123 (đối chiếu 5/12/2026, ChatGPT rà). Kiểm thử giữ một bản chép câu luật để so. */
export const ND30_DIEU7: readonly string[] = ["nghi quyet", "quyet dinh", "chi thi", "quy che", "quy dinh", "thong cao", "thong bao", "huong dan", "chuong trinh", "ke hoach", "phuong an", "de an", "du an", "bao cao", "bien ban", "to trinh", "hop dong", "cong van", "cong dien", "ban ghi nho", "ban thoa thuan", "giay uy quyen", "giay moi", "giay gioi thieu", "giay nghi phep", "phieu gui", "phieu chuyen", "phieu bao", "thu cong"];
/** Loại của Điều 7 KHÔNG dùng làm dấu hiệu tự chạy, kèm lý do (quyết định của đợt kiểm định, Gemini N1) */
export const ND30_NOT_AUTO: Readonly<Record<string, string>> = {
  "cong van": "công văn không có dòng tên loại; nhận ra qua dòng “V/v”",
  "hop dong": "hợp đồng giữa các bên trình bày theo thỏa thuận, không theo mẫu Phụ lục NĐ30 — tự chạy là báo nhầm (nd30=true vẫn kiểm)",
  "ban ghi nho": "như hợp đồng",
  "ban thoa thuan": "như hợp đồng",
  "giay uy quyen": "như hợp đồng",
};
const ND30_TITLES = new Set(ND30_DIEU7.filter((t) => !(t in ND30_NOT_AUTO)));
/** Hợp đồng, thỏa thuận, biên bản thỏa thuận / bàn giao, ủy quyền, cam kết: có Quốc hiệu nhưng KHÔNG trình bày theo NĐ30 → không tự kiểm */
const NOT_ND30 = /^(hop dong|ban thoa thuan|thoa thuan|van ban thoa thuan|van ban chuyen nhuong|phu luc hop dong|phu luc so|bien ban (thoa thuan|ban giao|ghi nho|thanh ly|nghiem thu)|ban ghi nho|giay uy quyen|hop dong uy quyen|ban cam ket|giay cam ket|van ban cam ket|cam ket|giay xac nhan)( |$)/;
/** Ký hiệu hợp đồng, phụ lục, biên bản bàn giao / nghiệm thu / thanh lý, ủy quyền trong dòng "Số:" (Gemini rà vòng 2). Danh sách
 *  đóng: KHÔNG gồm HĐND, HĐQT, HĐTV (Hội đồng nhân dân, quản trị, thành viên — cơ quan ban hành văn bản hành chính).
 *  Kiểm toán nhóm 2, 6/12/2026, Gemini/ChatGPT: thêm ký hiệu hợp đồng bất động sản hay gặp — HĐMBCH, HĐMBNƠ, HĐNT, HĐDV, HĐTC,
 *  HĐMG, HĐGV, HĐCT, HĐTN (thuê nhà), TTĐC, VBCN, HĐCC. Ký hiệu so sau khi đổi NFC (chữ tổ hợp "Ơ" vẫn khớp). */
const CONTRACT_CODE = /^(HĐ|HĐMB|HĐĐC|HĐCN|HĐMBCH|HĐMBNƠ|HĐNT|HĐDV|HĐTC|HĐMG|HĐGV|HĐCT|HĐTN|HĐCC|TTĐC|VBCN|VBTT|PLHĐ|PL\d*|BBBG|BBNT|BBTL|UQ)$/u;
/** Dòng "Số: …/…-XX" của văn bản hành chính, không mang ký hiệu hợp đồng, phụ lục, biên bản bàn giao */
export function soNd30(line: string): boolean {
  if (!SO_ND30.test(line)) return false;
  const codes = line
    .replace(/^Số\s*:?\s*/u, "")
    .split(/[/\-\s]+/)
    .map((t) => t.normalize("NFC").toLocaleUpperCase("vi"))
    .filter(Boolean);
  return !codes.some((t) => CONTRACT_CODE.test(t));
}
/** "Số: 12/QĐ-UBND", "Số: …/TTr-SXD", "Số: 05/2026/QĐ-UBND" — có ký hiệu dạng "-XX" sau gạch chéo */
const SO_ND30 = /^Số\s*:?\s*[^\s/]*\s*\/\s*(?:\d{4}\s*\/\s*)?[\p{L}\d.]+-[\p{L}\d.-]+/u;

/** Tự chạy phép kiểm thành phần thể thức NĐ30 (không nêu nd30): có Quốc hiệu ở đầu VÀ có dấu hiệu văn bản hành chính (tên loại
 *  NĐ30 in hoa, dòng "V/v", hoặc "Số: …/…-XX"), KHÔNG có tên hợp đồng, thỏa thuận, biên bản bàn giao, giấy ủy quyền, cam kết.
 *  Gemini rà 5/12/2026 (N1): chỉ dựa vào Quốc hiệu thì hợp đồng bị báo nhầm. nd30=true vẫn chạy mọi văn bản. */
export function nd30Auto(paras: { text: string; allCaps?: boolean | null }[]): boolean {
  if (!hasQuocHieuTop(paras)) return false;
  const items = paras
    .slice(0, 60)
    .map((p) => ({ lines: linesOf(p.text), caps: p.allCaps === true }))
    .filter((x) => x.lines.length)
    .slice(0, 30);
  // Tên hợp đồng, thỏa thuận… chỉ xét trong vùng tên văn bản: trước "Kính gửi", "Căn cứ", "Điều 1." (phụ lục, biên bản nghiệm thu nằm
  // trong thân một quyết định không làm mất phép kiểm). Đoạn kiểu in hoa (allCaps, chữ gõ thường) cũng là chữ in hoa.
  const zone: { l: string; caps: boolean }[] = [];
  outer: for (const x of items)
    for (const l of x.lines) {
      if (RE.kinhGui.test(l) || RE.canCu.test(l) || /^Điều\s+1(?!\d)/u.test(l)) break outer;
      zone.push({ l, caps: x.caps });
    }
  if (zone.some(({ l, caps }) => (caps || isCaps(l)) && NOT_ND30.test(key(l)))) return false;
  // Dấu hiệu văn bản hành chính cũng chỉ tìm trong vùng tên văn bản và tính cả đoạn kiểu in hoa (kiểm toán nhóm 2, 6/12/2026,
  // Gemini/ChatGPT): trước đây quét mọi dòng (cả thân bài: "BÁO CÁO" trong điều khoản hợp đồng…) và bỏ cờ caps
  return zone.some(({ l, caps }) => ((caps || isCaps(l)) && ND30_TITLES.has(key(l))) || /^V\/v(?=[\s:])/u.test(l) || soNd30(l));
}

/** Đoạn kiểu tiêu đề: outlineLevel 1–9. Word trả số hoặc chuỗi "OutlineLevel1".."OutlineLevel9" ("OutlineLevelBodyText" = thân) (N2) */
export function isOutlineHeading(v: unknown): boolean {
  if (typeof v === "number") return v >= 1 && v <= 9;
  return typeof v === "string" && /^OutlineLevel[1-9]$/.test(v);
}

/** Từ chức năng: tiêu đề viết hoa cả các từ này là kiểu Title Case tiếng Anh (tiếng Việt chỉ viết hoa chữ đầu và tên riêng) */
const FUNCTION_WORDS = new Set(["của", "và", "về", "các", "trong", "cho", "với", "tại", "theo", "những", "là", "để", "đến", "từ", "trên", "dưới", "bởi", "hoặc", "khi", "đối", "thuộc", "giữa", "hay", "mà", "này"]);
const isCapWord = (w: string) => /^\p{Lu}/u.test(w);

/** Tiêu đề dài viết hoa mọi chữ đầu kể cả từ chức năng ("Về Việc Phê Duyệt Kế Hoạch Của Tỉnh Và Các Huyện").
 *  KHÔNG bắt: tiêu đề hợp đồng có thuật ngữ định nghĩa viết hoa nhưng từ chức năng viết thường ("Giá Trị Hợp Đồng và Phương Thức
 *  Thanh Toán"), dòng in hoa toàn bộ, tiêu đề ngắn (< 6 từ), câu văn thường. */
export function isTitleCaseHeading(text: string): boolean {
  let t = clean(text).replace(/\s+/g, " ").trim();
  if (!t || isCaps(t)) return false;
  t = t
    .replace(/^(Điều|Chương|Mục|Tiểu mục|Phần|Phụ lục)\s+[\dIVXLC]+[.:]?\s*/u, "")
    .replace(/^\d+(?:\.\d+)*[.)]\s*/u, "")
    .replace(/^[a-zđ]\)\s*/u, "")
    .replace(/^V\/v\s*:?\s*/u, "");
  // Bỏ phần trong ngoặc kép, ngoặc đơn (tên văn bản, tên riêng)
  t = t.replace(/[“"«][^”"»]*[”"»]/gu, " ").replace(/\([^)]*\)/g, " ");
  const toks = t.split(/\s+/).filter((w) => /\p{L}/u.test(w));
  if (toks.length < 6) return false;
  let capFn = 0;
  let lowFn = 0;
  let content = 0;
  let capContent = 0;
  for (let k = 1; k < toks.length; k++) {
    const raw = toks[k];
    if (/[.:;!?]$/.test(toks[k - 1])) continue; // đầu câu mới
    const w = raw.replace(/^[^\p{L}]+|[^\p{L}]+$/gu, "");
    if (!w) continue;
    if (FUNCTION_WORDS.has(w.toLocaleLowerCase("vi"))) {
      if (isCapWord(w)) capFn++;
      else lowFn++;
    } else {
      content++;
      if (isCapWord(w)) capContent++;
    }
  }
  return capFn >= 2 && lowFn === 0 && content > 0 && capContent / content >= 0.8;
}

interface Item {
  p: NdPara;
  t: string;
  lines: string[];
  first: string;
  /** Vị trí trong dãy đoạn có chữ */
  k: number;
  /** Vị trí trong dãy đoạn gốc */
  at: number;
}

export interface Nd30Result {
  /** Thành phần đã nhận ra (để người đọc biết phép kiểm dựa vào đâu) */
  found: string[];
  warnings: NdWarning[];
  /** Số đoạn nội dung thường đã xét */
  bodyParagraphs: number;
  /** Phần không kiểm được (nêu ra thay vì im lặng); chỉ có khi có */
  notes?: string[];
}

export function checkNd30(paras: NdPara[]): Nd30Result {
  const W: Omit<NdWarning, "kind">[] = [];
  const found: string[] = [];
  const notes: string[] = [];
  const warn = (element: Nd30Element, p: NdPara, actual: string, expected: string, extra: Partial<NdWarning> = {}) => W.push({ element, actual, expected, p: p.i, ...extra });
  const all: Item[] = [];
  paras.forEach((p, at) => {
    const lines = linesOf(p.text);
    if (lines.length) all.push({ p, t: lines.join(" "), lines, first: lines[0], k: all.length, at });
  });
  const head = all.slice(0, 40);
  const used = new Set<Item>();
  /** `upperOf`: chỉ xét in hoa trên dòng này (tên loại gộp trích yếu bằng Shift+Enter: dòng sau là chữ thường, đúng) */
  const fontChecks = (element: Nd30Element, it: Item, o: { size?: [number, number]; bold?: boolean; italic?: boolean; upper?: boolean; upperOf?: string }) => {
    const p = it.p;
    const ut = o.upperOf ?? it.t;
    if (o.upper === true && !isUpperPara(p, ut)) warn(element, p, `chữ thường: “${short(ut)}”`, "chữ in hoa");
    if (o.bold === true && p.bold === false) warn(element, p, "chữ không đậm", "chữ đậm");
    if (o.bold === false && p.bold === true) warn(element, p, "chữ đậm", "chữ đứng, không đậm");
    if (o.italic === true && p.italic === false) warn(element, p, "chữ đứng", "chữ nghiêng");
    if (o.italic === false && p.italic === true) warn(element, p, "chữ nghiêng", "chữ đứng");
    if (o.size && outOf(p.size, o.size[0], o.size[1])) warn(element, p, `cỡ ${sz(p.size as number)}`, range(o.size[0], o.size[1]));
  };

  // 1. Quốc hiệu (một dòng; ngắt bằng Shift+Enter trong một đoạn; ngắt thành hai đoạn) và Tiêu ngữ
  let qh: Item | undefined;
  /** Dòng Quốc hiệu trong đoạn, số dòng nó chiếm (2 = ngắt bằng Shift+Enter) */
  let qhLine = 0;
  let qhSpan = 1;
  for (const x of head.slice(0, 15)) {
    const j = x.lines.findIndex((l) => isQuocHieu(l));
    if (j >= 0) {
      qh = x;
      qhLine = j;
      break;
    }
    const s2 = x.lines.findIndex((_l, n) => qhSoft(x.lines, n));
    if (s2 >= 0) {
      qh = x;
      qhLine = s2;
      qhSpan = 2;
      break;
    }
  }
  if (!qh) {
    const broken = head.slice(0, 15).find((x, n) => key(x.lines[x.lines.length - 1]) === QH_A && key((head[n + 1]?.first) || "") === "viet nam");
    if (broken) {
      found.push("Quốc hiệu");
      warn("Quốc hiệu", broken.p, "ngắt thành hai đoạn", "một dòng: “" + QUOC_HIEU + "”");
      qh = broken;
      qhLine = broken.lines.length - 1;
      used.add(head[broken.k + 1]);
    }
  } else if (qhSpan === 2) {
    found.push("Quốc hiệu");
    warn("Quốc hiệu", qh.p, "ngắt xuống dòng (Shift+Enter) giữa “CHỦ NGHĨA” và “VIỆT NAM”", "một dòng: “" + QUOC_HIEU + "”");
    if (!isUpperPara(qh.p, qh.lines[qhLine] + qh.lines[qhLine + 1])) warn("Quốc hiệu", qh.p, "chữ thường", "chữ in hoa");
  } else {
    found.push("Quốc hiệu");
    const line = qh.lines[qhLine];
    // So chữ ở dạng in hoa: chữ thường do kiểu in hoa (allCaps) hay gõ thường chỉ báo MỘT lần ở phép in hoa dưới đây
    if (up(line) !== QUOC_HIEU) warn("Quốc hiệu", qh.p, `“${short(line, 60)}”`, `“${QUOC_HIEU}”`);
    // Cả đoạn chỉ có Quốc hiệu thì mới xét cỡ, kiểu chữ của đoạn (đoạn gộp Quốc hiệu + Tiêu ngữ: thuộc tính là của cả hai dòng)
    if (qh.lines.length === 1) {
      fontChecks("Quốc hiệu", qh, { size: [12, 13], bold: true, italic: false, upper: true });
      const size = qh.p.size;
      if (typeof size === "number" && size > 0 && qh.p.availPt && qh.p.availPt > 0) {
        const est = estimateWidthMm(QUOC_HIEU, size, { bold: true });
        const avail = qh.p.availPt / PT_PER_MM;
        if (est > avail * 1.05)
          warn("Quốc hiệu", qh.p, `ước lượng rộng ≈ ${Math.round(est)} mm ở cỡ ${sz(size)}, chỗ đặt rộng ${Math.round(avail)} mm — có thể xuống hai dòng`, "một dòng (ước lượng, xem lại trên trang)", { estimate: true });
      }
    } else {
      if (!isUpperPara(qh.p, line)) warn("Quốc hiệu", qh.p, "chữ thường", "chữ in hoa");
      // Chung đoạn với thành phần khác: cỡ, đậm, nghiêng là của cả đoạn → không kiểm riêng được; nói ra thay vì im lặng (ChatGPT rà)
      const other = qh.lines.find((_l, n) => n !== qhLine) as string;
      notes.push(`Không kiểm được định dạng Quốc hiệu (chung đoạn với ${isTieuNgu(other) ? "Tiêu ngữ" : `“${short(other, 40)}”`}): tách thành đoạn riêng để kiểm cỡ, đậm.`);
    }
  }
  if (qh) used.add(qh);
  let tn: Item | undefined;
  let tnLine = 0;
  if (qh) {
    const after = qhLine + qhSpan;
    if (qh.lines.length > after && isTieuNgu(qh.lines[after])) {
      tn = qh;
      tnLine = after;
    } else tn = head.slice(qh.k + 1, qh.k + 4).find((x) => isTieuNgu(x.first));
  }
  if (tn) {
    found.push("Tiêu ngữ");
    used.add(tn);
    const line = tn === qh ? tn.lines[tnLine] : tn.first;
    if (line !== TIEU_NGU) warn("Tiêu ngữ", tn.p, `“${line}”`, `“${TIEU_NGU}” (chữ thường, hoa chữ đầu cụm, gạch nối “-”)`);
    if (tn !== qh) {
      fontChecks("Tiêu ngữ", tn, { size: [13, 14], bold: true, italic: false });
      const a = qh?.lines.length === 1 ? qh.p.size : null;
      const b = tn.p.size;
      if (typeof a === "number" && typeof b === "number" && a > 0 && b > 0 && Math.abs(b - (a + 1)) > 0.05 && !outOf(b, 13, 14) && !outOf(a, 12, 13))
        warn("Tiêu ngữ", tn.p, `cỡ ${sz(b)}, Quốc hiệu cỡ ${sz(a)}`, `lớn hơn Quốc hiệu 1 cỡ (${sz(a)} → ${sz(a + 1)})`);
    }
  }

  // 2. Số, ký hiệu; địa danh, ngày tháng (phần đầu)
  const isSo = (s: string) => /^(Số|SỐ|số)(?=[\s:.])/u.test(s) && s.length <= 60 && (/[/\d]/.test(s) || /[.…_]{2,}|…/.test(s));
  const so = head.find((x) => !used.has(x) && isSo(x.first));
  if (so) {
    found.push("Số, ký hiệu");
    used.add(so);
    const line = so.first;
    if (!/^(Số|SỐ|số)\s*:/u.test(line)) warn("Số, ký hiệu", so.p, `“${short(line, 40)}”`, "“Số:” — có dấu hai chấm sau chữ Số");
    if (/^SỐ/u.test(line)) warn("Số, ký hiệu", so.p, "chữ “SỐ” in hoa", "chữ “Số” in thường");
    const m = /^(?:Số|SỐ|số)\s*:?\s*(\d+)\s*\//u.exec(line);
    if (m && Number(m[1]) < 10 && !m[1].startsWith("0")) warn("Số, ký hiệu", so.p, `số “${m[1]}”`, `số nhỏ hơn 10 thêm 0 phía trước: “0${m[1]}”`);
    if (so.lines.length === 1 && outOf(so.p.size, 13, 13)) warn("Số, ký hiệu", so.p, `cỡ ${sz(so.p.size as number)}`, "cỡ 13");
  }
  // 3. Tên loại, trích yếu; công văn "V/v"
  // Đề mục "QUYẾT ĐỊNH:" (có hai chấm) mở phần nội dung; "QUYẾT ĐỊNH" không hai chấm là tên loại
  const isHeading = (s: string) => RE.heading.test(s) && /:\s*$/.test(s);
  const markers = [RE.canCu, RE.deNghi, RE.kinhGui, RE.dieu, RE.noiNhan, RE.auth];
  const isMarker = (s: string) => isHeading(s) || markers.some((re) => re.test(s));
  const headEnd = (() => {
    const x = head.find((it) => !used.has(it) && (isMarker(it.first) || it.t.length > 200));
    return x ? x.k : head.length;
  })();
  const title = head.find((x) => x.k < headEnd && !used.has(x) && !/:\s*$/.test(x.first) && TITLE_OF.has(key(x.first)));
  let subject: Item | undefined;
  if (title) {
    found.push("Tên loại");
    used.add(title);
    fontChecks("Tên loại", title, { size: [13, 14], bold: true, upper: true, upperOf: title.first });
    const n = all[title.k + 1];
    // Tên loại và trích yếu cùng một đoạn (Shift+Enter): dòng sau là trích yếu; cỡ, đậm đã xét chung với tên loại
    if (title.lines.length > 1 && !isCaps(title.lines[1])) {
      subject = title;
      found.push("Trích yếu");
    } else if (n && !used.has(n) && !isMarker(n.first) && !isCaps(n.first) && n.t.length <= 250 && !/[.;:!?]$/.test(n.t) && !/^V\/v(?=[\s:])/u.test(n.first)) {
      subject = n;
      found.push("Trích yếu");
      used.add(n);
      if (n.lines.length === 1) fontChecks("Trích yếu", n, { size: [13, 14], bold: true });
    }
  }
  const vv = head.find((x) => x.k < headEnd + 1 && !used.has(x) && /^V\/v(?=[\s:])/u.test(x.first));
  if (vv) {
    found.push("Trích yếu công văn (V/v)");
    used.add(vv);
    if (vv.lines.length === 1 || vv.lines.every((l) => /^V\/v/u.test(l) || !isSo(l))) fontChecks("Trích yếu công văn", vv, { size: [12, 13], bold: false, italic: false });
  }
  const startBody = title ? (subject || title).k + 1 : headEnd;

  // Địa danh, ngày tháng (N3): dòng ≤ 80 ký tự, đúng mẫu "<địa danh>, ngày … tháng … năm …" (số hoặc để trống, chấm chờ điền);
  // địa danh có thể có số ("Quận 1"); không lấy "Hôm nay, ngày …", "Tại cuộc họp, ngày …"; chỉ tìm TRƯỚC phần nội dung
  const DATE_RE = /^([^,:;]{2,40}),\s*ngày\s*(\d{1,2}|[.…_]+)?\s*tháng\s*(\d{1,2}|[.…_]+)?\s*năm\s*(\d{4}|[.…_]+)?\s*\.?$/iu;
  const NOT_PLACE = /^(hôm nay|hôm|tại|vào|trong|sáng|chiều|tối|trưa|buổi|cuộc)(\s|,|$)/iu;
  // "Từ ngày …", "đến hết …": chặn; "Từ Sơn", "Từ Liêm" (địa danh viết hoa chữ sau) thì không (Gemini rà vòng 2)
  const NOT_PLACE_FROM = /^(Từ|từ|Đến|đến)\s+(?!\p{Lu})/u;
  const isDateLine = (l: string) => l.length <= 80 && DATE_RE.test(l) && !NOT_PLACE.test(l) && !NOT_PLACE_FROM.test(l);
  const date = head.find((x) => x.k < startBody && !used.has(x) && x.lines.some(isDateLine));
  if (date) {
    found.push("Địa danh, ngày tháng");
    used.add(date);
    const line = date.lines.find(isDateLine) as string;
    if (date.lines.length === 1) fontChecks("Địa danh, ngày tháng", date, { italic: true, size: [13, 14] });
    const m = /ngày\s+(\d{1,2})\s+tháng\s+(\d{1,2})\s+năm\s+(\d{4})/iu.exec(line);
    if (m) {
      const dayBad = Number(m[1]) < 10 && m[1].length === 1;
      const monBad = Number(m[2]) <= 2 && m[2].length === 1;
      if (dayBad || monBad) warn("Địa danh, ngày tháng", date.p, `“${m[0]}”`, `“${ndDate(m[1], m[2], m[3])}” (ngày nhỏ hơn 10, tháng 1, 2 thêm 0)`);
    }
  }

  // 4. Tên cơ quan: các dòng trước Quốc hiệu CHỈ KHI phần đầu là bảng và các dòng đó ở ô bên trái cùng hàng với ô Quốc hiệu (bố cục
  // hai cột); hộp chữ, bố cục không rõ (đoạn ngoài bảng, không đọc được ô) thì bỏ phép kiểm tên cơ quan, không đoán (ChatGPT rà
  // 5/12/2026). Không có thì dòng in hoa giữa Tiêu ngữ và Số.
  const firstMark = [qh, so, date, title, vv].filter(Boolean).map((x) => (x as Item).k);
  let org: Item[] = [];
  if (qh && qh.p.inTable && qh.p.cell) {
    const qc = qh.p.cell;
    const before = head.filter((x) => x.k < qh!.k);
    // Liền một bảng tới Quốc hiệu: từ dòng tên cơ quan tới Quốc hiệu không có đoạn ngoài bảng (hai bảng liền nhau Word gộp làm một)
    // Đoạn TRỐNG ngoài bảng không có trong `before` (đã lọc đoạn có chữ): bảng phía trên (vd. ô dấu "Mật") tách khỏi bảng đầu trang
    // bằng đoạn trống thì chữ của nó bị gộp vào tên cơ quan → chỉ nối khi MỌI đoạn gốc giữa hai đoạn đều trong bảng (kiểm toán nhóm 2,
    // 6/12/2026, Gemini; đã tái hiện bằng kiểm thử trước khi sửa)
    const joined = (from: Item, to: Item) => paras.slice(from.at + 1, to.at).every((q) => q.inTable === true);
    let s = before.length;
    while (s > 0 && before[s - 1].p.inTable && before[s - 1].p.cell?.row === qc.row && (before[s - 1].p.cell?.col ?? qc.col) < qc.col && joined(before[s - 1], s < before.length ? before[s] : qh)) s--;
    org = before.slice(s).filter((x) => !used.has(x));
  }
  if (!org.length && tn && so && so.k > tn.k) org = head.filter((x) => x.k > tn!.k && x.k < so.k && !used.has(x) && isCaps(x.first));
  org = org.filter((x) => !/^(Mẫu|Biểu|Phụ lục|DỰ THẢO|Dự thảo)/u.test(x.first) && !/^[\s_\-–—=.*]+$/u.test(x.t));
  if (org.length && org.length <= 4 && firstMark.length) {
    found.push("Tên cơ quan");
    org.forEach((x, n) => {
      used.add(x);
      const last = n === org.length - 1;
      fontChecks(last ? "Tên cơ quan ban hành" : "Tên cơ quan chủ quản", x, { size: [12, 13], upper: true, ...(last ? { bold: true } : {}) });
    });
  }

  // 5. Căn cứ: chỉ khi sau đó có đề mục "QUYẾT ĐỊNH:" / "QUYẾT NGHỊ:" hoặc "Điều 1." (văn bản có căn cứ ban hành)
  const stop = all.find((x) => x.k >= startBody && (isHeading(x.first) || RE.dieu.test(x.first)));
  // Chỉ khối căn cứ LIỀN ngay trước "QUYẾT ĐỊNH:" / "Điều 1." (V3): "Căn cứ …" rải trong phần khác không phải căn cứ ban hành
  const bases: Item[] = [];
  if (stop)
    for (let j = stop.k - 1; j >= startBody; j--) {
      if (RE.canCu.test(all[j].first) || RE.deNghi.test(all[j].first)) bases.unshift(all[j]);
      else break;
    }
  if (bases.length) {
    found.push("Căn cứ");
    const notItalic = bases.filter((x) => x.p.italic === false);
    if (notItalic.length) W.push({ element: "Căn cứ", actual: `${notItalic.length} dòng chữ đứng`, expected: "chữ nghiêng", p: notItalic[0].p.i, ...(notItalic.length > 1 ? { also: notItalic.slice(1, 12).map((x) => x.p.i) } : {}) });
    bases.forEach((x, n) => {
      const last = n === bases.length - 1;
      const end = x.t.slice(-1);
      if (last ? end !== "." : end !== ";") warn("Căn cứ", x.p, `cuối dòng “…${x.t.slice(-20)}”`, last ? "dòng căn cứ cuối cùng kết thúc bằng dấu chấm (.)" : "kết thúc bằng dấu chấm phẩy (;)");
    });
    bases.forEach((x) => used.add(x));
  }
  if (stop && isHeading(stop.first)) used.add(stop);

  // Phụ lục kèm theo (V3): dòng in hoa "PHỤ LỤC" sau phần nội dung, đã có Nơi nhận hoặc quyền hạn ký trước nó → phần chính dừng ở đó;
  // khối ký, Nơi nhận tìm trước phụ lục; phụ lục không xét như nội dung
  const NN_RE = /^Nơi nhận(?:\s*:|\s*$)/iu;
  const apx = all.find((x) => x.k > startBody && /^PHỤ LỤC(?=[\s:.]|$)/u.test(x.first) && isCaps(x.first) && all.some((y) => y.k > startBody && y.k < x.k && (NN_RE.test(y.first) || RE.auth.test(y.first))));
  const mainEnd = apx ? apx.k : all.length;

  // 6. Nơi nhận (N4: nhãn là "Nơi nhận:" hoặc cả dòng "Nơi nhận"; "Nơi nhận hồ sơ là …" không phải)
  const tail = all.slice(Math.max(0, mainEnd - 40), mainEnd);
  const nn = tail
    .slice()
    .reverse()
    .find((x) => NN_RE.test(x.first) && x.first.length < 120);
  /** Gộp dòng ngắt mềm thuộc cùng một mục: dòng không bắt đầu bằng gạch mà dòng trước chưa kết bằng ; . là phần tiếp của mục trước */
  const entries = (lines: string[]) => {
    const out: string[] = [];
    for (const l of lines) {
      if (out.length && !/^[-–•+]/.test(l) && !/[;.]$/.test(out[out.length - 1])) out[out.length - 1] += " " + l;
      else out.push(l);
    }
    return out;
  };
  const nnItems: { it: Item; line: string; own: boolean }[] = [];
  if (nn) {
    found.push("Nơi nhận");
    used.add(nn);
    const label = /^Nơi nhận\s*:?/iu.exec(nn.first)![0];
    if (!/:$/.test(label)) warn("Nơi nhận", nn.p, `“${label}”`, "“Nơi nhận:” — có dấu hai chấm");
    if (nn.lines.length === 1 && nn.first === label) fontChecks("Nơi nhận (nhãn)", nn, { size: [12, 12], bold: true, italic: true });
    // Danh sách: các dòng sau nhãn trong cùng đoạn (xuống dòng mềm), rồi các đoạn sau khi còn là dòng gạch đầu dòng / dòng ngắn kết ; .
    const rest = nn.first.slice(label.length).trim();
    entries([...(rest ? [rest] : []), ...nn.lines.slice(1)]).forEach((l) => nnItems.push({ it: nn, line: l, own: false }));
    if (nn.lines.length === 1 && !rest) {
      for (let k = nn.k + 1; k < mainEnd; k++) {
        const x = all[k];
        // Mục danh sách: có gạch đầu dòng (gõ tay hoặc danh sách tự động của Word), hoặc dòng ngắn kết ; . — một mục có thể ngắt mềm
        const listy = /^[-–•+]\s*/.test(x.first) || x.p.isList === true || (/[;.]$/.test(x.t) && words(x.first) <= 15);
        if (!listy || RE.auth.test(x.first)) break;
        entries(x.lines).forEach((l) => nnItems.push({ it: x, line: l, own: true }));
        used.add(x);
      }
    }
    if (nnItems.length) {
      const paraOf = (list: typeof nnItems) => Array.from(new Set(list.map((x) => x.it)));
      const small = paraOf(nnItems.filter((x) => x.own && outOf(x.it.p.size, 11, 11)));
      if (small.length) W.push({ element: "Nơi nhận (danh sách)", actual: `cỡ ${sz(small[0].p.size as number)} (${small.length} dòng)`, expected: "cỡ 11", p: small[0].p.i, ...(small.length > 1 ? { also: small.slice(1, 12).map((x) => x.p.i) } : {}) });
      const ital = paraOf(nnItems.filter((x) => x.own && x.it.p.italic === true));
      if (ital.length) W.push({ element: "Nơi nhận (danh sách)", actual: `chữ nghiêng (${ital.length} dòng)`, expected: "chữ đứng", p: ital[0].p.i, ...(ital.length > 1 ? { also: ital.slice(1, 12).map((x) => x.p.i) } : {}) });
      // Danh sách tự động của Word (isList): gạch đầu dòng là ký hiệu danh sách, không nằm trong chữ → không xét gạch
      const noDash = nnItems.filter((x) => !(x.own && x.it.p.isList === true) && !/^[-–]\s*/.test(x.line));
      if (noDash.length) W.push({ element: "Nơi nhận (danh sách)", actual: `${noDash.length} dòng không có gạch đầu dòng, ví dụ “${short(noDash[0].line, 40)}”`, expected: "đầu dòng có gạch (-)", p: noDash[0].it.p.i });
      nnItems.forEach((x, n) => {
        const last = n === nnItems.length - 1;
        const end = x.line.slice(-1);
        if (!last && end !== ";") warn("Nơi nhận (danh sách)", x.it.p, `“${short(x.line, 40)}”`, "cuối dòng có dấu chấm phẩy (;)");
        if (last) {
          const body = x.line.replace(/^[-–•+]\s*/, "");
          if (!/^Lưu\s*:/u.test(body)) warn("Nơi nhận (danh sách)", x.it.p, `dòng cuối “${short(x.line, 40)}”`, "dòng cuối “- Lưu: VT, …” (VT, đơn vị soạn thảo, số bản)");
          else if (end !== ".") warn("Nơi nhận (danh sách)", x.it.p, `“${short(x.line, 40)}”`, "dòng cuối kết thúc bằng dấu chấm (.)");
        }
      });
    }
  }

  // 7. Người ký: quyền hạn (TM., KT., TL., TUQ., Q.), chức vụ, họ tên
  const sigZone = all.filter((x) => x.k >= Math.max(0, mainEnd - 30) && x.k < mainEnd && !used.has(x));
  const auth = sigZone.filter((x) => RE.auth.test(x.first) && words(x.first) <= 10 && !/[.;,:]$/.test(x.first) && x.lines.length === 1 && (isCaps(x.first) || x.k >= mainEnd - 15));
  auth.forEach((x) => {
    used.add(x);
    fontChecks("Quyền hạn ký", x, { upper: true, bold: true });
  });
  if (auth.length) found.push("Quyền hạn ký");
  const nextFree = (k: number) => {
    let j = k;
    while (j < mainEnd && (used.has(all[j]) || isSignNote(all[j].first))) j++;
    return j;
  };
  const isTitleLine = (t: string) => words(t) <= 8 && !/[.;,:]$/.test(t) && !RE.heading.test(t) && !RE.dieu.test(t) && /^\p{Lu}/u.test(t);
  let sTitle: Item | undefined;
  let sName: Item | undefined;
  if (auth.length) {
    const ti = nextFree(auth[auth.length - 1].k + 1);
    const t = ti < mainEnd ? all[ti] : undefined;
    if (t && t.lines.length === 1 && isTitleLine(t.first) && (isCaps(t.first) || words(t.first) <= 5) && !isPersonName(t.first)) {
      sTitle = t;
      const ni = nextFree(ti + 1);
      if (ni < mainEnd && all[ni].lines.length === 1 && isPersonName(all[ni].first, true)) sName = all[ni];
    } else if (t && t.lines.length === 1 && isPersonName(t.first, true)) sName = t;
  } else {
    // Ký trực tiếp: họ tên là dòng cuối dạng tên người, ngay trên là chức vụ viết HOA
    const cands = sigZone.filter((x) => x.lines.length === 1 && isPersonName(x.first, true));
    for (const c of cands.reverse()) {
      let j = c.k - 1;
      while (j >= 0 && isSignNote(all[j].first)) j--;
      const t = all[j];
      if (t && !used.has(t) && t.lines.length === 1 && isCaps(t.first) && isTitleLine(t.first) && key(t.first) !== key(c.first)) {
        sTitle = t;
        sName = c;
        break;
      }
    }
  }
  if (sTitle) {
    found.push("Chức vụ người ký");
    used.add(sTitle);
    fontChecks("Chức vụ người ký", sTitle, { upper: true, bold: true });
  }
  if (sName) {
    found.push("Họ tên người ký");
    used.add(sName);
    if (sName.p.bold === false) warn("Họ tên người ký", sName.p, "chữ không đậm", "chữ đậm");
    if (sName.p.allCaps === true || isCaps(sName.first)) warn("Họ tên người ký", sName.p, `in hoa: “${sName.first}”`, "chữ in thường (hoa chữ đầu mỗi tiếng), đậm");
  }

  // 8. Đoạn nội dung thường: canh đều, lùi đầu dòng, cách đoạn, giãn dòng (gộp theo loại)
  const headerMax = Math.max(-1, ...[qh, tn, so, date, title, subject, vv, ...org, ...bases].filter(Boolean).map((x) => (x as Item).k), stop && isHeading(stop.first) ? stop.k : -1);
  const sigMin = Math.min(mainEnd, ...[nn, ...auth, sTitle, sName].filter(Boolean).map((x) => (x as Item).k));
  let kinhGui = false;
  const body: Item[] = [];
  for (const x of all) {
    if (x.k <= headerMax || x.k >= sigMin || used.has(x)) continue;
    const p = x.p;
    if (RE.kinhGui.test(x.first)) {
      kinhGui = true;
      continue;
    }
    if (kinhGui && /^[-–•+]\s*/.test(x.first)) continue;
    kinhGui = false;
    if (p.inTable || p.isList || p.heading || x.t.length < BODY_MIN_CHARS || isCaps(x.t)) continue;
    if (p.bold === true || p.italic === true || p.align === "Centered" || p.align === "Right") continue;
    if ([RE.heading, RE.canCu, RE.deNghi, RE.noiNhan, RE.auth].some((re) => re.test(x.first))) continue;
    body.push(x);
  }
  const group = (element: Nd30Element, list: Item[], actual: (n: number) => string, expected: string) => {
    if (!list.length) return;
    W.push({ element, actual: actual(list.length), expected, p: list[0].p.i, ...(list.length > 1 ? { also: list.slice(1, 12).map((x) => x.p.i) } : {}) });
  };
  group("Nội dung (canh lề)", body.filter((x) => x.p.align === "Left"), (n) => `canh trái (${n} đoạn)`, "canh đều hai lề");
  // Thụt lề trái hay thụt dòng đầu không đọc được (null / undefined: đoạn lẫn kiểu) thì bỏ đoạn đó, không coi là 0 (ChatGPT rà)
  const badIndent = body.filter((x) => typeof x.p.leftIndent === "number" && x.p.leftIndent <= 1 && typeof x.p.firstIndent === "number" && (x.p.firstIndent < INDENT_OK[0] || x.p.firstIndent > INDENT_OK[1]));
  group("Nội dung (lùi đầu dòng)", badIndent, (n) => `${sz(Math.round(((badIndent[0].p.firstIndent as number) / PT_PER_MM) * 10) / 10)} mm${n > 1 ? ` (${n} đoạn)` : ""}`, "1 cm hoặc 1,27 cm");
  // Cách đoạn: so với đoạn CÓ CHỮ kế tiếp (ChatGPT rà 5/12/2026). Có đoạn trống xen giữa (đã tạo khoảng cách), đoạn sau trong bảng,
  // danh sách, hay thuộc khối ký thì không xét.
  const nextOf = (x: Item) => {
    const n = all[x.k + 1];
    if (!n || n.at !== x.at + 1 || n.p.inTable || n.p.isList || n.k >= sigMin) return null;
    return n;
  };
  const gapOf = (x: Item) => (x.p.spaceAfter as number) + (nextOf(x)?.p.spaceBefore as number);
  // spaceBefore của đoạn sau không đọc được (null: lẫn kiểu) thì không xét, không coi là 0 (kiểm toán nhóm 2, 6/12/2026, Gemini/ChatGPT)
  const badGap = body.filter((x) => typeof x.p.spaceAfter === "number" && typeof nextOf(x)?.p.spaceBefore === "number" && gapOf(x) < PARA_GAP_MIN);
  group("Nội dung (cách đoạn)", badGap, (n) => `${sz(Math.round(gapOf(badGap[0]) * 10) / 10)} pt${n > 1 ? ` (${n} đoạn)` : ""}`, "tối thiểu 6 pt giữa các đoạn");
  const badLine = body.filter((x) => typeof x.p.lineSpacing === "number" && x.p.lineSpacing > 0 && (x.p.lineSpacing < LINE_MIN || x.p.lineSpacing >= LINE_DOUBLE));
  group("Nội dung (giãn dòng)", badLine, (n) => `${sz(Math.round(((badLine[0].p.lineSpacing as number) / 12) * 100) / 100)} dòng${n > 1 ? ` (${n} đoạn)` : ""}`, "từ dòng đơn tới 1,5 dòng");

  // 9. Tiêu đề viết kiểu Title Case (viết hoa cả từ chức năng)
  const heads = [subject, vv, ...all.filter((x) => x.k < mainEnd && (x.p.heading || (RE.dieu.test(x.first) && x.lines.length === 1 && words(x.first) <= 30 && !/[.;]$/.test(x.first))))].filter(Boolean) as Item[];
  const headText = (x: Item) => (x === subject && x === title ? x.lines.slice(1).join(" ") : x.first);
  const tc = Array.from(new Set(heads)).filter((x) => isTitleCaseHeading(headText(x)));
  group("Tiêu đề viết hoa mọi chữ đầu", tc, (n) => `“${short(headText(tc[0]), 60)}”${n > 1 ? ` (${n} tiêu đề)` : ""}`, "chỉ viết hoa chữ đầu và tên riêng; từ như “của, và, về, các” viết thường");

  W.sort((a, b) => a.p - b.p);
  const warnings: NdWarning[] = W.map((w) => ({ kind: KIND_OF.get(w.element) as Nd30Kind, ...w }));
  return { found: Array.from(new Set(found)), warnings, bodyParagraphs: body.length, ...(notes.length ? { notes } : {}) };
}
