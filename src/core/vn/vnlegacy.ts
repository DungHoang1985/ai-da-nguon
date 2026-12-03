/** Đổi chữ tiếng Việt bảng mã cũ (TCVN3/ABC, VNI Windows) sang Unicode dựng sẵn — hàm thuần, không phụ thuộc Office
 *  (kiểm thử ở test/unit/vnlegacy.test.ts).
 *
 *  Văn bản gõ bằng phông cũ được Office.js trả về dưới dạng ký tự Windows-1252 / Latin-1 (mỗi byte của bảng mã cũ thành
 *  ký tự U+00xx cùng số), ví dụ TCVN3 "ViÖt Nam", VNI "Vieät Nam". Ký tự U+F0xx (ký hiệu phông Symbol / Wingdings: ✓, ☐)
 *  giữ NGUYÊN — đổi về U+00xx là biến ký hiệu thành chữ (soát mã 2/12/2026).
 *
 *  Nguồn bảng (tra 02/12/2026, không đoán):
 *  - TCVN3: TCVN 5712:1993 bộ VN3 (VSCII-3) — bảng mã VSCII trên Wikipedia "VSCII": 0xA1–0xAE là Ă Â Ê Ô Ơ Ư Đ ă â ê ô ơ ư đ,
 *    0xB5–0xFE là 60 nguyên âm thường có dấu thanh. VN3 KHÔNG có mã cho chữ HOA có dấu thanh (các ô 0xBA, 0xBF, 0xC0–0xC5,
 *    0xCD, 0xD9–0xDB, 0xE0, 0xF0, 0xFF là chữ hoa của bộ VN1, không thuộc VN3) → các ô đó giữ nguyên, không đổi.
 *    Phông "H" (.VnTimeH…) dùng chính mã chữ thường để hiện chữ HOA.
 *  - VNI Windows: bảng "VNI" cột VNI Hex ở vietunicode.sourceforge.net/charset/ — nguyên âm gốc ASCII + một byte dấu;
 *    ơ ư đ, i có dấu và ỵ là MỘT byte (ơ = ô 0xF4, ư = ö 0xF6, đ = ñ 0xF1, ỵ = î 0xEE, ỉ = æ 0xE6, ĩ = ó 0xF3, ị = ò 0xF2).
 *    Byte dấu chữ thường đi với nguyên âm thường, chữ hoa đi với nguyên âm hoa; ở đây chấp nhận cả hai (chữ hoa/thường theo nguyên âm gốc).
 *    Một số phông/bộ gõ VNI cũ ghi ỵ là "y" + dấu nặng (yï): cách giải chung đã cho ra ỵ. */

export type LegacyEncoding = "tcvn3" | "vni";

// ---------- nhận phông ----------

/** Phông TCVN3 (ABC) có tên bắt đầu ".Vn" (.VnTime, .VnTimeH, .VnArial, .VnCentury Schoolbook…); phông VNI bắt đầu "VNI-" hoặc "VNI "
 *  (VNI-Times, VNI-Helve, VNI-Univer…). Còn lại null. */
export function legacyFontEncoding(fontName: string): LegacyEncoding | null {
  const n = (fontName || "").trim();
  if (/^\.vn[a-z]/i.test(n)) return "tcvn3";
  if (/^vni[- ][a-z]/i.test(n)) return "vni";
  return null;
}

/** Phông TCVN3 chữ hoa: tên kết thúc bằng "H" HOA (.VnTimeH, .VnArialH, .VnBlackH). Các phông này dùng mã chữ thường có dấu để hiện chữ HOA. */
export function isUpperVariantFont(fontName: string): boolean {
  const n = (fontName || "").trim();
  return legacyFontEncoding(n) === "tcvn3" && n[n.length - 1] === "H";
}

// ---------- TCVN3 ----------

/** Bảng TCVN3 (VN3): mã byte → Unicode. Ghi theo số byte để không lẫn ký tự nhìn giống nhau. */
const TCVN3_CODES: [number, string][] = [
  [0xa1, "Ă"], [0xa2, "Â"], [0xa3, "Ê"], [0xa4, "Ô"], [0xa5, "Ơ"], [0xa6, "Ư"], [0xa7, "Đ"],
  [0xa8, "ă"], [0xa9, "â"], [0xaa, "ê"], [0xab, "ô"], [0xac, "ơ"], [0xad, "ư"], [0xae, "đ"],
  // a: huyền, hỏi, ngã, sắc, nặng
  [0xb5, "à"], [0xb6, "ả"], [0xb7, "ã"], [0xb8, "á"], [0xb9, "ạ"],
  // ă
  [0xbb, "ằ"], [0xbc, "ẳ"], [0xbd, "ẵ"], [0xbe, "ắ"], [0xc6, "ặ"],
  // â
  [0xc7, "ầ"], [0xc8, "ẩ"], [0xc9, "ẫ"], [0xca, "ấ"], [0xcb, "ậ"],
  // e
  [0xcc, "è"], [0xce, "ẻ"], [0xcf, "ẽ"], [0xd0, "é"], [0xd1, "ẹ"],
  // ê
  [0xd2, "ề"], [0xd3, "ể"], [0xd4, "ễ"], [0xd5, "ế"], [0xd6, "ệ"],
  // i
  [0xd7, "ì"], [0xd8, "ỉ"], [0xdc, "ĩ"], [0xdd, "í"], [0xde, "ị"],
  // o
  [0xdf, "ò"], [0xe1, "ỏ"], [0xe2, "õ"], [0xe3, "ó"], [0xe4, "ọ"],
  // ô
  [0xe5, "ồ"], [0xe6, "ổ"], [0xe7, "ỗ"], [0xe8, "ố"], [0xe9, "ộ"],
  // ơ
  [0xea, "ờ"], [0xeb, "ở"], [0xec, "ỡ"], [0xed, "ớ"], [0xee, "ợ"],
  // u
  [0xef, "ù"], [0xf1, "ủ"], [0xf2, "ũ"], [0xf3, "ú"], [0xf4, "ụ"],
  // ư
  [0xf5, "ừ"], [0xf6, "ử"], [0xf7, "ữ"], [0xf8, "ứ"], [0xf9, "ự"],
  // y
  [0xfa, "ỳ"], [0xfb, "ỷ"], [0xfc, "ỹ"], [0xfd, "ý"], [0xfe, "ỵ"],
];

const TCVN3_MAP: { [c: string]: string } = {};
for (const [b, u] of TCVN3_CODES) TCVN3_MAP[String.fromCharCode(b)] = u;

/** TCVN3 (ABC) → Unicode dựng sẵn. upperVariant = true (phông .VnTimeH…): đổi xong viết HOA cả chuỗi
 *  (phông H hiện mọi chữ thành chữ hoa, kể cả chữ ASCII). Ký tự không có trong bảng giữ nguyên. */
export function tcvn3ToUnicode(s: string, upperVariant = false): string {
  let out = "";
  for (const c of s) out += TCVN3_MAP[c] ?? c;
  return upperVariant ? out.toLocaleUpperCase("vi") : out;
}

// ---------- VNI ----------

/** Ký tự VNI một byte: ơ ư đ, i có dấu, ỵ (thường và hoa) */
const VNI_SINGLE: { [c: string]: string } = {
  "ô": "ơ", "Ô": "Ơ", // ô Ô
  "ö": "ư", "Ö": "Ư", // ö Ö
  "ñ": "đ", "Ñ": "Đ", // ñ Ñ
  "ì": "ì", "Ì": "Ì", // ì Ì
  "í": "í", "Í": "Í", // í Í
  "æ": "ỉ", "Æ": "Ỉ", // æ Æ
  "ó": "ĩ", "Ó": "Ĩ", // ó Ó
  "ò": "ị", "Ò": "Ị", // ò Ò
  "î": "ỵ", "Î": "Ỵ", // î Î
};

type MarkKind = "tone" | "circ" | "breve";
/** Byte dấu VNI (dạng thường; dạng hoa = toUpperCase): loại dấu + dấu thanh tổ hợp */
const VNI_MARKS: { [c: string]: { kind: MarkKind; tone: string } } = {};
const addMarks = (kind: MarkKind, list: [string, string][]) => {
  for (const [c, tone] of list) {
    VNI_MARKS[c] = { kind, tone };
    VNI_MARKS[c.toUpperCase()] = { kind, tone };
  }
};
// chỉ dấu thanh: ø huyền, ù sắc, û hỏi, õ ngã, ï nặng
addMarks("tone", [["ø", "̀"], ["ù", "́"], ["û", "̉"], ["õ", "̃"], ["ï", "̣"]]);
// mũ (â ê ô) + thanh: â không thanh, á sắc, à huyền, å hỏi, ã ngã, ä nặng
addMarks("circ", [["â", ""], ["á", "́"], ["à", "̀"], ["å", "̉"], ["ã", "̃"], ["ä", "̣"]]);
// trăng (ă) + thanh: ê không thanh, é sắc, è huyền, ú hỏi, ü ngã, ë nặng
addMarks("breve", [["ê", ""], ["é", "́"], ["è", "̀"], ["ú", "̉"], ["ü", "̃"], ["ë", "̣"]]);

/** Nguyên âm gốc nhận được từng loại dấu (so dạng thường) */
const MARK_BASES: { [k in MarkKind]: string } = { tone: "aeiouyơư", circ: "aeo", breve: "a" };
const VOWEL_MOD: { [k in MarkKind]: string } = { tone: "", circ: "̂", breve: "̆" };

/** VNI Windows → Unicode dựng sẵn. Byte dấu chỉ được ghép khi đứng ngay sau nguyên âm hợp lệ; đứng lẻ thì giữ nguyên. */
export function vniToUnicode(s: string): string {
  const src = Array.from(s);
  let out = "";
  for (let i = 0; i < src.length; i++) {
    const c = src[i];
    const base = VNI_SINGLE[c] ?? c;
    const mark = VNI_MARKS[src[i + 1]];
    // i có dấu là một byte nên chỉ "i" trơn nhận dấu ghép (phòng văn bản lai); ơ ư nhận dấu thanh
    if (mark && MARK_BASES[mark.kind].includes(base.toLowerCase())) {
      out += (base + VOWEL_MOD[mark.kind] + mark.tone).normalize("NFC");
      i++;
      continue;
    }
    out += base;
  }
  return out;
}

/** Chữ đã có ký tự tiếng Việt Unicode đặc trưng thì KHÔNG phải chữ bảng mã cũ (TCVN3 / VNI không sinh ra các ký tự này) */
export function looksUnicodeVietnamese(s: string): boolean {
  return VN_UNICODE_RE.test(s);
}

/** Đổi sang Unicode. Chữ đã là Unicode tiếng Việt thì trả nguyên — kể cả khi người gọi nêu rõ bảng mã hoặc phông là .VnTime
 *  (soát mã 2/12/2026: `encoding=tcvn3` trên cả văn bản lẫn Unicode làm "Cộng hòa" thành "Cộng hũa"). */
export function legacyToUnicode(s: string, enc: LegacyEncoding, upperVariant = false): string {
  if (looksUnicodeVietnamese(s)) return s;
  if (enc === "tcvn3") return tcvn3ToUnicode(s, upperVariant);
  const r = vniToUnicode(s);
  return upperVariant ? r.toLocaleUpperCase("vi") : r;
}

// ---------- đoán bảng mã ----------

/** Chữ tiếng Việt Unicode đặc trưng (ă đ ĩ ũ ơ ư và khối U+1EA0–U+1EF9): có là văn bản Unicode, không đoán nữa */
const VN_UNICODE_RE = /[ĂăĐđĨĩŨũƠơƯưẠ-ỹ]/;

/** Mọi ký tự là ASCII hoặc chữ cái tiếng Việt Unicode (kể cả các chữ có sẵn trong Latin-1 như á, ú, ô) */
const VN_PLAIN_RE = /^[\x20-\x7E\t\n\r\u00A0àáâãèéêìíòóôõùúýÀÁÂÃÈÉÊÌÍÒÓÔÕÙÚÝĂăĐđĨĩŨũƠơƯưẠ-ỹ“”‘’–—…]*$/;

/** Chữ trông như tiếng Việt Unicode bình thường (chỉ gồm ASCII và chữ cái tiếng Việt). "Ghi chú" không có ký tự riêng của Unicode
 *  (ú có cả trong TCVN3) nên `looksUnicodeVietnamese` không nhận ra; chữ TCVN3 thật hầu như luôn có ký hiệu ngoài tập này (¸ µ © ¬ …). */
export function plainUnicodeVietnamese(s: string): boolean {
  return VN_PLAIN_RE.test(s);
}

/** Bảng mã cũ cho một ô / đoạn khi chuyển mã. Chạy thật 3/12/2026: model truyền encoding "tcvn3" cho cả vùng có hàng tiêu đề Unicode
 *  → "Ghi chú" thành "Ghi chỳ". Bảng mã người gọi nêu chỉ áp cho chữ có dấu hiệu mã cũ: phông cũ, đoán theo chữ, hoặc có ký tự
 *  ngoài tập chữ tiếng Việt Unicode. */
export function resolveLegacyEncoding(explicit: string | undefined, font: string, text: string): LegacyEncoding | null {
  const ex: LegacyEncoding | null = explicit === "tcvn3" || explicit === "vni" ? explicit : null;
  const byFont = legacyFontEncoding(font);
  if (byFont) return ex || byFont;
  const guess = guessLegacy(text);
  if (guess) return ex || guess;
  if (ex && !plainUnicodeVietnamese(text)) return ex;
  return null;
}

/** Ký hiệu TCVN3 hiếm gặp trong chữ Tây khi nằm giữa từ: ¡¢£¤¥¦§ ¨©ª«¬­® µ¶·¸¹ »¼½¾ */
const T3_SYMBOLS = "¡¢£¤¥¦§¨©ª«¬­®µ¶·¸¹»¼½¾";
/** Mã TCVN3 chữ thường có dấu rơi vào chữ HOA Latin-1 (Æ Ç…Þ): đứng ngay sau chữ thường là dấu hiệu mạnh ("ViÖt", "nghÜa") */
const T3_UPPER_LOOKING = "ÆÇÈÉÊËÌÎÏÐÑÒÓÔÕÖ×ØÜÝÞ";

const isAsciiLetter = (c: string | undefined): boolean => !!c && /^[A-Za-z]$/.test(c);
const isAsciiLower = (c: string | undefined): boolean => !!c && c >= "a" && c <= "z";
/** Ký tự có thể là một phần chữ trong văn bản TCVN3: chữ ASCII hoặc mã 0xA1–0xFE */
const isT3Letterish = (c: string | undefined): boolean => isAsciiLetter(c) || (!!c && c >= "¡" && c <= "þ");

/** Điểm TCVN3 của một từ: 2 = dấu hiệu mạnh, 1 = yếu, 0 = không có */
function tcvn3WordScore(w: string[]): number {
  let best = 0;
  for (let i = 0; i < w.length; i++) {
    const c = w[i];
    const p = w[i - 1];
    const n = w[i + 1];
    let sc = 0;
    if (c === "®" || c === "§") {
      // đ / Đ luôn đứng đầu âm tiết: phải có chữ theo sau ("®Êt"); "Word®" không tính
      if (isT3Letterish(n) && !isT3Letterish(p)) sc = 2;
    } else if (T3_SYMBOLS.includes(c)) {
      const pl = isT3Letterish(p);
      const nl = isT3Letterish(n);
      // "col·lecció" (tiếng Catalan) không tính
      if (c === "·" && (p === "l" || p === "L") && (n === "l" || n === "L")) sc = 0;
      else if (pl && nl) sc = 2; // giữa từ: "c«ng", "H¹nh", "tr­êng"
      else if (pl) sc = 1; // cuối từ: "x·", "lµ" (cũng có thể là "Product¹")
    } else if (T3_UPPER_LOOKING.includes(c)) {
      if (isAsciiLower(p) && (c !== "×" || isT3Letterish(n))) sc = 2;
    }
    if (sc > best) best = sc;
  }
  return best;
}

/** Điểm VNI của một từ */
function vniWordScore(w: string[]): number {
  let best = 0;
  for (let i = 0; i < w.length; i++) {
    const c = w[i];
    const p = w[i - 1];
    const n = w[i + 1];
    let sc = 0;
    const lc = c.toLowerCase();
    const mark = VNI_MARKS[c];
    if (mark && p) {
      const pb = (VNI_SINGLE[p] ?? p).toLowerCase();
      if (MARK_BASES[mark.kind].includes(pb) && pb !== "i") {
        if (mark.kind === "tone") {
          // ø õ sau nguyên âm hầu như không có trong chữ Tây; ơ/ư + dấu ("ôø", "öù") cũng vậy. ù û ï: "où", "goût", "naïve" → yếu
          sc = "øõ".includes(lc) || pb === "ơ" || pb === "ư" ? 2 : 1;
        } else if (mark.kind === "circ") {
          // "oà", "oá", "oã" có trong chữ Việt Unicode kiểu cũ (hoà, hoá, hoãn) → yếu; â ä å → mạnh
          sc = "âäå".includes(lc) || pb !== "o" ? 2 : 1;
        } else {
          // ă: "aê" mạnh; "aé" (aérien), "aú" (baú), "aë" (Israël)… yếu
          sc = lc === "ê" ? 2 : 1;
        }
      }
    } else if ((c === "ñ" || c === "Ñ") && !isAsciiLetter(p) && n && /^[aeiouyAEIOUY]$/.test(n)) {
      sc = 2; // "ñaõ", "Ñoäc": đ đầu từ (tiếng Tây Ban Nha gần như không có ñ đầu từ)
    } else if ((c === "ö" && n === "ô") || (c === "Ö" && n === "Ô")) {
      sc = 2; // "öô" = ươ
    }
    if (sc > best) best = sc;
  }
  return best;
}

/** Đoán bảng mã cũ theo chữ khi không biết phông. Ưu tiên KHÔNG báo nhầm:
 *  - có chữ tiếng Việt Unicode đặc trưng → null;
 *  - mỗi bảng mã tính điểm theo từ (mạnh 2, yếu 1); chỉ nhận khi có ít nhất một từ dấu hiệu mạnh, tổng điểm ≥ 2
 *    và tổng điểm ≥ 15% số từ; hai bảng cùng đạt thì lấy bảng điểm cao hơn, bằng nhau → null. */
export function guessLegacy(s: string): LegacyEncoding | null {
  if (!s || VN_UNICODE_RE.test(s)) return null;
  const words = s.split(/\s+/).filter((w) => /[A-Za-z¡-þ]/.test(w));
  if (!words.length) return null;
  const tally = (f: (w: string[]) => number) => {
    let score = 0;
    let strong = 0;
    for (const w of words) {
      const v = f(Array.from(w));
      score += v;
      if (v >= 2) strong++;
    }
    return strong >= 1 && score >= 2 && score / words.length >= 0.15 ? score : 0;
  };
  const t = tally(tcvn3WordScore);
  const v = tally(vniWordScore);
  if (t > v) return "tcvn3";
  if (v > t) return "vni";
  return null;
}

/** Phông Unicode đặt cho ô Excel vừa chuyển mã (Chạy thật 2/12/2026: luôn đặt Times New Roman làm bảng lẫn hai phông khi in):
 *  phông gặp nhiều nhất trong các ô của vùng không dùng phông TCVN3/VNI; không có thì phông của kiểu Normal của sổ; phông đó cũng là
 *  phông cũ (sổ soạn từ thời .VnTime) hoặc không biết thì Times New Roman. */
export function unicodeFontFor(fonts: string[], normal = ""): string {
  const count = new Map<string, number>();
  for (const f of fonts) {
    const n = (f || "").trim();
    if (n && !legacyFontEncoding(n)) count.set(n, (count.get(n) || 0) + 1);
  }
  let best = "";
  let most = 0;
  for (const [n, k] of count) if (k > most) [best, most] = [n, k];
  if (best) return best;
  const nm = (normal || "").trim();
  return nm && !legacyFontEncoding(nm) ? nm : "Times New Roman";
}
