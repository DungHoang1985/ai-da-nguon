/**
 * Soát chính tả tiếng Việt theo luật âm tiết (phụ âm đầu + vần + thanh), không dùng từ điển ngoài.
 * Hàm thuần, không phụ thuộc Office.
 *
 * Nguyên tắc: ƯU TIÊN KHÔNG BÁO NHẦM. Chỉ báo "invalid" khi âm tiết chắc chắn không viết được như vậy trong tiếng Việt;
 * từ nước ngoài, tên riêng, viết tắt, địa chỉ web được bỏ qua. Gợi ý sửa chỉ khi chỉ có một cách sửa (nghành → ngành).
 */

export interface SpellIssue {
  /** Vị trí ký tự đầu trong chuỗi gốc */
  index: number;
  length: number;
  word: string;
  kind: "invalid" | "common" | "foreign";
  reason: string;
  suggest?: string;
}

// ───────────────────────── Bảng chữ cái, thanh, vần ─────────────────────────

const VN_LETTERS = new Set("aăâbcdđeêghiklmnoôơpqrstuưvxy");
const VOWELS = new Set("aăâeêioôơuưy");
const FOREIGN_LETTERS = new Set("fjwz");
/** Dấu thanh (dạng tách NFD): huyền, sắc, hỏi, ngã, nặng */
const TONE_MARKS: Record<string, number> = { "̀": 1, "́": 2, "̉": 3, "̃": 4, "̣": 5 };
/** Dấu tạo chữ cái (giữ lại khi bỏ thanh): mũ (â ê ô), trăng (ă), móc (ơ ư) */
const QUALITY_MARKS = new Set(["̂", "̆", "̛"]);

/** Vần hợp lệ (không thanh). Gồm cả vần có âm đệm o/u và vài vần vay mượn đã Việt hóa (xoong, soóc). */
const RHYMES = new Set(
  (
    "a ai ao au ay ac ach am an ang anh ap at " +
    "ăc ăm ăn ăng ăp ăt " +
    "âc âm ân âng âp ât âu ây " +
    "e ec em en eng eo ep et " +
    "ê êch êm ên ênh êp êt êu " +
    "i ia ich im in inh ip it iu iêc iêm iên iêng iêp iêt iêu " +
    "y yêm yên yêng yêt yêu " +
    "o oc oi om on ong op ot oong ooc " +
    "ô ôc ôi ôm ôn ông ôp ôt " +
    "ơ ơi ơm ơn ơp ơt " +
    "u ua uc ui um un ung up ut uôc uôi uôm uôn uông uôt " +
    "ư ưa ưc ưi ưm ưn ưng ưt ưu ươc ươi ươm ươn ương ươp ươt ươu " +
    "oa oac oach oai oam oan oang oanh oao oap oat oay oăc oăm oăn oăng oăt " +
    "oe oen oeo oet " +
    "uê uênh uêch uân uât uâng uây " +
    "uy uya uyên uyêt uynh uych uyt uyu uơ"
  ).split(" ")
);
/** Phụ âm đầu nhiều chữ, xét từ dài tới ngắn */
const MULTI_ONSETS = ["ngh", "ng", "nh", "ch", "gh", "kh", "ph", "th", "tr"];
const SINGLE_ONSETS = new Set("bcdđghklmnpqrstvx");
/** Âm cuối hợp lệ */
const CODAS = ["ch", "ng", "nh", "c", "m", "n", "p", "t", "i", "y", "o", "u"];
const FRONT = new Set(["i", "e", "ê", "y"]);

/** Mã lỗi nội bộ: "shape" = không có hình dạng âm tiết Việt (từ nước ngoài, viết tắt); "rule" = đúng hình dạng nhưng sai luật chính tả */
type FailCode = "letters" | "foreign" | "marks" | "shape" | "rhyme" | "rule" | "stop";

interface Analysis {
  ok: boolean;
  reason?: string;
  code?: FailCode;
  /** Gợi ý sửa (chữ thường, đã NFC) khi chắc chắn */
  suggest?: string;
}

interface Decomposed {
  /** Âm tiết chữ thường, đã bỏ thanh (NFC) */
  base: string;
  tone: number;
  /** Có dấu tiếng Việt (thanh hoặc ă â đ ê ô ơ ư) */
  marked: boolean;
}

/** Tách thanh khỏi âm tiết; null kèm lý do nếu dấu không thuộc tiếng Việt */
function decompose(word: string): Decomposed | { error: string; code: FailCode } {
  const nfd = word.normalize("NFC").toLowerCase().normalize("NFD");
  let tone = 0;
  let toneCount = 0;
  let out = "";
  let prev = "";
  for (const ch of nfd) {
    if (ch in TONE_MARKS) {
      toneCount++;
      tone = TONE_MARKS[ch];
      if (!VOWELS.has(prev.normalize("NFC")) && !"aeiouy".includes(prev)) return { error: "Dấu thanh không đặt trên nguyên âm", code: "marks" };
      continue;
    }
    if (/\p{M}/u.test(ch) && !QUALITY_MARKS.has(ch)) return { error: "Có dấu không thuộc tiếng Việt", code: "letters" };
    out += ch;
    if (!/\p{M}/u.test(ch)) prev = ch;
    else prev = (prev + ch).normalize("NFC");
  }
  if (toneCount > 1) return { error: "Có hơn một dấu thanh", code: "marks" };
  const base = out.normalize("NFC");
  return { base, tone, marked: tone > 0 || /[ăâđêôơư]/.test(base) };
}

/** Đuôi vần (âm cuối) */
function codaOf(rhyme: string): string {
  for (const c of CODAS) if (rhyme.endsWith(c) && rhyme.length > c.length) return c;
  return "";
}

/** Xét vần sau khi đã tách phụ âm đầu. onset có thể rỗng. */
function checkRhyme(onset: string, rhyme: string, tone: number): Analysis {
  if (!rhyme) return { ok: false, code: "shape", reason: "Thiếu vần" };
  if (!VOWELS.has(rhyme[0])) return { ok: false, code: "shape", reason: "Phụ âm đầu không có trong tiếng Việt" };
  if (!RHYMES.has(rhyme)) {
    // Vần có đuôi phụ âm lạ (k, l, s, x, d…) hoặc chuỗi nguyên âm lạ: không phải hình dạng âm tiết Việt
    const tail = /[^aăâeêioôơuưy]+$/.exec(rhyme)?.[0] || "";
    if (tail && !["c", "ch", "m", "n", "ng", "nh", "p", "t"].includes(tail)) return { ok: false, code: "shape", reason: "Âm cuối không có trong tiếng Việt" };
    if (/[^aăâeêioôơuưy]/.test(rhyme.slice(0, rhyme.length - tail.length))) return { ok: false, code: "shape", reason: "Vần không có trong tiếng Việt" };
    return { ok: false, code: "rhyme", reason: `Vần "${rhyme}" không có trong tiếng Việt` };
  }
  const coda = codaOf(rhyme);
  if (["c", "ch", "p", "t"].includes(coda) && tone !== 2 && tone !== 5)
    return { ok: false, code: "stop", reason: "Vần tận cùng c, ch, p, t chỉ mang dấu sắc hoặc nặng" };
  const f = rhyme[0];
  if (!onset) {
    if (rhyme.startsWith("iê")) return { ok: false, code: "rule", reason: "Âm tiết không có phụ âm đầu viết yê, không viết iê", suggest: "y" + rhyme.slice(1) };
  } else if (rhyme.startsWith("yê")) return { ok: false, code: "rule", reason: "Sau phụ âm đầu viết iê, không viết yê", suggest: onset + "i" + rhyme.slice(1) };
  if (rhyme === "uơ" && onset !== "h" && onset !== "th") return { ok: false, code: "rhyme", reason: "Vần uơ chỉ có trong thuở, huơ, quơ" };
  switch (onset) {
    case "k":
      if (!FRONT.has(f)) return { ok: false, code: "rule", reason: "k chỉ đứng trước i, e, ê, y", suggest: "c" + rhyme };
      break;
    case "c":
      if (FRONT.has(f)) return { ok: false, code: "rule", reason: "c không đứng trước i, e, ê, y (viết k)", suggest: "k" + rhyme };
      if (/^(oa|oă|oe|uy|uê|uâ)/.test(rhyme)) return { ok: false, code: "rule", reason: "c không đi với âm đệm (viết qu)" };
      break;
    case "g":
      if (f === "e" || f === "ê") return { ok: false, code: "rule", reason: "g không đứng trước e, ê (viết gh)", suggest: "gh" + rhyme };
      if (f === "y") return { ok: false, code: "rule", reason: "g không đứng trước y" };
      break;
    case "gh":
      if (!FRONT.has(f) || f === "y") return { ok: false, code: "rule", reason: "gh chỉ đứng trước i, e, ê" };
      break;
    case "ngh":
      if (!FRONT.has(f) || f === "y") return { ok: false, code: "rule", reason: "ngh chỉ đứng trước i, e, ê", suggest: "ng" + rhyme };
      break;
    case "ng":
      if (f === "y") return { ok: false, code: "rule", reason: "ng không đứng trước y" };
      if (FRONT.has(f)) return { ok: false, code: "rule", reason: "ng không đứng trước i, e, ê (viết ngh)", suggest: "ngh" + rhyme };
      break;
  }
  return { ok: true };
}

/** Phân tích một âm tiết (đã bỏ thanh, chữ thường). */
function analyzeBase(base: string, tone: number): Analysis {
  for (const ch of base) {
    if (FOREIGN_LETTERS.has(ch)) return { ok: false, code: "foreign", reason: "Có chữ cái không thuộc tiếng Việt (f, j, w, z)" };
    if (!VN_LETTERS.has(ch)) return { ok: false, code: "letters", reason: "Có ký tự không thuộc chữ cái tiếng Việt" };
  }
  if (![...base].some((c) => VOWELS.has(c))) return { ok: false, code: "shape", reason: "Không có nguyên âm" };
  // q luôn đi với u: qu + vần (âm đệm u gộp vào chữ u)
  if (base[0] === "q") {
    if (base[1] !== "u") return { ok: false, code: "rule", reason: "q luôn đi với u" };
    const rest = base.slice(2);
    if (!rest) return { ok: false, code: "rule", reason: "Sau qu phải có vần" };
    // "quo…" không dấu có thể là "quô…" (quoc = quốc) trong văn bản không dấu: mã "rhyme" để bộ soát bỏ qua khi không dấu
    if (/^[uưo]/.test(rest)) return { ok: false, code: rest[0] === "o" ? "rhyme" : "rule", reason: `Không viết "qu${rest[0]}"` };
    const a = checkRhyme("", rest, tone);
    if (a.ok || (a.code === "rule" && rest.startsWith("yê"))) return { ok: true };
    const b = checkRhyme("", "u" + rest, tone);
    if (b.ok) return { ok: true };
    const bad = a.code === "stop" ? a : b.code === "stop" ? b : a;
    return { ok: false, code: bad.code, reason: bad.reason }; // không gợi ý: phần vần đã tách khỏi qu
  }
  // gi: phụ âm đầu "gi" (giá, giữa, giường); i của vần gộp vào gi (gì, gìn, giếng)
  if (base.startsWith("gi")) {
    const rest = base.slice(2);
    if (rest) {
      const a = checkRhyme("gi", rest, tone);
      if (a.ok) return a;
    }
    const b = checkRhyme("gi", "i" + rest, tone);
    if (b.ok) return b;
    return rest ? checkRhyme("gi", rest, tone) : b;
  }
  let onset = "";
  for (const m of MULTI_ONSETS) {
    if (base.startsWith(m)) {
      onset = m;
      break;
    }
  }
  if (!onset && SINGLE_ONSETS.has(base[0])) onset = base[0];
  return checkRhyme(onset, base.slice(onset.length), tone);
}

/** Phân tích đầy đủ (có mã lỗi, gợi ý) — dùng nội bộ */
function analyze(word: string): Analysis & { marked: boolean } {
  const d = decompose(word);
  if ("error" in d) return { ok: false, reason: d.error, code: d.code, marked: true };
  const a = analyzeBase(d.base, d.tone);
  return { ...a, marked: d.marked };
}

/**
 * Xét một âm tiết tiếng Việt (viết hoa hay thường đều được; chấp nhận kiểu bỏ dấu cũ và mới: hoà/hòa, thuý/thúy; quí/quý, kĩ/kỹ).
 * Trả ok = false kèm lý do ngắn bằng tiếng Việt nếu âm tiết sai luật.
 */
export function checkSyllable(word: string): { ok: boolean; reason?: string } {
  if (!word) return { ok: false, reason: "Rỗng" };
  const a = analyze(word);
  return a.ok ? { ok: true } : { ok: false, reason: a.reason };
}

// ───────────────────────── Lỗi cụm từ hay gặp ─────────────────────────

/** Một lỗi cụm từ: wrong luôn sai trong mọi ngữ cảnh (trừ các ngữ cảnh loại trừ khai báo ở unlessPrev / unlessNext) */
export interface CommonError {
  wrong: string;
  right: string;
  /** Không báo nếu từ đứng ngay trước là một trong các từ này */
  unlessPrev?: string[];
  /** Không báo nếu từ đứng ngay sau là một trong các từ này */
  unlessNext?: string[];
}

/**
 * Cặp lỗi hay gặp, CHẮC CHẮN sai. Không đưa các cặp còn tranh cãi (tham quan/thăm quan, dành/giành, yếu điểm,
 * chín muồi/chín mùi, xao nhãng/sao nhãng, đường sá/đường xá, tựu trung/tựu chung, chia sẻ/chia xẻ…),
 * cũng không đưa cặp dễ trùng một cụm đúng khi ghép với từ bên cạnh (khả năng xuất khẩu ≠ "năng xuất";
 * hồ sơ xuất trình ≠ "sơ xuất"; khoản lãi xuất hiện ≠ "lãi xuất").
 */
export const COMMON_ERRORS: CommonError[] = [
  { wrong: "chuẩn đoán", right: "chẩn đoán" },
  { wrong: "sát nhập", right: "sáp nhập", unlessPrev: ["giám", "kiểm", "khảo", "quan", "thanh"], unlessNext: ["khẩu", "cảnh", "học", "ngũ", "môn", "kho", "liệu", "viện"] },
  { wrong: "xát nhập", right: "sáp nhập" },
  { wrong: "sáng lạng", right: "xán lạn" },
  { wrong: "suất sắc", right: "xuất sắc" },
  { wrong: "nổ lực", right: "nỗ lực", unlessNext: ["lượng"] },
  { wrong: "chau dồi", right: "trau dồi" },
  { wrong: "giữ liệu", right: "dữ liệu" },
  { wrong: "xử dụng", right: "sử dụng" },
  { wrong: "sữ dụng", right: "sử dụng" },
  { wrong: "bổ xung", right: "bổ sung", unlessNext: ["quanh"] },
  { wrong: "xơ xuất", right: "sơ suất" },
  { wrong: "kiệt suất", right: "kiệt xuất" },
  { wrong: "đột suất", right: "đột xuất" },
  { wrong: "sản suất", right: "sản xuất" },
  { wrong: "suất xứ", right: "xuất xứ" },
  { wrong: "suất khẩu", right: "xuất khẩu", unlessPrev: ["thuế", "tỷ", "tỉ"] },
  { wrong: "dãi bày", right: "giãi bày" },
  { wrong: "cọ sát", right: "cọ xát" },
  { wrong: "chưng cầu", right: "trưng cầu" },
  { wrong: "chưng bày", right: "trưng bày" },
  { wrong: "chanh chấp", right: "tranh chấp" },
  { wrong: "chường hợp", right: "trường hợp" },
  { wrong: "chiển khai", right: "triển khai" },
  { wrong: "chính sác", right: "chính xác" },
  { wrong: "sác định", right: "xác định" },
  { wrong: "sác nhận", right: "xác nhận" },
  { wrong: "sây dựng", right: "xây dựng" },
  { wrong: "sửa chửa", right: "sửa chữa" },
  { wrong: "chỉnh chu", right: "chỉn chu" },
  { wrong: "vô hình chung", right: "vô hình trung" },
  { wrong: "trân thành", right: "chân thành" },
  { wrong: "chân trọng", right: "trân trọng" },
  { wrong: "hổ trợ", right: "hỗ trợ" },
  { wrong: "hỗ chợ", right: "hỗ trợ" },
  { wrong: "chải nghiệm", right: "trải nghiệm" },
  { wrong: "sẳn sàng", right: "sẵn sàng" },
  { wrong: "dể dàng", right: "dễ dàng" },
  { wrong: "nghỉa vụ", right: "nghĩa vụ" },
  { wrong: "đầy đũ", right: "đầy đủ" },
  { wrong: "dữ gìn", right: "giữ gìn" },
  { wrong: "chặt chẻ", right: "chặt chẽ" },
  { wrong: "rỏ ràng", right: "rõ ràng" },
  { wrong: "nghiêm ngặc", right: "nghiêm ngặt" },
  { wrong: "trấn chỉnh", right: "chấn chỉnh" },
  { wrong: "chật tự", right: "trật tự" },
  { wrong: "sử lý", right: "xử lý", unlessPrev: ["lịch", "tiền", "dã", "quốc", "chính"] },
  { wrong: "sử phạt", right: "xử phạt" },
  { wrong: "xét sử", right: "xét xử" },
  { wrong: "xơ thẩm", right: "sơ thẩm" },
  { wrong: "thẫm quyền", right: "thẩm quyền" },
  { wrong: "xem sét", right: "xem xét" },
  { wrong: "kiểm xoát", right: "kiểm soát" },
  { wrong: "sáng xuốt", right: "sáng suốt" },
  { wrong: "xuôn sẻ", right: "suôn sẻ" },
  { wrong: "sắp sếp", right: "sắp xếp" },
  { wrong: "xắp xếp", right: "sắp xếp" },
  { wrong: "sứng đáng", right: "xứng đáng" },
  { wrong: "giở dang", right: "dở dang" },
  { wrong: "chọn vẹn", right: "trọn vẹn" },
  { wrong: "lựa trọn", right: "lựa chọn" },
  { wrong: "trương trình", right: "chương trình" },
  { wrong: "hoàn chĩnh", right: "hoàn chỉnh" },
  { wrong: "chực tiếp", right: "trực tiếp" },
  { wrong: "dán tiếp", right: "gián tiếp" },
  { wrong: "sâm phạm", right: "xâm phạm" },
  { wrong: "sâm hại", right: "xâm hại" },
  { wrong: "súi giục", right: "xúi giục" },
  { wrong: "chia sẽ", right: "chia sẻ" },
  { wrong: "chình bày", right: "trình bày" },
  { wrong: "chuẫn bị", right: "chuẩn bị" },
  { wrong: "tiêu chuẫn", right: "tiêu chuẩn" },
  { wrong: "nghĩ ngơi", right: "nghỉ ngơi" },
  { wrong: "suy nghỉ", right: "suy nghĩ" },
  { wrong: "lẩn lộn", right: "lẫn lộn" },
  { wrong: "nhầm lẩn", right: "nhầm lẫn" },
  { wrong: "mảnh liệt", right: "mãnh liệt" },
  { wrong: "sung đột", right: "xung đột" },
];

// ───────────────────────── Soát cả đoạn văn ─────────────────────────

/** Khóa so khớp của một âm tiết: chữ thường bỏ thanh + số thanh (hòa / hoà cùng khóa "hoa1") */
function syllableKey(word: string): string {
  const d = decompose(word);
  return "error" in d ? word.normalize("NFC").toLowerCase() : d.base + d.tone;
}

interface CompiledError {
  keys: string[];
  entry: CommonError;
  prev: Set<string>;
  next: Set<string>;
}
let compiled: Map<string, CompiledError[]> | null = null;
function compiledErrors(): Map<string, CompiledError[]> {
  if (compiled) return compiled;
  compiled = new Map();
  for (const e of COMMON_ERRORS) {
    const keys = e.wrong.split(" ").map(syllableKey);
    const c: CompiledError = { keys, entry: e, prev: new Set((e.unlessPrev || []).map(syllableKey)), next: new Set((e.unlessNext || []).map(syllableKey)) };
    const list = compiled.get(keys[0]) || [];
    list.push(c);
    compiled.set(keys[0], list);
  }
  return compiled;
}

/** Vùng địa chỉ web, email, tên miền trong văn bản: từ nằm trong đó bỏ qua */
const SKIP_SPANS: RegExp[] = [
  /\b(?:https?|ftp):\/\/[^\s<>"'”)]+/giu,
  /\bwww\.[^\s<>"'”)]+/giu,
  /[\p{L}\p{N}._%+-]+@[\p{L}\p{N}.-]+\.[\p{L}]{2,}/giu,
  /\b[\p{L}\p{N}-]+(?:\.[\p{L}\p{N}-]+)*\.(?:com|net|org|vn|gov|edu|io|info|biz|ai|dev|app)\b[^\s<>"'”)]*/giu,
];

/** Từ không mang dấu tiếng Việt, viết thường, sai vì hình dạng không phải âm tiết Việt / thiếu dấu ở vần c, ch, p, t: bỏ qua (tiếng Anh, văn bản không dấu) */
const ASCII_SKIP_CODES = new Set<FailCode | undefined>(["shape", "rhyme", "stop", "letters"]);
/** Âm tiết vay mượn đã quen dùng tuy trái luật chính tả */
const LOAN_OK = new Set(["gen"]);

const upperFirst = (s: string) => s.charAt(0).toUpperCase() + s.slice(1);
const hasUpper = (s: string) => s !== s.toLowerCase();

/**
 * Soát chính tả một đoạn văn: duyệt từng từ (chuỗi chữ cái liền) và các cụm lỗi hay gặp (COMMON_ERRORS).
 * Bỏ qua: từ có chữ số, từ một chữ cái, từ không có nguyên âm (viết tắt: đc, tp, km), từ VIẾT HOA TOÀN BỘ (viết tắt),
 * từ trong địa chỉ web / email, từ viết hoa không dấu tiếng Việt mà sai luật (tên riêng nước ngoài),
 * từ viết hoa lẫn giữa từ (iPhone, eKYC).
 * Từ viết thường có f, j, w, z → "foreign"; từ viết thường không dấu mà không có hình dạng âm tiết Việt (online, and, chat) → bỏ qua.
 */
export function spellCheck(text: string): SpellIssue[] {
  if (!text) return [];
  const skip: [number, number][] = [];
  for (const re of SKIP_SPANS) {
    re.lastIndex = 0;
    let m: RegExpExecArray | null;
    while ((m = re.exec(text))) skip.push([m.index, m.index + m[0].length]);
  }
  const inSkip = (a: number, b: number) => skip.some(([s, e]) => a < e && b > s);

  // Tách từ: chuỗi chữ cái (kèm dấu tổ hợp), chữ số, gạch dưới liền nhau
  const words: { w: string; at: number; key: string }[] = [];
  const re = /[\p{L}\p{M}\p{N}_]+/gu;
  let m: RegExpExecArray | null;
  while ((m = re.exec(text))) words.push({ w: m[0], at: m.index, key: syllableKey(m[0]) });

  const issues: SpellIssue[] = [];
  const covered = new Set<number>(); // chỉ số từ đã nằm trong một lỗi cụm từ

  // 1. Lỗi cụm từ hay gặp: các từ phải liền nhau, chỉ cách bằng khoảng trắng
  const table = compiledErrors();
  for (let i = 0; i < words.length; i++) {
    const cands = table.get(words[i].key);
    if (!cands) continue;
    for (const c of cands) {
      const n = c.keys.length;
      if (i + n > words.length) continue;
      let match = true;
      for (let k = 0; k < n && match; k++) {
        if (words[i + k].key !== c.keys[k]) match = false;
        else if (k > 0) {
          const gap = text.slice(words[i + k - 1].at + words[i + k - 1].w.length, words[i + k].at);
          if (!/^[ \t ]+$/.test(gap)) match = false;
        }
      }
      if (!match) continue;
      const prev = words[i - 1];
      if (prev && c.prev.has(prev.key) && /^[ \t ]+$/.test(text.slice(prev.at + prev.w.length, words[i].at))) continue;
      const next = words[i + n];
      const last = words[i + n - 1];
      if (next && c.next.has(next.key) && /^[ \t ]+$/.test(text.slice(last.at + last.w.length, next.at))) continue;
      const start = words[i].at;
      const end = last.at + last.w.length;
      if (inSkip(start, end)) continue;
      const original = text.slice(start, end);
      issues.push({
        index: start,
        length: end - start,
        word: original,
        kind: "common",
        reason: `Lỗi hay gặp: viết đúng là “${c.entry.right}”`,
        suggest: hasUpper(original.charAt(0)) ? upperFirst(c.entry.right) : c.entry.right,
      });
      for (let k = 0; k < n; k++) covered.add(i + k);
      break;
    }
  }

  // 2. Từng từ theo luật âm tiết
  for (let i = 0; i < words.length; i++) {
    if (covered.has(i)) continue;
    const { w, at } = words[i];
    if (/[\p{N}_]/u.test(w)) continue;
    const nfc = w.normalize("NFC");
    if ([...nfc].length < 2) continue;
    if (inSkip(at, at + w.length)) continue;
    const lower = nfc.toLowerCase();
    const allUpper = nfc === nfc.toUpperCase() && hasUpper(nfc);
    if (allUpper) continue; // viết tắt
    if (hasUpper(nfc.slice(1))) continue; // viết hoa lẫn giữa từ: tên thương hiệu
    if (!/[aeiouy]/.test(lower.normalize("NFD").replace(/\p{M}/gu, ""))) continue; // không có nguyên âm: viết tắt (đc, tp, km)
    const a = analyze(nfc);
    if (a.ok) continue;
    const capitalized = hasUpper(nfc.charAt(0));
    if (a.code === "foreign") {
      if (!capitalized) issues.push({ index: at, length: w.length, word: w, kind: "foreign", reason: a.reason || "Từ nước ngoài" });
      continue;
    }
    if (a.code === "letters" && !a.marked) continue; // chữ của ngôn ngữ khác
    if (!a.marked && (capitalized || ASCII_SKIP_CODES.has(a.code))) continue; // tên riêng nước ngoài, từ tiếng Anh, văn bản không dấu
    if (!a.marked && [...nfc].length <= 2) continue; // hai chữ không dấu (ci, cy, ko): thường là mã, ký hiệu, viết tắt
    if (LOAN_OK.has(lower)) continue;
    // Âm tiết của từ phiên âm nối gạch (cen-ti-mét, káp-pa, a-đrê-na-lin): không theo luật âm tiết Việt — gợi ý "ken", "cáp" là sửa sai
    if (text[at - 1] === "-" || text[at + w.length] === "-") continue;
    // Tên riêng có dấu không theo hình dạng âm tiết Việt (Đắk Lắk, Krông) hoặc trái luật phụ âm đầu (Bắc Kạn, Kon Tum, Kỳ):
    // bỏ qua — gợi ý "Cạn" mà bị "Sửa mọi chỗ có gợi ý" áp vào là đổi sai tên tỉnh (đo trên từ điển Vietnam.txt 2/12/2026)
    // Đầu câu thì chữ hoa không cho biết là tên riêng: vẫn báo ("Nghành …") nhưng KHÔNG gợi ý ("Kon Tum là …" không được thành "Con")
    const before = text.slice(Math.max(0, at - 8), at);
    const sentenceStart = (at <= 8 && /^[\s"“'([]*$/u.test(before)) || /[.!?…:;\n\r\u000b][\s"“'([]*$/u.test(before);
    if (capitalized && (a.code === "shape" || (a.code === "rule" && !sentenceStart))) continue;
    const issue: SpellIssue = { index: at, length: w.length, word: w, kind: "invalid", reason: a.reason || "Âm tiết sai luật chính tả" };
    const sug = capitalized ? undefined : suggestFor(nfc, a);
    if (sug) issue.suggest = sug;
    issues.push(issue);
  }
  issues.sort((x, y) => x.index - y.index);
  return issues;
}

/** Gợi ý sửa chắc chắn: chỉ đổi phụ âm đầu (ngh↔ng, k↔c, g→gh) hoặc iê↔yê, giữ nguyên dấu thanh và chữ hoa đầu từ */
function suggestFor(word: string, a: Analysis): string | undefined {
  if (!a.suggest) return undefined;
  const lower = word.toLowerCase();
  const d = decompose(lower);
  if ("error" in d) return undefined;
  // Phần khác nhau giữa âm tiết gốc (bỏ thanh) và gợi ý chỉ nằm ở đầu từ: thay đúng phần đầu đó trong từ gốc (giữ thanh)
  const base = d.base;
  const target = a.suggest;
  let tailLen = 0;
  while (tailLen < base.length && tailLen < target.length && base[base.length - 1 - tailLen] === target[target.length - 1 - tailLen]) tailLen++;
  const headOld = base.length - tailLen;
  const headNew = target.slice(0, target.length - tailLen);
  // Phần đầu bị thay không được mang thanh (chỉ phụ âm hoặc y/i trơn), nếu không bỏ gợi ý
  const oldHead = lower.slice(0, headOld);
  if (oldHead !== base.slice(0, headOld)) return undefined;
  let out = headNew + lower.slice(headOld);
  if (!analyze(out).ok) return undefined;
  if (hasUpper(word.charAt(0))) out = upperFirst(out);
  return out;
}
