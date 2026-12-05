/** Kiểm bài trình chiếu theo mẫu bằng mã (Đợt 3, việc B3) — hàm thuần, không tốn token:
 *  phông lệch chuẩn, chữ quá nhỏ, slide thiếu tiêu đề, chữ ước lượng tràn khung, hình ra ngoài slide, khung chữ chồng nhau,
 *  chữ mẫu còn sót, màu chữ ngoài bảng màu chủ đề, chữ tương phản thấp với nền (WCAG 2.x, 5/12/2026),
 *  slide quá nhiều chữ, chuỗi slide dày chữ liền nhau, chữ bị hình khác che (nhóm 2, 5/12/2026 — chỉ cảnh báo, không chặn).
 *  Kết quả là "điểm cần xem"; riêng chữ tràn là ước lượng (không đo được chữ thật). */
import { contrast } from "./printcheck";
import { DECK_CODES, withCodes } from "./findingcodes";

export interface DeckPara {
  text: string;
  /** Tên phông; null = đoạn dùng lẫn nhiều phông */
  font: string | null;
  /** Cỡ chữ (pt); null = lẫn nhiều cỡ */
  size: number | null;
  color?: string | null;
  /** Đậm cả đoạn; null = lẫn đậm / thường hoặc không đọc được */
  bold?: boolean | null;
}

/** Nền tô của hình hoặc của slide như Office.js đọc ra (fill.type, màu #RRGGBB, độ trong 0 = đặc) */
export interface DeckFill {
  /** "Solid", "NoFill", "Gradient", "Pattern", "Picture"… (slide: "PictureOrTexture") */
  type: string;
  color?: string | null;
  transparency?: number | null;
}

export interface DeckShape {
  name: string;
  /** Số thứ tự của hình trên slide (1-based) — để chỉ đúng hình khi nhiều hình trùng tên */
  n?: number;
  type: string;
  /** Ô giữ chỗ tiêu đề của slide */
  isTitle?: boolean;
  /** left, top, width, height (pt) */
  box: [number, number, number, number];
  paragraphs?: DeckPara[];
  /** Khung tự giãn theo chữ (không tràn) hoặc chữ tự co */
  autoSize?: string;
  wordWrap?: boolean;
  /** Thứ tự vẽ (zOrderPosition, 0 = dưới cùng); không có = không đọc được → không kiểm tương phản */
  z?: number;
  /** Nền tô của hình; không có = không đọc được (ảnh, biểu đồ, bảng, nhóm…) */
  fill?: DeckFill;
  /** Chữ trong các ô của bảng (hàng × cột); không có = không phải bảng hoặc không đọc được */
  cells?: string[][];
}

export interface DeckSlide {
  slide: number;
  layout?: string;
  shapes: DeckShape[];
  /** Nền slide; không có = không đọc được */
  background?: DeckFill;
  /** Khung (left, top, width, height) các hình trang trí của bố cục và mẫu slide (bỏ ô giữ chỗ, đường kẻ): vẽ giữa nền slide và hình trên slide.
   *  Không có = không đọc được → không dùng nền slide làm nền của chữ */
  inherited?: [number, number, number, number][];
}

export interface DeckOptions {
  slideW: number;
  slideH: number;
  /** Phông của mẫu (tiêu đề, nội dung). Rỗng = lấy phông dùng nhiều nhất trong bài làm chuẩn */
  themeFonts?: string[];
  /** Màu chủ đề (#RRGGBB) */
  themeColors?: string[];
  /** Cỡ chữ nhỏ nhất chấp nhận (mặc định 12) */
  minSize?: number;
  /** Màu chủ đề để gợi ý màu chữ khi tương phản thấp (Dark1, Light1…); không bật phép kiểm màu như themeColors */
  suggestColors?: string[];
}

export type DeckIssueKind = "missing_title" | "font" | "small_text" | "overflow" | "off_slide" | "overlap" | "placeholder_text" | "color" | "contrast" | "dense_text" | "dense_run" | "covered_text";

export interface DeckIssue {
  kind: DeckIssueKind;
  /** Mã trong sổ mã chung (findingcodes.ts) */
  code?: string;
  slide: number;
  shape?: string;
  message: string;
  /** Gợi ý sửa bằng công cụ */
  fix?: string;
}

export interface DeckReport {
  standardFonts: string[];
  minSize: number;
  slides: number;
  issues: DeckIssue[];
  counts: Partial<Record<DeckIssueKind, number>>;
}

const LABEL: Record<DeckIssueKind, string> = {
  missing_title: "slide thiếu tiêu đề",
  font: "phông lệch mẫu",
  small_text: "chữ quá nhỏ",
  overflow: "chữ tràn khung",
  off_slide: "hình ra ngoài slide",
  overlap: "khung chữ chồng nhau",
  placeholder_text: "chữ mẫu còn sót",
  color: "màu chữ ngoài bảng màu chủ đề",
  contrast: "chữ tương phản thấp với nền",
  dense_text: "slide quá nhiều chữ",
  dense_run: "chuỗi slide dày chữ liền nhau",
  covered_text: "chữ bị hình khác che",
};

/** Số tiếng (âm tiết) của một đoạn chữ: đếm các cụm cách nhau bằng khoảng trắng CÓ chữ cái. Cụm chỉ gồm số / dấu ("2026", "1.000", "–", "%")
 *  KHÔNG đếm: ngưỡng đặt cho lời văn phải đọc; bảng số liệu nhiều ô số không phải "nhiều chữ" và đã có phép kiểm cỡ chữ, tràn khung riêng. */
export function countSyllables(text: string): number {
  return String(text || "")
    .split(/\s+/)
    .filter((t) => /\p{L}/u.test(t)).length;
}

/** Số tiếng trên một slide: chữ trong mọi hình có chữ và ô bảng; ô giữ chỗ trống không có chữ nên không tính; ghi chú diễn giả không đọc */
export function slideSyllables(s: DeckSlide): number {
  let n = 0;
  for (const sh of s.shapes) {
    for (const p of sh.paragraphs || []) n += countSyllables(p.text);
    for (const row of sh.cells || []) for (const c of row) n += countSyllables(c);
  }
  return n;
}

/** Ngưỡng cảnh báo chữ dày (Q9, chỉ cảnh báo): một slide quá 200 tiếng; từ 3 slide liền nhau, mỗi slide quá 150 tiếng */
export const DENSE_SLIDE = 200;
export const DENSE_RUN_EACH = 150;
export const DENSE_RUN_MIN = 3;
/** Che chữ: phần bị che quá 25% vùng chữ; hình tô đặc khi độ trong dưới 0,5 */
const COVER_SHARE = 0.25;
/** Loại hình luôn che chữ nằm dưới (không trong suốt) */
const OPAQUE_TYPES = new Set(["Image", "Table", "Chart"]);
/** Hình này che được chữ nằm dưới không: ảnh, bảng, biểu đồ; hoặc hình tô Solid độ trong dưới 0,5. Không tô, đường kẻ, chưa đọc được nền tô → không */
export function opaqueCover(o: DeckShape): boolean {
  if (OPAQUE_TYPES.has(String(o.type))) return true;
  const f = o.fill;
  return !!f && f.type === "Solid" && typeof f.transparency === "number" && f.transparency >= 0 && f.transparency < 0.5;
}
/** Hình chữ nhật [trái, trên, phải, dưới] */
type Rect4 = [number, number, number, number];
/** Diện tích hợp các hình chữ nhật (nén tọa độ; số hình trên một slide nhỏ nên O(n³) đủ nhanh). Hình rỗng bỏ qua. */
export function unionArea(rects: Rect4[]): number {
  const rs = rects.filter((q) => q[2] > q[0] && q[3] > q[1]);
  if (!rs.length) return 0;
  const xs = [...new Set(rs.flatMap((q) => [q[0], q[2]]))].sort((a, b) => a - b);
  const ys = [...new Set(rs.flatMap((q) => [q[1], q[3]]))].sort((a, b) => a - b);
  let s = 0;
  for (let i = 0; i + 1 < xs.length; i++)
    for (let j = 0; j + 1 < ys.length; j++) {
      const cx = (xs[i] + xs[i + 1]) / 2;
      const cy = (ys[j] + ys[j + 1]) / 2;
      if (rs.some((q) => cx > q[0] && cx < q[2] && cy > q[1] && cy < q[3])) s += (xs[i + 1] - xs[i]) * (ys[j + 1] - ys[j]);
    }
  return s;
}
export const deckIssueLabel = (k: DeckIssueKind) => LABEL[k];

/** Kết quả ppt_check_deck gửi model: mỗi điểm GIỮ mã sổ mã chung (kiểm toán nhóm 2, Gemini N2, 6/12/2026: lớp Office từng dựng lại
 *  đối tượng mà bỏ mất `code`). Lớp Office chỉ gọi hàm này; kiểm thử chặn thiếu mã. */
export function deckIssuesOut(issues: DeckIssue[], max = 120) {
  return issues.slice(0, max).map((i) => ({ kind: i.kind, code: i.code as string, slide: i.slide, ...(i.shape ? { shape: i.shape } : {}), message: i.message, ...(i.fix ? { fix: i.fix } : {}) }));
}

const norm = (f: string) => f.trim().toLowerCase();
const cut = (s: string, n = 40) => (s.length > n ? s.slice(0, n) + "…" : s);
const PLACEHOLDER_TEXT = /^(click to add|bấm để thêm|nhấp để thêm|lorem ipsum|xxx+|tbd)(?=\W|$)|\[(cần bổ sung|điền|todo)[^\]]*\]/i;

/** Phông dùng nhiều nhất (theo số ký tự) */
export function dominantFonts(slides: DeckSlide[], top = 1): string[] {
  const n = new Map<string, number>();
  for (const s of slides) for (const sh of s.shapes) for (const p of sh.paragraphs || []) if (p.font && p.text.trim()) n.set(p.font, (n.get(p.font) || 0) + p.text.length);
  return [...n.entries()]
    .sort((a, b) => b[1] - a[1])
    .slice(0, top)
    .map((x) => x[0]);
}

const HEX = /^#[0-9A-F]{6}$/i;
/** Nền đặc: tô Solid, màu đọc được, độ trong ≈ 0 */
const solidColor = (f: DeckFill | undefined): string | null =>
  f && f.type === "Solid" && f.color && HEX.test(f.color) && typeof f.transparency === "number" && Math.abs(f.transparency) <= 0.01 ? f.color.toUpperCase() : null;
/** Không tô: nhìn xuyên qua tới lớp dưới (khung chữ NoFill đọc độ trong 1 hoặc −1) */
const noFill = (f: DeckFill | undefined) => !!f && f.type === "NoFill";

type Box = [number, number, number, number];
/** Sai số khi so khung (pt) */
const TOL = 2;
/** Khung a chứa trọn khung b (cho sai số TOL) */
const covers = (a: Box, b: Box) => a[0] <= b[0] + TOL && a[1] <= b[1] + TOL && a[0] + a[2] >= b[0] + b[2] - TOL && a[1] + a[3] >= b[1] + b[3] - TOL;
/** Hai khung chồng lên nhau thật (phần chung rộng và cao hơn TOL) */
const meets = (a: Box, b: Box) => Math.min(a[0] + a[2], b[0] + b[2]) - Math.max(a[0], b[0]) > TOL && Math.min(a[1] + a[3], b[1] + b[3]) - Math.max(a[1], b[1]) > TOL;

/** Màu nền ngay sau chữ của một hình (#RRGGBB), hoặc null = không xác định được thì BỎ QUA, không đoán đen / trắng.
 *  Bước 1 — có xác định được không (như nhau dù khung chữ tự tô hay không tô, soát ChatGPT 5/12/2026): phải biết thứ tự vẽ của khung chữ
 *  và mọi hình chạm khung; hình nằm TRÊN (zOrderPosition lớn hơn) chạm khung chữ mà có tô (kể cả nửa trong, chuyển sắc) hoặc không đọc
 *  được nền tô (ảnh, bảng, biểu đồ, nhóm…) → null: màu mắt thấy đã bị lớp trên đổi. Hình trên không tô, đường kẻ thì bỏ qua.
 *  (Che quá 25% vùng chữ thì có thêm điểm covered_text; chạm bất kỳ là đủ để không kết luận tương phản.)
 *  Bước 2 — tính màu: nền tô đặc của chính hình → các hình nằm DƯỚI chạm khung, từ trên xuống: không tô thì nhìn xuyên qua; tô đặc
 *  CHỨA TRỌN khung chữ thì lấy màu đó; tô (hoặc không đọc được) chỉ che MỘT PHẦN, hay chuyển sắc, ảnh, hoa văn, nửa trong → null
 *  → hết hình trên slide: hình trang trí của bố cục / mẫu chạm khung chữ (hoặc không đọc được) → null; không có thì lấy nền slide tô đặc. */
export function backgroundBehind(sh: DeckShape, s: DeckSlide): string | null {
  if (typeof sh.z !== "number") return null;
  const z = sh.z;
  const touching = s.shapes.filter((o) => o !== sh && String(o.type) !== "Line" && meets(o.box, sh.box));
  // Một hình chạm khung chữ mà không biết thứ tự vẽ: không biết nó nằm trên hay dưới → không kết luận
  if (touching.some((o) => typeof o.z !== "number")) return null;
  if (touching.some((o) => (o.z as number) > z && !noFill(o.fill))) return null;
  const own = solidColor(sh.fill);
  if (own) return own;
  if (!noFill(sh.fill)) return null;
  const under = touching.filter((o) => (o.z as number) < z);
  for (const o of under.sort((a, b) => (b.z as number) - (a.z as number))) {
    if (noFill(o.fill)) continue;
    const c = solidColor(o.fill);
    return c && covers(o.box, sh.box) ? c : null;
  }
  if (!s.inherited || s.inherited.some((b) => meets(b, sh.box))) return null;
  return solidColor(s.background);
}

/** Ngưỡng tương phản WCAG 2.x: chữ lớn (≥ 18 pt, hoặc ≥ 14 pt đậm) 3:1, chữ thường 4,5:1.
 *  Không rõ cỡ (đoạn lẫn nhiều cỡ) thì 3:1 (chỉ báo khi chắc chắn thiếu). Cỡ 14–18 pt mà không rõ đậm (đoạn lẫn đậm / thường:
 *  phần chữ thường cần 4,5:1) thì tính như chữ thường, câu báo ghi "không rõ đậm". */
export function contrastNeed(size: number | null | undefined, bold: boolean | null | undefined): number {
  if (typeof size !== "number" || size <= 0) return 3;
  if (size >= 18 || (size >= 14 && bold === true)) return 3;
  return 4.5;
}

/** Số tỷ lệ tương phản kiểu Việt, làm tròn XUỐNG một chữ số (4,46 → 4,4, không hiện thành 4,5 như đã đạt); cộng 1e-9 để 4,5 tính
 *  bằng số thực ra 4,4999… vẫn hiện 4,5 */
export const ratioText = (r: number) => (Math.floor(r * 10 + 1e-9) / 10).toFixed(1).replace(".", ",");

/** Màu chữ gợi ý: màu chủ đề tương phản cao nhất nếu đạt ngưỡng, không thì đen hoặc trắng */
export function suggestTextColor(bg: string, need: number, theme: string[] = []): { color: string; ratio: number } {
  const score = (c: string) => contrast(c, bg) ?? 0;
  const themed = theme.filter((c) => HEX.test(c)).map((c) => ({ color: c.toUpperCase(), ratio: score(c) })).sort((a, b) => b.ratio - a.ratio)[0];
  if (themed && themed.ratio >= need) return themed;
  return [{ color: "#000000", ratio: score("#000000") }, { color: "#FFFFFF", ratio: score("#FFFFFF") }].sort((a, b) => b.ratio - a.ratio)[0];
}

/** Chiều cao chữ ước lượng của một khung (pt): mỗi ký tự rộng khoảng nửa cỡ chữ, dòng cao 1,2 lần cỡ chữ */
export function estimateTextHeight(paras: DeckPara[], innerWidth: number, fallbackSize = 18): number {
  let h = 0;
  for (const p of paras) {
    const size = p.size || fallbackSize;
    const perLine = Math.max(1, Math.floor(innerWidth / (size * 0.5)));
    const lines = Math.max(1, Math.ceil(p.text.length / perLine));
    h += lines * size * 1.2;
  }
  return h;
}

export function checkDeck(slides: DeckSlide[], o: DeckOptions): DeckReport {
  const minSize = o.minSize && o.minSize > 0 ? o.minSize : 12;
  const standard = (o.themeFonts && o.themeFonts.filter(Boolean).length ? o.themeFonts.filter(Boolean) : dominantFonts(slides, 1)).map((f) => f.trim());
  const std = new Set(standard.map(norm));
  const palette = new Set((o.themeColors || []).map((c) => c.toUpperCase()));
  const neutral = /^#(000000|FFFFFF|[0-9A-F]{6})$/i;
  const issues: DeckIssue[] = [];
  const add = (i: DeckIssue) => issues.push(i);
  /** Cách gọi một hình trong câu báo: kèm số thứ tự để AI chỉ đúng hình khi tên trùng nhau */
  const q = (sh: DeckShape) => (sh.n ? `“${sh.name}” (hình số ${sh.n})` : `“${sh.name}”`);
  /** Vùng chữ thật của một khung (ước lượng, chữ neo trên): khung rộng mà ít chữ thì không tính phần trống là "chồng" */
  const textRect = (sh: DeckShape): [number, number, number, number] => {
    const [l, t, w, h] = sh.box;
    const paras = (sh.paragraphs || []).filter((p) => p.text.trim());
    const need = estimateTextHeight(paras, Math.max(10, w - 14.4)) + 7.2;
    return [l, t, w, Math.min(h, need)];
  };

  for (const s of slides) {
    const texty = s.shapes.filter((sh) => (sh.paragraphs || []).some((p) => p.text.trim()));
    // Tiêu đề
    const title = s.shapes.find((sh) => sh.isTitle);
    if (!title || !(title.paragraphs || []).some((p) => p.text.trim())) {
      add({ kind: "missing_title", slide: s.slide, message: `Slide ${s.slide} ${title ? "có ô tiêu đề nhưng để trống" : "không có tiêu đề"}.`, fix: title ? "ppt_set_shape_text vào ô tiêu đề" : "đổi bố cục slide sang bố cục có tiêu đề (chế độ Miễn phí: nhóm sap_xep) rồi điền tiêu đề" });
    }
    for (const sh of texty) {
      const paras = (sh.paragraphs || []).filter((p) => p.text.trim());
      // Phông: gộp theo hình, mỗi phông lạ một điểm
      const odd = new Map<string, string>();
      for (const p of paras) {
        const key = p.font === null ? "(lẫn nhiều phông trong một đoạn)" : p.font;
        if (std.size && (p.font === null || !std.has(norm(p.font))) && !odd.has(key)) odd.set(key, p.text);
      }
      for (const [font, sample] of odd)
        add({ kind: "font", slide: s.slide, shape: sh.name, message: `Slide ${s.slide}, ${q(sh)}: phông ${font} (mẫu dùng ${standard.join(", ")}) — “${cut(sample.trim())}”.`, fix: `ppt_format_text với font_name "${standard[standard.length - 1]}"` });
      // Cỡ chữ: mỗi hình một điểm, lấy cỡ nhỏ nhất
      const small = paras.filter((p) => p.size !== null && p.size < minSize).sort((a, b) => (a.size as number) - (b.size as number));
      if (small.length)
        add({ kind: "small_text", slide: s.slide, shape: sh.name, message: `Slide ${s.slide}, ${q(sh)}: chữ cỡ ${small[0].size} pt (nhỏ hơn ${minSize} pt) — “${cut(small[0].text.trim())}”.`, fix: `ppt_format_text với font_size từ ${minSize} trở lên, hoặc tách bớt nội dung sang slide khác` });
      // Chữ mẫu còn sót
      const ph = paras.find((p) => PLACEHOLDER_TEXT.test(p.text.trim()));
      if (ph) add({ kind: "placeholder_text", slide: s.slide, shape: sh.name, message: `Slide ${s.slide}, ${q(sh)}: còn chữ mẫu “${cut(ph.text.trim())}”.` });
      // Màu chữ
      if (palette.size) {
        const bad = paras.find((p) => p.color && neutral.test(p.color) && !palette.has(p.color.toUpperCase()) && !/^#(000000|FFFFFF)$/i.test(p.color));
        if (bad) add({ kind: "color", slide: s.slide, shape: sh.name, message: `Slide ${s.slide}, ${q(sh)}: màu chữ ${bad.color} không thuộc bảng màu chủ đề.` });
      }
      // Tương phản chữ / nền (WCAG 2.x): mỗi hình một điểm, lấy đoạn tệ nhất. Đoạn lẫn nhiều màu (màu đọc ra rỗng) thì bỏ qua đoạn đó.
      const bg = backgroundBehind(sh, s);
      if (bg) {
        let worst: { p: DeckPara; ratio: number; need: number } | null = null;
        for (const p of paras) {
          if (!p.color || !HEX.test(p.color)) continue;
          const ratio = contrast(p.color, bg);
          const need = contrastNeed(p.size, p.bold);
          if (ratio !== null && ratio < need - 1e-9 && (!worst || ratio / need < worst.ratio / worst.need)) worst = { p, ratio, need };
        }
        if (worst) {
          const { p, ratio, need } = worst;
          const sug = suggestTextColor(bg, need, o.suggestColors);
          add({
            kind: "contrast",
            slide: s.slide,
            shape: sh.name,
            message: `Slide ${s.slide}, ${q(sh)}: chữ ${p.color!.toUpperCase()} trên nền ${bg} tương phản ${ratioText(ratio)}:1, cần từ ${String(need).replace(".", ",")}:1 (chữ ${p.size ? p.size + " pt" : "không rõ cỡ"}${p.bold ? " đậm" : p.size && p.size >= 14 && p.size < 18 && typeof p.bold !== "boolean" ? ", không rõ đậm nên tính như chữ thường" : ""}) — “${cut(p.text.trim())}”.`,
            fix: `ppt_format_text với font_color "${sug.color}" (tương phản ${ratioText(sug.ratio)}:1), hoặc đổi màu nền (ppt_update_shape fill_color)`,
          });
        }
      }
      // Chữ tràn khung (ước lượng): chỉ với khung không tự giãn / tự co
      const [, , w, h] = sh.box;
      const fixed = !sh.autoSize || sh.autoSize === "AutoSizeNone";
      if (fixed && sh.wordWrap !== false && w > 20 && h > 0) {
        const need = estimateTextHeight(paras, Math.max(10, w - 14.4)) + 7.2;
        if (need > h * 1.15 + 4) add({ kind: "overflow", slide: s.slide, shape: sh.name, message: `Slide ${s.slide}, ${q(sh)}: chữ ước cao ${Math.round(need)} pt trong khung cao ${Math.round(h)} pt — có thể tràn khung.`, fix: "giảm cỡ chữ (ppt_format_text), nới khung (ppt_update_shape) hoặc tách nội dung; rồi chụp lại slide để xem" });
      }
    }
    // Ra ngoài slide
    for (const sh of s.shapes) {
      const [l, t, w, h] = sh.box;
      if (w <= 0 || h <= 0) continue;
      if (l < -2 || t < -2 || l + w > o.slideW + 2 || t + h > o.slideH + 2)
        add({ kind: "off_slide", slide: s.slide, shape: sh.name, message: `Slide ${s.slide}, ${q(sh)}: nằm ngoài slide (trái ${Math.round(l)}, trên ${Math.round(t)}, rộng ${Math.round(w)}, cao ${Math.round(h)}; slide ${Math.round(o.slideW)}×${Math.round(o.slideH)}).`, fix: "ppt_update_shape đặt lại left, top, width, height" });
    }
    // Chữ bị che: hình che được (ảnh, bảng, biểu đồ, tô đặc) nằm TRÊN khung chữ (zOrderPosition lớn hơn) và phủ quá 25% vùng chữ ước lượng.
    // Cặp đã báo ở đây thì không báo thêm "overlap" (overlap chỉ còn cho hai khung chữ mà khung trên không che — chữ đè chữ).
    // Theo đối tượng hình (không theo tên: hai hình có thể trùng tên)
    const coveredBy = new Map<DeckShape, Set<DeckShape>>();
    const paired = (a: DeckShape, b: DeckShape) => !!coveredBy.get(a)?.has(b) || !!coveredBy.get(b)?.has(a);
    for (const t of texty) {
      if (typeof t.z !== "number") continue;
      const r = textRect(t);
      const area = r[2] * r[3];
      if (area <= 0) continue;
      // Kiểm toán nhóm 2 (ChatGPT B1, 6/12/2026): tỷ lệ che tính trên DIỆN TÍCH HỢP phần giao của mọi hình che (hai hình 15% không
      // chồng nhau = 30% → báo; hai hình chồng nhau không đếm trùng), không xét riêng từng hình.
      const tops = s.shapes
        .filter((u) => u !== t && typeof u.z === "number" && u.z > (t.z as number) && opaqueCover(u))
        .map((u) => {
          const x0 = Math.max(r[0], u.box[0]);
          const y0 = Math.max(r[1], u.box[1]);
          const x1 = Math.min(r[0] + r[2], u.box[0] + u.box[2]);
          const y1 = Math.min(r[1] + r[3], u.box[1] + u.box[3]);
          const hit: Rect4 = [x0, y0, x1, y1];
          return { u, hit, share: x1 > x0 && y1 > y0 ? ((x1 - x0) * (y1 - y0)) / area : 0 };
        })
        .filter((x) => x.share > 0)
        .sort((a, b) => b.share - a.share);
      const union = unionArea(tops.map((x) => x.hit)) / area;
      if (!(union > COVER_SHARE)) continue;
      coveredBy.set(t, new Set(tops.map((x) => x.u)));
      const what = (u: DeckShape) => (u.type === "Image" ? "ảnh" : u.type === "Table" ? "bảng" : u.type === "Chart" ? "biểu đồ" : "hình tô màu");
      const sum = tops.length > 1 ? ` — tổng cộng ${Math.round(union * 100)}% vùng chữ bị che` : "";
      add({
        kind: "covered_text",
        slide: s.slide,
        shape: t.name,
        message: `Slide ${s.slide}: chữ của ${q(t)} bị ${tops.map((x) => `${what(x.u)} ${q(x.u)} (${x.share < 0.005 ? "dưới 1%" : `${Math.round(x.share * 100)}%`} vùng chữ)`).join(", ")} nằm đè lên che mất${sum}.`,
        fix: "ppt_update_shape dời hoặc thu nhỏ hình đang che, hoặc dời khung chữ ra chỗ trống; rồi chụp lại slide để xem",
      });
    }
    // Chữ của hai khung chồng nhau (đáng kể: phần chồng quá 25% vùng chữ nhỏ hơn). So theo vùng chữ ước lượng, không theo cả khung.
    for (let i = 0; i < texty.length; i++)
      for (let j = i + 1; j < texty.length; j++) {
        if (paired(texty[i], texty[j])) continue;
        const [al, at, aw, ah] = textRect(texty[i]);
        const [bl, bt, bw, bh] = textRect(texty[j]);
        const ox = Math.min(al + aw, bl + bw) - Math.max(al, bl);
        const oy = Math.min(at + ah, bt + bh) - Math.max(at, bt);
        if (ox > 0 && oy > 0 && ox * oy > 0.25 * Math.min(aw * ah, bw * bh))
          add({ kind: "overlap", slide: s.slide, shape: texty[i].name, message: `Slide ${s.slide}: chữ của ${q(texty[i])} và ${q(texty[j])} chồng lên nhau.`, fix: "ppt_update_shape dời hoặc thu nhỏ một trong hai" });
      }
  }
  // Chữ dày: từng slide quá DENSE_SLIDE tiếng; chuỗi từ DENSE_RUN_MIN slide LIỀN NHAU (số slide liên tiếp) mỗi slide quá DENSE_RUN_EACH tiếng → MỘT điểm cho cả chuỗi
  const syl = slides.map((s) => ({ slide: s.slide, n: slideSyllables(s) }));
  for (const x of syl)
    if (x.n > DENSE_SLIDE)
      add({
        kind: "dense_text",
        slide: x.slide,
        message: `Slide ${x.slide} có khoảng ${x.n} tiếng chữ (quá ${DENSE_SLIDE}): người xem khó đọc hết khi nghe trình bày.`,
        fix: "tách bớt ý sang slide mới (ppt_add_slide, ppt_set_shape_text) hoặc rút gọn; phần giải thích dài để người dùng tự chép vào ghi chú diễn giả (add-in không ghi được ghi chú)",
      });
  let run: typeof syl = [];
  const flush = () => {
    if (run.length >= DENSE_RUN_MIN)
      add({
        kind: "dense_run",
        slide: run[0].slide,
        message: `Slide ${run[0].slide}–${run[run.length - 1].slide}: ${run.length} slide liền nhau đều dày chữ (mỗi slide quá ${DENSE_RUN_EACH} tiếng: ${run.map((x) => x.n).join(", ")}).`,
        fix: "xen slide hình ảnh, biểu đồ hoặc slide một ý ngắn; tách bớt chữ sang slide mới (ppt_add_slide)",
      });
    run = [];
  };
  for (const x of syl) {
    if (x.n > DENSE_RUN_EACH && (!run.length || x.slide === run[run.length - 1].slide + 1)) run.push(x);
    else {
      flush();
      if (x.n > DENSE_RUN_EACH) run.push(x);
    }
  }
  flush();
  const counts: Partial<Record<DeckIssueKind, number>> = {};
  for (const i of issues) counts[i.kind] = (counts[i.kind] || 0) + 1;
  return { standardFonts: standard, minSize, slides: slides.length, issues: withCodes(issues, DECK_CODES), counts };
}

/** Một dòng tóm tắt hiện trên khung */
export function deckBrief(r: DeckReport): string {
  if (!r.issues.length) return `${r.slides} slide, không thấy điểm lệch mẫu`;
  return `${r.issues.length} điểm cần xem: ` + (Object.keys(r.counts) as DeckIssueKind[]).map((k) => `${r.counts[k]} ${LABEL[k]}`).join(", ");
}
