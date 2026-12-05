/** ppt_check_deck: chữ tương phản thấp với nền (WCAG 2.x, 5/12/2026, docs/quy-tac/powerpoint.md).
 *  Chữ thường cần ≥ 4,5:1; chữ lớn (≥ 18 pt, hoặc ≥ 14 pt đậm) cần ≥ 3:1. Nền không chắc (ảnh, chuyển sắc, nửa trong) thì bỏ qua, không đoán. */
import * as assert from "assert";
import { DeckFill, DeckPara, DeckShape, DeckSlide, backgroundBehind, checkDeck, contrastNeed, suggestTextColor } from "../../src/core/deckcheck";
import { contrast } from "../../src/core/printcheck";

const O = { slideW: 960, slideH: 540, themeFonts: ["Calibri"] };
const solid = (color: string, transparency = 0): DeckFill => ({ type: "Solid", color, transparency });
const NOFILL: DeckFill = { type: "NoFill", color: "", transparency: 1 };
const WHITE_BG = solid("#FFFFFF");
const para = (text: string, color: string | null, size: number | null = 24, bold: boolean | null = false): DeckPara => ({ text, font: "Calibri", size, color, bold });
const box = (name: string, z: number, fill: DeckFill | undefined, paragraphs?: DeckPara[], b: [number, number, number, number] = [100, 200, 300, 80], type = "TextBox"): DeckShape => ({
  name,
  type,
  z,
  fill,
  box: b,
  paragraphs,
  autoSize: "AutoSizeShapeToFitText",
});
const title = (): DeckShape => ({ name: "Title 1", type: "Placeholder", isTitle: true, z: 0, fill: NOFILL, box: [40, 20, 880, 60], paragraphs: [para("Tiêu đề", "#000000", 40)], autoSize: "AutoSizeShapeToFitText" });
/** Nền slide mặc định trắng đặc; null = không đọc được nền slide */
const slideOf = (shapes: DeckShape[], background: DeckFill | null = WHITE_BG): DeckSlide => ({ slide: 1, shapes: [title(), ...shapes], background: background || undefined });
const lows = (s: DeckSlide) => checkDeck([s], O).issues.filter((i) => i.kind === "contrast");

/** Màu xám có tương phản với nền trắng gần bằng `target` (dò từng mức xám) */
function greyOnWhite(target: number): string {
  let best = "#000000";
  let gap = Infinity;
  for (let v = 0; v <= 255; v++) {
    const h = v.toString(16).padStart(2, "0");
    const c = `#${h}${h}${h}`.toUpperCase();
    const d = Math.abs((contrast(c, "#FFFFFF") as number) - target);
    if (d < gap) [best, gap] = [c, d];
  }
  return best;
}

describe("PowerPoint · kiểm bài: chữ tương phản thấp với nền (WCAG 2.x)", () => {
  it("Ngưỡng: chữ thường 4,5:1; ≥ 18 pt hoặc ≥ 14 pt đậm 3:1; không rõ cỡ hoặc đậm thì 3:1 (chỉ báo khi chắc thiếu)", () => {
    assert.strictEqual(contrastNeed(12, false), 4.5);
    assert.strictEqual(contrastNeed(16, false), 4.5);
    assert.strictEqual(contrastNeed(17.9, false), 4.5);
    assert.strictEqual(contrastNeed(18, false), 3);
    assert.strictEqual(contrastNeed(14, true), 3);
    assert.strictEqual(contrastNeed(13, true), 4.5);
    assert.strictEqual(contrastNeed(null, false), 3);
    assert.strictEqual(contrastNeed(16, null), 3);
  });

  describe("Phải bắt", () => {
    it("Chữ trắng trên khối vàng đặc (nền tô của chính hình) → báo, gợi ý màu chữ đạt ngưỡng", () => {
      const r = lows(slideOf([box("Vàng", 1, solid("#FFFF00"), [para("Cảnh báo", "#FFFFFF", 24)], [100, 200, 300, 80], "GeometricShape")]));
      assert.strictEqual(r.length, 1);
      assert.strictEqual(r[0].shape, "Vàng");
      assert.match(r[0].message, /#FFFFFF trên nền #FFFF00 tương phản 1,0:1, cần từ 3:1/);
      assert.match(r[0].fix || "", /ppt_format_text với font_color "#000000"/);
    });
    it("Chữ xám nhạt trên nền slide trắng (khung chữ không tô) → báo", () => {
      const r = lows(slideOf([box("Ghi chú", 1, NOFILL, [para("Nguồn: số liệu nội bộ", "#C0C0C0", 12)])]));
      assert.strictEqual(r.length, 1);
      assert.match(r[0].message, /#C0C0C0 trên nền #FFFFFF/);
      assert.match(r[0].message, /cần từ 4,5:1 \(chữ 12 pt\)/);
    });
    it("Chữ 16 pt thường tương phản 3,5:1 → báo (chưa phải chữ lớn); hiện tỷ lệ làm tròn xuống", () => {
      const g = greyOnWhite(3.5);
      const ratio = contrast(g, "#FFFFFF") as number;
      assert.ok(ratio > 3.3 && ratio < 3.7, String(ratio));
      const r = lows(slideOf([box("Nội dung", 1, NOFILL, [para("Ý chính", g, 16, false)])]));
      assert.strictEqual(r.length, 1);
      assert.match(r[0].message, /cần từ 4,5:1 \(chữ 16 pt\)/);
      assert.match(r[0].message, new RegExp(`tương phản ${(Math.floor(ratio * 10) / 10).toFixed(1).replace(".", ",")}:1`));
    });
    it("Nền lấy từ hình đặc phía sau (zOrderPosition nhỏ hơn, chứa tâm khung chữ), không lấy nền slide", () => {
      const back = box("Dải vàng", 1, solid("#FFFF00"), undefined, [0, 150, 960, 200], "GeometricShape");
      const text = box("Chữ trên dải", 2, NOFILL, [para("Chữ trắng", "#FFFFFF", 24)]);
      // Nền slide xanh đậm: tiêu đề đen của slide thử cũng bị báo (đúng) — chỉ xét khung chữ trên dải
      const r = lows(slideOf([back, text], solid("#002060"))).filter((i) => i.shape !== "Title 1");
      assert.strictEqual(r.length, 1);
      assert.strictEqual(r[0].shape, "Chữ trên dải");
      assert.match(r[0].message, /trên nền #FFFF00/);
    });
    it("Mỗi hình một điểm, lấy đoạn tệ nhất; đếm vào counts và nhãn", () => {
      const r = checkDeck([slideOf([box("Hai đoạn", 1, NOFILL, [para("Đoạn tạm", "#767676", 12), para("Đoạn rất nhạt", "#EEEEEE", 12)])])], O);
      const c = r.issues.filter((i) => i.kind === "contrast");
      assert.strictEqual(c.length, 1);
      assert.match(c[0].message, /#EEEEEE/);
      assert.strictEqual(r.counts.contrast, 1);
    });
  });

  describe("Không được bắt", () => {
    it("Chữ trắng trên khối xanh đậm", () => {
      assert.deepStrictEqual(lows(slideOf([box("Xanh", 1, solid("#1F3864"), [para("Kết luận", "#FFFFFF", 14)], undefined, "GeometricShape")])), []);
    });
    it("Chữ 20 pt tương phản 3,2:1 (chữ lớn chỉ cần 3:1); chữ 14 pt đậm cũng vậy", () => {
      const g = greyOnWhite(3.2);
      const ratio = contrast(g, "#FFFFFF") as number;
      assert.ok(ratio >= 3 && ratio < 3.4, String(ratio));
      assert.deepStrictEqual(lows(slideOf([box("Lớn", 1, NOFILL, [para("Tiêu đề phụ", g, 20)])])), []);
      assert.deepStrictEqual(lows(slideOf([box("Đậm", 1, NOFILL, [para("Nhấn mạnh", g, 14, true)])])), []);
    });
    it("Chữ đặt trên ảnh (ảnh không có nền tô đọc được) → bỏ qua, dù nền slide trắng và chữ trắng", () => {
      const pic: DeckShape = { name: "Ảnh nền", type: "Image", z: 1, box: [0, 0, 960, 540] };
      assert.deepStrictEqual(lows(slideOf([pic, box("Chữ trên ảnh", 2, NOFILL, [para("Chữ trắng", "#FFFFFF", 12)])])), []);
    });
    it("Chữ trên biểu đồ, bảng hoặc nhóm phía sau → bỏ qua", () => {
      for (const type of ["Chart", "Table", "Group"]) {
        const under: DeckShape = { name: type, type, z: 1, box: [0, 100, 960, 300] };
        assert.deepStrictEqual(lows(slideOf([under, box("Chữ", 2, NOFILL, [para("x", "#FFFFFF", 12)])])), [], type);
      }
    });
    it("Nền slide chuyển sắc, ảnh, hoa văn, nửa trong hoặc không đọc được → bỏ qua (không đoán đen / trắng)", () => {
      const t = () => box("Chữ", 1, NOFILL, [para("Chữ trắng", "#FFFFFF", 12)]);
      for (const bg of [{ type: "Gradient" }, { type: "PictureOrTexture" }, { type: "Pattern" }, solid("#FFFFFF", 0.5), null])
        assert.deepStrictEqual(lows(slideOf([t()], bg as DeckFill | null)), [], JSON.stringify(bg));
    });
    it("Hình phía sau chuyển sắc hoặc nửa trong → bỏ qua; nền tô của chính hình chuyển sắc → bỏ qua", () => {
      const back = (f: DeckFill) => box("Sau", 1, f, undefined, [0, 0, 960, 540], "GeometricShape");
      assert.deepStrictEqual(lows(slideOf([back({ type: "Gradient" }), box("Chữ", 2, NOFILL, [para("x", "#FFFFFF", 12)])])), []);
      assert.deepStrictEqual(lows(slideOf([back(solid("#FFFFFF", 0.4)), box("Chữ", 2, NOFILL, [para("x", "#FFFFFF", 12)])])), []);
      assert.deepStrictEqual(lows(slideOf([box("Chữ", 1, { type: "Gradient", color: "#FFFFFF", transparency: 0 }, [para("x", "#FFFFFF", 12)])])), []);
    });
    it("Đoạn lẫn nhiều màu (màu đọc ra rỗng / null) → bỏ qua đoạn đó", () => {
      assert.deepStrictEqual(lows(slideOf([box("Lẫn màu", 1, NOFILL, [para("Đỏ và trắng", null, 12), para("Xanh và vàng", "", 12)])])), []);
    });
    it("Hình không có chữ (hình chữ nhật trơn đọc màu chữ #FFFFFF) → không xét", () => {
      assert.deepStrictEqual(lows(slideOf([box("Hình trơn", 1, solid("#FFFFFF"), [], undefined, "GeometricShape"), box("Hình rỗng", 2, solid("#FFFFFF"), undefined, undefined, "GeometricShape")])), []);
    });
    it("Không đọc được thứ tự vẽ (PowerPoint cũ) hoặc nền tô → không kết luận", () => {
      const noZ = box("Chữ", 1, NOFILL, [para("x", "#FFFFFF", 12)]);
      delete noZ.z;
      assert.deepStrictEqual(lows(slideOf([noZ])), []);
      assert.deepStrictEqual(lows(slideOf([box("Chữ", 1, undefined, [para("x", "#FFFFFF", 12)])])), []);
    });
    it("Hình nằm TRÊN khung chữ (zOrderPosition lớn hơn) không phải nền; khung không tô phía sau thì nhìn xuyên qua", () => {
      const text = box("Chữ", 2, NOFILL, [para("Chữ đen", "#000000", 12)]);
      const above = box("Khối đen phía trên", 3, solid("#000000"), undefined, [0, 0, 960, 540], "GeometricShape");
      const clear = box("Khung trong", 1, NOFILL, [], [0, 0, 960, 540]);
      assert.strictEqual(backgroundBehind(text, slideOf([clear, text, above])), "#FFFFFF");
      assert.deepStrictEqual(lows(slideOf([clear, text, above])), []);
    });
    it("Đường kẻ chạy qua tâm khung chữ không che nền", () => {
      const line: DeckShape = { name: "Đường", type: "Line", z: 1, box: [0, 0, 960, 540] };
      const text = box("Chữ", 2, NOFILL, [para("x", "#000000", 12)]);
      assert.strictEqual(backgroundBehind(text, slideOf([line, text])), "#FFFFFF");
    });
  });

  it("Gợi ý màu chữ: màu chủ đề tương phản cao nhất nếu đạt ngưỡng, không thì đen / trắng", () => {
    assert.deepStrictEqual(suggestTextColor("#FFFF00", 4.5, ["#44546A", "#FFFFFF"]).color, "#44546A");
    assert.strictEqual(suggestTextColor("#1F3864", 4.5, ["#FFFF00"]).color, "#FFFF00");
    assert.strictEqual(suggestTextColor("#808080", 4.5, ["#777777"]).color, "#000000");
    assert.strictEqual(suggestTextColor("#002060", 4.5).color, "#FFFFFF");
    const r = checkDeck([slideOf([box("Vàng", 1, solid("#FFFF00"), [para("x", "#FFFFFF", 12)], undefined, "GeometricShape")])], { ...O, suggestColors: ["#44546A", "#E7E6E6"] });
    assert.match(r.issues.find((i) => i.kind === "contrast")!.fix || "", /font_color "#44546A"/);
  });

  it("suggestColors không bật phép kiểm màu ngoài bảng màu chủ đề", () => {
    const r = checkDeck([slideOf([box("Đỏ", 1, NOFILL, [para("x", "#C00000", 24)])])], { ...O, suggestColors: ["#000000"] });
    assert.ok(!r.issues.some((i) => i.kind === "color"));
  });
});
