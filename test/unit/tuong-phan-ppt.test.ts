/** ppt_check_deck: chữ tương phản thấp với nền (WCAG 2.x, 5/12/2026, docs/quy-tac/powerpoint.md).
 *  Chữ thường cần ≥ 4,5:1; chữ lớn (≥ 18 pt, hoặc ≥ 14 pt đậm) cần ≥ 3:1. Nền không chắc (ảnh, chuyển sắc, nửa trong) thì bỏ qua, không đoán. */
import * as assert from "assert";
import { DeckFill, DeckPara, DeckShape, DeckSlide, backgroundBehind, checkDeck, contrastNeed, ratioText, suggestTextColor } from "../../src/core/deckcheck";
import { contrastFillOk, decorBoxes } from "../../src/office/pptDesign";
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
const slideOf = (shapes: DeckShape[], background: DeckFill | null = WHITE_BG, inherited: [number, number, number, number][] | null = []): DeckSlide => ({
  slide: 1,
  shapes: [title(), ...shapes],
  background: background || undefined,
  inherited: inherited || undefined, // null = chưa đọc được hình của bố cục / mẫu
});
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
  it("Ngưỡng: chữ thường 4,5:1; ≥ 18 pt hoặc ≥ 14 pt đậm 3:1; không rõ cỡ thì 3:1; 14–18 pt không rõ đậm thì 4,5:1 (soát Gemini)", () => {
    assert.strictEqual(contrastNeed(12, false), 4.5);
    assert.strictEqual(contrastNeed(16, false), 4.5);
    assert.strictEqual(contrastNeed(17.9, false), 4.5);
    assert.strictEqual(contrastNeed(18, false), 3);
    assert.strictEqual(contrastNeed(14, true), 3);
    assert.strictEqual(contrastNeed(13, true), 4.5);
    assert.strictEqual(contrastNeed(null, false), 3);
    assert.strictEqual(contrastNeed(16, null), 4.5);
    assert.strictEqual(contrastNeed(16, undefined), 4.5);
    assert.strictEqual(contrastNeed(20, null), 3);
  });
  it("Câu báo ghi “không rõ đậm” khi 14–18 pt lẫn đậm / thường; tỷ lệ 4,5 tính ra 4,4999… vẫn hiện 4,5", () => {
    const g = greyOnWhite(3.5);
    const r = lows(slideOf([box("Lẫn đậm", 1, NOFILL, [para("Ý chính", g, 16, null)])]));
    assert.strictEqual(r.length, 1);
    assert.match(r[0].message, /cần từ 4,5:1 \(chữ 16 pt, không rõ đậm nên tính như chữ thường\)/);
    // Ca cố ý sai: cùng chữ nhưng biết là đậm → chữ lớn, 3,5:1 đạt → không báo
    assert.deepStrictEqual(lows(slideOf([box("Đậm", 1, NOFILL, [para("Ý chính", g, 16, true)])])), []);
    assert.strictEqual(ratioText(4.5 - 1e-12), "4,5");
    assert.strictEqual(ratioText(4.46), "4,4");
    assert.strictEqual(ratioText(2.999999999999), "3,0");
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
    it("Nền lấy từ hình đặc phía sau (zOrderPosition nhỏ hơn, chứa trọn khung chữ), không lấy nền slide", () => {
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
    it("Khung không tô phía sau thì nhìn xuyên qua; khung không tô phía TRÊN không đổi nền", () => {
      const text = box("Chữ", 2, NOFILL, [para("Chữ đen", "#000000", 12)]);
      const clear = box("Khung trong", 1, NOFILL, [], [0, 0, 960, 540]);
      const clearAbove = box("Khung trong phía trên", 3, NOFILL, [para("ghi chú", "#000000", 12)], [0, 0, 960, 540]);
      assert.strictEqual(backgroundBehind(text, slideOf([clear, text, clearAbove])), "#FFFFFF");
      assert.deepStrictEqual(lows(slideOf([clear, text, clearAbove])), []);
    });
    it("Đường kẻ chạy qua tâm khung chữ không che nền", () => {
      const line: DeckShape = { name: "Đường", type: "Line", z: 1, box: [0, 0, 960, 540] };
      const text = box("Chữ", 2, NOFILL, [para("x", "#000000", 12)]);
      assert.strictEqual(backgroundBehind(text, slideOf([line, text])), "#FFFFFF");
    });
  });

  describe("Soát độc lập (Gemini) — N10a/b/c", () => {
    const text = () => box("Chữ", 5, NOFILL, [para("Chữ trắng", "#FFFFFF", 12)]); // khung [100, 200, 300, 80], tâm (250, 240)
    it("N10a: hình tô đặc phía sau chứa TÂM nhưng không chứa trọn khung chữ → không kết luận (trước đây lấy màu của nó)", () => {
      const half = box("Nửa vàng", 1, solid("#FFFF00"), undefined, [0, 150, 260, 200], "GeometricShape");
      const t = text();
      assert.strictEqual(backgroundBehind(t, slideOf([half, t], solid("#002060"))), null);
      assert.deepStrictEqual(lows(slideOf([half, t], solid("#002060"))).filter((i) => i.shape === "Chữ"), []);
    });
    it("N10a: hình tô đặc che một góc (không chứa tâm) → không kết luận, không lấy nền slide", () => {
      const corner = box("Góc xanh", 1, solid("#002060"), undefined, [0, 150, 150, 200], "GeometricShape");
      const t = text();
      assert.strictEqual(backgroundBehind(t, slideOf([corner, t])), null);
    });
    it("N10a: chứa trọn với sai số 2 pt thì nhận; hụt 5 pt thì không; hình không tô che một phần thì nhìn xuyên qua", () => {
      const t = text();
      const near = box("Gần khít", 1, solid("#FFFF00"), undefined, [101, 201, 298, 78], "GeometricShape");
      assert.strictEqual(backgroundBehind(t, slideOf([near, t])), "#FFFF00");
      const short = box("Hụt", 1, solid("#FFFF00"), undefined, [105, 205, 290, 70], "GeometricShape");
      assert.strictEqual(backgroundBehind(t, slideOf([short, t])), null);
      const clear = box("Khung trong lệch", 2, NOFILL, [para("ghi chú", "#000000", 12)], [200, 100, 400, 150]);
      const full = box("Nền vàng", 1, solid("#FFFF00"), undefined, [0, 0, 960, 540], "GeometricShape");
      assert.strictEqual(backgroundBehind(t, slideOf([full, clear, t])), "#FFFF00");
    });
    it("N10a: hình đặc chứa trọn nằm trên một hình che một phần → lấy hình trên (hình dưới bị che hết)", () => {
      const t = text();
      const partial = box("Che một phần", 1, solid("#002060"), undefined, [0, 150, 150, 200], "GeometricShape");
      const full = box("Nền vàng", 2, solid("#FFFF00"), undefined, [50, 150, 500, 200], "GeometricShape");
      assert.strictEqual(backgroundBehind(t, slideOf([partial, full, t])), "#FFFF00");
    });
    it("N10b: chỉ đọc nền tô của hình có khung chữ thật; ô giữ chỗ trống loại Content / Picture (có thể chứa ảnh, bảng, biểu đồ) thì không", () => {
      assert.strictEqual(contrastFillOk("GeometricShape", ""), true);
      assert.strictEqual(contrastFillOk("TextBox", "abc"), true);
      assert.strictEqual(contrastFillOk("Placeholder", "Tiêu đề", "Title"), true);
      assert.strictEqual(contrastFillOk("Placeholder", "", "Body"), true);
      // Ca cố ý sai: ô giữ chỗ đang chứa ảnh / bảng / biểu đồ
      for (const holder of ["Content", "Picture", "Chart", "Table", "Object", undefined]) assert.strictEqual(contrastFillOk("Placeholder", "", holder), false, String(holder));
      assert.strictEqual(contrastFillOk("Placeholder", undefined, "Body"), false);
      assert.strictEqual(contrastFillOk("GeometricShape", undefined), false);
      assert.strictEqual(contrastFillOk("Image", ""), false);
    });
    it("N10b: ô giữ chỗ chứa ảnh (không có nền tô) nằm dưới khung chữ → nền không biết, không báo", () => {
      const holder: DeckShape = { name: "Ô ảnh", type: "Placeholder", z: 1, box: [0, 100, 960, 300] };
      const t = text();
      assert.strictEqual(backgroundBehind(t, slideOf([holder, t])), null);
      assert.deepStrictEqual(lows(slideOf([holder, t])).filter((i) => i.shape === "Chữ"), []);
    });
    it("N10c: hình trang trí của bố cục / mẫu chạm khung chữ, hoặc chưa đọc được → không dùng nền slide", () => {
      const t = () => text();
      // Ca cố ý sai: không có hình trang trí nào chạm → nền slide trắng, chữ trắng → phải báo
      assert.strictEqual(lows(slideOf([t()], WHITE_BG, [[0, 0, 960, 60]])).filter((i) => i.shape === "Chữ").length, 1);
      assert.strictEqual(backgroundBehind(t(), slideOf([t()], WHITE_BG, [[0, 0, 960, 60]])), "#FFFFFF");
      assert.strictEqual(backgroundBehind(t(), slideOf([t()], WHITE_BG, [[0, 220, 960, 40]])), null);
      assert.strictEqual(backgroundBehind(t(), slideOf([t()], WHITE_BG, null)), null);
      assert.deepStrictEqual(lows(slideOf([t()], WHITE_BG, [[0, 220, 960, 40]])).filter((i) => i.shape === "Chữ"), []);
    });
    it("N10c: hình đặc trên slide chứa trọn khung chữ thì che hình của bố cục / mẫu → vẫn kết luận", () => {
      const tt = text();
      const full = box("Nền vàng", 1, solid("#FFFF00"), undefined, [0, 0, 960, 540], "GeometricShape");
      assert.strictEqual(backgroundBehind(tt, slideOf([full, tt], WHITE_BG, null)), "#FFFF00");
    });
    it("N10c: khung hình trang trí bỏ ô giữ chỗ và đường kẻ của bố cục / mẫu", () => {
      const items = [
        { type: "Placeholder", left: 0, top: 0, width: 960, height: 100 },
        { type: "Line", left: 0, top: 100, width: 960, height: 0 },
        { type: "Image", left: 860, top: 480, width: 80, height: 40 },
        { type: "GeometricShape", left: 0, top: 500, width: 960, height: 40 },
      ];
      assert.deepStrictEqual(decorBoxes(items), [
        [860, 480, 80, 40],
        [0, 500, 960, 40],
      ]);
    });
  });

  describe("Soát độc lập (ChatGPT) — 3 điểm Vừa", () => {
    // Khung chữ [100, 200, 300, 80]
    const above = (fill: DeckFill | undefined, type = "GeometricShape", b: [number, number, number, number] = [300, 180, 200, 60]): DeckShape => ({ name: "Phía trên", type, z: 9, fill, box: b });
    it("#1 (không sửa, mã đã đúng): dải màu KHÔNG có chữ dưới khung chữ không tô vẫn được đọc nền tô và lấy làm nền", () => {
      assert.strictEqual(contrastFillOk("GeometricShape", ""), true);
      const band = box("Dải màu", 1, solid("#FFFF00"), [], [0, 150, 960, 200], "GeometricShape");
      const t = box("Chữ", 2, NOFILL, [para("Chữ trắng", "#FFFFFF", 12)]);
      assert.strictEqual(backgroundBehind(t, slideOf([band, t])), "#FFFF00");
      assert.strictEqual(lows(slideOf([band, t])).filter((i) => i.shape === "Chữ").length, 1);
      // Ca cố ý sai: dải màu chưa đọc được nền tô (fill không có) khác hẳn NoFill → không kết luận
      const unread = box("Dải lạ", 1, undefined, [], [0, 150, 960, 200], "Freeform");
      assert.strictEqual(backgroundBehind(t, slideOf([unread, t])), null);
    });
    it("#2: khung chữ tự tô đặc nhưng có hình tô nằm TRÊN chạm khung → không kết luận, không báo", () => {
      const own = () => box("Vàng", 5, solid("#FFFF00"), [para("Cảnh báo", "#FFFFFF", 24)], undefined, "GeometricShape");
      // Ca cố ý sai: không có gì phía trên → phải báo
      assert.strictEqual(lows(slideOf([own()])).length, 1);
      for (const f of [solid("#1F3864"), solid("#000000", 0.6), { type: "Gradient" } as DeckFill]) {
        const t = own();
        assert.strictEqual(backgroundBehind(t, slideOf([t, above(f)])), null, JSON.stringify(f));
        assert.deepStrictEqual(lows(slideOf([t, above(f)])), [], JSON.stringify(f));
      }
      for (const type of ["Image", "Chart", "Table", "Group"]) {
        const t = own();
        assert.strictEqual(backgroundBehind(t, slideOf([t, above(undefined, type)])), null, type);
      }
    });
    it("#2: hình phía trên không tô, đường kẻ, hoặc không chạm khung chữ → vẫn kết luận", () => {
      const t = () => box("Vàng", 5, solid("#FFFF00"), [para("Cảnh báo", "#FFFFFF", 24)], undefined, "GeometricShape");
      const a = t();
      assert.strictEqual(backgroundBehind(a, slideOf([a, above(NOFILL, "TextBox")])), "#FFFF00");
      const b = t();
      assert.strictEqual(backgroundBehind(b, slideOf([b, above(undefined, "Line")])), "#FFFF00");
      const c = t();
      assert.strictEqual(backgroundBehind(c, slideOf([c, above(solid("#1F3864"), "GeometricShape", [500, 200, 100, 80])])), "#FFFF00");
    });
    it("#3: cùng một luật cho khung chữ không tô — hình tô phía trên chạm khung thì bỏ qua, che quá 25% thì có covered_text", () => {
      const t = () => box("Chữ", 5, NOFILL, [para("Chữ trắng", "#FFFFFF", 12)]);
      // Ca cố ý sai: không có gì phía trên → nền trắng, chữ trắng → phải báo
      assert.strictEqual(lows(slideOf([t()])).filter((i) => i.shape === "Chữ").length, 1);
      const small = above(solid("#1F3864"), "GeometricShape", [380, 180, 100, 60]); // chạm mép phải, dưới 25%
      const a = t();
      assert.strictEqual(backgroundBehind(a, slideOf([a, small])), null);
      const r1 = checkDeck([slideOf([t(), small])], O).issues.filter((i) => i.shape === "Chữ");
      assert.deepStrictEqual(r1.map((i) => i.kind), []);
      const big = above(solid("#1F3864"), "GeometricShape", [100, 180, 300, 120]);
      const r2 = checkDeck([slideOf([t(), big])], O).issues.filter((i) => i.shape === "Chữ");
      assert.deepStrictEqual(r2.map((i) => i.kind), ["covered_text"]);
    });
    it("#3: khung chữ không đọc được thứ tự vẽ thì bỏ qua cả khi tự tô đặc (trước đây vẫn kết luận)", () => {
      const t = box("Vàng", 5, solid("#FFFF00"), [para("Cảnh báo", "#FFFFFF", 24)], undefined, "GeometricShape");
      delete t.z;
      assert.strictEqual(backgroundBehind(t, slideOf([t])), null);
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
