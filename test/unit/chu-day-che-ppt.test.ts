/** ppt_check_deck, nhóm 2 (5/12/2026, quyết định Q9: chỉ cảnh báo, không chặn): slide quá nhiều chữ, chuỗi slide dày chữ liền nhau,
 *  chữ bị hình khác che. Quy tắc ở docs/quy-tac/powerpoint.md. Mỗi phép kiểm có ca cố ý sai (phải không báo / phải báo). */
import * as assert from "assert";
import { DeckFill, DeckShape, DeckSlide, DENSE_RUN_EACH, DENSE_SLIDE, checkDeck, countSyllables, deckIssuesOut, opaqueCover, slideSyllables, unionArea } from "../../src/core/deckcheck";
import { DECK_CODES } from "../../src/core/findingcodes";

const O = { slideW: 960, slideH: 540, themeFonts: ["Calibri"] };
const NOFILL: DeckFill = { type: "NoFill", color: "", transparency: 1 };
const solid = (color: string, transparency = 0): DeckFill => ({ type: "Solid", color, transparency });
const words = (n: number) => Array.from({ length: n }, (_, i) => (i % 2 ? "nội" : "dung")).join(" ");
const title = (): DeckShape => ({ name: "Title 1", type: "Placeholder", isTitle: true, z: 0, fill: NOFILL, box: [40, 20, 880, 60], paragraphs: [{ text: "Tiêu đề", font: "Calibri", size: 32, color: "#000000" }], autoSize: "AutoSizeShapeToFitText" });
/** Khung chữ; `text` rỗng = ô giữ chỗ trống */
const tb = (name: string, z: number, text: string, box: [number, number, number, number], fill: DeckFill = NOFILL, type = "TextBox"): DeckShape => ({
  name,
  type,
  z,
  fill,
  box,
  paragraphs: text ? [{ text, font: "Calibri", size: 18, color: "#000000" }] : [],
  autoSize: "AutoSizeShapeToFitText",
});
const slide = (n: number, shapes: DeckShape[]): DeckSlide => ({ slide: n, shapes: [title(), ...shapes], background: solid("#FFFFFF"), inherited: [] });
/** Slide có tiêu đề (2 tiếng) + thân bài để tổng số tiếng đúng `total` */
const withSyllables = (n: number, total: number) => slide(n, [tb("Body", 1, words(total - 2), [40, 100, 880, 400])]);
const kinds = (slides: DeckSlide[], k: string) => checkDeck(slides, O).issues.filter((i) => i.kind === k);

describe("PowerPoint · kiểm bài nhóm 2: chữ dày, chuỗi dày, chữ bị che", () => {
  describe("Đếm tiếng", () => {
    it("đếm cụm có chữ cái; cụm chỉ số / dấu không đếm", () => {
      assert.strictEqual(countSyllables("Bên Thuê có nghĩa vụ"), 5);
      assert.strictEqual(countSyllables("  Nội dung,\n12 tháng\v(2026)  "), 3);
      assert.strictEqual(countSyllables("Điều 5."), 1); // "5." không có chữ cái
      // Ca cố ý sai: toàn số và dấu
      assert.strictEqual(countSyllables("2026 1.000 – % 15,5 (3)"), 0);
      assert.strictEqual(countSyllables(""), 0);
    });
    it("tính chữ mọi hình có chữ và ô bảng; ô giữ chỗ trống không tính", () => {
      const tab: DeckShape = { name: "Bảng", type: "Table", z: 2, box: [40, 300, 400, 100], cells: [["Hạng mục", "Giá trị"], ["Móng", "1.000"]] };
      const s = slide(1, [tb("Body", 1, "một hai ba", [40, 100, 400, 100]), tb("Trống", 3, "", [500, 100, 400, 100], NOFILL, "Placeholder"), tab]);
      assert.strictEqual(slideSyllables(s), 2 + 3 + 5); // tiêu đề + thân + ô bảng ("1.000" không đếm)
    });
  });

  describe("dense_text: slide quá 200 tiếng", () => {
    it("201 tiếng → một điểm, gợi ý tách slide và chuyển vào ghi chú (người dùng tự làm); 200 tiếng thì không", () => {
      const r = kinds([withSyllables(1, DENSE_SLIDE + 1)], "dense_text");
      assert.strictEqual(r.length, 1);
      assert.match(r[0].message, /khoảng 201 tiếng/);
      assert.match(r[0].fix || "", /ppt_add_slide/);
      assert.match(r[0].fix || "", /ghi chú diễn giả/);
      // Ca cố ý sai: đúng ngưỡng
      assert.deepStrictEqual(kinds([withSyllables(1, DENSE_SLIDE)], "dense_text"), []);
    });
    it("chữ trong bảng cộng vào; bảng toàn số không làm slide thành dày chữ", () => {
      const text: DeckShape = { name: "Bảng chữ", type: "Table", z: 2, box: [40, 300, 400, 100], cells: [[words(60)]] };
      assert.strictEqual(kinds([slide(1, [tb("Body", 1, words(150), [40, 100, 880, 150]), text])], "dense_text").length, 1);
      const nums: DeckShape = { name: "Bảng số", type: "Table", z: 2, box: [40, 300, 400, 100], cells: Array.from({ length: 30 }, (_, i) => Array.from({ length: 10 }, (_, j) => String(i * 10 + j))) };
      assert.deepStrictEqual(kinds([slide(1, [tb("Body", 1, words(150), [40, 100, 880, 150]), nums])], "dense_text"), []);
    });
  });

  describe("dense_run: từ 3 slide liền nhau, mỗi slide quá 150 tiếng", () => {
    const dense = DENSE_RUN_EACH + 10;
    it("3 slide liền nhau → MỘT điểm cho cả chuỗi (Slide a–b), không mỗi slide một điểm", () => {
      const r = kinds([1, 2, 3].map((n) => withSyllables(n, dense)), "dense_run");
      assert.strictEqual(r.length, 1);
      assert.strictEqual(r[0].slide, 1);
      assert.match(r[0].message, /^Slide 1–3: 3 slide liền nhau/);
    });
    it("4 slide liền nhau → một điểm Slide 1–4; hai chuỗi tách nhau → hai điểm", () => {
      const r = kinds([1, 2, 3, 4].map((n) => withSyllables(n, dense)), "dense_run");
      assert.strictEqual(r.length, 1);
      assert.match(r[0].message, /^Slide 1–4/);
      const two = [1, 2, 3].map((n) => withSyllables(n, dense)).concat(withSyllables(4, 20), ...[5, 6, 7].map((n) => withSyllables(n, dense)));
      assert.deepStrictEqual(kinds(two, "dense_run").map((i) => i.slide), [1, 5]);
    });
    it("ca cố ý sai: 2 slide; slide giữa đúng 150 tiếng; số slide không liền nhau (kiểm slide 1, 2, 4) → không báo", () => {
      assert.deepStrictEqual(kinds([1, 2].map((n) => withSyllables(n, dense)), "dense_run"), []);
      assert.deepStrictEqual(kinds([withSyllables(1, dense), withSyllables(2, DENSE_RUN_EACH), withSyllables(3, dense)], "dense_run"), []);
      assert.deepStrictEqual(kinds([1, 2, 4].map((n) => withSyllables(n, dense)), "dense_run"), []);
    });
  });

  describe("covered_text: chữ nằm dưới hình che được, phần che quá 25% vùng chữ", () => {
    const text = () => tb("Chữ", 1, "Nội dung quan trọng của slide", [100, 200, 300, 40]);
    const over = (fill: DeckFill | undefined, type = "GeometricShape", z = 2, box: [number, number, number, number] = [100, 190, 300, 60]): DeckShape => ({ name: "Che", type, z, fill, box });
    it("hình tô đặc, ảnh, bảng, biểu đồ nằm trên → báo, nêu tỷ lệ che", () => {
      const r = kinds([slide(1, [text(), over(solid("#4472C4"))])], "covered_text");
      assert.strictEqual(r.length, 1);
      assert.strictEqual(r[0].shape, "Chữ");
      assert.match(r[0].message, /hình tô màu “Che” \(100% vùng chữ\)/);
      for (const [type, word] of [["Image", "ảnh"], ["Table", "bảng"], ["Chart", "biểu đồ"]]) {
        const x = kinds([slide(1, [text(), over(undefined, type)])], "covered_text");
        assert.strictEqual(x.length, 1, type);
        assert.match(x[0].message, new RegExp(`bị ${word} “Che”`));
      }
    });
    it("ca cố ý sai: hình không tô, nửa trong (≥ 0,5), đường kẻ, nằm DƯỚI chữ, che dưới 25%, thiếu thứ tự vẽ → không báo", () => {
      assert.deepStrictEqual(kinds([slide(1, [text(), over(NOFILL)])], "covered_text"), []);
      assert.deepStrictEqual(kinds([slide(1, [text(), over(solid("#4472C4", 0.5))])], "covered_text"), []);
      assert.deepStrictEqual(kinds([slide(1, [text(), over(undefined, "Line")])], "covered_text"), []);
      assert.deepStrictEqual(kinds([slide(1, [text(), over(solid("#4472C4"), "GeometricShape", 0)])], "covered_text"), []);
      // Phủ 20% bề ngang vùng chữ
      assert.deepStrictEqual(kinds([slide(1, [text(), over(solid("#4472C4"), "GeometricShape", 2, [340, 190, 60, 60])])], "covered_text"), []);
      const noZ = text();
      delete noZ.z;
      assert.deepStrictEqual(kinds([slide(1, [noZ, over(solid("#4472C4"))])], "covered_text"), []);
      // Khung chữ trống không tô nằm trên: không che
      assert.deepStrictEqual(kinds([slide(1, [text(), tb("Trống", 2, "", [100, 190, 300, 60])])], "covered_text"), []);
    });
    it("hình tô đặc CÓ CHỮ đè lên khung chữ: báo covered_text, KHÔNG báo thêm overlap cho cùng cặp", () => {
      const r = checkDeck([slide(1, [text(), tb("Nhãn", 2, "Nhãn đè lên", [100, 195, 300, 40], solid("#FFC000"), "GeometricShape")])], O).issues;
      assert.strictEqual(r.filter((i) => i.kind === "covered_text").length, 1);
      assert.strictEqual(r.filter((i) => i.kind === "overlap").length, 0);
    });
    it("ca cố ý sai: hai khung chữ không tô chồng nhau → vẫn là overlap (chữ đè chữ), không phải covered_text", () => {
      const r = checkDeck([slide(1, [text(), tb("Chữ 2", 2, "Chữ khác đè lên", [100, 195, 300, 40])])], O).issues;
      assert.strictEqual(r.filter((i) => i.kind === "overlap").length, 1);
      assert.strictEqual(r.filter((i) => i.kind === "covered_text").length, 0);
    });
    it("hai hình trùng tên: tách cặp theo đối tượng, không theo tên", () => {
      const a = tb("Text 2", 1, "Chữ dưới", [100, 200, 300, 40]);
      const b = tb("Text 2", 2, "Chữ trên không tô", [100, 195, 300, 40]);
      const c = tb("Text 2", 3, "Chữ trên tô đặc", [100, 195, 300, 40], solid("#FFC000"), "GeometricShape");
      const r = checkDeck([slide(1, [a, b, c])], O).issues;
      // a bị c che, b bị c che: 2 covered_text; a–b là chữ đè chữ: 1 overlap
      assert.strictEqual(r.filter((i) => i.kind === "covered_text").length, 2);
      assert.strictEqual(r.filter((i) => i.kind === "overlap").length, 1);
    });
    // Kiểm toán nhóm 2 (ChatGPT B1, 6/12/2026): tỷ lệ che theo DIỆN TÍCH HỢP của mọi hình che
    it("hai hình mỗi hình che 15%, không chồng nhau → tổng 30% → báo, nêu cả hai hình và tổng", () => {
      // Vùng chữ ước lượng của text(): chiều ngang 300 → mỗi hình rộng 45 (15%) phủ hết chiều cao
      const a: DeckShape = { name: "Che A", type: "GeometricShape", z: 2, fill: solid("#4472C4"), box: [100, 190, 45, 60] };
      const b: DeckShape = { name: "Che B", type: "GeometricShape", z: 3, fill: solid("#4472C4"), box: [355, 190, 45, 60] };
      const r = kinds([slide(1, [text(), a, b])], "covered_text");
      assert.strictEqual(r.length, 1);
      assert.match(r[0].message, /“Che A”.*“Che B”|“Che B”.*“Che A”/);
      assert.match(r[0].message, /tổng cộng \d+% vùng chữ bị che/);
    });
    it("hình chỉ sượt mép (dưới 0,5% vùng chữ) ghi “dưới 1%”, không ghi “0%” (Gemini, phản biện phát hành 4.23.0)", () => {
      const a: DeckShape = { name: "Che lớn", type: "GeometricShape", z: 2, fill: solid("#4472C4"), box: [100, 190, 150, 60] };
      const b: DeckShape = { name: "Che mép", type: "GeometricShape", z: 3, fill: solid("#4472C4"), box: [399, 190, 30, 60] };
      const r = kinds([slide(1, [text(), a, b])], "covered_text");
      assert.strictEqual(r.length, 1);
      assert.match(r[0].message, /“Che mép” \(dưới 1% vùng chữ\)/);
      assert.doesNotMatch(r[0].message, /\(0% vùng chữ\)/);
    });
    it("ca cố ý sai: hai hình 20% CHỒNG LÊN NHAU (cùng chỗ) → hợp vẫn 20% → không báo (không đếm trùng)", () => {
      const a: DeckShape = { name: "Che A", type: "GeometricShape", z: 2, fill: solid("#4472C4"), box: [340, 190, 60, 60] };
      const b: DeckShape = { name: "Che B", type: "GeometricShape", z: 3, fill: solid("#4472C4"), box: [340, 190, 60, 60] };
      assert.deepStrictEqual(kinds([slide(1, [text(), a, b])], "covered_text"), []);
    });
    it("unionArea: hợp hình chữ nhật, phần chồng không đếm trùng, hình rỗng bỏ qua", () => {
      assert.strictEqual(unionArea([]), 0);
      assert.strictEqual(unionArea([[0, 0, 10, 10]]), 100);
      assert.strictEqual(unionArea([[0, 0, 10, 10], [5, 5, 15, 15]]), 175);
      assert.strictEqual(unionArea([[0, 0, 10, 10], [0, 0, 10, 10]]), 100);
      assert.strictEqual(unionArea([[0, 0, 10, 10], [20, 0, 10, 10]]), 100); // hình rỗng (phải < trái)
    });
    it("kết quả gửi model (deckIssuesOut) giữ mã PPxx ở mọi điểm; chữ bị che là PP12 mức cảnh báo (vùng chữ là ước lượng)", () => {
      const rep = checkDeck([slide(1, [text(), { name: "Che", type: "Image", z: 2, box: [100, 190, 300, 60] }]), withSyllables(2, DENSE_SLIDE + 5)], O);
      const out = deckIssuesOut(rep.issues);
      assert.ok(out.length >= 2);
      for (const i of out) assert.match(i.code, /^PP\d\d$/, i.kind);
      assert.strictEqual(out.find((i) => i.kind === "covered_text")?.code, "PP12");
      assert.strictEqual(DECK_CODES.covered_text.level, "cảnh báo");
    });
    it("opaqueCover: ảnh / bảng / biểu đồ luôn che; tô Solid độ trong dưới 0,5; không đọc được nền tô thì không", () => {
      assert.strictEqual(opaqueCover({ name: "a", type: "Image", box: [0, 0, 1, 1] }), true);
      assert.strictEqual(opaqueCover({ name: "a", type: "GeometricShape", box: [0, 0, 1, 1], fill: solid("#000000", 0.49) }), true);
      assert.strictEqual(opaqueCover({ name: "a", type: "GeometricShape", box: [0, 0, 1, 1], fill: { type: "Gradient" } }), false);
      assert.strictEqual(opaqueCover({ name: "a", type: "Group", box: [0, 0, 1, 1] }), false);
      assert.strictEqual(opaqueCover({ name: "a", type: "Placeholder", box: [0, 0, 1, 1] }), false);
    });
  });
});
