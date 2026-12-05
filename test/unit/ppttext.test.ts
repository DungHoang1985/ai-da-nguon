import * as assert from "assert";
import { diffWords } from "../../src/core/worddiff";
import { applyTextEdits, checkPptTextArgs, planTextEdits, spellIssuesOf, transformPptText } from "../../src/core/ppttext";

describe("Tiện ích chữ PowerPoint (src/core/ppttext.ts)", () => {
  const roundTrip = (a: string, b: string) => assert.strictEqual(applyTextEdits(a, planTextEdits(a, b)), b, `${JSON.stringify(a)} → ${JSON.stringify(b)}`);

  it("kế hoạch thay khúc: áp lên chữ cũ ra đúng chữ mới", () => {
    roundTrip("Hợp  đồng thuê   NHÀ", "Hợp đồng thuê NHÀ");
    roundTrip("a", "b");
    roundTrip("", "mới");
    roundTrip("Bên A", "");
    roundTrip("thuê nhà", "thuê căn nhà");
    roundTrip("nhà", "căn nhà");
    roundTrip("nhà", "nhà ở");
    roundTrip("Dòng 1\rDòng  2\r\rDòng 3 .", "Dòng 1\rDòng 2\r\rDòng 3.");
    roundTrip('Ông "A" nói', "Ông “A” nói");
  });

  it("kế hoạch thay khúc: ngẫu nhiên 500 cặp", () => {
    const pool = ["a", "b", " ", "  ", "đồng", "Ư", ".", ",", "\r", "\v", "x y", "“"];
    let seed = 7;
    const rnd = (n: number) => ((seed = (seed * 1103515245 + 12345) % 2147483648), seed % n);
    const make = () => Array.from({ length: rnd(9) }, () => pool[rnd(pool.length)]).join("");
    for (let i = 0; i < 500; i++) roundTrip(make(), make());
  });

  it("mỗi lần thay chạm ít nhất một ký tự, không chồng nhau, xếp phải → trái", () => {
    const e = planTextEdits("thuê nhà ở", "thuê căn nhà ở đó");
    assert.ok(e.length >= 2);
    e.forEach((x) => assert.ok(x.len >= 1));
    for (let k = 1; k < e.length; k++) assert.ok(e[k].at + e[k].len <= e[k - 1].at);
  });

  it("Ca cố ý sai: áp các lần thay theo thứ tự trái → phải thì vị trí xô, ra sai chữ", () => {
    const a = "Hợp  đồng thuê   NHÀ  ở";
    const b = "Hợp đồng thuê NHÀ ở";
    const e = planTextEdits(a, b);
    assert.ok(e.length >= 2);
    assert.notStrictEqual(applyTextEdits(a, e.slice().reverse()), b);
  });

  // Soát mã 5/12/2026 #1: diffWords gộp các chỗ đổi chỉ cách nhau khoảng trắng (kể cả xuống dòng) → IN HOA thành MỘT lần ghi cả khung,
  // mất chữ đậm, màu giữa câu và cấp đầu dòng. Kế hoạch phải thay từng từ và không lần nào vắt qua dấu xuống dòng.
  const crosses = (text: string, e: { at: number; len: number }[]) => e.some((x) => /[\r\n\v]/.test(text.slice(x.at, x.at + x.len)));
  it("IN HOA: thay từng từ, không lần thay nào vắt qua dấu xuống dòng", () => {
    const a = "Hợp đồng mua bán\rđiều khoản chung\vbên A";
    const b = transformPptText("change_case", { case: "upper" }, a)!;
    const e = planTextEdits(a, b);
    assert.strictEqual(applyTextEdits(a, e), b);
    assert.ok(!crosses(a, e), JSON.stringify(e));
    assert.ok(e.every((x) => !/\s/.test(a.slice(x.at, x.at + x.len))), `có lần thay nuốt khoảng trắng: ${JSON.stringify(e)}`);
    assert.strictEqual(e.length, 8);
  });
  it("Ca cố ý sai: lập kế hoạch thẳng từ diffWords thì vắt qua dấu xuống dòng — phép kiểm phải bắt", () => {
    const a = "Hợp đồng mua bán\rđiều khoản chung";
    const naive = diffWords(a, a.toUpperCase()).map((h) => ({ at: h.at, len: h.del.length }));
    assert.ok(crosses(a, naive));
  });
  it("chèn thuần nuốt nguyên từ đứng cạnh, không nuốt nửa cặp surrogate hay dấu xuống dòng", () => {
    const a = "😀abc\r“x”";
    const b = "😀 abc\r“ x”";
    const e = planTextEdits(a, b);
    assert.strictEqual(applyTextEdits(a, e), b);
    assert.ok(!crosses(a, e), JSON.stringify(e));
    for (const x of e) {
      const s = a.slice(x.at, x.at + x.len);
      assert.ok(!/^[\uDC00-\uDFFF]|[\uD800-\uDBFF]$/.test(s) && !/^[\uDC00-\uDFFF]|[\uD800-\uDBFF]$/.test(x.text), `cắt đôi surrogate: ${JSON.stringify(x)}`);
    }
  });

  it("chuẩn hóa từng đoạn, giữ dấu xuống đoạn và xuống dòng mềm", () => {
    assert.strictEqual(transformPptText("normalize", {}, "Bên  A ,thuê\rnhà  ở\vsố 5 ."), "Bên A, thuê\rnhà ở\vsố 5.");
    assert.strictEqual(transformPptText("normalize", {}, "Đã chuẩn."), null);
  });

  it("đổi hoa thường, kiểu bỏ dấu", () => {
    assert.strictEqual(transformPptText("change_case", { case: "upper" }, "hợp đồng\rthuê"), "HỢP ĐỒNG\rTHUÊ");
    assert.strictEqual(transformPptText("retone", { style: "new" }, "hoà thuận"), "hòa thuận");
  });

  it("chuyển mã TCVN3 theo phông; chữ Unicode giữ nguyên", () => {
    assert.strictEqual(transformPptText("convert_legacy", {}, "Hîp ®ång", ".VnTime"), "Hợp đồng");
    assert.strictEqual(transformPptText("convert_legacy", { encoding: "tcvn3" }, "Ghi chú", "Arial"), null);
  });

  it("soát chính tả: vị trí tính trên cả chữ của hình", () => {
    const t = "Dòng đầu\rsản suất";
    const x = spellIssuesOf(t).find((i) => i.word === "sản suất" || i.word === "suất");
    assert.ok(x, JSON.stringify(spellIssuesOf(t)));
    assert.strictEqual(t.slice(x!.index, x!.index + x!.length), x!.word);
    assert.strictEqual(transformPptText("spell_fix", {}, t), "Dòng đầu\rsản xuất");
  });

  it("kiểm tham số", () => {
    assert.throws(() => checkPptTextArgs({ action: "xoa" }), /không hỗ trợ/);
    assert.throws(() => checkPptTextArgs({ action: "change_case" }), /case/);
    assert.strictEqual(checkPptTextArgs({ action: "normalize" }), "normalize");
  });
});
