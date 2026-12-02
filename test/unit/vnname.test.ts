/** Tách / ghép họ tên người Việt (src/core/vn/vnname.ts) */
import * as assert from "assert";
import { joinName, splitFullName } from "../../src/core/vn/vnname";

describe("vnname · tách và ghép họ tên", () => {
  it("Ba từ trở lên: họ = từ đầu, tên = từ cuối, đệm = phần giữa", () => {
    assert.deepStrictEqual(splitFullName("Nguyễn Văn An"), { hoDem: "Nguyễn Văn", ten: "An", ho: "Nguyễn", dem: "Văn" });
    assert.deepStrictEqual(splitFullName("Tôn Nữ Thị Ninh"), { hoDem: "Tôn Nữ Thị", ten: "Ninh", ho: "Tôn", dem: "Nữ Thị" });
    assert.deepStrictEqual(splitFullName("Trần Thị Thu Hà"), { hoDem: "Trần Thị Thu", ten: "Hà", ho: "Trần", dem: "Thị Thu" });
  });

  it("Hai từ: không có đệm; một từ: chỉ có tên; rỗng: mọi phần rỗng", () => {
    assert.deepStrictEqual(splitFullName("Lê Lợi"), { hoDem: "Lê", ten: "Lợi", ho: "Lê", dem: "" });
    assert.deepStrictEqual(splitFullName("An"), { hoDem: "", ten: "An", ho: "", dem: "" });
    assert.deepStrictEqual(splitFullName(""), { hoDem: "", ten: "", ho: "", dem: "" });
    assert.deepStrictEqual(splitFullName("     "), { hoDem: "", ten: "", ho: "", dem: "" });
  });

  it("Chuẩn hóa khoảng trắng (nhiều dấu cách, tab, khoảng trắng không ngắt, xuống dòng) và Unicode NFC", () => {
    assert.deepStrictEqual(splitFullName("  Nguyễn \t Văn  An \n"), { hoDem: "Nguyễn Văn", ten: "An", ho: "Nguyễn", dem: "Văn" });
    const nfd = "Phạm Thị Hương".normalize("NFD");
    const r = splitFullName(nfd);
    assert.strictEqual(r.ten, "Hương");
    assert.strictEqual(r.ten, r.ten.normalize("NFC"));
  });

  it("joinName ghép, bỏ phần rỗng, chuẩn hóa khoảng trắng; tách rồi ghép lại ra đúng tên đã chuẩn hóa", () => {
    assert.strictEqual(joinName("Nguyễn", "Văn", "An"), "Nguyễn Văn An");
    assert.strictEqual(joinName("Nguyễn", "", " Văn  An "), "Nguyễn Văn An");
    assert.strictEqual(joinName(), "");
    assert.strictEqual(joinName("", "  "), "");
    for (const full of ["Nguyễn Văn An", "  Lê   Lợi ", "An", "Tôn Nữ Thị Ninh"]) {
      const p = splitFullName(full);
      assert.strictEqual(joinName(p.ho, p.dem, p.ten), joinName(full));
      assert.strictEqual(joinName(p.hoDem, p.ten), joinName(full));
    }
  });

  it("Ca cố ý sai phải trượt: kỳ vọng tên = từ đầu bị bắt", () => {
    assert.throws(() => assert.strictEqual(splitFullName("Nguyễn Văn An").ten, "Nguyễn"));
  });
});
