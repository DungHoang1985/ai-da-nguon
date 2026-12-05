/** Sổ mã phát hiện dùng chung (Q10 C): mã duy nhất, gắn vào kết quả phép kiểm, tài liệu sinh từ bảng không lệch */
import * as assert from "assert";
import * as fs from "fs";
import * as path from "path";
import { DECK_CODES, MODEL_CODES, TABLE_CODES, codeBookMarkdown, duplicateCodes, withCodes } from "../../src/core/findingcodes";
import { checkDeck } from "../../src/core/deckcheck";
import { auditModel } from "../../src/core/modelaudit";

const DOC = path.join(__dirname, "../../docs/quy-tac/ma-phat-hien.md");

describe("Sổ mã phát hiện (findingcodes.ts)", () => {
  it("không có mã trùng giữa các bảng; mã theo dạng 2 chữ + 2 số", () => {
    assert.deepStrictEqual(duplicateCodes(), []);
    for (const t of [DECK_CODES, TABLE_CODES, MODEL_CODES]) for (const e of Object.values(t)) assert.match(e.code, /^[A-Z]{2}\d{2}$/);
  });

  it("ca cố ý sai: hai bảng dùng cùng một mã thì duplicateCodes bắt được", () => {
    const a = { x: { code: "PP01", name: "a", level: "lỗi" as const, fix: "" } };
    const b = { y: { code: "PP01", name: "b", level: "lỗi" as const, fix: "" } };
    assert.deepStrictEqual(duplicateCodes([{ table: a }, { table: b }]), ["PP01"]);
  });

  it("withCodes gắn mã theo loại, giữ nguyên trường khác; loại lạ ra chuỗi rỗng", () => {
    const out = withCodes([{ kind: "contrast" as const, slide: 2 }], DECK_CODES);
    assert.deepStrictEqual(out, [{ kind: "contrast", slide: 2, code: "PP09" }]);
    const odd = withCodes([{ kind: "khong_co" }] as { kind: "khong_co" }[], {} as Record<"khong_co", never>);
    assert.strictEqual(odd[0].code, "");
  });

  it("kết quả checkDeck và auditModel mang mã", () => {
    const deck = checkDeck([{ slide: 1, shapes: [] } as never], { slideW: 960, slideH: 540, themeFonts: [], minSize: 12 });
    for (const i of deck.issues) assert.ok(i.code, `phát hiện ${i.kind} thiếu mã`);
    assert.ok(deck.issues.length > 0, "slide trống phải có ít nhất một phát hiện (thiếu tiêu đề)");
    const m = auditModel({
      r1c1: [["=R[0]C[-1]*1.1", "=R[0]C[-1]*1.1", "=R[0]C[-1]*1.2"]],
      formulas: [["=A1*1.1", "=B1*1.1", "=C1*1.2"]],
      values: [[1, 2, 3]],
      sheet: "S",
      origin: { row: 0, col: 1 },
      addr: (r: number, c: number) => `${String.fromCharCode(65 + c)}${r + 1}`,
    } as never);
    for (const f of m.findings) assert.match(String(f.code), /^XM\d{2}$/);
  });

  it("tài liệu docs/quy-tac/ma-phat-hien.md khớp bảng mã (GOLDEN_UPDATE=1 để sinh lại)", () => {
    const want = codeBookMarkdown();
    if (process.env.GOLDEN_UPDATE === "1") fs.writeFileSync(DOC, want, "utf8");
    assert.ok(fs.existsSync(DOC), "thiếu docs/quy-tac/ma-phat-hien.md — chạy GOLDEN_UPDATE=1 npm test");
    assert.strictEqual(fs.readFileSync(DOC, "utf8").replace(/\r\n/g, "\n"), want, "tài liệu lệch bảng mã — chạy GOLDEN_UPDATE=1 npm test");
  });
});
