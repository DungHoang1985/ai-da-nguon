/** Sổ mã phát hiện dùng chung (Q10 C): mã duy nhất, gắn vào kết quả phép kiểm, tài liệu sinh từ bảng không lệch */
import * as assert from "assert";
import * as fs from "fs";
import * as path from "path";
import { DECK_CODES, MODEL_CODES, TABLE_CODES, WORD_CONSISTENCY_CODES, WORD_PAGE_CODES, codeBookMarkdown, consistencyCode, duplicateCodes, withCodes } from "../../src/core/findingcodes";
import { checkConsistency } from "../../src/core/consistency";
import { checkToc, pageNumberWarning } from "../../src/core/docstructure";
import { ND30_ELEMENTS, checkNd30 } from "../../src/core/nd30check";
import { objectWarnings } from "../../src/core/pageobjects";
import { ParaRow } from "../../src/core/outline";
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

describe("Sổ mã phát hiện — Word (WN, WT)", () => {
  const rowsOf = (xs: [string, number?][]): ParaRow[] => xs.map(([text, lv], i) => ({ i, text, outlineLevel: lv ?? 10 }));

  it("tiền tố đúng nhóm: soát nhất quán WN, thể thức trang WT; không trùng với các bảng khác", () => {
    for (const e of Object.values(WORD_CONSISTENCY_CODES)) assert.match(e.code, /^WN\d{2}$/);
    for (const e of Object.values(WORD_PAGE_CODES)) assert.match(e.code, /^WT\d{2}$/);
    assert.deepStrictEqual(duplicateCodes(), []);
    // mã đã cấp không đổi (5/12/2026)
    assert.strictEqual(WORD_CONSISTENCY_CODES.numbering.code, "WN01");
    assert.strictEqual(WORD_CONSISTENCY_CODES.heading_jump.code, "WN11");
    assert.strictEqual(WORD_PAGE_CODES.page_number_missing.code, "WT01");
    assert.strictEqual(WORD_PAGE_CODES.tieu_de_hoa_moi_chu.code, "WT26");
  });

  it("tiêu đề nhảy cấp, mục lục lệch tiêu đề mang mã luật con (WN11–13), không lẫn mã loại (WN01, WN02)", () => {
    const jumps = checkConsistency(rowsOf([["Chương I", 1], ["Mục con", 3]]), { checks: ["numbering"] }).issues;
    assert.deepStrictEqual(jumps.map(consistencyCode), ["WN11"]);
    const toc = checkToc({ code: 'TOC \\o "1-3"', entries: [{ i: 0, text: "Chương cũ\t1" }] }, rowsOf([["mục lục"], ["Chương mới", 1]]));
    assert.deepStrictEqual(toc.map(consistencyCode).sort(), ["WN12", "WN13"]);
    // loại không có luật con: theo loại
    assert.strictEqual(consistencyCode({ kind: "amount" }), "WN06");
  });

  it("cảnh báo thể thức trang mang loại có mã: số trang, bảng / ảnh, thành phần NĐ30", () => {
    const pn = pageNumberWarning({ found: "none", pages: 3, paragraphs: 10, nd30: false });
    assert.strictEqual(WORD_PAGE_CODES[pn!.kind].code, "WT01");
    // chân trang chỉ báo khi nhiều trang (kiểm toán nhóm 2, 6/12/2026: văn bản một trang không báo)
    const ft = pageNumberWarning({ found: "footer", pages: 3, paragraphs: 10, nd30: true });
    assert.strictEqual(WORD_PAGE_CODES[ft!.kind].code, "WT02");
    const ow = objectWarnings([{ kind: "table", n: 1, width: 700, content: 467, rows: 12, headerRows: 0 }]);
    assert.deepStrictEqual(ow.map((w) => WORD_PAGE_CODES[w.what].code), ["WT03", "WT05"]);
    // mỗi thành phần NĐ30 có mã; loại của cảnh báo khớp tên thành phần
    for (const k of Object.keys(ND30_ELEMENTS) as (keyof typeof ND30_ELEMENTS)[]) assert.match(WORD_PAGE_CODES[k].code, /^WT\d{2}$/, k);
    const nd = checkNd30([
      { i: 0, text: "CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM", size: 16, bold: false },
      { i: 1, text: "Độc lập - Tự do - Hạnh phúc", size: 14, bold: true },
      { i: 2, text: "Số: 5/QĐ-UBND", size: 14 },
    ]);
    assert.ok(nd.warnings.length >= 2, JSON.stringify(nd.warnings));
    for (const w of nd.warnings) assert.strictEqual(ND30_ELEMENTS[w.kind], w.element);
    assert.ok(nd.warnings.some((w) => WORD_PAGE_CODES[w.kind].code === "WT06") && nd.warnings.some((w) => WORD_PAGE_CODES[w.kind].code === "WT10"));
  });
});
