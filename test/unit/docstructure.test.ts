/** Cấu trúc văn bản Word: tiêu đề nhảy cấp, mục lục lệch tiêu đề, thiếu số trang (src/core/docstructure.ts, nhóm 2 kiểm định văn
 *  phòng 5/12/2026). Mỗi luật có ca PHẢI bắt và ca giống mà KHÔNG được bắt. */
import * as assert from "assert";
import { ND30_PAGE_RULE, checkToc, headingJumps, isPageFieldCode, isTocCode, pageNumberWarning, stripLabel, tocEntryText, tocLevels } from "../../src/core/docstructure";
import { checkConsistency } from "../../src/core/consistency";
import { ParaRow } from "../../src/core/outline";

const rowsOf = (xs: [string, number?, Partial<ParaRow>?][]): ParaRow[] => xs.map(([text, lv, more], i) => ({ i, text, outlineLevel: lv ?? 10, ...(more || {}) }));

describe("Tiêu đề nhảy cấp (docstructure.ts)", () => {
  it("Heading 1 → Heading 3 thì báo, nêu cấp nhảy tới và cấp nên là", () => {
    const r = rowsOf([["Chương I", 1], ["Nội dung", 10], ["Mục con", 3], ["Mục tiếp", 3]]);
    const w = headingJumps(r);
    assert.strictEqual(w.length, 1);
    assert.strictEqual(w[0].p, 2);
    assert.match(w[0].message, /cấp 3 ngay sau tiêu đề cấp 1 — nên là cấp 2/);
    // vào soát nhất quán qua phép "numbering"
    assert.ok(checkConsistency(r, { checks: ["numbering"] }).issues.some((x) => x.p === 2 && /nhảy cấp/.test(x.message)));
  });

  it("không báo: đi xuống từng cấp, đi lên nhiều cấp, tiêu đề đầu văn bản là cấp 3, tiêu đề trong bảng, đoạn rỗng, đã xóa", () => {
    assert.deepStrictEqual(headingJumps(rowsOf([["A", 1], ["B", 2], ["C", 3], ["D", 1], ["E", 2]])), []);
    assert.deepStrictEqual(headingJumps(rowsOf([["Đầu", 3], ["Sau", 4]])), []);
    assert.deepStrictEqual(headingJumps(rowsOf([["A", 1], ["Bảng", 3, { inTable: true }], ["B", 2]])), []);
    assert.deepStrictEqual(headingJumps(rowsOf([["A", 1], ["", 3], ["B", 2]])), []);
    assert.deepStrictEqual(headingJumps(rowsOf([["A", 1], ["xóa", 3, { deleted: true }], ["B", 2]])), []);
    // thân văn bản (10) không phải tiêu đề
    assert.deepStrictEqual(headingJumps(rowsOf([["A", 1], ["thân", 10], ["B", 2]])), []);
  });
});

describe("Mục lục lệch tiêu đề (docstructure.ts)", () => {
  const doc = () =>
    rowsOf([
      ["MỤC LỤC", 1],
      ["1. Giới thiệu\t1", 10],
      ["1.1. Phạm vi\t2", 10],
      ["2. Quy định chung\t3", 10],
      ["Giới thiệu", 1, { listString: "1." }],
      ["Phạm vi", 2, { listString: "1.1." }],
      ["Quy định chung", 1, { listString: "2." }],
      ["Chi tiết cấp 4", 4],
    ]);
  const toc = (r: ParaRow[], code = 'TOC \\o "1-3" \\h \\z \\u') => ({ code, entries: [1, 2, 3].map((i) => ({ i, text: r[i].text })) });

  it("mục lục khớp (kể cả số tự đánh, tiêu đề cấp 4 ngoài khoảng \\o 1-3, tiêu đề “MỤC LỤC”) thì không báo", () => {
    const r = doc();
    assert.deepStrictEqual(checkToc(toc(r), r), []);
  });

  it("tiêu đề đổi chữ: báo mục không khớp VÀ tiêu đề chưa có trong mục lục, gợi ý cập nhật mục lục", () => {
    const r = doc();
    r[6].text = "Quy định chung về hợp đồng";
    const w = checkToc(toc(r), r);
    assert.deepStrictEqual(w.map((x) => x.p), [3, 6]);
    assert.ok(w.every((x) => /References → Update Table/.test(x.message)));
    assert.match(w[0].message, /1 mục không khớp/);
    assert.match(w[1].message, /1 tiêu đề cấp 1–3 chưa có/);
  });

  it("tiêu đề mới thêm sau khi lập mục lục thì báo; khác hoa thường, khoảng trắng, NFC thì KHÔNG", () => {
    const r = doc();
    r.push({ i: 8, text: "Điều khoản thi hành", outlineLevel: 1 });
    assert.deepStrictEqual(checkToc(toc(r), r).map((x) => x.p), [8]);
    const s = doc();
    s[5].text = "  PHẠM   VI ".normalize("NFD");
    assert.deepStrictEqual(checkToc(toc(s), s), []);
  });

  it("mục lục chưa có mục nào (“No table of contents entries found.”) → mọi tiêu đề trong khoảng đều thiếu", () => {
    const r = doc();
    const w = checkToc({ code: 'TOC \\o "1-3"', entries: [{ i: 1, text: "No table of contents entries found." }] }, r);
    assert.strictEqual(w.length, 1);
    assert.match(w[0].message, /^3 tiêu đề/);
  });

  it("không có \\o (mục lục theo kiểu riêng \\t): chỉ báo mục không khớp, không báo tiêu đề thiếu", () => {
    const r = doc();
    r.push({ i: 8, text: "Điều khoản thi hành", outlineLevel: 1 });
    assert.deepStrictEqual(checkToc(toc(r, 'TOC \\h \\z \\t "Heading 1,1"'), r), []);
  });

  it("đọc mã trường, bỏ số trang", () => {
    assert.deepStrictEqual(tocLevels('TOC \\o "1-3" \\h'), [1, 3]);
    assert.deepStrictEqual(tocLevels("TOC \\o \\h"), [1, 9]);
    assert.strictEqual(tocLevels('TOC \\t "Tiêu đề,1"'), null);
    assert.ok(isTocCode(" TOC \\o") && !isTocCode("TOA \\h") && !isTocCode("TC \"x\""));
    assert.strictEqual(tocEntryText("Chương II. Quy định\t12"), "Chương II. Quy định");
    assert.strictEqual(tocEntryText("Phụ lục\tiv"), "Phụ lục");
    assert.strictEqual(tocEntryText("Chương II"), "Chương II", "không có tab: không cắt số La Mã của tiêu đề");
    assert.strictEqual(tocEntryText("Mở đầu ........ 5"), "Mở đầu");
    assert.strictEqual(stripLabel("chương ii. quy định"), "quy định");
    assert.strictEqual(stripLabel("1.2. phạm vi"), "phạm vi");
  });
});

describe("Thiếu số trang (docstructure.ts)", () => {
  it("nhiều trang, không có trường PAGE: báo; NĐ30 kèm quy định lề trên", () => {
    assert.match(pageNumberWarning({ found: "none", pages: 3, paragraphs: 10, nd30: false })!.actual, /3 trang/);
    assert.strictEqual(pageNumberWarning({ found: "none", pages: 3, paragraphs: 10, nd30: true })!.expected, ND30_PAGE_RULE);
    assert.match(pageNumberWarning({ found: "none", paragraphs: 41, nd30: false })!.actual, /ước 41 đoạn/);
    // NĐ30: số trang đặt ở chân trang
    assert.ok(pageNumberWarning({ found: "footer", pages: 3, paragraphs: 10, nd30: true }));
  });

  it("không báo: một trang, 40 đoạn trở xuống khi không biết số trang, đã có số trang, không đọc được, chân trang ở văn bản thường", () => {
    assert.strictEqual(pageNumberWarning({ found: "none", pages: 1, paragraphs: 500, nd30: true }), null);
    assert.strictEqual(pageNumberWarning({ found: "none", paragraphs: 40, nd30: false }), null);
    assert.strictEqual(pageNumberWarning({ found: "header", pages: 9, paragraphs: 99, nd30: true }), null);
    assert.strictEqual(pageNumberWarning({ found: "unknown", pages: 9, paragraphs: 99, nd30: true }), null);
    assert.strictEqual(pageNumberWarning({ found: "footer", pages: 9, paragraphs: 99, nd30: false }), null);
  });

  it("mã trường: PAGE, NUMPAGES là số trang; PAGEREF không phải", () => {
    for (const c of ["PAGE", " PAGE \\* MERGEFORMAT", "NUMPAGES", "page"]) assert.ok(isPageFieldCode(c), c);
    for (const c of ["PAGEREF _Toc1 \\h", "SECTIONPAGES", "TOC \\o"]) assert.ok(!isPageFieldCode(c), c);
  });
});
