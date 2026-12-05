/** Cấu trúc văn bản Word: tiêu đề nhảy cấp, mục lục lệch tiêu đề, thiếu số trang (src/core/docstructure.ts, nhóm 2 kiểm định văn
 *  phòng 5/12/2026). Mỗi luật có ca PHẢI bắt và ca giống mà KHÔNG được bắt. */
import * as assert from "assert";
import {
  ND30_PAGE_RULE,
  checkToc,
  headingJumps,
  isHeadingTocCode,
  isPageFieldCode,
  isPageNumberCode,
  isTocCode,
  pageFieldPlace,
  pageNumberWarning,
  stripLabel,
  tocEntryText,
  tocLevels,
} from "../../src/core/docstructure";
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

describe("Cấu trúc văn bản — kiểm toán nhóm 2 (6/12/2026, Gemini/ChatGPT)", () => {
  const doc = () =>
    rowsOf([
      ["MỤC LỤC", 1],
      ["1. Giới thiệu\t1", 10],
      ["1.1. Phạm vi\t2", 10],
      ["2. Quy định chung\t3", 10],
      ["Giới thiệu", 1, { listString: "1." }],
      ["Phạm vi", 2, { listString: "1.1." }],
      ["Quy định chung", 1, { listString: "2." }],
    ]);
  const toc = (r: ParaRow[], code = 'TOC \\o "1-3" \\h \\z \\u') => ({ code, entries: [1, 2, 3].map((i) => ({ i, text: r[i].text })) });

  it("1. chọn mục lục TIÊU ĐỀ: bỏ danh mục bảng / hình (\\c, \\a), bỏ \\f không kèm \\o", () => {
    for (const c of ['TOC \\o "1-3" \\h \\z \\u', " TOC \\h \\z \\t \"Heading 1,1\"", 'TOC \\o "1-3" \\f', "TOC \\o \\b Phan1"]) assert.ok(isHeadingTocCode(c), c);
    for (const c of ['TOC \\h \\z \\c "Figure"', 'TOC \\h \\z \\c "Bảng"', 'TOC \\a "Hình" \\h', "TOC \\f \\h", 'TOC \\f "B" \\l 1-3', "TOA \\h", "TC \"x\""]) assert.ok(!isHeadingTocCode(c), c);
    // \c trong ngoặc kép (tên kiểu) không phải khóa
    assert.ok(isHeadingTocCode('TOC \\o "1-3" \\t "\\c Kieu,1"'));
  });

  it("1. mã có \\t hoặc \\f (mục lấy từ kiểu riêng, trường TC): không báo toc_orphan; vẫn báo toc_missing khi có \\o", () => {
    const r = doc();
    r[3].text = "Danh sách người ký\t3"; // mục lấy từ kiểu riêng, không ứng với tiêu đề outline
    assert.deepStrictEqual(checkToc(toc(r, 'TOC \\o "1-3" \\h \\t "Kieu rieng,1"'), r).map((x) => x.rule), ["toc_missing"]);
    assert.deepStrictEqual(checkToc(toc(r, 'TOC \\o "1-3" \\f \\h'), r).map((x) => x.rule), ["toc_missing"]);
    // CA ĐỐI CHỨNG: cùng mục lục mà không \t, \f thì báo cả mục thừa
    assert.deepStrictEqual(checkToc(toc(r), r).map((x) => x.rule), ["toc_orphan", "toc_missing"]);
  });

  it("1. mã có \\b (chỉ lấy trong bookmark) hoặc mục lục chưa đọc hết (truncated): không báo toc_missing", () => {
    const r = doc();
    r.push({ i: 7, text: "Điều khoản thi hành", outlineLevel: 1 });
    assert.deepStrictEqual(checkToc(toc(r, 'TOC \\o "1-3" \\b PhanMot \\h'), r), []);
    assert.deepStrictEqual(checkToc({ ...toc(r), truncated: true }, r), []);
    // CA ĐỐI CHỨNG: đọc hết, không \b → báo tiêu đề thiếu
    assert.deepStrictEqual(checkToc(toc(r), r).map((x) => x.rule), ["toc_missing"]);
  });

  it("2. bỏ số trang kèm số chương sau tab và sau dãy dấu chấm: 1-1, 2-15, II-3, A-4, gạch ngang dài", () => {
    for (const pg of ["1-1", "2-15", "II-3", "A-4", "3–7", "4—2", "1.5", "2:4", " 12 "]) {
      assert.strictEqual(tocEntryText(`Quy định chung\t${pg}`), "Quy định chung", pg);
      assert.strictEqual(tocEntryText(`Quy định chung ........ ${pg}`), "Quy định chung", `chấm ${pg}`);
    }
    // Không có tab / chấm dẫn: giữ nguyên (tiêu đề có số chương)
    assert.strictEqual(tocEntryText("Phụ lục A-4"), "Phụ lục A-4");
    assert.strictEqual(tocEntryText("Chương 2-15"), "Chương 2-15");
    // Sau tab không phải số trang: giữ
    assert.strictEqual(tocEntryText("Bảng giá\tđồng"), "Bảng giá\tđồng");
    // checkToc khớp khi số trang kèm số chương
    const r = doc();
    r[1].text = "1. Giới thiệu\t1-1";
    r[2].text = "1.1. Phạm vi\t1–2";
    r[3].text = "2. Quy định chung\tII-3";
    assert.deepStrictEqual(checkToc(toc(r), r), []);
  });

  it("3. hai tiêu đề cùng chữ mà mục lục chỉ có một mục: tiêu đề sau là thiếu (ghép một-một theo thứ tự)", () => {
    const r = rowsOf([
      ["MỤC LỤC", 1],
      ["Chương I. Dự án A\t1", 10],
      ["Nguyên tắc thực hiện\t2", 10],
      ["Chương II. Dự án B\t3", 10],
      ["Chương I. Dự án A", 1],
      ["Nguyên tắc thực hiện", 2],
      ["Chương II. Dự án B", 1],
      ["Nguyên tắc thực hiện", 2],
    ]);
    const t = { code: 'TOC \\o "1-3" \\h', entries: [1, 2, 3].map((i) => ({ i, text: r[i].text })) };
    const w = checkToc(t, r);
    assert.deepStrictEqual(
      w.map((x) => [x.rule, x.p]),
      [["toc_missing", 7]]
    );
    // Đủ hai mục trùng chữ thì không báo gì (mục trùng chữ cũng không bị coi là mục thừa)
    r.splice(4, 0, { i: 99, text: "Nguyên tắc thực hiện\t4", outlineLevel: 10 });
    r.forEach((x, k) => (x.i = k));
    const t2 = { code: t.code, entries: [1, 2, 3, 4].map((i) => ({ i, text: r[i].text })) };
    assert.deepStrictEqual(checkToc(t2, r), []);
  });

  it("4a. số trang ở chân trang: chỉ báo khi văn bản nhiều trang (một trang thì “Khác trang đầu” đã ẩn số)", () => {
    assert.strictEqual(pageNumberWarning({ found: "footer", pages: 1, paragraphs: 30, nd30: true }), null);
    assert.strictEqual(pageNumberWarning({ found: "footer", paragraphs: 25, nd30: true }), null, "không biết số trang, ít đoạn");
    // CA ĐỐI CHỨNG: nhiều trang thì vẫn báo
    assert.strictEqual(pageNumberWarning({ found: "footer", pages: 2, paragraphs: 30, nd30: true })?.kind, "page_number_footer");
    assert.strictEqual(pageNumberWarning({ found: "footer", paragraphs: 41, nd30: true })?.kind, "page_number_footer");
  });

  it("4b. chỉ trường PAGE là đánh số trang ở chân trang; NUMPAGES một mình không tính", () => {
    for (const c of ["PAGE", " PAGE \\* MERGEFORMAT", "page"]) assert.ok(isPageNumberCode(c), c);
    for (const c of ["NUMPAGES", "PAGEREF _Toc1 \\h", "SECTIONPAGES"]) assert.ok(!isPageNumberCode(c), c);
    const none = { headerAny: false, footerPage: false, footerAny: false, headerShapes: false, footerShapes: false };
    // Chân trang chỉ có NUMPAGES ("Văn bản gồm N trang"): không phải "footer"; có trường số trang nên cũng không phải "none"
    assert.strictEqual(pageFieldPlace({ ...none, footerAny: true }), "unknown");
    assert.strictEqual(pageFieldPlace({ ...none, footerPage: true, footerAny: true }), "footer");
    assert.strictEqual(pageFieldPlace({ ...none, headerAny: true, footerPage: true, footerAny: true }), "header");
    assert.strictEqual(pageFieldPlace(none), "none");
  });

  it("4c. tách hình ở đầu trang và ở chân trang: đầu trang có hình (số trang có thể trong đó) thì không kết luận “chân trang”", () => {
    const none = { headerAny: false, footerPage: false, footerAny: false, headerShapes: false, footerShapes: false };
    assert.strictEqual(pageFieldPlace({ ...none, footerPage: true, footerAny: true, headerShapes: true }), "unknown");
    // Hình ở chân trang không làm mất kết luận "số trang ở chân trang"
    assert.strictEqual(pageFieldPlace({ ...none, footerPage: true, footerAny: true, footerShapes: true }), "footer");
    assert.strictEqual(pageFieldPlace({ ...none, headerShapes: true }), "unknown");
    assert.strictEqual(pageFieldPlace({ ...none, footerShapes: true }), "unknown");
  });

  it("4d. đầu trang chỉ có NUMPAGES không che lỗi PAGE ở chân trang (Gemini, phản biện phát hành 4.23.0)", () => {
    const none = { headerAny: false, headerPage: false, footerPage: false, footerAny: false, headerShapes: false, footerShapes: false };
    assert.strictEqual(pageFieldPlace({ ...none, headerAny: true, footerPage: true, footerAny: true }), "footer");
    assert.strictEqual(pageFieldPlace({ ...none, headerAny: true, headerPage: true, footerPage: true, footerAny: true }), "header");
    // Chỉ NUMPAGES ở đầu trang, không có PAGE nào: không kết luận
    assert.strictEqual(pageFieldPlace({ ...none, headerAny: true }), "unknown");
  });
});
