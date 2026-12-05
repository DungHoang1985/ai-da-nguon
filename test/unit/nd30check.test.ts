/** Kiểm thành phần thể thức NĐ30 trên văn bản có sẵn (src/core/nd30check.ts) và bảng / ảnh tràn vùng trình bày
 *  (src/core/pageobjects.ts) — đợt kiểm định văn phòng 5/12/2026. Mỗi luật: ca PHẢI bắt và ca giống mà KHÔNG được bắt. */
import * as assert from "assert";
import { NdPara, checkNd30, hasQuocHieuTop, isOutlineHeading, isTitleCaseHeading, nd30Auto, ND30_DIEU7, ND30_NOT_AUTO, soNd30 } from "../../src/core/nd30check";
import { LONG_TABLE_ROWS, PageObj, fitPlan, objectWarnings } from "../../src/core/pageobjects";
import { planAdminDocument } from "../../src/core/adminDoc";
import { PT_PER_MM } from "../../src/core/pageformat";

const VT = String.fromCharCode(11);
const body = { size: 14, bold: false, italic: false, align: "Justified", firstIndent: 28.35, leftIndent: 0, spaceAfter: 6, spaceBefore: 0, lineSpacing: 12 };
const cell = { inTable: true, align: "Centered", firstIndent: 0, spaceAfter: 0, spaceBefore: 0, lineSpacing: 12 };

/** Quyết định đúng thể thức (bố cục bảng hai cột như văn bản thật): không được có cảnh báo nào */
function good(): NdPara[] {
  const rows: Omit<NdPara, "i">[] = [
    { ...cell, cell: { row: 0, col: 0 }, text: "UBND TỈNH ĐỒNG NAI", size: 13, bold: false, italic: false },
    { ...cell, cell: { row: 0, col: 0 }, text: "SỞ TÀI NGUYÊN VÀ MÔI TRƯỜNG", size: 13, bold: true, italic: false },
    { ...cell, cell: { row: 0, col: 0 }, text: "", size: 13, bold: false, italic: false },
    { ...cell, cell: { row: 0, col: 1 }, text: "CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM", size: 13, bold: true, italic: false, availPt: 98 * PT_PER_MM },
    { ...cell, text: "Độc lập - Tự do - Hạnh phúc", size: 14, bold: true, italic: false },
    { ...cell, text: "", size: 14, bold: false, italic: false },
    { ...cell, text: "Số: 05/QĐ-STNMT", size: 13, bold: false, italic: false },
    { ...cell, text: "Đồng Nai, ngày 05 tháng 02 năm 2026", size: 14, bold: false, italic: true },
    { text: "QUYẾT ĐỊNH", size: 14, bold: true, italic: false, align: "Centered" },
    { text: "Về việc phê duyệt kế hoạch sử dụng đất của các huyện", size: 14, bold: true, italic: false, align: "Centered" },
    { text: "GIÁM ĐỐC SỞ TÀI NGUYÊN VÀ MÔI TRƯỜNG", size: 14, bold: true, italic: false, align: "Centered" },
    { ...body, text: "Căn cứ Luật Đất đai ngày 18 tháng 01 năm 2024;", italic: true },
    { ...body, text: "Căn cứ Quyết định số 12/2024/QĐ-UBND ngày 05 tháng 3 năm 2024 của Ủy ban nhân dân tỉnh;", italic: true },
    { ...body, text: "Theo đề nghị của Trưởng phòng Quản lý đất đai.", italic: true },
    { text: "QUYẾT ĐỊNH:", size: 14, bold: true, italic: false, align: "Centered" },
    { ...body, text: "Điều 1. Phê duyệt kế hoạch sử dụng đất năm 2026 của các huyện trên địa bàn tỉnh theo phụ lục kèm theo.", bold: null },
    { ...body, text: "Điều 2. Quyết định này có hiệu lực kể từ ngày ký và thay thế các văn bản trước đây trái với quy định.", bold: null },
    { ...cell, text: "Nơi nhận:", size: 12, bold: true, italic: true, align: "Left" },
    { ...cell, text: "- Như Điều 2;", size: 11, bold: false, italic: false, align: "Left" },
    { ...cell, text: "- Lưu: VT, QLĐĐ.", size: 11, bold: false, italic: false, align: "Left" },
    { ...cell, text: "KT. GIÁM ĐỐC", size: 14, bold: true, italic: false },
    { ...cell, text: "PHÓ GIÁM ĐỐC", size: 14, bold: true, italic: false },
    { ...cell, text: "", size: 14, bold: false, italic: false },
    { ...cell, text: "Nguyễn Văn An", size: 14, bold: true, italic: false },
  ];
  return rows.map((r, i) => ({ ...r, i }));
}
/** Văn bản đúng chuẩn với một đoạn bị sửa */
const bad = (i: number, patch: Partial<NdPara>) => {
  const a = good();
  a[i] = { ...a[i], ...patch };
  return a;
};
const els = (ps: NdPara[]) => checkNd30(ps).warnings.map((w) => `${w.element}@${w.p}`);
const has = (ps: NdPara[], element: string, p: number) => {
  const w = els(ps);
  assert.ok(w.includes(`${element}@${p}`), `phải bắt “${element}” ở [¶${p}], thấy: ${JSON.stringify(w)}`);
  return w;
};

describe("NĐ30 — kiểm thành phần thể thức văn bản có sẵn (nd30check.ts)", () => {
  it("văn bản đúng thể thức: nhận ra đủ thành phần, KHÔNG có cảnh báo nào", () => {
    const r = checkNd30(good());
    assert.deepStrictEqual(r.warnings, []);
    for (const e of ["Quốc hiệu", "Tiêu ngữ", "Tên cơ quan", "Số, ký hiệu", "Địa danh, ngày tháng", "Tên loại", "Trích yếu", "Căn cứ", "Nơi nhận", "Quyền hạn ký", "Chức vụ người ký", "Họ tên người ký"])
      assert.ok(r.found.includes(e), `không nhận ra ${e}: ${r.found.join(", ")}`);
    assert.strictEqual(r.bodyParagraphs, 2);
  });

  it("tự chạy khi có Quốc hiệu ở đầu; văn bản không có Quốc hiệu (hợp đồng thường, thư) thì không", () => {
    assert.ok(hasQuocHieuTop(good()));
    assert.ok(!hasQuocHieuTop([{ text: "HỢP ĐỒNG THUÊ NHÀ" }, { text: "Bên A: …" }]));
    const far = [...Array.from({ length: 20 }, () => ({ text: "Đoạn văn" })), { text: "CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM" }];
    assert.ok(!hasQuocHieuTop(far), "Quốc hiệu nằm sâu trong văn bản (văn bản trích dẫn) không tự chạy");
  });

  it("Quốc hiệu: chữ, in hoa, đậm, cỡ 12–13; ngắt thành hai đoạn", () => {
    has(bad(3, { size: 14 }), "Quốc hiệu", 3);
    has(bad(3, { bold: false }), "Quốc hiệu", 3);
    has(bad(3, { text: "CỘNG HOÀ XÃ HỘI CHỦ NGHĨA VIỆT NAM" }), "Quốc hiệu", 3);
    has(bad(3, { text: "Cộng hòa xã hội chủ nghĩa Việt Nam" }), "Quốc hiệu", 3);
    const split = good();
    split.splice(3, 1, { ...split[3], text: "CỘNG HÒA XÃ HỘI CHỦ NGHĨA" }, { ...split[3], text: "VIỆT NAM" });
    has(split.map((p, i) => ({ ...p, i })), "Quốc hiệu", 3);
  });

  it("Quốc hiệu một dòng chỉ là ƯỚC LƯỢNG: ô 98 mm cỡ 13 không báo; ô 80 mm cỡ 13 báo kèm estimate", () => {
    assert.ok(!checkNd30(good()).warnings.some((w) => w.estimate));
    const w = checkNd30(bad(3, { availPt: 80 * PT_PER_MM })).warnings.find((x) => x.estimate);
    assert.ok(w && /ước lượng/.test(w.actual) && /ước lượng/.test(w.expected), JSON.stringify(w));
  });

  it("Tiêu ngữ: đậm, cỡ 13–14, lớn hơn Quốc hiệu 1 cỡ; chữ đúng", () => {
    has(bad(4, { size: 13 }), "Tiêu ngữ", 4); // Quốc hiệu 13 → Tiêu ngữ phải 14
    has(bad(4, { bold: false }), "Tiêu ngữ", 4);
    has(bad(4, { text: "ĐỘC LẬP - TỰ DO - HẠNH PHÚC" }), "Tiêu ngữ", 4);
    const ok12 = good();
    ok12[3].size = 12;
    ok12[4].size = 13;
    assert.deepStrictEqual(els(ok12), [], "Quốc hiệu 12 + Tiêu ngữ 13 là đúng");
  });

  it("Tên cơ quan: in hoa, cỡ 12–13; cơ quan ban hành đậm; cơ quan chủ quản không đậm là đúng", () => {
    has(bad(1, { bold: false }), "Tên cơ quan ban hành", 1);
    has(bad(1, { text: "Sở Tài nguyên và Môi trường" }), "Tên cơ quan ban hành", 1);
    has(bad(0, { size: 14 }), "Tên cơ quan chủ quản", 0);
    assert.deepStrictEqual(els(bad(0, { bold: false })), []);
  });

  it("Số: dấu hai chấm, cỡ 13, số nhỏ hơn 10 thêm 0; số ≥ 10 và số để trống không báo", () => {
    has(bad(6, { text: "Số: 5/QĐ-STNMT" }), "Số, ký hiệu", 6);
    has(bad(6, { text: "Số 05/QĐ-STNMT" }), "Số, ký hiệu", 6);
    has(bad(6, { size: 14 }), "Số, ký hiệu", 6);
    assert.deepStrictEqual(els(bad(6, { text: "Số: 15/QĐ-STNMT" })), []);
    assert.deepStrictEqual(els(bad(6, { text: "Số:      /QĐ-STNMT" })), []);
  });

  it("Địa danh, ngày tháng: nghiêng; ngày < 10, tháng 1–2 thêm 0; tháng 3 không thêm 0 là đúng", () => {
    has(bad(7, { text: "Đồng Nai, ngày 5 tháng 02 năm 2026" }), "Địa danh, ngày tháng", 7);
    has(bad(7, { text: "Đồng Nai, ngày 05 tháng 2 năm 2026" }), "Địa danh, ngày tháng", 7);
    has(bad(7, { italic: false }), "Địa danh, ngày tháng", 7);
    assert.deepStrictEqual(els(bad(7, { text: "Đồng Nai, ngày 15 tháng 3 năm 2026" })), []);
    assert.deepStrictEqual(els(bad(7, { text: "Đồng Nai, ngày      tháng      năm 2026" })), []);
  });

  it("Tên loại in hoa đậm 13–14; trích yếu đậm; công văn V/v cỡ 12–13 không đậm", () => {
    has(bad(8, { bold: false }), "Tên loại", 8);
    has(bad(8, { text: "Quyết định" }), "Tên loại", 8);
    has(bad(9, { bold: false }), "Trích yếu", 9);
    const cv = good();
    cv.splice(8, 3, { ...cv[8], text: "V/v góp ý dự thảo kế hoạch", size: 13, bold: true, align: "Centered" });
    const fixed = cv.map((p, i) => ({ ...p, i }));
    has(fixed, "Trích yếu công văn", 8);
    fixed[8].bold = false;
    assert.ok(!els(fixed).some((x) => x.startsWith("Trích yếu công văn")));
  });

  it("Căn cứ: nghiêng; “;” cuối mỗi dòng, dòng cuối “.” (theo đoạn); căn cứ trong công văn không có QUYẾT ĐỊNH: thì không xét", () => {
    has(bad(12, { text: "Căn cứ Quyết định số 12/2024/QĐ-UBND ngày 05 tháng 3 năm 2024 của Ủy ban nhân dân tỉnh." }), "Căn cứ", 12);
    has(bad(13, { text: "Theo đề nghị của Trưởng phòng Quản lý đất đai;" }), "Căn cứ", 13);
    has(bad(11, { italic: false }), "Căn cứ", 11);
    const cv = good().filter((p) => p.i !== 14 && p.i !== 15 && p.i !== 16).map((p, i) => ({ ...p, i }));
    cv[12].text = "Căn cứ Công văn số 12/UBND, Sở báo cáo như sau:";
    assert.ok(!els(cv).some((x) => x.startsWith("Căn cứ")), JSON.stringify(els(cv)));
  });

  it("Nội dung: canh đều, lùi đầu dòng 1 / 1,27 cm, cách đoạn ≥ 6 pt, giãn dòng; dòng đơn, 1,5 dòng, 1,27 cm đều ĐÚNG", () => {
    has(bad(15, { align: "Left" }), "Nội dung (canh lề)", 15);
    has(bad(15, { firstIndent: 0 }), "Nội dung (lùi đầu dòng)", 15);
    has(bad(15, { spaceAfter: 0 }), "Nội dung (cách đoạn)", 15);
    has(bad(15, { lineSpacing: 24 }), "Nội dung (giãn dòng)", 15);
    has(bad(15, { lineSpacing: 10 }), "Nội dung (giãn dòng)", 15);
    for (const p of [{ lineSpacing: 12 }, { lineSpacing: 18 }, { lineSpacing: 20 }, { firstIndent: 36 }])
      assert.deepStrictEqual(els(bad(15, p)), [], JSON.stringify(p));
    // spaceBefore của đoạn sau cộng vào: 0 + 6 = đủ
    const a = bad(15, { spaceAfter: 0 });
    a[16].spaceBefore = 6;
    assert.deepStrictEqual(els(a), []);
    // Đoạn trong bảng, danh sách, tiêu đề, đoạn ngắn không xét
    for (const p of [{ inTable: true }, { isList: true }, { heading: true }, { text: "Trân trọng./." }]) assert.deepStrictEqual(els(bad(15, { ...p, align: "Left", firstIndent: 0 })), [], JSON.stringify(p));
  });

  it("Nơi nhận: nhãn cỡ 12 đậm nghiêng có “:”; danh sách cỡ 11 đứng, “-” đầu dòng, “;” cuối dòng, dòng cuối “Lưu: VT, ….”", () => {
    has(bad(17, { size: 13 }), "Nơi nhận (nhãn)", 17);
    has(bad(17, { italic: false }), "Nơi nhận (nhãn)", 17);
    has(bad(17, { text: "Nơi nhận" }), "Nơi nhận", 17);
    has(bad(18, { size: 13 }), "Nơi nhận (danh sách)", 18);
    has(bad(18, { italic: true }), "Nơi nhận (danh sách)", 18);
    has(bad(18, { text: "Như Điều 2;" }), "Nơi nhận (danh sách)", 18);
    has(bad(18, { text: "- Như Điều 2" }), "Nơi nhận (danh sách)", 18);
    has(bad(19, { text: "- Lưu: VT, QLĐĐ;" }), "Nơi nhận (danh sách)", 19);
    has(bad(19, { text: "- Sở Tài chính." }), "Nơi nhận (danh sách)", 19);
    // Nhãn và danh sách trong cùng một đoạn (xuống dòng mềm): xét dấu câu theo dòng
    const soft = good().filter((p) => p.i !== 18 && p.i !== 19).map((p, i) => ({ ...p, i }));
    soft[17] = { ...soft[17], text: `Nơi nhận:${VT}- Như Điều 2;${VT}- Lưu: VT, QLĐĐ`, size: null };
    has(soft, "Nơi nhận (danh sách)", 17);
  });

  it("Người ký: quyền hạn, chức vụ in hoa đậm; họ tên đậm, KHÔNG in hoa", () => {
    has(bad(20, { bold: false }), "Quyền hạn ký", 20);
    has(bad(21, { text: "Phó Giám đốc" }), "Chức vụ người ký", 21);
    has(bad(21, { bold: false }), "Chức vụ người ký", 21);
    has(bad(23, { text: "NGUYỄN VĂN AN" }), "Họ tên người ký", 23);
    has(bad(23, { bold: false }), "Họ tên người ký", 23);
    has(bad(23, { allCaps: true }), "Họ tên người ký", 23);
  });

  it("Tiêu đề viết hoa mọi chữ đầu (kể cả từ chức năng) thì báo; tiêu đề hợp đồng có thuật ngữ viết hoa thì KHÔNG", () => {
    has(bad(9, { text: "Về Việc Phê Duyệt Kế Hoạch Sử Dụng Đất Của Các Huyện" }), "Tiêu đề viết hoa mọi chữ đầu", 9);
    assert.ok(isTitleCaseHeading("Điều 3. Quyền Và Nghĩa Vụ Của Các Bên Trong Hợp Đồng"));
    for (const t of [
      "Điều 5. Giá Trị Hợp Đồng và Phương Thức Thanh Toán",
      "Về việc phê duyệt kế hoạch sử dụng đất của các huyện",
      "Bộ Tài Nguyên Và Môi Trường",
      "QUYỀN VÀ NGHĨA VỤ CỦA CÁC BÊN",
      "Điều 7. Quyền và nghĩa vụ của Bên Thuê",
      "Thông báo kết luận của Giám đốc Sở Tài chính tại cuộc họp ngày 05 tháng 12",
    ])
      assert.ok(!isTitleCaseHeading(t), t);
  });

  it("văn bản do word_create_admin_document dựng (bản vẽ planAdminDocument) không bị báo nhầm", () => {
    for (const doc_type of ["cong_van", "quyet_dinh", "to_trinh"]) {
      const plan = planAdminDocument({
        doc_type,
        parent_org: "UBND TỈNH ĐỒNG NAI",
        org: "SỞ TÀI NGUYÊN VÀ MÔI TRƯỜNG",
        number: "05",
        symbol: "STNMT-QLĐĐ",
        place: "Đồng Nai",
        date: "ngày 05 tháng 02 năm 2026",
        subject: "phê duyệt kế hoạch sử dụng đất của các huyện",
        to: doc_type === "cong_van" ? ["Ủy ban nhân dân tỉnh Đồng Nai"] : undefined,
        body:
          doc_type === "quyet_dinh"
            ? "_Căn cứ Luật Đất đai ngày 18 tháng 01 năm 2024;_\n_Theo đề nghị của Trưởng phòng Quản lý đất đai._\n# QUYẾT ĐỊNH:\n## Điều 1. Phê duyệt kế hoạch sử dụng đất năm 2026 của các huyện trên địa bàn tỉnh.\nĐiều 2. Quyết định này có hiệu lực kể từ ngày ký và thay thế các văn bản trước đây."
            : "Sở Tài nguyên và Môi trường báo cáo kết quả thực hiện kế hoạch sử dụng đất năm 2026 của các huyện trên địa bàn tỉnh như sau.\nĐề nghị Ủy ban nhân dân tỉnh xem xét, chỉ đạo các huyện hoàn thành trong quý I năm 2026.",
        signer_authority: "KT. GIÁM ĐỐC",
        signer_title: "PHÓ GIÁM ĐỐC",
        signer_name: "Nguyễn Văn An",
        recipients: ["Như trên", "Lưu: VT, QLĐĐ"],
      });
      const ps: NdPara[] = [];
      const add = (x: any, inTable: boolean, availPt?: number) =>
        ps.push({
          i: ps.length,
          text: x.text,
          size: x.size,
          bold: x.boldLead ? null : !!x.bold,
          italic: !!x.italic,
          align: x.align,
          firstIndent: x.indent ? 28.35 : 0,
          leftIndent: (x.leftMm || 0) * PT_PER_MM,
          spaceAfter: x.after ?? 0,
          spaceBefore: x.before ?? 0,
          lineSpacing: (x.line ?? 1) * 12,
          inTable,
          ...(availPt ? { availPt } : {}),
        });
      for (const b of plan.blocks) {
        if (b.kind === "para") add(b, false);
        else for (const row of b.rows) row.forEach((c, k) => c.forEach((x) => add(x, true, b.widths[k] * PT_PER_MM)));
      }
      const r = checkNd30(ps);
      assert.deepStrictEqual(r.warnings, [], `${doc_type}: ${JSON.stringify(r.warnings)}`);
      assert.ok(r.found.includes("Quốc hiệu") && r.found.includes("Nơi nhận"), `${doc_type}: ${r.found.join(", ")}`);
    }
  });
});

describe("Bảng, ảnh rộng hơn vùng trình bày; bảng dài chưa lặp hàng tiêu đề (pageobjects.ts)", () => {
  const content = 160 * PT_PER_MM;
  const T = (o: Partial<PageObj>): PageObj => ({ kind: "table", n: 1, p: 5, width: content, content, rows: 3, headerRows: 0, ...o });
  it("bảng rộng hơn vùng trình bày (theo bề rộng ô cộng lại, vùng của chính phần chứa nó) thì báo; trong 2 pt thì không", () => {
    assert.deepStrictEqual(objectWarnings([T({ width: content + 30 })]).map((w) => w.what), ["table_width"]);
    assert.deepStrictEqual(objectWarnings([T({ width: content + 1.5 })]), []);
    // Phần trang ngang: vùng trình bày rộng hơn → cùng bề rộng không còn tràn
    assert.deepStrictEqual(objectWarnings([T({ width: content + 30, content: 247 * PT_PER_MM })]), []);
  });
  it("bảng không viền (khối tiêu đề, khối ký), bảng lồng, ảnh trong ô bảng: không xét", () => {
    assert.deepStrictEqual(objectWarnings([T({ width: content + 50, borderless: true, rows: 20 })]), []);
    assert.deepStrictEqual(objectWarnings([T({ width: content + 50, nested: true })]), []);
    assert.deepStrictEqual(objectWarnings([{ kind: "picture", n: 1, width: content + 50, content, inCell: true }]), []);
    assert.deepStrictEqual(objectWarnings([{ kind: "picture", n: 1, width: content + 50, content }]).map((w) => w.what), ["picture_width"]);
  });
  it(`bảng dữ liệu từ ${LONG_TABLE_ROWS} hàng chưa lặp hàng tiêu đề thì báo; ${LONG_TABLE_ROWS - 1} hàng hoặc đã lặp thì không`, () => {
    assert.deepStrictEqual(objectWarnings([T({ rows: LONG_TABLE_ROWS })]).map((w) => w.what), ["table_header"]);
    assert.deepStrictEqual(objectWarnings([T({ rows: LONG_TABLE_ROWS - 1 })]), []);
    assert.deepStrictEqual(objectWarnings([T({ rows: 40, headerRows: 1 })]), []);
  });
  it("kế hoạch sửa: hệ số thu nhỏ đưa bề rộng về ≤ vùng trình bày; đặt hàng tiêu đề cho bảng dài", () => {
    const objs = [T({ width: 700 }), T({ n: 2, rows: 12 }), { kind: "picture" as const, n: 1, width: content * 1.5, content }, T({ n: 3 })];
    const plan = fitPlan(objs);
    assert.deepStrictEqual(plan.map((s) => s.k), [0, 1, 2]);
    assert.ok(plan[0].scale! * 700 <= content && plan[0].scale! * 700 > content - 1);
    assert.ok(plan[1].header && plan[1].scale === undefined);
    assert.ok(Math.abs(plan[2].scale! - 1 / 1.5) < 0.001);
  });
});

/** Gemini rà độc lập 5/12/2026, nhóm 1 (Word): mỗi điểm có ca phải bắt và ca giống không được bắt */
describe("NĐ30 — sửa theo rà soát độc lập (N1–N4, V3)", () => {
  const re = (ps: Omit<NdPara, "i">[]) => ps.map((p, i) => ({ ...p, i }));
  const found = (ps: NdPara[]) => checkNd30(ps).found;
  const contract = (): NdPara[] =>
    re([
      { ...cell, text: "CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM", size: 13, bold: true },
      { ...cell, text: "Độc lập - Tự do - Hạnh phúc", size: 13, bold: true },
      { text: "HỢP ĐỒNG MUA BÁN CĂN HỘ CHUNG CƯ", size: 16, bold: true, align: "Centered" },
      { text: "Số: 01/2026/HĐMB", size: 13, align: "Centered" },
      { ...body, text: "Căn cứ Bộ luật Dân sự ngày 24 tháng 11 năm 2015;", italic: true },
      { ...body, text: "Hôm nay, ngày 5 tháng 1 năm 2026, tại trụ sở Công ty, chúng tôi gồm:", align: "Left", firstIndent: 0 },
      { ...body, text: "Điều 1. Đối tượng của Hợp đồng là căn hộ số 1205 thuộc dự án Khu nhà ở ABC.", align: "Left", firstIndent: 0 },
    ]);

  it("N1: tự chạy chỉ với văn bản hành chính (tên loại NĐ30, V/v, Số …/…-XX); hợp đồng có Quốc hiệu thì KHÔNG", () => {
    assert.ok(nd30Auto(good()), "quyết định");
    const cv = re([
      { text: "CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM" },
      { text: "Độc lập - Tự do - Hạnh phúc" },
      { text: "Số: 125/SXD-QLN" },
      { text: "V/v góp ý dự thảo quy chế quản lý nhà chung cư" },
    ]);
    assert.ok(nd30Auto(cv), "công văn có Số …/…-XX và V/v");
    assert.ok(nd30Auto(re([{ text: "CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM" }, { text: "Số: …/TTr-SXD" }])), "Số để trống có ký hiệu");
    // hợp đồng: có Quốc hiệu, có "Số: …/…", có "Căn cứ", có ngày, có Điều — vẫn không tự chạy (bản cũ chỉ xét Quốc hiệu nên có chạy)
    assert.ok(hasQuocHieuTop(contract()));
    assert.ok(!nd30Auto(contract()), "hợp đồng không được tự chạy");
    for (const t of ["THỎA THUẬN HỢP TÁC", "PHỤ LỤC HỢP ĐỒNG", "BIÊN BẢN BÀN GIAO CĂN HỘ", "BIÊN BẢN THỎA THUẬN", "GIẤY ỦY QUYỀN", "BẢN CAM KẾT"]) {
      const c = contract();
      c[2] = { ...c[2], text: t };
      c[3] = { ...c[3], text: "Số: 05/QĐ-UBND" };
      assert.ok(!nd30Auto(c), t);
    }
    // Quốc hiệu mà không có dấu hiệu văn bản hành chính (đơn, thư): không tự chạy
    assert.ok(!nd30Auto(re([{ text: "CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM" }, { text: "Độc lập - Tự do - Hạnh phúc" }, { text: "ĐƠN ĐỀ NGHỊ" }, { text: "Kính gửi: Ủy ban nhân dân phường" }])));
    // "BIÊN BẢN" họp (loại NĐ30) vẫn tự chạy
    assert.ok(nd30Auto(re([{ text: "CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM" }, { text: "BIÊN BẢN" }, { text: "Họp giao ban tháng 12" }])));
  });

  it("N2: outlineLevel nhận cả số và chuỗi OutlineLevel1..9", () => {
    for (const v of [1, 9, "OutlineLevel1", "OutlineLevel9"]) assert.ok(isOutlineHeading(v), String(v));
    for (const v of [0, 10, "OutlineLevelBodyText", "3", null, undefined]) assert.ok(!isOutlineHeading(v), String(v));
  });

  it("N3: địa danh, ngày tháng — “Hôm nay, ngày …”, “Tại cuộc họp, ngày …” trong nội dung không phải; không kéo phần đầu xuống", () => {
    const a = good().filter((p) => p.i !== 7);
    a.splice(15, 0, { ...body, i: 0, text: "Tại cuộc họp, ngày 5 tháng 1 năm 2026" });
    const ps = a.map((p, i) => ({ ...p, i }));
    ps[14] = { ...ps[14], align: "Left" }; // Điều 1 canh trái: phải báo (bản cũ lấy dòng "Tại cuộc họp" làm ngày tháng → bỏ qua đoạn này)
    assert.ok(!found(ps).includes("Địa danh, ngày tháng"), JSON.stringify(found(ps)));
    has(ps, "Nội dung (canh lề)", 14);
    assert.ok(!els(ps).some((x) => x.startsWith("Địa danh")), JSON.stringify(els(ps)));
    const hom = good();
    hom[7] = { ...hom[7], text: "Hôm nay, ngày 5 tháng 1 năm 2026" };
    assert.ok(!found(hom).includes("Địa danh, ngày tháng"));
  });

  it("N3: địa danh có số (“Quận 1”), ngày để trống chờ điền vẫn nhận; dòng quá 80 ký tự thì không", () => {
    assert.deepStrictEqual(els(bad(7, { text: "Quận 1, ngày 05 tháng 02 năm 2026" })), []);
    has(bad(7, { text: "Quận 1, ngày 5 tháng 02 năm 2026" }), "Địa danh, ngày tháng", 7);
    assert.deepStrictEqual(els(bad(7, { text: "Hà Nội, ngày      tháng      năm 2026" })), []);
    has(bad(7, { text: "Hà Nội, ngày …… tháng …… năm 2026", italic: false }), "Địa danh, ngày tháng", 7);
    const long = bad(7, { text: "Thành phố Hồ Chí Minh và các tỉnh lân cận vùng Đông Nam Bộ, ngày 5 tháng 1 năm 2026 lúc" });
    assert.ok(!found(long).includes("Địa danh, ngày tháng"));
  });

  it("N4: “Nơi nhận hồ sơ: …” không phải nhãn Nơi nhận; danh sách tự động (isList) không đòi gạch; mục ngắt mềm vẫn đọc tới “Lưu: VT”", () => {
    const hs = bad(17, { text: "Nơi nhận hồ sơ: Bộ phận một cửa" });
    assert.ok(!els(hs).some((x) => x.startsWith("Nơi nhận")), JSON.stringify(els(hs)));
    assert.deepStrictEqual(els(bad(18, { text: "Như Điều 2;", isList: true })), []);
    has(bad(18, { text: "Như Điều 2;" }), "Nơi nhận (danh sách)", 18);
    // "Lưu" ngắt mềm (bản cũ dừng ở đoạn nhiều dòng → báo dòng cuối không phải “Lưu: VT”)
    assert.deepStrictEqual(els(bad(19, { text: `- Lưu: VT,${VT}QLĐĐ.` })), []);
    assert.deepStrictEqual(els(bad(18, { text: `- Ủy ban nhân dân tỉnh${VT}Đồng Nai;` })), []);
    // ca đối chứng: ngắt mềm mà mục cuối thật sự thiếu “Lưu”
    has(bad(19, { text: `- Sở Tài chính${VT}tỉnh Đồng Nai.` }), "Nơi nhận (danh sách)", 19);
  });

  it("V3: Quốc hiệu ngắt bằng Shift+Enter trong một đoạn — nhận ra, báo một lần, vẫn tìm Tiêu ngữ", () => {
    const ps = bad(3, { text: `CỘNG HÒA XÃ HỘI CHỦ NGHĨA${VT}VIỆT NAM` });
    assert.ok(hasQuocHieuTop(ps));
    const f = found(ps);
    assert.ok(f.includes("Quốc hiệu") && f.includes("Tiêu ngữ"), JSON.stringify(f));
    assert.deepStrictEqual(els(ps), ["Quốc hiệu@3"]);
    const both = bad(3, { text: `CỘNG HÒA XÃ HỘI CHỦ NGHĨA${VT}VIỆT NAM${VT}Độc lập - Tự do - Hạnh phúc` });
    assert.ok(found(both).includes("Tiêu ngữ"));
  });

  it("V3: kiểu in hoa (allCaps) thì chữ gõ thường không bị báo; không allCaps thì báo MỘT lần", () => {
    assert.deepStrictEqual(els(bad(3, { text: "Cộng hòa xã hội chủ nghĩa Việt Nam", allCaps: true })), []);
    assert.deepStrictEqual(els(bad(3, { text: "Cộng hòa xã hội chủ nghĩa Việt Nam" })), ["Quốc hiệu@3"]);
    // chữ sai thật (HOÀ) vẫn báo dù allCaps
    has(bad(3, { text: "Cộng hoà xã hội chủ nghĩa Việt Nam", allCaps: true }), "Quốc hiệu", 3);
  });

  it("V3: tên loại gộp trích yếu bằng Shift+Enter — chỉ xét in hoa dòng đầu; trích yếu nhận ra", () => {
    const a = good().filter((p) => p.i !== 9);
    a[8] = { ...a[8], text: `QUYẾT ĐỊNH${VT}Về việc phê duyệt kế hoạch sử dụng đất của các huyện` };
    const ps = a.map((p, i) => ({ ...p, i }));
    assert.deepStrictEqual(els(ps), []);
    assert.ok(found(ps).includes("Trích yếu"));
    // ca đối chứng: dòng đầu chữ thường thì vẫn báo
    const low = ps.map((p) => ({ ...p }));
    low[8].text = `Quyết định${VT}Về việc phê duyệt kế hoạch`;
    assert.ok(!found(low).includes("Tên loại") || els(low).includes("Tên loại@8"));
  });

  it("V3: căn cứ chỉ là khối liền ngay trước “QUYẾT ĐỊNH:”; câu “Căn cứ …” lẻ phía trên không xét", () => {
    const a = good();
    a.splice(11, 0, { ...body, i: 0, text: "Căn cứ vào đề xuất của các phòng, Sở tổng hợp ý kiến như sau." }, { ...body, i: 0, text: "Các phòng đã thống nhất nội dung kế hoạch sử dụng đất năm 2026 của các huyện." });
    const ps = a.map((p, i) => ({ ...p, i }));
    assert.ok(!els(ps).some((x) => x.startsWith("Căn cứ")), JSON.stringify(els(ps)));
    // ca đối chứng: lỗi trong khối liền vẫn bắt
    ps[14] = { ...ps[14], text: "Căn cứ Quyết định số 12/2024/QĐ-UBND ngày 05 tháng 3 năm 2024 của Ủy ban nhân dân tỉnh." };
    has(ps, "Căn cứ", 14);
  });

  it("V3: phụ lục kèm theo dài — khối ký, Nơi nhận tìm trước phụ lục; phụ lục không xét như nội dung", () => {
    const a: Omit<NdPara, "i">[] = good();
    a.push({ text: "PHỤ LỤC", size: 14, bold: true, align: "Centered" }, { text: "DANH MỤC KẾ HOẠCH SỬ DỤNG ĐẤT CÁC HUYỆN", size: 14, bold: true, align: "Centered" });
    for (let n = 0; n < 45; n++) a.push({ ...body, text: `Huyện số ${n + 1}: chuyển mục đích sử dụng đất trồng lúa sang đất ở đô thị theo kế hoạch.`, align: "Left", firstIndent: 0 });
    a.push({ text: "Trần Văn Bình", size: 14, bold: false });
    const ps = re(a);
    const f = found(ps);
    for (const x of ["Nơi nhận", "Quyền hạn ký", "Chức vụ người ký", "Họ tên người ký"]) assert.ok(f.includes(x), `${x}: ${JSON.stringify(f)}`);
    assert.deepStrictEqual(els(ps), []);
  });

  it("nhẹ: Quốc hiệu, Tiêu ngữ, V/v nghiêng thì báo; Quốc hiệu ngắt hai đoạn vẫn ghi nhận thành phần", () => {
    has(bad(3, { italic: true }), "Quốc hiệu", 3);
    has(bad(4, { italic: true }), "Tiêu ngữ", 4);
    const cv = good().filter((p) => p.i !== 8 && p.i !== 9);
    cv.splice(7, 0, { ...cell, i: 0, text: "V/v phê duyệt kế hoạch sử dụng đất", size: 13, bold: false, italic: true });
    const ps = cv.map((p, i) => ({ ...p, i }));
    has(ps, "Trích yếu công văn", 7);
    const split = good();
    split.splice(3, 1, { ...split[3], text: "CỘNG HÒA XÃ HỘI CHỦ NGHĨA" }, { ...split[3], text: "VIỆT NAM" });
    assert.ok(found(split.map((p, i) => ({ ...p, i }))).includes("Quốc hiệu"));
  });
});

// Gemini rà vòng 2 (5/12/2026) — mỗi mục có ca cố ý sai phải trượt
describe("NĐ30 — rà vòng 2 (Gemini)", () => {
  const found = (ps: NdPara[]) => checkNd30(ps).found;
  const re = (ps: Omit<NdPara, "i">[]) => ps.map((p, i) => ({ ...p, i }));
  const QH = { text: "CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM" };

  it("G3: dòng Số mang ký hiệu hợp đồng, phụ lục, biên bản bàn giao không phải dấu hiệu văn bản hành chính; HĐND, HĐQT vẫn là", () => {
    for (const s of ["Số: 01/2026/HĐMB-ABC", "Số: 12/VBTT-CĐT", "Số: 03/PL01-HĐMB", "Số: 07/BBBG-CĐT", "Số: 02/UQ-CTY", "Số: 15/2026/HĐĐC-XYZ"]) assert.ok(!soNd30(s), s);
    for (const s of ["Số: 15/NQ-HĐND", "Số: 125/SXD-QLN", "Số: 05/QĐ-HĐQT", "Số: …/TTr-SXD", "Số: 05/2026/QĐ-UBND"]) assert.ok(soNd30(s), s);
    // chỉ có Quốc hiệu và dòng Số hợp đồng: không tự chạy (bản cũ: Số …/…-XX là đủ)
    assert.ok(!nd30Auto(re([QH, { text: "Số: 01/2026/HĐMB-ABC" }])));
    assert.ok(nd30Auto(re([QH, { text: "Số: 15/NQ-HĐND" }])));
  });

  it("G3: tên thỏa thuận, chuyển nhượng, phụ lục số, biên bản nghiệm thu, giấy xác nhận — không tự chạy dù có Số …/QĐ-…", () => {
    for (const t of ["VĂN BẢN THỎA THUẬN", "VĂN BẢN CHUYỂN NHƯỢNG HỢP ĐỒNG MUA BÁN", "PHỤ LỤC SỐ 01", "BIÊN BẢN NGHIỆM THU", "GIẤY XÁC NHẬN"]) {
      assert.ok(!nd30Auto(re([QH, { text: t }, { text: "Số: 05/QĐ-UBND" }])), t);
    }
    // đối chứng: cùng dòng Số, tên loại NĐ30 thì chạy
    assert.ok(nd30Auto(re([QH, { text: "THÔNG BÁO" }, { text: "Số: 05/TB-UBND" }])));
  });

  it("G3: tên hợp đồng gõ chữ thường nhưng kiểu in hoa (allCaps) vẫn nhận là hợp đồng; không allCaps thì không xét như tên", () => {
    const ps = (caps?: boolean) => re([QH, { text: "Hợp đồng mua bán căn hộ", ...(caps === undefined ? {} : { allCaps: caps }) }, { text: "Số: 05/QĐ-UBND" }]);
    assert.ok(!nd30Auto(ps(true)), "allCaps: là tên hợp đồng");
    assert.ok(nd30Auto(ps(false)), "chữ thường, không allCaps: không phải dòng tên");
    assert.ok(nd30Auto(ps()));
  });

  it("G3: tên hợp đồng / biên bản nghiệm thu chỉ xét trong vùng tên văn bản (trước Kính gửi, Căn cứ, Điều 1.)", () => {
    const qd = (extra: Omit<NdPara, "i">, at: "head" | "body") => {
      const rows: Omit<NdPara, "i">[] = [QH, { text: "Độc lập - Tự do - Hạnh phúc" }, { text: "Số: 05/QĐ-UBND" }, { text: "QUYẾT ĐỊNH" }, { text: "Về việc nghiệm thu công trình" }];
      if (at === "head") rows.push(extra);
      rows.push({ text: "Căn cứ Luật Xây dựng ngày 18 tháng 6 năm 2014;" }, { text: "QUYẾT ĐỊNH:" }, { text: "Điều 1. Phê duyệt kết quả nghiệm thu theo biên bản dưới đây." });
      if (at === "body") rows.push(extra);
      return re(rows);
    };
    const bb = { text: "BIÊN BẢN NGHIỆM THU" };
    assert.ok(nd30Auto(qd(bb, "body")), "biên bản trong thân quyết định không làm mất phép kiểm");
    assert.ok(!nd30Auto(qd(bb, "head")), "đối chứng: cùng dòng nằm ở vùng tên thì là biên bản nghiệm thu");
  });

  it("G2: công văn hai cột — ngày tháng nằm sau V/v (ô phải hàng 2) vẫn nhận, không có tên loại", () => {
    const ps = re([
      { ...cell, text: "UBND TỈNH ĐỒNG NAI", size: 13 },
      { ...cell, text: "SỞ XÂY DỰNG", size: 13, bold: true },
      { ...cell, text: "CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM", size: 13, bold: true, availPt: 98 * PT_PER_MM },
      { ...cell, text: "Độc lập - Tự do - Hạnh phúc", size: 14, bold: true },
      { ...cell, text: "Số: 125/SXD-QLN", size: 13 },
      { ...cell, text: "V/v góp ý dự thảo quy chế quản lý nhà chung cư", size: 12 },
      { ...cell, text: "Đồng Nai, ngày 05 tháng 02 năm 2026", size: 14, italic: true },
      { text: "Kính gửi: Ủy ban nhân dân tỉnh Đồng Nai.", size: 14, align: "Centered" },
      { ...body, text: "Sở Xây dựng nhận được văn bản số 10/UBND-KT ngày 02 tháng 02 năm 2026 về việc góp ý dự thảo quy chế." },
    ]);
    const r = checkNd30(ps);
    assert.ok(r.found.includes("Trích yếu công văn (V/v)"), JSON.stringify(r.found));
    assert.ok(r.found.includes("Địa danh, ngày tháng"), JSON.stringify(r.found));
    assert.ok(!r.warnings.some((w) => w.element.startsWith("Địa danh")), JSON.stringify(r.warnings));
  });

  it("G6: “Từ Sơn, ngày …” là địa danh; “từ hôm qua, ngày …”, “Đến nay, ngày …” thì không", () => {
    assert.deepStrictEqual(els(bad(7, { text: "Từ Sơn, ngày 05 tháng 02 năm 2026" })), []);
    assert.ok(found(bad(7, { text: "Từ Sơn, ngày 05 tháng 02 năm 2026" })).includes("Địa danh, ngày tháng"));
    assert.ok(found(bad(7, { text: "Từ Liêm, ngày 05 tháng 02 năm 2026" })).includes("Địa danh, ngày tháng"));
    for (const t of ["từ hôm qua, ngày 05 tháng 02 năm 2026", "Đến nay, ngày 05 tháng 02 năm 2026"]) assert.ok(!found(bad(7, { text: t })).includes("Địa danh, ngày tháng"), t);
  });
});

// ChatGPT rà nd30check.ts (5/12/2026) — mỗi mục có ca cố ý sai phải trượt
describe("NĐ30 — rà nd30check (ChatGPT)", () => {
  const found = (ps: NdPara[]) => checkNd30(ps).found;
  const gapAt = (ps: NdPara[]) => els(ps).filter((x) => x.startsWith("Nội dung (cách đoạn)"));
  const indentAt = (ps: NdPara[]) => els(ps).filter((x) => x.startsWith("Nội dung (lùi đầu dòng)"));

  it("C4: cách đoạn so với đoạn có chữ kế tiếp; đoạn sau trong bảng (Nơi nhận, khối ký), danh sách, hay có đoạn trống xen giữa thì không xét", () => {
    // đối chứng: Điều 1 → Điều 2 sát nhau thì báo
    assert.deepStrictEqual(gapAt(bad(15, { spaceAfter: 0 })), ["Nội dung (cách đoạn)@15"]);
    // Điều 2 ngay trên khối Nơi nhận (trong bảng): không xét (bản cũ lấy paras[at + 1] là “Nơi nhận:” nên báo)
    assert.deepStrictEqual(gapAt(bad(16, { spaceAfter: 0 })), []);
    // đoạn sau là danh sách
    const list = bad(15, { spaceAfter: 0 });
    list[16] = { ...list[16], isList: true };
    assert.deepStrictEqual(gapAt(list), []);
    // đoạn sau là ô bảng dữ liệu (không phải khối ký)
    const tb = bad(15, { spaceAfter: 0 });
    tb.splice(16, 0, { ...cell, i: 0, text: "Bảng giá đất năm 2026 của các huyện", size: 13 });
    assert.deepStrictEqual(gapAt(tb.map((p, i) => ({ ...p, i }))), []);
    // có đoạn trống xen giữa
    const a = bad(15, { spaceAfter: 0 });
    a.splice(16, 0, { ...body, i: 0, text: "" });
    assert.deepStrictEqual(gapAt(a.map((p, i) => ({ ...p, i }))), []);
  });

  it("C5: thụt lề trái / thụt dòng đầu không đọc được (null, undefined) thì bỏ, không coi là 0", () => {
    assert.deepStrictEqual(indentAt(bad(15, { firstIndent: 0 })), ["Nội dung (lùi đầu dòng)@15"], "đối chứng");
    assert.deepStrictEqual(indentAt(bad(15, { firstIndent: 0, leftIndent: undefined })), []);
    assert.deepStrictEqual(indentAt(bad(15, { firstIndent: 0, leftIndent: null as any })), []);
    assert.deepStrictEqual(indentAt(bad(15, { firstIndent: undefined })), []);
  });

  it("C6: tên cơ quan chỉ lấy ở ô trái cùng hàng với ô Quốc hiệu; không rõ ô, ngoài bảng (hộp chữ), khác hàng thì bỏ phép kiểm", () => {
    has(bad(1, { bold: false }), "Tên cơ quan ban hành", 1);
    const noCell = (ps: NdPara[]) => ps.map((p) => ({ ...p, cell: undefined }));
    assert.ok(!found(noCell(good())).includes("Tên cơ quan"), "không đọc được ô: không đoán");
    assert.deepStrictEqual(els(noCell(bad(1, { bold: false }))), []);
    // ngoài bảng (đầu văn bản là hộp chữ / đoạn thường)
    const flat = (ps: NdPara[]) => ps.map((p, i) => (i <= 7 ? { ...p, inTable: false, cell: undefined } : p));
    assert.ok(!found(flat(good())).includes("Tên cơ quan"));
    // khác hàng: dòng cơ quan ở hàng trên, Quốc hiệu ở hàng dưới
    const rows = bad(1, { bold: false }).map((p, i) => (i <= 2 ? { ...p, cell: { row: 0, col: 0 } } : i <= 5 ? { ...p, cell: { row: 1, col: 1 } } : p));
    assert.deepStrictEqual(els(rows).filter((x) => x.startsWith("Tên cơ quan")), []);
  });

  it("C7: danh sách loại văn bản khớp đủ Điều 7 NĐ30 (dòng 123); loại không tự chạy đều có lý do", () => {
    // Chép nguyên câu luật (nd-30-2020-toan-van.md dòng 123)
    const LAW =
      "Nghị quyết (cá biệt), quyết định (cá biệt), chỉ thị, quy chế, quy định, thông cáo, thông báo, hướng dẫn, chương trình, kế hoạch, phương án, đề án, dự án, báo cáo, biên bản, tờ trình, hợp đồng, công văn, công điện, bản ghi nhớ, bản thỏa thuận, giấy ủy quyền, giấy mời, giấy giới thiệu, giấy nghỉ phép, phiếu gửi, phiếu chuyển, phiếu báo, thư công";
    const fromLaw = LAW.split(",").map((x) => x.replace(/\(.*?\)/g, "").trim().normalize("NFD").replace(/\p{M}/gu, "").replace(/đ/g, "d").replace(/Đ/g, "D").toLowerCase());
    assert.strictEqual(fromLaw.length, 29);
    assert.deepStrictEqual([...ND30_DIEU7].sort(), fromLaw.slice().sort());
    for (const k of Object.keys(ND30_NOT_AUTO)) assert.ok(ND30_DIEU7.includes(k) && ND30_NOT_AUTO[k].length > 5, k);
    // loại tự chạy: dòng tên loại in hoa + Quốc hiệu
    for (const t of ["CÔNG ĐIỆN", "PHIẾU BÁO", "THƯ CÔNG", "THÔNG CÁO"]) assert.ok(nd30Auto([{ text: "CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM" }, { text: t }]), t);
  });

  it("C8: Quốc hiệu chung đoạn với thành phần khác — ghi chú không kiểm được định dạng, thay vì im lặng", () => {
    const both = checkNd30(bad(3, { text: `CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM${VT}Độc lập - Tự do - Hạnh phúc`, size: 16 }));
    assert.ok((both.notes || []).some((n) => /Không kiểm được định dạng Quốc hiệu \(chung đoạn với Tiêu ngữ\)/.test(n)), JSON.stringify(both.notes));
    assert.strictEqual(checkNd30(good()).notes, undefined, "đoạn riêng: không ghi chú");
  });
});

// Kiểm toán nhóm 2 (6/12/2026, Gemini/ChatGPT) — mỗi mục có ca cố ý sai phải trượt khi hoàn nguyên bản sửa
describe("NĐ30 — kiểm toán nhóm 2 (6/12/2026)", () => {
  const re = (ps: Omit<NdPara, "i">[]) => ps.map((p, i) => ({ ...p, i }));
  const QH = { text: "CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM" };
  const TN = { text: "Độc lập - Tự do - Hạnh phúc" };

  it("7a. cách đoạn: spaceBefore của đoạn sau không đọc được (null) thì không xét, không coi là 0", () => {
    const a = bad(15, { spaceAfter: 0 });
    a[16] = { ...a[16], spaceBefore: null as unknown as number };
    assert.ok(!els(a).includes("Nội dung (cách đoạn)@15"), JSON.stringify(els(a)));
    a[16] = { ...a[16], spaceBefore: undefined };
    assert.ok(!els(a).includes("Nội dung (cách đoạn)@15"), "undefined cũng không xét");
    // CA ĐỐI CHỨNG: đọc được 0 thì vẫn báo
    has(bad(15, { spaceAfter: 0 }), "Nội dung (cách đoạn)", 15);
  });

  it("7b. tự chạy: tên loại chỉ tìm trong vùng tên văn bản (trước Kính gửi, Căn cứ, Điều 1.) và tính đoạn kiểu in hoa (allCaps)", () => {
    // Đơn (không phải văn bản hành chính) có dòng "BÁO CÁO" ở thân sau "Kính gửi": không tự chạy
    assert.ok(!nd30Auto(re([QH, TN, { text: "ĐƠN ĐỀ NGHỊ" }, { text: "Kính gửi: Ủy ban nhân dân phường" }, { text: "BÁO CÁO" }, { text: "Tôi xin trình bày như sau." }])));
    // CA ĐỐI CHỨNG: cùng dòng ở vùng tên thì tự chạy
    assert.ok(nd30Auto(re([QH, TN, { text: "BÁO CÁO" }, { text: "Kính gửi: Ủy ban nhân dân phường" }])));
    // Tên loại gõ chữ thường nhưng kiểu in hoa (allCaps) là dòng tên loại
    assert.ok(nd30Auto(re([QH, TN, { text: "Quyết định", allCaps: true }, { text: "Về việc phê duyệt kế hoạch" }])));
    // CA ĐỐI CHỨNG: chữ thường không allCaps thì không phải dòng tên loại
    assert.ok(!nd30Auto(re([QH, TN, { text: "Quyết định", allCaps: false }, { text: "Về việc phê duyệt kế hoạch" }])));
    // Các kiểm thử tự chạy có sẵn (quyết định, công văn, V/v) vẫn đúng
    assert.ok(nd30Auto(good()));
  });

  it("7c. ký hiệu hợp đồng bất động sản trong dòng Số không phải dấu hiệu văn bản hành chính; HĐND, HĐQT, HĐTV vẫn là", () => {
    for (const c of ["HĐMBCH", "HĐMBNƠ", "HĐNT", "HĐDV", "HĐTC", "HĐMG", "HĐGV", "HĐCT", "HĐTN", "TTĐC", "VBCN", "HĐCC"]) {
      assert.ok(!soNd30(`Số: 01/2026/${c}-ABC`), c);
      assert.ok(!soNd30(`Số: 05/CTY-${c}`), `${c} ở cuối`);
    }
    // chữ tổ hợp (NFD) vẫn nhận ra
    assert.ok(!soNd30(`Số: 05/CTY-${"HĐMBNƠ".normalize("NFD")}`));
    // CA ĐỐI CHỨNG: cơ quan ban hành văn bản hành chính
    for (const s of ["Số: 15/NQ-HĐND", "Số: 05/QĐ-HĐQT", "Số: 03/QĐ-HĐTV", "Số: 05/QĐ-UBND"]) assert.ok(soNd30(s), s);
    assert.ok(!nd30Auto(re([QH, TN, { text: "Số: 12/2026/HĐMBCH-ABC" }])));
  });

  it("7d. bảng phía trên (ô “Mật”) tách khỏi bảng đầu trang bằng đoạn trống ngoài bảng: không gộp vào tên cơ quan", () => {
    const rows: Omit<NdPara, "i">[] = [
      { ...cell, cell: { row: 0, col: 0 }, text: "Mật", size: 14, bold: true, italic: false },
      { text: "", inTable: false, size: 14 },
      ...good().map(({ i: _i, ...p }) => p),
    ];
    const r = checkNd30(re(rows));
    assert.ok(r.found.includes("Tên cơ quan"), JSON.stringify(r.found));
    const at0 = r.warnings.filter((w) => w.p === 0);
    assert.deepStrictEqual(at0, [], `ô “Mật” bị coi là tên cơ quan: ${JSON.stringify(at0)}`);
    // Tên cơ quan vẫn là hai dòng của bảng đầu trang: sửa cỡ dòng chủ quản thì báo đúng chỗ
    const r2 = rows.slice();
    r2[2] = { ...r2[2], size: 15 };
    assert.ok(checkNd30(re(r2)).warnings.some((w) => w.p === 2 && w.element === "Tên cơ quan chủ quản"));
  });
});
