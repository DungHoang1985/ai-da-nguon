/** Kiểm thành phần thể thức NĐ30 trên văn bản có sẵn (src/core/nd30check.ts) và bảng / ảnh tràn vùng trình bày
 *  (src/core/pageobjects.ts) — đợt kiểm định văn phòng 5/12/2026. Mỗi luật: ca PHẢI bắt và ca giống mà KHÔNG được bắt. */
import * as assert from "assert";
import { NdPara, checkNd30, hasQuocHieuTop, isTitleCaseHeading } from "../../src/core/nd30check";
import { LONG_TABLE_ROWS, PageObj, fitPlan, objectWarnings } from "../../src/core/pageobjects";
import { planAdminDocument } from "../../src/core/adminDoc";
import { PT_PER_MM } from "../../src/core/pageformat";

const VT = String.fromCharCode(11);
const body = { size: 14, bold: false, italic: false, align: "Justified", firstIndent: 28.35, leftIndent: 0, spaceAfter: 6, spaceBefore: 0, lineSpacing: 12 };
const cell = { inTable: true, align: "Centered", firstIndent: 0, spaceAfter: 0, spaceBefore: 0, lineSpacing: 12 };

/** Quyết định đúng thể thức (bố cục bảng hai cột như văn bản thật): không được có cảnh báo nào */
function good(): NdPara[] {
  const rows: Omit<NdPara, "i">[] = [
    { ...cell, text: "UBND TỈNH ĐỒNG NAI", size: 13, bold: false, italic: false },
    { ...cell, text: "SỞ TÀI NGUYÊN VÀ MÔI TRƯỜNG", size: 13, bold: true, italic: false },
    { ...cell, text: "", size: 13, bold: false, italic: false },
    { ...cell, text: "CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM", size: 13, bold: true, italic: false, availPt: 98 * PT_PER_MM },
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
