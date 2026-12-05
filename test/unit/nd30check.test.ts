/** Kiểm thành phần thể thức NĐ30 trên văn bản có sẵn (src/core/nd30check.ts) và bảng / ảnh tràn vùng trình bày
 *  (src/core/pageobjects.ts) — đợt kiểm định văn phòng 5/12/2026. Mỗi luật: ca PHẢI bắt và ca giống mà KHÔNG được bắt. */
import * as assert from "assert";
import { NdPara, checkNd30, hasQuocHieuTop, isOutlineHeading, isTitleCaseHeading, nd30Auto } from "../../src/core/nd30check";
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

