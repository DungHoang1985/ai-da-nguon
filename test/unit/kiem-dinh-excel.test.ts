/** Đợt kiểm định văn phòng (5/12/2026), phần Excel:
 *  Q4 — NPV chiết khấu cả dòng tiền năm 0 (excel_audit_model, src/core/modelaudit.ts): ca phải bắt và ca giống mà không được báo.
 *  Q5 — ô trộn (src/core/mergedcells.ts, src/core/tablecheck.ts): đọc độ rộng vùng trộn, kế hoạch bỏ trộn, phân loại tiêu đề / thân bảng. */
import * as assert from "assert";
import { auditModel, npvCalls, npvYear0 } from "../../src/core/modelaudit";
import { areaAddress, extentFrom, formatsBesides, MergeArea, mergeAreasFrom, parseArea, planCenterAcross } from "../../src/core/mergedcells";
import { checkTable, tableBrief } from "../../src/core/tablecheck";

const addr = (c: number, r: number) => {
  let s = "";
  let n = c + 1;
  while (n > 0) {
    const m = (n - 1) % 26;
    s = String.fromCharCode(65 + m) + s;
    n = Math.floor((n - 1) / 26);
  }
  return `${s}${r + 1}`;
};

describe("Q4 · NPV chiết khấu cả dòng tiền năm 0", () => {
  /** Mô hình dọc: A = kỳ, B = dòng tiền (B2 = −1000 là năm 0), E1 = lãi suất. Công thức thử đặt ở G2. */
  const grid = (formula: string, opts: { periods?: any[]; first?: number } = {}) => {
    const p = opts.periods || [0, 1, 2, 3, 4];
    const values: any[][] = [
      ["Năm", "Dòng tiền", "", "Lãi suất", 0.1, "", 0],
      [p[0], opts.first ?? -1000, "", "", "", "", 0],
      [p[1], 300, "", "", "", "", ""],
      [p[2], 400, "", "", "", "", ""],
      [p[3], 500, "", "", "", "", ""],
      [p[4], 200, "", "", "", "", ""],
    ];
    const formulas = values.map((r) => r.slice());
    formulas[1][6] = formula;
    return { values, formulas };
  };
  const hits = (formula: string, opts: { periods?: any[]; first?: number; sheet?: string } = {}) => {
    const g = grid(formula, opts);
    return auditModel({ r1c1: g.formulas, formulas: g.formulas, values: g.values, sheet: opts.sheet, origin: { col: 0, row: 0 }, addr }).findings.filter((f) => f.kind === "npv_year0");
  };

  describe("phải bắt", () => {
    it("cột dọc =NPV(E1,B2:B6): gợi ý =B2+NPV(E1,B3:B6), nêu nhãn kỳ 0, nhắc XNPV", () => {
      const h = hits("=NPV(E1,B2:B6)");
      assert.strictEqual(h.length, 1);
      assert.strictEqual(h[0].cell, "G2");
      assert.strictEqual(h[0].suggestion, "=B2+NPV(E1,B3:B6)");
      assert.match(h[0].detail, /B2 \(-1000\)/);
      assert.match(h[0].detail, /kỳ 0/);
      assert.match(h[0].detail, /XNPV/);
    });
    it("hàng ngang =NPV($E$1,B9:F9): gợi ý giữ chiều ngang =B9+NPV($E$1,C9:F9)", () => {
      const values: any[][] = [
        ["Lãi suất", 0.1, "", "", "", ""],
        ["Kỳ", 0, 1, 2, 3, 4],
        ["Dòng tiền", -500, 200, 200, 200, 200],
        ["NPV", 0, "", "", "", ""],
      ];
      const formulas = values.map((r) => r.slice());
      formulas[3][1] = "=NPV($B$1,B3:F3)";
      const f = auditModel({ r1c1: formulas, formulas, values, origin: { col: 0, row: 6 }, addr }).findings.filter((x) => x.kind === "npv_year0");
      // origin hàng 6: B3 của lưới là ô B9 trên sheet
      const g2 = { values, formulas: formulas.map((r) => r.map((v) => (v === "=NPV($B$1,B3:F3)" ? "=NPV($B$7,B9:F9)" : v))) };
      const f2 = auditModel({ r1c1: g2.formulas, formulas: g2.formulas, values: g2.values, origin: { col: 0, row: 6 }, addr }).findings.filter((x) => x.kind === "npv_year0");
      assert.strictEqual(f.length, 0, "vùng B3:F3 nằm ngoài lưới (lưới bắt đầu ở hàng 7): không đọc được giá trị thì không báo");
      assert.strictEqual(f2.length, 1);
      assert.strictEqual(f2[0].cell, "B10");
      assert.strictEqual(f2[0].suggestion, "=B9+NPV($B$7,C9:F9)");
      assert.match(f2[0].detail, /kỳ 0/);
    });
    it("NPV nằm trong biểu thức lớn hơn không cộng năm 0: ROUND(...), IF theo lãi suất, chia đơn vị", () => {
      assert.strictEqual(hits("=ROUND(NPV(E1,B2:B6),0)")[0]?.suggestion, "=ROUND((B2+NPV(E1,B3:B6)),0)");
      assert.strictEqual(hits("=IF(E1>0,NPV(E1,B2:B6),0)").length, 1);
      assert.strictEqual(hits("=NPV(E1,B2:B6)/1000").length, 1);
    });
    it("không có nhãn kỳ 0 (năm dương lịch) vẫn bắt — nhãn chỉ để nói rõ hơn", () => {
      const h = hits("=NPV(E1,B2:B6)", { periods: [2025, 2026, 2027, 2028, 2029] });
      assert.strictEqual(h.length, 1);
      assert.doesNotMatch(h[0].detail, /kỳ 0/);
    });
    it("vùng 2 ô: gợi ý =B2+NPV(E1,B3)", () => {
      assert.strictEqual(hits("=NPV(E1,B2:B3)")[0]?.suggestion, "=B2+NPV(E1,B3)");
    });
    it("vùng ghi tên sheet đang soát: giữ tên sheet trong gợi ý", () => {
      const h = hits("=NPV(E1,'Dòng tiền'!B2:B6)", { sheet: "Dòng tiền" });
      assert.strictEqual(h[0]?.suggestion, "='Dòng tiền'!B2+NPV(E1,'Dòng tiền'!B3:B6)");
    });
  });

  describe("không được báo", () => {
    const none = (f: string, opts = {}) => assert.strictEqual(hits(f, opts).length, 0, f);
    it("ô đầu dương (vùng bắt đầu từ năm 1)", () => none("=NPV(E1,B3:B6)"));
    it("=B2+NPV(E1,B3:B6) và =NPV(E1,B3:B6)+B2 (đã cộng năm 0 riêng)", () => {
      none("=B2+NPV(E1,B3:B6)");
      none("=NPV(E1,B3:B6)+B2");
    });
    it("cộng ô năm 0 nhưng vùng NPV vẫn bắt đầu từ ô âm khác: có ô ngoài NPV thì không chắc, không báo", () => none("=B2+NPV(E1,B2:B6)"));
    it("=NPV(E1,B2:B6)*(1+E1) — quy ước đầu kỳ (đúng), và *(1+E1)^0.5 giữa năm", () => {
      none("=NPV(E1,B2:B6)*(1+E1)");
      none("=NPV(E1,B2:B6)*(1+E1)^0.5");
      none("=NPV(E1, B2:B6) * ( 1 + $E$1 )");
    });
    it("NPV trong biểu thức lớn đã cộng năm 0", () => {
      none("=IFERROR(B2+NPV(E1,B3:B6),0)");
      none('=IF(E1>0,NPV(E1,B3:B6)+B2,"")');
    });
    it("nhãn bên cạnh ô đầu ghi kỳ 1 (dòng tiền âm cuối năm 1: chiết khấu một kỳ là đúng)", () => {
      none("=NPV(E1,B2:B6)", { periods: ["Năm 1", "Năm 2", "Năm 3", "Năm 4", "Năm 5"] });
      none("=NPV(E1,B2:B6)", { periods: [1, 2, 3, 4, 5] });
    });
    it("XNPV, chữ trong nháy, tên tự đặt chứa NPV", () => {
      none("=XNPV(E1,B2:B6,A2:A6)");
      none('="NPV(E1,B2:B6)"');
      none("=MY_NPV(E1,B2:B6)");
    });
    it("vùng khối 2 chiều, nhiều đối số dòng tiền, vùng ở sheet khác", () => {
      none("=NPV(E1,B2:C6)");
      none("=NPV(E1,B2,B3:B6)");
      none("=NPV(E1,Khac!B2:B6)", { sheet: "Mô hình" });
    });
    it("ô đầu là 0 hoặc chữ", () => {
      none("=NPV(E1,B2:B6)", { first: 0 });
    });
    it("không có values (gọi kiểu cũ) thì không chạy phép kiểm", () => {
      const g = grid("=NPV(E1,B2:B6)");
      const r = auditModel({ r1c1: g.formulas, formulas: g.formulas, origin: { col: 0, row: 0 }, addr });
      assert.strictEqual(r.counts.npv_year0, 0);
    });
  });

  it("npvCalls tách đối số đúng khi có hàm lồng, mảng hằng, chuỗi có dấu phẩy", () => {
    const c = npvCalls('=NPV(IF(A1>0,E1,E2),B2:B6)+LEN("NPV(x,y)")+NPV(E1,{1,2,3})');
    assert.strictEqual(c.length, 2);
    assert.deepStrictEqual(c[0].args, ["IF(A1>0,E1,E2)", "B2:B6"]);
    assert.deepStrictEqual(c[1].args, ["E1", "{1,2,3}"]);
  });
  it("npvYear0: lãi suất là biểu thức có ô → ô đó được nhắc lại bên ngoài vẫn tính là lãi suất", () => {
    const g = grid("");
    const h = npvYear0("=IF(E1+0.01>0,NPV(E1+0.01,B2:B6),0)", { values: g.values, origin: { col: 0, row: 0 }, addr });
    assert.strictEqual(h.length, 1);
  });
  it("số liệu đo trong Excel 5/12/2026 khớp công thức NPV (−19,12 / −21,04 chỉ khác nhau đúng một kỳ chiết khấu)", () => {
    // Cùng tính chất: NPV(r, v0..vn) = (v0 + NPV(r, v1..vn)) / (1+r) → dạng sai = dạng đúng / (1+r)
    const r = 0.1;
    const cf = [-1000, 300, 400, 500];
    const npv = (xs: number[]) => xs.reduce((s, v, k) => s + v / Math.pow(1 + r, k + 1), 0);
    const wrong = npv(cf);
    const right = cf[0] + npv(cf.slice(1));
    assert.ok(Math.abs(wrong - right / (1 + r)) < 1e-9);
    assert.ok(Math.abs(npv(cf) * (1 + r) - right) < 1e-9, "NPV(r, cả năm 0)*(1+r) đúng bằng dạng đúng: không báo nhầm");
  });
});

describe("Q5 · Ô trộn", () => {
  it("parseArea / areaAddress", () => {
    assert.deepStrictEqual(parseArea("'Sheet 1'!$A$1:$D$3"), { row: 0, col: 0, rows: 3, cols: 4 });
    assert.deepStrictEqual(parseArea("Sheet!A3"), { row: 2, col: 0, rows: 1, cols: 1 });
    assert.strictEqual(parseArea("A:A"), null);
    assert.strictEqual(areaAddress({ row: 0, col: 0, rows: 1, cols: 4 }), "A1:D1");
    assert.strictEqual(areaAddress({ row: 2, col: 26, rows: 3, cols: 1 }), "AA3:AA5");
  });

  describe("mergeAreasFrom — địa chỉ vùng chỉ ra ô trên-trái (đo 5/12/2026)", () => {
    it("lấy rowCount / columnCount khi địa chỉ chỉ là một ô", () => {
      const r = mergeAreasFrom([
        { address: "'S'!A1", rowCount: 1, columnCount: 4 },
        { address: "'S'!A3", rowCount: 3, columnCount: 1 },
      ]);
      assert.deepStrictEqual(r.areas.map(areaAddress), ["A1:D1", "A3:A5"]);
      assert.strictEqual(r.unsure.length, 0);
    });
    it("rowCount / columnCount cũng 1 → lấy theo địa chỉ cả RangeAreas", () => {
      const r = mergeAreasFrom(
        [
          { address: "'S'!A1", rowCount: 1, columnCount: 1 },
          { address: "'S'!A3", rowCount: 1, columnCount: 1 },
        ],
        "'S'!A1:D1,'S'!A3:A5"
      );
      assert.deepStrictEqual(r.areas.map(areaAddress), ["A1:D1", "A3:A5"]);
    });
    it("mọi nguồn đều 1 ô → chưa chắc, phải dò", () => {
      const r = mergeAreasFrom([{ address: "'S'!A1", rowCount: 1, columnCount: 1 }], "'S'!A1");
      assert.strictEqual(r.areas.length, 0);
      assert.deepStrictEqual(r.unsure, [{ row: 0, col: 0, rows: 1, cols: 1 }]);
    });
    it("địa chỉ đầy đủ thì dùng luôn", () => {
      assert.deepStrictEqual(mergeAreasFrom([{ address: "S!B2:C2" }]).areas.map(areaAddress), ["B2:C2"]);
    });
    it("extentFrom đếm ô liền nhau cùng ô trên-trái", () => {
      const A1: MergeArea = { row: 0, col: 0, rows: 1, cols: 1 };
      const E1: MergeArea = { row: 0, col: 4, rows: 1, cols: 1 };
      assert.deepStrictEqual(extentFrom(A1, [A1, A1, A1, null, A1], [A1, null]), { row: 0, col: 0, rows: 1, cols: 3 });
      assert.deepStrictEqual(extentFrom(A1, [A1, A1, E1], [A1, A1, A1]), { row: 0, col: 0, rows: 3, cols: 2 });
    });
  });

  it("planCenterAcross: chỉ bỏ trộn vùng ngang một hàng nằm trọn trong vùng; từ chối dọc / khối; bỏ qua vùng vượt ra ngoài", () => {
    const p = planCenterAcross(
      [parseArea("A1:D1")!, parseArea("A3:A5")!, parseArea("B7:C8")!, parseArea("H1:K1")!, parseArea("F2")!],
      parseArea("A1:J10")!
    );
    assert.deepStrictEqual(p.fix.map(areaAddress), ["A1:D1"]);
    assert.deepStrictEqual(p.vertical.map(areaAddress), ["A3:A5", "B7:C8"]);
    assert.deepStrictEqual(p.outside.map(areaAddress), ["H1:K1"]);
  });

  it("formatsBesides: chỉ center_across (Hoàn tác chụp từng vùng trộn, không hỏi) và kèm định dạng khác (chụp cả vùng)", () => {
    assert.strictEqual(formatsBesides({ address: "A1:H3", sheet: "S", center_across: true }), false);
    assert.strictEqual(formatsBesides({ address: "A1:H3", center_across: true, bold: undefined }), false);
    assert.strictEqual(formatsBesides({ address: "A1:H3", center_across: true, bold: true }), true);
    assert.strictEqual(formatsBesides({ address: "A1:H3", center_across: true, fill_color: "#FFFFFF" }), true);
  });

  describe("checkTable với ô trộn", () => {
    const TABLE: any[][] = [
      ["BẢNG KÊ ĐỀN BÙ", "", "", "", "", ""],
      ["STT", "Họ và tên", "Diện tích", "", "Số tiền", "Ghi chú"],
      ["", "", "Đất ở", "Đất NN", "", ""],
      [1, "Nguyễn Văn An", 100, 50, 1000000, ""],
      ["", "Nguyễn Văn An", 20, 10, 200000, ""],
      [2, "Lê Văn Bình", 80, 0, 800000, ""],
      ["II. Hộ tái định cư", "", "", "", "", ""],
      [1, "Trần Thị Hòa", 90, 0, 900000, ""],
    ];
    const M = ["A1:F1", "C2:D2", "A2:A3", "A4:A5", "A7:F7"].map((x) => parseArea(x)!);
    const run = (merges?: MergeArea[], values = TABLE, origin = { row: 0, col: 0 }) => checkTable({ values, origin, merges });

    it("tiêu đề: A1:F1 và C2:D2 sửa được (merged_header); STT trộn dọc ở tiêu đề hai tầng không báo", () => {
      const h = run(M).issues.filter((i) => i.kind === "merged_header");
      assert.strictEqual(h.length, 1);
      assert.deepStrictEqual(h[0].cells, ["A1:F1", "C2:D2"]);
      assert.match(h[0].message, /center_across/);
      assert.ok(!run(M).issues.some((i) => i.cells.includes("A2:A3")));
    });
    it("thân bảng: trộn dọc A4:A5 chỉ báo, cảnh báo SUM cộng trùng, KHÔNG gợi ý sửa tự động", () => {
      const b = run(M).issues.filter((i) => i.kind === "merged_cells");
      const block = b.find((i) => i.cells.includes("A4:A5"))!;
      assert.ok(block);
      assert.match(block.message, /cộng trùng/);
      assert.match(block.message, /sắp xếp, lọc, dán và SUM/);
      assert.doesNotMatch(block.message, /center_across/);
      const flat = b.find((i) => i.cells.includes("A7:F7"))!;
      assert.ok(flat && flat !== block);
      assert.match(tableBrief(run(M).counts), /ô trộn trong thân bảng: 2/);
    });
    it("không có ô trộn / không truyền merges: không báo ô trộn", () => {
      for (const r of [run(), run([])]) assert.ok(!r.issues.some((i) => i.kind === "merged_cells" || i.kind === "merged_header"));
    });
    it("vùng trộn nằm ngoài vùng soát thì bỏ qua", () => {
      const r = run([parseArea("H1:K1")!, parseArea("A20:A22")!]);
      assert.ok(!r.issues.some((i) => i.kind === "merged_cells" || i.kind === "merged_header"));
    });
    it("bảng không nhận được tiêu đề: dòng tên bảng một ô vẫn là phần tiêu đề, không tính thân bảng", () => {
      const values = [
        ["Danh sách", "", ""],
        [1, 2, 3],
        [4, 5, 6],
      ];
      const r = checkTable({ values, origin: { row: 0, col: 0 }, hasHeaders: false, merges: [parseArea("A1:C1")!] });
      assert.deepStrictEqual(r.issues.filter((i) => i.kind === "merged_header").map((i) => i.cell), ["A1"]);
      assert.ok(!r.issues.some((i) => i.kind === "merged_cells"));
    });
    it("vùng soát không bắt đầu từ A1 (origin): địa chỉ vẫn đúng", () => {
      const r = run([parseArea("C11:H11")!, parseArea("C14:C15")!], TABLE, { row: 10, col: 2 });
      assert.deepStrictEqual(r.issues.filter((i) => i.kind === "merged_header").map((i) => i.cells), [["C11:H11"]]);
      assert.deepStrictEqual(r.issues.filter((i) => i.kind === "merged_cells").map((i) => i.cells), [["C14:C15"]]);
    });
  });
});
