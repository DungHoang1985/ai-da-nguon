/** Đợt kiểm định văn phòng (5/12/2026), phần Excel:
 *  Q4 — NPV chiết khấu cả dòng tiền năm 0 (excel_audit_model, src/core/modelaudit.ts): ca phải bắt và ca giống mà không được báo.
 *  Q5 — ô trộn (src/core/mergedcells.ts, src/core/tablecheck.ts): đọc độ rộng vùng trộn, kế hoạch bỏ trộn, phân loại tiêu đề / thân bảng. */
import * as assert from "assert";
import { auditModel, npvCalls, npvYear0, periodOf } from "../../src/core/modelaudit";
import {
  alignAfterUnmerge,
  areaAddress,
  centerAcrossMessage,
  centerAcrossTooBig,
  formatsBesides,
  MergeArea,
  mergeAreasFromItems,
  parseArea,
  planCenterAcross,
} from "../../src/core/mergedcells";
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
  const grid = (formula: string, opts: { periods?: any[]; first?: number; flows?: number[] } = {}) => {
    const p = opts.periods || [0, 1, 2, 3, 4];
    const fl = opts.flows || [300, 400, 500, 200];
    const values: any[][] = [
      ["Năm", "Dòng tiền", "", "Lãi suất", 0.1, "", 0],
      [p[0], opts.first ?? -1000, "", "", "", "", 0],
      [p[1], fl[0], "", "", "", "", ""],
      [p[2], fl[1], "", "", "", "", ""],
      [p[3], fl[2], "", "", "", "", ""],
      [p[4], fl[3], "", "", "", "", ""],
    ];
    const formulas = values.map((r) => r.slice());
    formulas[1][6] = formula;
    return { values, formulas };
  };
  const hits = (formula: string, opts: { periods?: any[]; first?: number; flows?: number[]; sheet?: string } = {}) => {
    const g = grid(formula, opts);
    return auditModel({ r1c1: g.formulas, formulas: g.formulas, values: g.values, sheet: opts.sheet, origin: { col: 0, row: 0 }, addr }).findings.filter((f) => f.kind === "npv_year0");
  };
  /** Mô hình ngang: dòng tiền ở hàng `flowRow`, các hàng khác do ca thử đặt */
  const wide = (rows: any[][], formula: string, at: [number, number]) => {
    const formulas = rows.map((r) => r.slice());
    formulas[at[0]][at[1]] = formula;
    return auditModel({ r1c1: formulas, formulas, values: rows, origin: { col: 0, row: 0 }, addr }).findings.filter((f) => f.kind === "npv_year0");
  };

  describe("phải bắt", () => {
    it("cột dọc =NPV(E1,B2:B6), cột kỳ 0..4 bên trái: gợi ý =B2+NPV(E1,B3:B6), nêu nhãn kỳ 0, nhắc XNPV", () => {
      const h = hits("=NPV(E1,B2:B6)");
      assert.strictEqual(h.length, 1);
      assert.strictEqual(h[0].cell, "G2");
      assert.strictEqual(h[0].suggestion, "=B2+NPV(E1,B3:B6)");
      assert.match(h[0].detail, /B2 \(-1000, nhãn kỳ “0”\)/);
      assert.match(h[0].detail, /XNPV/);
    });
    it("hàng ngang, hàng nhãn “Năm 0…Năm 4” cách mấy hàng phía trên (giữa là hàng số liệu): gợi ý giữ chiều ngang", () => {
      const rows: any[][] = [
        ["Lãi suất", 0.1, "", "", "", ""],
        ["Chỉ tiêu", "Năm 0", "Năm 1", "Năm 2", "Năm 3", "Năm 4"],
        ["Doanh thu", 0, 900, 900, 900, 900],
        ["Thuế TNDN", 0, 0, 0, 0, 0],
        ["Dòng tiền", -500, 200, 200, 200, 200],
        ["NPV", 0, "", "", "", ""],
      ];
      const h = wide(rows, "=NPV($B$1,B5:F5)", [5, 1]);
      assert.strictEqual(h.length, 1);
      assert.strictEqual(h[0].suggestion, "=B5+NPV($B$1,C5:F5)");
      assert.match(h[0].detail, /nhãn kỳ “Năm 0”/);
    });
    it("vùng ngoài lưới soát thì không đọc được giá trị → không báo; trong lưới (origin hàng 6) thì báo đúng ô", () => {
      const values: any[][] = [
        ["Lãi suất", 0.1, "", "", "", ""],
        ["Kỳ", 0, 1, 2, 3, 4],
        ["Dòng tiền", -500, 200, 200, 200, 200],
        ["NPV", 0, "", "", "", ""],
      ];
      const at = (f: string) => {
        const formulas = values.map((r) => r.slice());
        formulas[3][1] = f;
        return auditModel({ r1c1: formulas, formulas, values, origin: { col: 0, row: 6 }, addr }).findings.filter((x) => x.kind === "npv_year0");
      };
      assert.strictEqual(at("=NPV($B$1,B3:F3)").length, 0);
      const f2 = at("=NPV($B$7,B9:F9)");
      assert.strictEqual(f2.length, 1);
      assert.strictEqual(f2[0].cell, "B10");
      assert.strictEqual(f2[0].suggestion, "=B9+NPV($B$7,C9:F9)");
    });
    it("NPV trong hàm khác, không có phép tính ngoài NPV: ROUND(...), IF theo lãi suất", () => {
      assert.strictEqual(hits("=ROUND(NPV(E1,B2:B6),0)")[0]?.suggestion, "=ROUND((B2+NPV(E1,B3:B6)),0)");
      assert.strictEqual(hits("=IF(E1>0,NPV(E1,B2:B6),0)").length, 1);
    });
    it("không có nhãn kỳ / năm dương lịch: báo khi ô đầu âm, các kỳ sau đều ≥ 0 và |ô đầu| ≥ 2 × kỳ lớn nhất", () => {
      const h = hits("=NPV(E1,B2:B6)", { periods: [2025, 2026, 2027, 2028, 2029] });
      assert.strictEqual(h.length, 1);
      // Phản biện Gemini vòng 2: nhãn năm dương lịch thì nói rõ, không nói "không có nhãn kỳ"
      assert.match(h[0].detail, /nhãn là năm dương lịch \(“2025”\), không rõ kỳ 0/);
      assert.doesNotMatch(h[0].detail, /không có nhãn kỳ/);
      const none = hits("=NPV(E1,B2:B6)", { periods: ["", "", "", "", ""] });
      assert.strictEqual(none.length, 1);
      assert.match(none[0].detail, /không có nhãn kỳ/);
    });
    it("vùng 2 ô: gợi ý =B2+NPV(E1,B3)", () => {
      assert.strictEqual(hits("=NPV(E1,B2:B3)")[0]?.suggestion, "=B2+NPV(E1,B3)");
    });
    it("V7 · tên sheet so không phân biệt hoa thường; gợi ý giữ tên sheet", () => {
      assert.strictEqual(hits("=NPV(E1,'Dòng tiền'!B2:B6)", { sheet: "Dòng tiền" })[0]?.suggestion, "='Dòng tiền'!B2+NPV(E1,'Dòng tiền'!B3:B6)");
      assert.strictEqual(hits("=NPV(E1,'DÒNG TIỀN'!B2:B6)", { sheet: "dòng tiền" }).length, 1);
      assert.strictEqual(hits("=NPV(E1,MoHinh!B2:B6)", { sheet: "mohinh" }).length, 1);
    });
    it("V7 · một ô có hai lời gọi NPV sai: MỘT điểm, gợi ý sửa cả hai", () => {
      const h = hits("=IF(E1>0,NPV(E1,B2:B6),NPV(E1,B2:B3))");
      assert.strictEqual(h.length, 1);
      assert.strictEqual(h[0].suggestion, "=IF(E1>0,(B2+NPV(E1,B3:B6)),(B2+NPV(E1,B3)))");
      assert.strictEqual(npvYear0("=IF(E1>0,NPV(E1,B2:B6),NPV(E1,B2:B3))", { values: grid("").values, origin: { col: 0, row: 0 }, addr }).length, 2);
    });
  });

  describe("không được báo", () => {
    const none = (f: string, opts = {}) => assert.strictEqual(hits(f, opts).length, 0, f);
    it("ô đầu dương (vùng bắt đầu từ năm 1)", () => none("=NPV(E1,B3:B6)"));
    it("=B2+NPV(E1,B3:B6) và =NPV(E1,B3:B6)+B2 (đã cộng năm 0 riêng)", () => {
      none("=B2+NPV(E1,B3:B6)");
      none("=NPV(E1,B3:B6)+B2");
    });
    it("N8 · có phép tính ngoài NPV: cộng / trừ hằng số, ô, biểu thức", () => {
      none("=B2+NPV(E1,B2:B6)");
      none("=-1000+NPV(E1,B2:B6)");
      none("=NPV(E1,B2:B6)-1000");
      none("=NPV(E1,B2:B6)+SUM(B2:B2)");
      none("=-NPV(E1,B2:B6)");
      none("=IF(E1+0.01>0,NPV(E1,B2:B6),0)");
    });
    it("N8 · quy ước đầu kỳ / giữa năm: *(1+r), *(1+r)^0.5, *(1+r/2), *(1+0.1), *số, /số", () => {
      none("=NPV(E1,B2:B6)*(1+E1)");
      none("=NPV(E1,B2:B6)*(1+E1)^0.5");
      none("=NPV(E1, B2:B6) * ( 1 + $E$1 )");
      none("=NPV(E1,B2:B6)*(1+E1/2)");
      none("=NPV(E1,B2:B6)*(1+0.1)");
      none("=NPV(E1,B2:B6)*1.05");
      none("=NPV(E1,B2:B6)/1000");
    });
    it("NPV trong biểu thức lớn đã cộng năm 0", () => {
      none("=IFERROR(B2+NPV(E1,B3:B6),0)");
      none('=IF(E1>0,NPV(E1,B3:B6)+B2,"")');
    });
    it("N7 · dãy kỳ bên trái bắt đầu từ kỳ 1 (dòng tiền âm cuối năm 1: chiết khấu một kỳ là đúng)", () => {
      none("=NPV(E1,B2:B6)", { periods: ["Năm 1", "Năm 2", "Năm 3", "Năm 4", "Năm 5"] });
      none("=NPV(E1,B2:B6)", { periods: [1, 2, 3, 4, 5] });
    });
    it("N7 · mô hình thường: hàng “Thuế TNDN” toàn 0 ngay trên dòng tiền, hàng “Năm 1…” cách mấy hàng phía trên → không báo", () => {
      const rows: any[][] = [
        ["Lãi suất", 0.1, "", "", "", ""],
        ["Chỉ tiêu", "Năm 1", "Năm 2", "Năm 3", "Năm 4", "Năm 5"],
        ["Doanh thu", 0, 900, 900, 900, 900],
        ["Chi phí", 1000, 300, 300, 300, 300],
        ["Thuế TNDN", 0, 0, 0, 0, 0],
        ["Dòng tiền", -1000, 200, 200, 200, 200],
        ["NPV", 0, "", "", "", ""],
      ];
      assert.strictEqual(wide(rows, "=NPV($B$1,B6:F6)", [6, 1]).length, 0);
      // Ca đối chứng: cùng mô hình nhưng dãy kỳ từ "Năm 0" thì báo
      const r0 = rows.map((r, i) => (i === 1 ? ["Chỉ tiêu", "Năm 0", "Năm 1", "Năm 2", "Năm 3", "Năm 4"] : r));
      assert.strictEqual(wide(r0, "=NPV($B$1,B6:F6)", [6, 1]).length, 1);
    });
    it("N7 · không có nhãn kỳ và không chắc là khoản đầu tư: ô đầu âm nhỏ, hoặc các kỳ sau có âm → không báo", () => {
      const blank = ["", "", "", "", ""];
      none("=NPV(E1,B2:B6)", { periods: blank, first: -300 });
      none("=NPV(E1,B2:B6)", { periods: blank, flows: [-200, 400, 500, 200] });
      none("=NPV(E1,B2:B6)", { periods: [2025, 2026, 2027, 2028, 2029], first: -600 });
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
    it("ô đầu là 0", () => none("=NPV(E1,B2:B6)", { first: 0 }));
    it("không có values (gọi kiểu cũ) thì không chạy phép kiểm", () => {
      const g = grid("=NPV(E1,B2:B6)");
      const r = auditModel({ r1c1: g.formulas, formulas: g.formulas, origin: { col: 0, row: 0 }, addr });
      assert.strictEqual(r.counts.npv_year0, 0);
    });
  });

  it("periodOf: nhãn kỳ và năm; chữ khác → null", () => {
    assert.deepStrictEqual(["Năm 0", "Kỳ 2", "year 3", 0, 5, 2025, "2026", "Năm thứ 1"].map(periodOf), [0, 2, 3, 0, 5, 2025, 2026, 1]);
    assert.deepStrictEqual(["Thuế TNDN", "", -1, 1.5, "Năm", null].map(periodOf), [null, null, null, null, null, null]);
  });
  it("npvCalls tách đối số đúng khi có hàm lồng, mảng hằng, chuỗi có dấu phẩy", () => {
    const c = npvCalls('=NPV(IF(A1>0,E1,E2),B2:B6)+LEN("NPV(x,y)")+NPV(E1,{1,2,3})');
    assert.strictEqual(c.length, 2);
    assert.deepStrictEqual(c[0].args, ["IF(A1>0,E1,E2)", "B2:B6"]);
    assert.deepStrictEqual(c[1].args, ["E1", "{1,2,3}"]);
  });
  it("số liệu đo trong Excel 5/12/2026 khớp công thức NPV (−19,12 / −21,04 chỉ khác nhau đúng một kỳ chiết khấu)", () => {
    const r = 0.1;
    const cf = [-1000, 300, 400, 500];
    const npv = (xs: number[]) => xs.reduce((s, v, k) => s + v / Math.pow(1 + r, k + 1), 0);
    const right = cf[0] + npv(cf.slice(1));
    assert.ok(Math.abs(npv(cf) - right / (1 + r)) < 1e-9);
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

  describe("mergeAreasFromItems — độ rộng lấy từ chỉ số từng vùng (đo 5/12/2026: address chỉ ra ô đầu, chỉ số đúng)", () => {
    it("rowIndex / columnIndex / rowCount / columnCount → vùng, cả vùng 50 cột; address chỉ là ô đầu không ảnh hưởng", () => {
      const r = mergeAreasFromItems([
        { address: "'thamdo, o ''tron'' 1'!A1", rowIndex: 0, columnIndex: 0, rowCount: 1, columnCount: 4 },
        { address: "'thamdo, o ''tron'' 1'!A5", rowIndex: 4, columnIndex: 0, rowCount: 4, columnCount: 1 },
        { address: "'thamdo, o ''tron'' 1'!A10", rowIndex: 9, columnIndex: 0, rowCount: 1, columnCount: 50 },
      ]);
      assert.deepStrictEqual(r.areas.map(areaAddress), ["A1:D1", "A5:A8", "A10:AX10"]);
      assert.strictEqual(r.unknown.length, 0);
    });
    it("thiếu số hoặc ra 1×1 → không xác định (không đưa vào danh sách bỏ trộn), nêu ô đầu", () => {
      const r = mergeAreasFromItems([
        { address: "'S'!$B$2", rowIndex: 1, columnIndex: 1, rowCount: 1, columnCount: 1 },
        { address: "'S'!C3" },
        { address: "'S'!D4", rowIndex: 3, columnIndex: 3, rowCount: 1, columnCount: 2 },
      ]);
      assert.deepStrictEqual(r.areas.map(areaAddress), ["D4:E4"]);
      assert.deepStrictEqual(r.unknown, ["B2", "C3"]);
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

  describe("V6 · bỏ trộn: chỉ vùng căn giữa mới đặt Căn giữa qua vùng chọn; giới hạn ô Hoàn tác; câu kết quả", () => {
    it("alignAfterUnmerge: Center → CenterAcrossSelection; Left, Right, General (cả chữ) → giữ", () => {
      assert.strictEqual(alignAfterUnmerge("Center"), "CenterAcrossSelection");
      for (const x of ["Left", "Right", "General", "Justify", undefined]) assert.strictEqual(alignAfterUnmerge(x), null, String(x));
    });
    it("centerAcrossTooBig: tổng ô các vùng so với ngưỡng", () => {
      assert.strictEqual(centerAcrossTooBig([parseArea("A1:D1")!, parseArea("A3:F3")!], 10), false);
      assert.strictEqual(centerAcrossTooBig([parseArea("A1:D1")!, parseArea("A3:H3")!], 10), true);
    });
    it("câu kết quả nói đúng vùng nào giữ hình thức, vùng nào chỉ bỏ trộn", () => {
      const m = centerAcrossMessage([
        { area: parseArea("A1:D1")!, align: "Center", center: true },
        { area: parseArea("F1:H1")!, align: "Right", center: false },
      ]);
      assert.strictEqual(m, "bỏ trộn 2 vùng: 1 vùng căn giữa → Căn giữa qua vùng chọn (A1:D1), hình thức như cũ; 1 vùng căn phải chỉ bỏ trộn, giữ căn lề (F1:H1) — chữ dời về mép phải ô đầu");
      const left = centerAcrossMessage([{ area: parseArea("A1:D1")!, align: "Left", center: false }]);
      assert.doesNotMatch(left, /hình thức như cũ/);
      assert.match(left, /1 vùng căn trái chỉ bỏ trộn/);
    });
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
    it("V5 · tiêu đề hai tầng mà dòng dưới là năm (không nhận ra dòng tiêu đề phụ): STT A1:A2 trộn dọc từ dòng tiêu đề không phải thân bảng", () => {
      const values: any[][] = [
        ["STT", "Họ và tên", "Doanh thu", ""],
        ["", "", "2024", "2025"],
        [1, "Nguyễn Văn An", 100, 120],
        [2, "Lê Văn Bình", 80, 90],
      ];
      const merges = ["A1:A2", "B1:B2", "C1:D1"].map((x) => parseArea(x)!);
      const r = checkTable({ values, origin: { row: 0, col: 0 }, merges });
      assert.ok(!r.issues.some((i) => i.kind === "merged_cells"), JSON.stringify(r.issues.map((i) => [i.kind, i.cells])));
      assert.deepStrictEqual(r.issues.filter((i) => i.kind === "merged_header").map((i) => i.cells), [["C1:D1"]]);
      // Ca đối chứng: trộn dọc A3:A4 trong thân bảng vẫn báo; trộn dọc dài từ tiêu đề xuống hết thân bảng (A1:A7) vẫn là thân bảng
      assert.ok(checkTable({ values, origin: { row: 0, col: 0 }, merges: [parseArea("A3:A4")!] }).issues.some((i) => i.kind === "merged_cells"));
      const long = [...values, [3, "Trần Hòa", 70, 75], [4, "Đỗ Châu", 60, 65], [5, "Phạm Dũng", 50, 55]];
      assert.ok(checkTable({ values: long, origin: { row: 0, col: 0 }, merges: [parseArea("A1:A7")!] }).issues.some((i) => i.kind === "merged_cells"));
    });
    it("V5 · ô trộn ở dòng “Tổng cộng” không báo; ô trộn ở dòng thường ngay trên vẫn báo", () => {
      const values: any[][] = [
        ["STT", "Họ và tên", "Diện tích", "Số tiền"],
        [1, "Nguyễn Văn An", 100, 1000],
        [2, "Lê Văn Bình", 80, 800],
        ["Tổng cộng", "", "", 1800],
      ];
      const r = checkTable({ values, origin: { row: 0, col: 0 }, merges: [parseArea("A4:C4")!] });
      assert.ok(!r.issues.some((i) => i.kind === "merged_cells" || i.kind === "merged_header"));
      const r2 = checkTable({ values, origin: { row: 0, col: 0 }, merges: [parseArea("A4:C4")!, parseArea("B3:C3")!] });
      assert.deepStrictEqual(r2.issues.filter((i) => i.kind === "merged_cells").map((i) => i.cells), [["B3:C3"]]);
    });
    it("vùng soát không bắt đầu từ A1 (origin): địa chỉ vẫn đúng", () => {
      const r = run([parseArea("C11:H11")!, parseArea("C14:C15")!], TABLE, { row: 10, col: 2 });
      assert.deepStrictEqual(r.issues.filter((i) => i.kind === "merged_header").map((i) => i.cells), [["C11:H11"]]);
      assert.deepStrictEqual(r.issues.filter((i) => i.kind === "merged_cells").map((i) => i.cells), [["C14:C15"]]);
    });
  });
});
