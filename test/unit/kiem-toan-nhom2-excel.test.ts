/** Kiểm toán nhóm 2, 6/12/2026 — các điểm đã nhận cho phần Excel (CHỈ BÁO, ưu tiên không báo nhầm):
 *  1. mã phát hiện (XB, XM) bị rơi ở lớp Office → hàm thuần `tableFindingsOut`, `modelFindingsOut`, lớp Office gọi hàm đó;
 *  2. tiêu đề nhiều tầng có vùng trộn dọc nối tiếp (A1:A2, B2:B3) bị coi là thân bảng;
 *  3. chữ bị cắt: tra ô trộn O(1), căn giữa ở mép vùng, ô xoay chữ;
 *  4. cột tràn trang in: cột ẩn cuối vùng, co vừa trang không phóng to, cột tự nó rộng hơn trang;
 *  5. câu hỏi rủi ro ghép tên sheet hai lần;
 *  6. câu kết quả bỏ trộn gọi Justify / Fill / General chứa TRUE là "căn trái".
 *  Mỗi bản sửa có ca cố ý sai (đã thử hoàn nguyên bản sửa và thấy ca đó trượt). */
import * as assert from "assert";
import * as fs from "fs";
import * as path from "path";
import { checkTable, DisplayCell, tableFindingsOut } from "../../src/core/tablecheck";
import { auditModel, modelFindingsOut } from "../../src/core/modelaudit";
import { centerAcrossMessage, parseArea } from "../../src/core/mergedcells";
import { columnSpill, PageInfo } from "../../src/core/printcheck";
import { cellAddress, sheetPrefixed } from "../../src/office/util";

const src = (f: string) => fs.readFileSync(path.join(__dirname, "../../src", f), "utf8");

describe("Kiểm toán nhóm 2 (6/12/2026) · 1. Mã phát hiện tới được kết quả công cụ Excel", () => {
  const pref = (c: string) => `'Bảng 1'!${c}`;

  it("CỐ Ý SAI: tableFindingsOut giữ code XB của mọi phát hiện, đặt ngay sau kind", () => {
    const values: any[][] = [
      ["STT", "Họ và tên", "Số CCCD", "Số tiền"],
      [1, "Nguyễn Văn Hòa", "001085012345", 150000000],
      [2, "Lê Văn An", "001086012346", "250.000.000"],
      [4, "nguyễn văn hoà", "001085012345", 98500000],
      [5, "Trần Bình", 24190000123, 120000000],
      [6, "Đỗ Châu", "036088001234", 75000000],
    ];
    const res = checkTable({ values, origin: { row: 0, col: 0 }, merges: [parseArea("B5:C5")!] });
    const out = tableFindingsOut(res.issues, pref);
    assert.ok(out.length >= 4, JSON.stringify(out.map((x) => x.kind)));
    for (const f of out) {
      assert.match(String(f.code), /^XB\d\d$/, `${f.kind} thiếu mã: ${JSON.stringify(f)}`);
      assert.strictEqual(Object.keys(f)[1], "code", "code đặt ngay sau kind");
      assert.ok(f.cell.startsWith("'Bảng 1'!"));
    }
    assert.strictEqual(out.find((f) => f.kind === "number_as_text")?.code, "XB01");
  });

  it("CỐ Ý SAI: modelFindingsOut giữ code XM của mọi phát hiện, đặt ngay sau kind; tối đa max điểm", () => {
    // NPV năm 0 (cột kỳ 0..5 bên trái), liên kết tệp ngoài, tỷ lệ gõ trong công thức
    const values: any[][] = Array.from({ length: 10 }, () => Array(8).fill(""));
    values[0][7] = 0.1;
    values[2][2] = "Năm";
    [-1000, 300, 400, 500, 200, 100].forEach((v, i) => {
      values[3 + i][3] = v;
      values[3 + i][2] = i;
    });
    const formulas = values.map((r) => r.slice());
    formulas[3][5] = "=NPV(H1,D4:D9)";
    formulas[5][5] = "=[Nguon.xlsx]Sheet1!$A$1";
    formulas[6][5] = "=D7*0.05";
    const r1c1 = formulas.map((r) => r.slice());
    r1c1[5][5] = "=[1]Sheet1!R1C1";
    r1c1[6][5] = "=RC[-2]*0.05";
    const res = auditModel({ r1c1, formulas, values, sheet: "Dòng tiền", origin: { col: 0, row: 0 }, addr: cellAddress });
    const out = modelFindingsOut(res.findings, pref);
    const kinds = out.map((f) => f.kind).sort();
    assert.deepStrictEqual(kinds, ["embedded_rate", "external_link", "npv_year0"], JSON.stringify(out));
    for (const f of out) {
      assert.match(String(f.code), /^XM\d\d$/, `${f.kind} thiếu mã: ${JSON.stringify(f)}`);
      assert.strictEqual(Object.keys(f)[1], "code", "code đặt ngay sau kind");
    }
    assert.strictEqual(out.find((f) => f.kind === "npv_year0")?.code, "XM05");
    assert.strictEqual(out.find((f) => f.kind === "npv_year0")?.suggestion, "=D4+NPV(H1,D5:D9)");
    assert.strictEqual(modelFindingsOut(res.findings, pref, 1).length, 1);
  });

  it("lớp Office ánh xạ qua đúng hàm thuần (không tự map lại, dễ rơi mã lần nữa)", () => {
    const all = src("office/excelCheck.ts");
    const check = all.slice(all.indexOf("export async function executeExcelCheck"), all.indexOf("export async function executeExcelCompare"));
    assert.match(check, /tableFindingsOut\(res\.issues, pref\)/);
    assert.doesNotMatch(check, /res\.issues\.map\(/);
    const model = src("office/excelModel.ts");
    assert.match(model, /modelFindingsOut\(res\.findings, pref, 80\)/);
    assert.doesNotMatch(model, /res\.findings\.slice\(0, 80\)\.map\(/);
    // Tự kiểm tra có khẳng định mã
    const st = src("office/selftestExcel.ts");
    assert.match(st, /\^XB\\d\\d\$/);
    assert.match(st, /\^XM\\d\\d\$/);
  });
});

describe("Kiểm toán nhóm 2 (6/12/2026) · 2. Tiêu đề nhiều tầng: vùng trộn dọc nối tiếp", () => {
  // Hàng 1: STT (A1:A2), "Thông tin thửa"; hàng 2: "Số thửa" trộn dọc B2:B3, ô "2024" (không nhận ra dòng tiêu đề phụ)
  const values: any[][] = [
    ["STT", "Thông tin thửa", "", "Doanh thu"],
    ["", "Số thửa", "Tờ", "2024"],
    ["", "", "bản đồ", "VNĐ"],
    [1, "T01", 5, 100],
    [2, "T02", 6, 120],
    [3, "T03", 7, 90],
    [4, "T04", 8, 95],
  ];
  const body = (merges: string[], v = values) =>
    checkTable({ values: v, origin: { row: 0, col: 0 }, merges: merges.map((a) => parseArea(a)!) })
      .issues.filter((i) => i.kind === "merged_cells")
      .flatMap((i) => i.cells)
      .sort();

  it("CỐ Ý SAI: A1:A2 rồi B2:B3 (bắt đầu trong phần tiêu đề đã nới) là tiêu đề, không phải thân bảng", () => {
    assert.deepStrictEqual(body(["A1:A2", "B2:B3"]), []);
    // thứ tự vùng trộn đọc từ Office không theo hàng vẫn ra như nhau
    assert.deepStrictEqual(body(["B2:B3", "A1:A2"]), []);
  });

  it("trần tổng: phần tiêu đề dài thêm tối đa 3 dòng; vùng chạm dòng thứ 4 trở đi vẫn là thân bảng", () => {
    // A1:A2 → B2:B3 → C3:C4 (tiêu đề dài thêm 3 dòng, tới hàng 4) — D4:D5 vượt trần → thân bảng
    assert.deepStrictEqual(body(["A1:A2", "B2:B3", "C3:C4", "D4:D5"]), ["D4:D5"]);
    // vùng trộn trong thân bảng không dính phần tiêu đề vẫn báo
    assert.deepStrictEqual(body(["A1:A2", "B2:B3", "A5:A6"]), ["A5:A6"]);
  });
});

describe("Kiểm toán nhóm 2 (6/12/2026) · 3. Chữ bị cắt", () => {
  const dc = (o: Partial<DisplayCell> = {}): DisplayCell => ({ wrap: false, shrink: false, size: 11, align: "General", ...o });
  const clipped = (v: any[][], widths: number[], cell: (r: number, c: number) => Partial<DisplayCell> = () => ({}), merges: string[] = []) =>
    checkTable({
      values: v,
      origin: { row: 0, col: 0 },
      hasHeaders: true,
      merges: merges.map((a) => parseArea(a)!),
      display: { text: v.map((r) => r.map(String)), widths, cells: v.map((r, i) => r.map((_, j) => dc(cell(i, j)))) },
    })
      .issues.filter((i) => i.kind === "clipped_text")
      .flatMap((i) => i.cells);

  it("CỐ Ý SAI: căn giữa ở mép vùng soát mà bên kia có dữ liệu → bị cắt bên đó", () => {
    const v = [
      ["Họ và tên", "Ghi chú"],
      ["Nguyễn Văn An", "đã nhận"],
      ["Trần Thị Bình", ""],
    ];
    // Cột A sát mép trái vùng soát, căn giữa, ô B có dữ liệu → A1, A2 bị cắt; A3 ô B trống → không
    assert.deepStrictEqual(clipped(v, [30, 60], (_, j) => ({ align: j === 0 ? "Center" : "General" })), ["A1", "A2"]);
  });

  it("CỐ Ý SAI: ô xoay chữ (textOrientation khác 0, kể cả chữ dọc 180) không xét; 0 thì vẫn xét", () => {
    const v = [
      ["Họ và tên", "Ghi chú"],
      ["Nguyễn Văn An", "đã nhận"],
    ];
    const v3 = v.map((r) => [...r, "x"]);
    assert.deepStrictEqual(clipped(v3, [30, 60, 60], (_, j) => (j === 0 ? { orientation: 90 } : {})), []);
    assert.deepStrictEqual(clipped(v3, [30, 60, 60], (_, j) => (j === 0 ? { orientation: 180 } : {})), []);
    assert.deepStrictEqual(clipped(v3, [30, 60, 60], (_, j) => (j === 0 ? { orientation: 0 } : {})), ["A1", "A2"]);
    assert.deepStrictEqual(clipped(v3, [30, 60, 60]), ["A1", "A2"], "không đọc được hướng chữ → coi như ngang");
  });

  it("ô trộn (tra theo tập ô): ô trong vùng trộn không xét, ô cạnh vùng trộn coi như có dữ liệu; vùng trộn lớn ngoài vùng soát không sao", () => {
    const v = [
      ["Họ và tên", "Ghi chú", "Tiền"],
      ["Nguyễn Văn An", "", 1],
      ["Trần Thị Bình", "", 2],
    ];
    // B2:C2 trộn: A2 tràn sang B2 (ô trộn) → bị cắt; A3: B3 trống → không
    assert.deepStrictEqual(clipped(v, [30, 60, 60], undefined, ["B2:C2"]), ["A1", "A2"]);
    // A2:A3 trộn → hai ô trong vùng trộn không xét
    assert.deepStrictEqual(clipped(v, [30, 60, 60], undefined, ["A2:A3"]), ["A1"]);
    // vùng trộn rất lớn vượt xa vùng soát: cắt theo vùng soát
    assert.deepStrictEqual(clipped(v, [30, 60, 60], undefined, ["B2:ZZ5000"]), ["A1", "A2", "A3"]);
  });

  it("mã nguồn: tra ô trộn bằng tập dựng một lần, không duyệt mọi vùng trộn cho từng ô", () => {
    const t = src("core/tablecheck.ts");
    const block = t.slice(t.indexOf("if (input.display) {"), t.indexOf("const clipped: string[] = []"));
    assert.match(block, /new Set<number>\(\)/);
    assert.doesNotMatch(block, /merges \|\| \[\]\)\.some\(/);
  });

  it("lớp Office: nạp textOrientation và độ rộng cột trong CÙNG một lượt đồng bộ", () => {
    const c = src("office/excelCheck.ts");
    const block = c.slice(c.indexOf("if (nCells <= MAX_DISPLAY_CELLS)"), c.indexOf("display = {"));
    assert.match(block, /textOrientation: true/);
    assert.strictEqual((block.match(/await ctx\.sync\(\)/g) || []).length, 1, "chỉ một lượt ctx.sync()");
    assert.match(c, /orientation: f\.textOrientation/);
  });
});

describe("Kiểm toán nhóm 2 (6/12/2026) · 4. Cột tràn trang in", () => {
  const A4 = (o: Partial<PageInfo> = {}): PageInfo => ({ paper: "A4", orientation: "Portrait", left: 51, right: 51, scale: 100, fitWide: null, fitTall: null, ...o });

  it("CỐ Ý SAI: cột ẩn (rộng 0) ở cuối vùng không tính là cột tràn", () => {
    // 400 + 90 = 490 vừa trang 1 (in được ~493pt); C sang trang 2; D, E ẩn
    const w = columnSpill([400, 90, 80, 0, 0], 0, A4());
    assert.match(w!, /^cột C tràn sang trang in thứ 2/);
    assert.doesNotMatch(w!, /cột C–E/);
    // cột ẩn xen giữa: cột cuối là cột cuối có in
    assert.match(columnSpill([400, 90, 80, 0, 70, 0], 0, A4())!, /^cột C–E tràn/);
  });

  it("CỐ Ý SAI: co vừa trang không phóng to — tỷ lệ đang 150% thì co vừa trang cao nhất ~100%", () => {
    // 8 × 50pt = 400pt × 150% = 600pt > 493pt; ở 100% là vừa
    const w = columnSpill(Array(8).fill(50), 0, A4({ scale: 150 }));
    assert.match(w!, /chữ co còn ~100%/);
    assert.doesNotMatch(w!, /~1[1-9]\d%/);
  });

  it("CỐ Ý SAI: một cột tự nó rộng hơn bề ngang in được → báo câu riêng", () => {
    const w = columnSpill([600], 0, A4());
    assert.ok(w, "phải báo");
    assert.match(w!, /^cột A \(~600pt\) tự nó rộng hơn bề ngang trang in \(in được ~493pt, khổ A4 dọc, tỷ lệ 100%; ước lượng\)/);
    assert.match(w!, /xoay giấy ngang \(orientation landscape\) là đủ chỗ/);
    // Rộng hơn cả giấy ngang thì không gợi ý xoay
    assert.doesNotMatch(columnSpill([800], 0, A4())!, /xoay giấy ngang/);
    // Có cả cột tràn trang: hai câu, câu tràn trang đứng trước
    const both = columnSpill([80, 600, 80], 0, A4());
    assert.match(both!, /^cột B–C tràn sang trang in thứ 2–3.*\. cột B \(~600pt\) tự nó rộng hơn/);
  });

  it("không báo: cột rộng vừa trong dung sai; đã co vừa 1 trang ngang; tỷ lệ nhỏ đã vừa", () => {
    assert.strictEqual(columnSpill([494], 0, A4()), null, "lố 1pt trong dung sai");
    assert.strictEqual(columnSpill([600], 0, A4({ fitWide: 1, scale: null })), null);
    assert.strictEqual(columnSpill([600], 0, A4({ scale: 80 })), null, "600 × 80% = 480pt vừa");
  });
});

describe("Kiểm toán nhóm 2 (6/12/2026) · 5. Câu hỏi rủi ro không ghép tên sheet hai lần", () => {
  it("CỐ Ý SAI: địa chỉ đã kèm sheet thì không ghép thêm", () => {
    assert.strictEqual(sheetPrefixed("Sheet1", "Sheet2!A1:Z1000"), "Sheet2!A1:Z1000");
    assert.strictEqual(sheetPrefixed("Sheet1", "'Quý 1'!A1"), "'Quý 1'!A1");
    assert.strictEqual(sheetPrefixed("Sheet1", "A1:Z1000"), "Sheet1!A1:Z1000");
    assert.strictEqual(sheetPrefixed(undefined, "A1"), "A1");
    assert.strictEqual(sheetPrefixed("", "A1"), "A1");
  });

  it("excelRisk dùng sheetPrefixed, không còn ghép `${sheet}!` trực tiếp", () => {
    const a = src("office/excelAdvanced.ts");
    const risk = a.slice(a.indexOf("export async function excelRisk"), a.indexOf("export async function executeExcelAdvanced"));
    assert.match(risk, /sheetPrefixed\(it\.sheet, p\)/);
    assert.doesNotMatch(risk, /sheet \? (it|a)\.sheet \+ "!" : ""/);
  });
});

describe("Kiểm toán nhóm 2 (6/12/2026) · 6. Câu kết quả bỏ trộn: Justify / Fill / General chứa TRUE không phải căn trái", () => {
  const d = (a: string, align: any, value?: any) => ({ area: parseArea(a)!, align, center: false, value });

  it("CỐ Ý SAI: Justify, Distributed, Fill, General chứa TRUE / mã lỗi → nhóm giữ cách căn cũ, không gọi là căn trái", () => {
    const m = centerAcrossMessage([d("A1:B1", "Justify", "x"), d("A2:B2", "Fill", "-"), d("A3:B3", "General", true), d("A4:B4", "Distributed", "y"), d("A5:B5", "General", "#N/A")]);
    assert.doesNotMatch(m, /căn trái/);
    assert.match(m, /5 vùng căn kiểu khác \(Justify, Fill, General chứa TRUE\/FALSE hoặc mã lỗi, Distributed\) chỉ bỏ trộn, giữ cách căn cũ \(A1:B1, A2:B2, A3:B3, A4:B4, A5:B5\)/);
  });

  it("Left và General chứa chữ / trống vẫn là căn trái; các nhóm cũ không đổi", () => {
    const m = centerAcrossMessage([d("A1:B1", "Left", "x"), d("A2:B2", "General", "Tên"), d("A3:B3", "General", ""), d("A4:B4", "Right", "y"), d("A5:B5", "General", 15), d("A6:B6", undefined)]);
    assert.match(m, /3 vùng căn trái chỉ bỏ trộn, giữ căn lề \(A1:B1, A2:B2, A3:B3\)/);
    assert.match(m, /1 vùng căn phải/);
    assert.match(m, /1 vùng chứa số/);
    assert.match(m, /1 vùng không đọc được căn cũ/);
    assert.doesNotMatch(m, /căn kiểu khác/);
  });
});
