import * as assert from "assert";
import { lineSummary } from "../../src/office/excelAdvanced";
import { checkPrint, contrast, neededWidth, PrintCell, PrintInput, printCheckNote, shrinkTo, tableHeaderIsWhite } from "../../src/core/printcheck";

// Dựng lại bảng của Chạy thật 3/12/2026 (model miễn phí, `tasks/viec-le/tien-ich-khong-ai/bang-chung/ds-sau-5.json`, `ds-sau-5-1.png`)
const cell = (text: string, value: any = text, o: Partial<PrintCell> = {}): PrintCell => ({
  text,
  value,
  format: "General",
  font: { name: "Aptos Narrow", color: "#000000", size: 11 },
  fill: "",
  ...o,
});
const HEAD = ["STT", "Họ và tên", "Ngày sinh", "Số CCCD", "Địa chỉ", "Diện tích (m2)", "Số tiền bồi thường (đồng)", "Ghi chú", "Số tiền bằng chữ"];
const ROWS: any[][] = [
  [1, "Nguyễn Văn An", "05/03/1980", "001080012345", "xóm Đồng Lụa, xã Tân Lập", 120.5, 150000000, "đã nhận tiền", "Một trăm năm mươi triệu đồng"],
  [2, "Trần Thị Bình", "12/11/1975", "025175004321", "xóm Gò Chè, xã Tân Lập", 98, 180250000, "", "Một trăm tám mươi triệu hai trăm năm mươi nghìn đồng"],
  [3, "Lê Văn Cường", "01/01/1968", "027068001234", "xãm §ång Lôa, x· T©n LËp", 75.25, 95000000, "", "Chín mươi lăm triệu đồng"],
];
const vn = (v: number, d: number) => v.toLocaleString("de-DE", { minimumFractionDigits: d, maximumFractionDigits: d });

function bangFree(): PrintInput {
  const head = HEAD.map((h) => cell(h, h, { fill: "#DDEBF7", font: { name: "Aptos Narrow", color: "#000000", size: 11, bold: true } }));
  const body = ROWS.map((r) =>
    r.map((v, j) => {
      if (j === 5) return cell(vn(v, 1), v, { format: "#,##0.0" });
      if (j === 6) return cell(vn(v, 0), v, { format: "#,##0" });
      if (j === 0) return cell(String(v), v);
      if (j === 4 && String(v).startsWith("xãm")) return cell(v, v, { font: { name: ".VnTime", color: "#000000", size: 11 } });
      return cell(String(v), v);
    })
  );
  return {
    row0: 2,
    col0: 0,
    cells: [head, ...body],
    widths: [493, 80, 60, 70, 140, 60, 110, 60, 260],
    above: [["DANH SÁCH HỘ GIA ĐÌNH ĐƯỢC BỒI THƯỜNG DỰ ÁN ĐƯỜNG GIAO THÔNG LIÊN XÃ TÂN LẬP - THƯỢNG CỬU", "", "", "", "", "", "", "", ""], Array(9).fill("")],
    tables: [{ style: "TableStyleMedium2", headerRow: 2, row0: 2, rows: 4, col0: 0, cols: 9 }],
  };
}

describe("Soát bản in Excel (3/12/2026)", () => {
  it("Bảng của model miễn phí: bắt đủ 5 lỗi bản in", () => {
    const r = checkPrint(bangFree());
    const kinds = r.fixes.map((f) => f.kind);
    // 1. Vùng in A3:I9 bỏ mất tiêu đề A1
    const pa = r.fixes.find((f) => f.kind === "print_area") as any;
    assert.ok(pa, "phải mở vùng in lên dòng tiêu đề");
    assert.strictEqual(pa.row0, 0);
    // 2. Cột A 493pt cho chữ "STT", "1"
    const cw = r.fixes.find((f) => f.kind === "col_width") as any;
    assert.ok(cw && cw.col === 0 && cw.width < 60, JSON.stringify(cw));
    assert.strictEqual(r.fixes.filter((f) => f.kind === "col_width").length, 1, "chỉ cột A rộng quá mức");
    // 3. Chữ trắng của kiểu Table Medium trên nền tô nhạt
    const fc = r.fixes.find((f) => f.kind === "font_color") as any;
    assert.ok(fc && fc.color === "#000000" && fc.cells.length === 9, JSON.stringify(fc));
    // 4. 75,25 in ra 75,3
    const nf = r.fixes.find((f) => f.kind === "number_format") as any;
    assert.ok(nf && nf.format === "#,##0.00", JSON.stringify(nf));
    assert.deepStrictEqual(nf.cells, [[5, 5]]);
    // 5. Địa chỉ còn mã TCVN3
    assert.ok(r.warnings.some((w) => w.includes("E6") && w.includes("convert_legacy")), r.warnings.join(" | "));
    assert.deepStrictEqual([...new Set(kinds)].sort(), ["col_width", "font_color", "number_format", "print_area"]);
    assert.match(printCheckNote(r), /^Soát bản in: /);
  });

  it("Bảng của model trả phí (bản in đạt): không báo nhầm", () => {
    const g = bangFree();
    g.row0 = 0;
    g.above = [];
    const title = g.cells[0].map((_, j) => cell(j ? "" : "DANH SÁCH HỘ GIA ĐÌNH ĐƯỢC BỒI THƯỜNG DỰ ÁN ĐƯỜNG GIAO THÔNG LIÊN XÃ TÂN LẬP - THƯỢNG CỬU", j ? "" : "x", { font: { name: "Aptos Narrow", color: "#000000", size: 11, bold: true } }));
    const blank = g.cells[0].map(() => cell(""));
    g.cells = [title, blank, ...g.cells];
    g.cells[5][4] = cell("xóm Đồng Lụa, xã Tân Lập");
    g.cells[2 + 3][5] = cell("75,25", 75.25, { format: "#,##0.00" });
    g.widths[0] = 30;
    g.tables = [];
    const r = checkPrint(g);
    assert.deepStrictEqual(r.fixes, [], JSON.stringify(r.fixes));
    assert.deepStrictEqual(r.warnings, []);
    assert.match(printCheckNote(r), /không thấy lỗi/);
  });

  it("Ca cố ý sai: tiêu đề cách vùng in quá 2 hàng trống thì không mở vùng in", () => {
    const g = bangFree();
    g.above = [g.above[0], Array(9).fill(""), Array(9).fill(""), Array(9).fill("")];
    g.row0 = 4;
    assert.ok(!checkPrint(g).fixes.some((f) => f.kind === "print_area"));
  });

  it("Ca cố ý sai: kiểu Table Light (chữ tiêu đề đen) trên nền nhạt không đổi màu chữ", () => {
    const g = bangFree();
    g.tables = [{ style: "TableStyleLight9", headerRow: 2, row0: 2, rows: 4, col0: 0, cols: 9 }];
    assert.ok(!checkPrint(g).fixes.some((f) => f.kind === "font_color"));
    assert.strictEqual(tableHeaderIsWhite("TableStyleMedium2"), true);
    assert.strictEqual(tableHeaderIsWhite("TableStyleLight9"), false);
  });

  it("Chữ trắng tô trực tiếp trên nền trắng, chữ đen trên nền đậm", () => {
    const g = bangFree();
    g.tables = [];
    g.cells[1][1] = cell("Nguyễn Văn An", "x", { font: { name: "Aptos Narrow", color: "#FFFFFF", size: 11 } });
    g.cells[1][2] = cell("05/03/1980", "x", { fill: "#1F3864" });
    const r = checkPrint(g);
    const black = r.fixes.find((f) => f.kind === "font_color" && f.color === "#000000") as any;
    const white = r.fixes.find((f) => f.kind === "font_color" && f.color === "#FFFFFF") as any;
    assert.deepStrictEqual(black.cells, [[3, 1]]);
    assert.deepStrictEqual(white.cells, [[3, 2]]);
    assert.ok((contrast("#FFFFFF", "#DDEBF7") as number) < 3);
    assert.ok((contrast("#000000", "#DDEBF7") as number) > 3);
  });

  it("Định dạng số riêng làm tròn: chỉ báo, không tự sửa", () => {
    const g = bangFree();
    g.cells[3][5] = cell("75,3 m²", 75.25, { format: '#,##0.0 "m²"' });
    const r = checkPrint(g);
    assert.ok(!r.fixes.some((f) => f.kind === "number_format"));
    assert.ok(r.warnings.some((w) => w.includes("F6") && w.includes("không tự sửa")));
  });

  it("Thu cột: chỉ khi rộng quá mức (1,5 lần, hơn 40pt, trên 80pt)", () => {
    assert.strictEqual(shrinkTo(493, neededWidth(["STT", "1", "2"], 11, true)), Math.round((neededWidth(["STT", "1", "2"], 11, true) * 1.15 + 6) * 10) / 10);
    assert.strictEqual(shrinkTo(70, 20), null, "cột dưới 80pt không đụng");
    assert.strictEqual(shrinkTo(120, 90), null, "rộng hơn chưa tới 1,5 lần không đụng");
    assert.strictEqual(shrinkTo(120, 0), null, "cột trống không đụng");
  });

  it("Phản biện 3/12: hàng phía trên là dữ liệu (nhiều ô) thì chỉ báo, không mở vùng in", () => {
    const g = bangFree();
    g.above = [["Mã", "Tên", "Số", "", "", "", "", "", ""], Array(9).fill("")];
    const r = checkPrint(g);
    assert.ok(!r.fixes.some((f) => f.kind === "print_area"));
    assert.ok(r.warnings.some((w) => w.includes("phía trên vùng in")));
  });

  it("Phản biện 3/12: không thu cột phần lớn để trống (cột Ký tên) và cột xuống dòng", () => {
    const g = bangFree();
    // Cột H (Ghi chú) rộng 200pt, chỉ 2/4 hàng có chữ → vẫn xét; cho trống thêm một ô → dưới một nửa → không thu
    g.widths[7] = 200;
    g.cells[1][7] = cell("");
    assert.ok(!checkPrint(g).fixes.some((f) => f.kind === "col_width" && f.col === 7));
    // Cột I (bằng chữ) 400pt nhưng có ô xuống dòng → không thu
    const h = bangFree();
    h.widths[8] = 400;
    h.cells[2][8] = { ...h.cells[2][8], wrap: true };
    assert.ok(!checkPrint(h).fixes.some((f) => f.kind === "col_width" && f.col === 8));
    // Ca cố ý sai: cùng cột I 400pt không xuống dòng thì phải thu
    const k = bangFree();
    k.widths[8] = 600;
    assert.ok(checkPrint(k).fixes.some((f) => f.kind === "col_width" && f.col === 8));
  });

  it("Phản biện 3/12: ô công thức và số nhiều chữ số lẻ chỉ báo, không đổi định dạng", () => {
    const g = bangFree();
    g.cells[3][5] = cell("75,3", 75.25, { format: "#,##0.0", formula: true });
    let r = checkPrint(g);
    assert.ok(!r.fixes.some((f) => f.kind === "number_format"), JSON.stringify(r.fixes));
    assert.ok(r.warnings.some((w) => w.includes("F6") && w.includes("công thức")));
    g.cells[3][5] = cell("1.235", 1234.567, { format: "#,##0" });
    r = checkPrint(g);
    assert.ok(!r.fixes.some((f) => f.kind === "number_format"));
  });

  it("Phản biện 3/12: ô thân bảng kiểu Medium không tô trực tiếp thì không xét tương phản (nền do kiểu bảng)", () => {
    const g = bangFree();
    g.cells[2][1] = cell("Trần Thị Bình", "x", { font: { name: "Aptos Narrow", color: "#FFFFFF", size: 11 } });
    assert.ok(!checkPrint(g).fixes.some((f) => f.kind === "font_color" && f.cells.some(([r, c]) => r === 4 && c === 1)));
  });

  it("Xóa hàng: câu hỏi nêu nội dung hàng (Chạy thật 3/12: model xóa nhầm hàng hộ 2,5 tỷ)", () => {
    const t = lineSummary([["6", "Đặng Văn Hùng", "30/04/1985", "001085009999", "xóm Bến Đá, xã Thượng Cửu", "1.050", "2.500.000.000", ""]], ["hàng 9"]);
    assert.strictEqual(t, "hàng 9: 6 | Đặng Văn Hùng | 30/04/1985 | 001085009999 | xóm Bến Đá, xã Thượng Cửu | 1.050 | …");
    assert.strictEqual(lineSummary([["", ""]], ["hàng 2"]), "hàng 2: (trống)");
    assert.strictEqual(lineSummary([["a"], ["b"], ["c"], ["d"]], ["hàng 1", "hàng 2", "hàng 3", "hàng 4"]), "hàng 1: a; hàng 2: b; hàng 3: c");
  });
});
