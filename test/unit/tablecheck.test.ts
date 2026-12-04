/** Soát bảng dữ liệu Excel (src/core/tablecheck.ts) — hai bộ: lỗi cài sẵn phải bắt; bảng sạch, bảng khó không được báo. */
import * as assert from "assert";
import { checkTable, nameKey, tableBrief, TableIssueKind } from "../../src/core/tablecheck";

const NBSP = String.fromCharCode(0xa0);
const NFD = "Hoà".normalize("NFD");
type Grid = any[][];
const run = (values: Grid, extra: { formulas?: Grid; formats?: Grid; hasHeaders?: boolean; keyColumns?: number[] } = {}) =>
  checkTable({ values, origin: { row: 0, col: 0 }, ...extra });
const kinds = (values: Grid, extra = {}) => run(values, extra).issues.map((i) => i.kind);
const only = (values: Grid, kind: TableIssueKind, extra = {}) => run(values, extra).issues.filter((i) => i.kind === kind);

/** Bảng bồi thường sạch: STT, họ tên, CCCD (chữ), điện thoại (chữ), ngày, số tiền (số, #,##0) */
const CLEAN: Grid = [
  ["DANH SÁCH BỒI THƯỜNG", "", "", "", "", ""],
  ["STT", "Họ và tên", "Số CCCD", "Điện thoại", "Ngày ký", "Số tiền"],
  [1, "Nguyễn Văn An", "001085012345", "0912345678", 46000, 150000000],
  [2, "Lê Văn Ân", "001086012346", "0912345679", 46001, 250000000],
  [3, "Trần Thị Hòa", "024190000123", "0912345678", 46002, 98500000],
  [4, "Phạm Hoà Bình", "036088001234", "0987654321", 46003, 120000000],
  [5, "Đỗ Minh Châu", "079201009999", "0901234567", 46004, 75250000],
  ["", "Tổng cộng", "", "", "", 693750000],
];
const CLEAN_FMT: Grid = CLEAN.map((r, i) => r.map((_, c) => (i < 2 ? "General" : c === 4 ? "dd/mm/yyyy" : c === 5 ? "#,##0" : c === 0 ? "General" : "@")));

describe("Soát bảng Excel — bảng sạch không được báo", () => {
  it("bảng bồi thường đủ cột (tiêu đề dòng 2, dòng tổng, tên gần giống nhưng khác người)", () => {
    const r = run(CLEAN, { formats: CLEAN_FMT });
    assert.strictEqual(r.headerRow, 1);
    assert.strictEqual(r.rows, 5);
    assert.deepStrictEqual(r.issues, [], JSON.stringify(r.issues, null, 1));
    assert.strictEqual(tableBrief(r.counts), "không thấy lỗi nhập liệu");
  });
  it("chữ giữ chỗ trong cột số, mã thửa trùng giữa các hộ, số điện thoại chung, CMND 9 chữ số", () => {
    const v: Grid = [
      ["Họ tên", "Số thửa", "Điện thoại", "Số CCCD", "Diện tích"],
      ["A", "123", "0912000001", 123456789, 100],
      ["B", "123", "0912000001", "001085000001", 200],
      ["C", "124", "0912000002", "001085000002", "-"],
      ["D", "125", "0912000003", "001085000003", 50],
      ["E", "126", "0912000004", "001085000004", "N/A"],
      ["F", "127", "0912000005", "001085000005", 75],
    ];
    assert.deepStrictEqual(kinds(v), []);
  });
  it("STT có dòng nhóm (I, II) đánh lại từ 1, mục con 1.1", () => {
    const v: Grid = [["STT", "Hạng mục", "Giá trị"], ["I", "Phần đất", ""], [1, "Đất ở", 10], [2, "Đất vườn", 20], ["II", "Tài sản", ""], [1, "Nhà", 30], ["1.1", "Tầng 1", 5], [2, "Cây", 40]];
    assert.deepStrictEqual(kinds(v), []);
  });
  it("ô công thức cho chữ, ô lỗi công thức, chữ xuống dòng trong ô", () => {
    const v: Grid = [["Tên", "Ghi chú", "Tiền"], ["A", "dòng 1\ndòng 2", 10], ["B", "ok", "#N/A"], ["C", "x", 30], ["D", "y", 40]];
    const f: Grid = [["Tên", "Ghi chú", "Tiền"], ["A", "dòng 1\ndòng 2", 10], ["B", "ok", "=VLOOKUP(1,X,2,0)"], ["C", "x", 30], ["D", "y", 40]];
    assert.deepStrictEqual(kinds(v, { formulas: f }), []);
  });
  it("năm, số hiệu gõ dạng chữ trong cột toàn chữ không bị coi là số dạng chữ", () => {
    const v: Grid = [["Văn bản", "Năm"], ["QĐ 12", "2024"], ["QĐ 15", "2025"], ["NĐ 99", "2022"]];
    assert.deepStrictEqual(kinds(v), []);
  });
});

describe("Soát bảng Excel — lỗi cài sẵn phải bắt", () => {
  it("số lưu dạng chữ trong cột số", () => {
    const v: Grid = [["Tên", "Số tiền"], ["A", 100000], ["B", "150.000.000"], ["C", 200000], ["D", 300000]];
    const i = only(v, "number_as_text");
    assert.strictEqual(i.length, 1);
    assert.deepStrictEqual(i[0].cells, ["B3"]);
  });
  it("cột toàn chữ số kiểu tiền (có dấu nghìn) cũng báo — SUM ra 0", () => {
    assert.strictEqual(only([["Tên", "Tiền"], ["A", "1.500.000"], ["B", "2.250.000,5"]], "number_as_text")[0]?.count, 2);
  });
  it("chữ lẫn trong cột số", () => {
    const v: Grid = [["Tên", "Giá"], ["A", 1], ["B", 2], ["C", "5 tỷ"], ["D", 4], ["E", 5], ["F", 6]];
    const i = only(v, "text_in_numbers");
    assert.ok(i.length === 1 && i[0].cell === "B4" && /5 tỷ/.test(i[0].message), JSON.stringify(i));
  });
  it("ngày dạng chữ lẫn với ngày thật", () => {
    const v: Grid = [["Tên", "Ngày ký"], ["A", 46000], ["B", "05/03/2026"], ["C", 46002]];
    const nf: Grid = [["General", "General"], ["@", "dd/mm/yyyy"], ["@", "@"], ["@", "dd/mm/yyyy"]];
    assert.deepStrictEqual(only(v, "date_as_text", { formats: nf })[0]?.cells, ["B3"]);
  });
  it("CCCD mất số 0 đầu, điện thoại lưu dạng số, số tài khoản trên 15 chữ số bị làm tròn", () => {
    const v: Grid = [
      ["Họ tên", "Số CCCD", "SĐT", "Số tài khoản"],
      ["A", "001085012345", "0912345678", "1903123456789012"],
      ["B", 1085012346, 912345679, 1903123456789013],
      ["C", 24190000123, "0987654321", "1903123456789014"],
    ];
    const i = only(v, "lost_leading_zero");
    assert.deepStrictEqual(i.map((x) => x.cells), [["B3", "B4"], ["C3"], ["D3"]], JSON.stringify(i));
  });
  it("khoảng trắng thừa, dấu cách không ngắt, chữ tổ hợp", () => {
    const v: Grid = [["Tên", "Địa chỉ"], [" Nguyễn Văn A", "Hà Nội"], ["Lê  Văn B", "Hà" + NBSP + "Nội"], [NFD, "Huế"]];
    const i = only(v, "spaces");
    assert.deepStrictEqual(i.map((x) => x.cells), [["A2", "A3", "A4"], ["B3"]]);
    assert.ok(/đầu\/cuối/.test(i[0].message) && /cách đôi/.test(i[0].message) && /tổ hợp/.test(i[0].message), i[0].message);
  });
  it("dòng trùng hết (không tính STT) và CCCD trùng ở hai người khác nhau", () => {
    const v: Grid = [
      ["STT", "Họ tên", "Số CCCD", "Tiền"],
      [1, "Nguyễn Văn A", "001085000001", 100],
      [2, "Lê Văn B", "001085000002", 200],
      [3, "Nguyễn Văn A", "001085000001", 100],
      [4, "Trần Văn C", "001085000002", 300],
    ];
    const r = run(v);
    const dr = r.issues.find((x) => x.kind === "duplicate_row");
    assert.ok(dr && /dòng 4 trùng dòng 2/.test(dr.message), JSON.stringify(r.issues));
    const dk = r.issues.filter((x) => x.kind === "duplicate_key");
    assert.ok(dk.length === 1 && dk[0].cells.join() === "C5" && /C5 trùng C3/.test(dk[0].message), JSON.stringify(dk));
  });
  it("cột so trùng do người dùng chỉ định", () => {
    const v: Grid = [["Căn", "Chủ"], ["A-1201", "An"], ["A-1202", "Bình"], ["a-1201", "Chi"]];
    assert.deepStrictEqual(only(v, "duplicate_key", { keyColumns: [0] })[0]?.cells, ["A4"]);
  });
  it("STT lặp, nhảy, lùi", () => {
    const v: Grid = [["STT", "Tên"], [1, "a"], [2, "b"], [2, "c"], [5, "d"], [4, "e"]];
    const i = only(v, "stt")[0];
    assert.ok(i && i.count === 3 && /số 2 lặp lại/.test(i.message) && /nhảy từ 2 lên 5 \(thiếu 3–4\)/.test(i.message) && /lùi từ 5 về 4/.test(i.message), JSON.stringify(i));
  });
  it("STT đánh lại từ 1 không có dòng nhóm", () => {
    assert.ok(/lùi từ 3 về 1/.test(only([["STT", "Tên"], [1, "a"], [2, "b"], [3, "c"], [1, "d"]], "stt")[0]?.message || ""));
  });
  it("định dạng số lệch trong cột", () => {
    const v: Grid = [["Tên", "Tiền"], ...Array.from({ length: 8 }, (_, k) => [`N${k}`, 1000000 + k])];
    const nf: Grid = v.map((_, i) => ["@", i === 0 ? "General" : i === 5 ? "General" : "#,##0"]);
    const i = only(v, "number_format", { formats: nf });
    assert.ok(i.length === 1 && i[0].cells.join() === "B6" && /“General” thay vì “#,##0”/.test(i[0].message), JSON.stringify(i));
  });
  it("số gõ tay hiện bị làm tròn; ô công thức không báo", () => {
    const v: Grid = [["Tên", "Tỷ lệ", "Diện tích"], ["A", 0.125, 75.25], ["B", 0.1, 80], ["C", 0.2, 33.333333]];
    const f: Grid = [["Tên", "Tỷ lệ", "Diện tích"], ["A", 0.125, 75.25], ["B", 0.1, 80], ["C", 0.2, "=100/3"]];
    const nf: Grid = [["General", "General", "General"], ["@", "0%", "#,##0"], ["@", "0%", "#,##0"], ["@", "0%", "#,##0"]];
    const i = only(v, "rounded_display", { formulas: f, formats: nf });
    assert.deepStrictEqual(i.map((x) => x.cells), [["B2"], ["C2"]], JSON.stringify(i));
  });
  it("cùng một tên viết khác (hoa thường, khoảng trắng, hoà/hòa); An / Ân không báo", () => {
    const v: Grid = [["Họ tên"], ["Nguyễn Văn Hòa"], ["nguyễn văn hoà"], ["Lê Văn An"], ["Lê Văn Ân"], ["Trần  Bình"], ["Trần Bình"]];
    const i = only(v, "name_variant");
    assert.strictEqual(i.length, 1, JSON.stringify(i));
    assert.deepStrictEqual(i[0].cells, ["A2", "A3"]);
    assert.strictEqual(nameKey("Nguyễn Văn Hoà"), nameKey("nguyễn  văn hòa"));
    assert.notStrictEqual(nameKey("Lê Văn An"), nameKey("Lê Văn Ân"));
  });
  it("địa chỉ ô theo vùng bắt đầu giữa sheet", () => {
    const r = checkTable({ values: [["Tên", "Tiền"], ["A", 1], ["B", "2.000"], ["C", 3]], origin: { row: 4, col: 2 } });
    assert.strictEqual(r.issues[0].cell, "D7");
  });
  it("tóm tắt đếm theo loại", () => {
    const r = run([["Tên", "Tiền"], [" A", 1], ["B", "2.000"], ["C", 3]]);
    assert.ok(/số dạng chữ: 1/.test(tableBrief(r.counts)) && /khoảng trắng, ký tự ẩn: 1/.test(tableBrief(r.counts)), tableBrief(r.counts));
  });
});
