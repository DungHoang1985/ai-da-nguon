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

describe("Soát bảng Excel — các ca phản biện mã 4/12/2026 (không báo nhầm, không bỏ sót)", () => {
  it("#1 dòng có tên công ty / Tổng công ty / Cộng đồng không bị bỏ như dòng tổng; 'Cộng I' và 'Tổng cộng:' vẫn bỏ", () => {
    const v: Grid = [
      ["STT", "Bên mua", "Mã căn", "Giá"],
      [1, "Nguyễn Văn A", "A-01", 100],
      [2, "Công ty CP ABC", "A-02", 200],
      [3, "Tổng công ty XYZ", "A-01", "5 tỷ"],
      [4, "Cộng đồng dân cư thôn 1", "A-04", 400],
      [5, "Lê B", "A-05", 500],
      ["", "Cộng I", "", 1200],
      ["", "Tổng cộng:", "", 1200],
    ];
    const r = run(v);
    assert.strictEqual(r.rows, 5);
    const k = r.issues.map((i) => i.kind);
    assert.ok(k.includes("duplicate_key") && k.includes("text_in_numbers") && !k.includes("stt"), JSON.stringify(r.issues));
  });
  it("#2 'Ngày cấp CCCD', 'Nơi cấp CCCD', 'Mã loại đất', 'Mã hộ', 'Số hợp đồng' không so trùng", () => {
    const v: Grid = [
      ["Họ tên", "Số CCCD", "Ngày cấp CCCD", "Nơi cấp CCCD", "Mã loại đất", "Mã hộ", "Số hợp đồng"],
      ["A", "001085000001", 45000, "Cục CS QLHC về TTXH", "ONT", "H01", "01/2026/HĐMB"],
      ["B", "001085000002", 45000, "Cục CS QLHC về TTXH", "ONT", "H01", "01/2026/HĐMB"],
      ["C", "001085000003", 45001, "Cục CS QLHC về TTXH", "CLN", "H02", "02/2026/HĐMB"],
    ];
    assert.deepStrictEqual(kinds(v), []);
  });
  it("#3 cột 'DT' là diện tích: không coi là điện thoại, vẫn soát số; cột 'ĐT' (có Đ) là điện thoại", () => {
    const v: Grid = [["Tên", "DT (m2)", "ĐT"], ["A", 150000000, "0912000001"], ["B", "1.500.000", 912000002], ["C", 230000000, "0912000003"], ["D", 120, "0912000004"]];
    const k = kinds(v);
    assert.ok(!only(v, "lost_leading_zero").some((i) => i.column === "B") && k.includes("number_as_text"), JSON.stringify(run(v).issues));
    assert.deepStrictEqual(only(v, "lost_leading_zero").map((i) => i.cells), [["C3"]]);
  });
  it("#4 #5 STT đánh lại từ 1 sau dòng nhóm, nhóm ở cột khác, 'Phần B', dòng 'Cộng I'", () => {
    const a: Grid = [["STT", "Hạng mục", "Tiền"], ["I", "Đất", ""], [1, "x", 1], ["II", "Nhà", ""], [1, "y", 2]];
    const b: Grid = [["STT", "Hạng mục", "Tiền"], ["", "I. Đất ở", ""], [1, "x", 1], [2, "y", 2], ["", "II. Nhà", ""], [1, "z", 3]];
    const c: Grid = [["STT", "Hạng mục", "Tiền"], ["Phần A", "Đất", ""], [1, "x", 1], [2, "y", 2], ["Phần B", "Nhà", ""], [1, "z", 3]];
    const d: Grid = [["STT", "Hạng mục", "Tiền"], [1, "x", 1], [2, "y", 2], ["", "Cộng I", 3], [1, "z", 3], [2, "w", 4]];
    for (const g of [a, b, c, d]) assert.deepStrictEqual(only(g, "stt"), [], JSON.stringify(g));
  });
  it("#6 tiêu đề hai tầng và dòng đánh số cột (1)(2)(3) / 1 2 3 4 không bị coi là dữ liệu", () => {
    const two: Grid = [["Họ tên", "Thửa", "Diện tích", ""], ["", "", "Đất ở", "Đất NN"], ["A", "12", 100, 200], ["B", "13", 150, 250], ["C", "14", 120, 220]];
    const r2 = run(two);
    assert.ok(!r2.issues.length && r2.rows === 3, JSON.stringify(r2.issues));
    const num: Grid = [["STT", "Họ tên", "Diện tích", "Tiền"], ["(1)", "(2)", "(3)", "(4)"], [1, "A", 100, 10], [2, "B", 120, 12], [3, "C", 130, 13]];
    const num2: Grid = [["STT", "Họ tên", "Diện tích", "Tiền"], [1, 2, 3, 4], [1, "A", 100, 10], [2, "B", 120, 12], [3, "C", 130, 13]];
    assert.deepStrictEqual(kinds(num), []);
    assert.deepStrictEqual(kinds(num2), []);
  });
  it("#7 tiêu đề có cột năm (2023, 2024) vẫn nhận là tiêu đề", () => {
    const v: Grid = [["Họ tên", "Năm 2023", 2024], ["A", 1, 2], ["B", 3, 4], ["C", 5, 6]];
    const r = run(v);
    assert.ok(r.headerRow === 0 && !r.issues.length, JSON.stringify(r));
  });
  it("#8 dòng nối của ô trộn và cùng hạng mục ở hai nhóm không báo trùng; trùng thật vẫn báo", () => {
    const v: Grid = [
      ["STT", "Họ tên", "Loại đất", "Diện tích"],
      [1, "A", "ONT", 100],
      ["", "", "CLN", 50],
      [2, "B", "ONT", 120],
      ["", "", "CLN", 50],
    ];
    assert.deepStrictEqual(only(v, "duplicate_row"), []);
    const s: Grid = [["STT", "Hạng mục", "Tiền"], ["I", "Nhà A", ""], [1, "Cây xoài", 5], ["II", "Nhà B", ""], [1, "Cây xoài", 5]];
    assert.deepStrictEqual(only(s, "duplicate_row"), []);
    const t: Grid = [["STT", "Hạng mục", "Tiền"], [1, "Cây xoài", 5], [2, "Cây mít", 6], [3, "Cây xoài", 5]];
    assert.strictEqual(only(t, "duplicate_row").length, 1);
  });
  it("#9 'Chưa có' trong cột CCCD không là mã trùng", () => {
    assert.deepStrictEqual(only([["Họ tên", "Số CCCD"], ["A", "Chưa có"], ["B", "chưa có"], ["C", "001085000001"]], "duplicate_key"), []);
  });
  it("#10 bảng không tiêu đề, toàn chữ: dòng đầu không bị nuốt làm tiêu đề", () => {
    const v: Grid = [["Nguyễn Văn A", "Hà Nội", "Kinh"], ["Lê Văn B", "Hà Nội", "Kinh"], ["Nguyễn Văn A", "Hà Nội", "Kinh"]];
    const r = run(v);
    assert.ok(r.headerRow === -1 && only(v, "duplicate_row").length === 1, JSON.stringify(r));
  });
  it("#11 60.000 ô một cột chạy dưới 1,5 giây", () => {
    const v: Grid = [["Tiền"], ...Array.from({ length: 60000 }, (_, k) => [1000 + k])];
    const nf: Grid = v.map((_, i) => [i % 7 === 0 ? "General" : "#,##0"]);
    const t0 = Date.now();
    run(v, { formats: nf });
    assert.ok(Date.now() - t0 < 1500, `${Date.now() - t0} ms`);
  });
  it("#12 '5%', '(1.000)', '1,500.50' trong cột số là số dạng chữ, không phải chữ lẫn", () => {
    const v: Grid = [["Tên", "Giá trị"], ["A", 1], ["B", 2], ["C", "5%"], ["D", "(1.000)"], ["E", "1,500.50"], ["F", 6], ["G", 7], ["H", 8], ["I", 9], ["J", 10], ["K", 11]];
    assert.deepStrictEqual(only(v, "text_in_numbers"), []);
    assert.deepStrictEqual(only(v, "number_as_text")[0]?.cells, ["B4", "B5", "B6"]);
  });
  it("cột toàn chữ số có ô kiểu tiền: báo cả ô không dấu phân cách (\"98\" cùng \"120,5\"); cột năm toàn chữ vẫn không báo", () => {
    assert.deepStrictEqual(only([["Tên", "Diện tích"], ["A", "120,5"], ["B", "98"], ["C", "75,25"], ["D", "210"]], "number_as_text")[0]?.cells, ["B2", "B3", "B4", "B5"]);
  });
  it("#13 mã loại đất, địa chỉ viết hoa thường khác nhau không báo 'tên viết khác'", () => {
    const v: Grid = [["Loại đất", "Địa chỉ"], ["ONT", "Thôn Đông"], ["ont", "thôn Đông"], ["CLN", "Thôn Tây"], ["Cln", "Thôn Tây"]];
    assert.deepStrictEqual(only(v, "name_variant"), []);
  });
});
