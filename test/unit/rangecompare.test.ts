/** Đối chiếu hai bảng Excel (src/core/rangecompare.ts) — lỗi cài sẵn phải bắt (dữ liệu bài đo B2), bảng khớp không được báo.
 *  Nhóm "phản biện mã 4/12" khóa 15 điểm của tác tử phản biện: mỗi ca đã cho trượt bằng cách làm hỏng đúng chỗ sửa trong mã. */
import * as assert from "assert";
import { CompareKind, PER_KIND, compareBrief, compareRanges } from "../../src/core/rangecompare";
import { dateTextToSerial } from "../../src/core/datetext";

type Grid = any[][];
const side = (values: Grid, name: string, row = 0, col = 0, text?: Grid) => ({ values, name, origin: { row, col }, ...(text ? { text } : {}) });
const cmp = (a: Grid, b: Grid, extra: { keyA?: number[]; keyB?: number[]; hasHeaders?: boolean } = {}) => compareRanges({ a: side(a, "HD!A1"), b: side(b, "TT!A1"), ...extra });
const of = (r: ReturnType<typeof compareRanges>, k: CompareKind) => r.issues.filter((i) => i.kind === k);

const HD: Grid = [
  ["Mã HĐ", "Bên mua", "Giá trị"],
  ["HD-001", "Công ty TNHH Minh Phát", 1200000000],
  ["HD-002", "Ông Nguyễn Văn Tâm", 850000000],
  ["HD-003", "Bà Lê Thị Hoa", 640000000],
  ["HD-004", "Công ty CP Đất Việt", 2300000000],
];
const TT: Grid = [
  ["Ngày", "Mã HĐ", "Số tiền"],
  ["05/09/2026", "HD-001", 400000000],
  ["12/09/2026", "HD-002", 300000000],
  ["20/09/2026", "HD-001", 300000000],
  ["01/10/2026", "HD-003", 640000000],
  ["15/10/2026", "hd-002 ", 250000000],
  ["20/10/2026", "HD-009", 200000000],
];

describe("Đối chiếu hai bảng — bài B2 (hợp đồng / lần thu)", () => {
  const r = cmp(HD, TT);
  it("ghép theo cột cùng tên 'Mã HĐ' ở hai bảng (cột A và cột B)", () => {
    assert.deepStrictEqual([r.keyA, r.keyB], [[0], [1]]);
  });
  it("mã viết khác 'hd-002 ' (dấu cách thừa) — dòng đó bị tra cứu, SUMIFS bỏ sót", () => {
    const i = of(r, "loose_match");
    assert.strictEqual(i.length, 1, JSON.stringify(i));
    assert.ok(i[0].cellB === "B6" && /dấu cách/.test(i[0].message), JSON.stringify(i[0]));
  });
  it("hợp đồng chưa thu lần nào / lần thu của mã không có hợp đồng", () => {
    assert.deepStrictEqual(of(r, "only_a").map((i) => i.key), ["HD-004"]);
    assert.deepStrictEqual(of(r, "only_b").map((i) => i.key), ["HD-009"]);
  });
  it("một hợp đồng nhiều lần thu: báo nhiều dòng (VLOOKUP chỉ lấy dòng đầu)", () => {
    const m = of(r, "multi").map((i) => i.key);
    assert.ok(m.includes("HD-001") && m.includes("HD-002"), JSON.stringify(m));
  });
  it("hai bảng khác cột (không cột chung ngoài mã) thì không so từng ô, có cảnh báo", () => {
    assert.deepStrictEqual(of(r, "diff"), []);
    assert.ok(/mã viết khác/.test(compareBrief(r)));
    assert.strictEqual(r.warnings.length, 1, JSON.stringify(r.warnings));
  });
});

describe("Đối chiếu hai bảng — so từng ô", () => {
  const A: Grid = [
    ["Mã căn", "Diện tích", "Giá", "Chủ"],
    ["A-01", 75.5, 3000000000, "Nguyễn Văn A"],
    ["A-02", 80, 3200000000, "Lê Thị B"],
    ["A-03", 90, 3600000000, "Trần C"],
  ];
  it("cột cùng tên (thứ tự cột khác), ô khác giá trị, số với chữ số cùng giá trị", () => {
    const B: Grid = [
      ["Chủ", "Mã căn", "Giá", "Diện tích"],
      ["Nguyễn Văn A", "A-01", 3000000000, 75.5],
      ["Lê Thị B", "A-02", "3.200.000.000", 80],
      ["Trần Văn C", "A-03", 3600000000, 95],
    ];
    const r = cmp(A, B);
    assert.deepStrictEqual(of(r, "type_diff").map((i) => [i.cellA, i.cellB]), [["C3", "C3"]]);
    assert.deepStrictEqual(of(r, "diff").map((i) => [i.cellA, i.cellB]).sort(), [["B4", "D4"], ["D4", "A4"]]);
  });
  it("hai bảng giống hệt (khác dấu cách thừa trong chữ, sai số dấu phẩy động) không báo gì", () => {
    const B: Grid = A.map((row) => row.slice());
    B[1][3] = "Nguyễn  Văn A ";
    B[1][1] = 75.50000000000001;
    const r = cmp(A, B);
    assert.deepStrictEqual(r.issues, [], JSON.stringify(r.issues));
    assert.strictEqual(compareBrief(r), "hai bảng khớp nhau");
    assert.strictEqual(r.matched, 3);
    assert.deepStrictEqual(r.warnings, []);
  });
  it("bảng không tiêu đề: so theo vị trí từ cột khóa; dòng tổng bị bỏ", () => {
    const a: Grid = [["X1", 10, "a"], ["X2", 20, "b"], ["", "Tổng cộng", 30]];
    const b: Grid = [["X1", 10, "a"], ["X2", 21, "b"]];
    const r = cmp(a, b, { hasHeaders: false });
    assert.deepStrictEqual(r.issues.map((i) => [i.kind, i.cellA, i.cellB]), [["diff", "B2", "B2"]]);
  });
  it("CCCD lưu dạng số ở một bảng, chữ ở bảng kia; mất số 0 đầu: đều là mã viết khác, không phải mã thiếu", () => {
    const a: Grid = [["Số CCCD", "Tên"], ["123456789012", "A"], ["001085000001", "B"]];
    const b: Grid = [["Số CCCD", "Tên"], [123456789012, "A"], ["1085000001", "B"]];
    const r = cmp(a, b);
    const l = of(r, "loose_match");
    assert.deepStrictEqual(l.map((i) => i.cellA), ["A2", "A3"]);
    assert.ok(/số, một bên là chữ/.test(l[0].message) && /mất số 0/.test(l[1].message), JSON.stringify(l));
    assert.deepStrictEqual(of(r, "only_a"), []);
  });
  it("địa chỉ ô theo vị trí vùng giữa sheet; cột khóa chỉ định", () => {
    const a: Grid = [["Tên", "Mã"], ["An", "K1"], ["Bình", "K2"]];
    const b: Grid = [["Tên", "Mã"], ["An", "K1"]];
    const r = compareRanges({ a: side(a, "S1!C5:D7", 4, 2), b: side(b, "S2!A1:B2"), keyA: [1], keyB: [1] });
    assert.deepStrictEqual(of(r, "only_a").map((i) => i.cellA), ["D7"]);
  });
});

describe("Đối chiếu hai bảng — phản biện mã 4/12", () => {
  it("#1 mã lặp nhiều dòng, một bên số một bên chữ: báo MỘT điểm kèm số dòng (không nhân đôi theo từng cặp dòng)", () => {
    const a: Grid = [["Mã", "Tiền"], ...Array.from({ length: 300 }, (_, i) => [1001, i])];
    const b: Grid = [["Mã", "Tiền"], ...Array.from({ length: 300 }, (_, i) => ["1001", i])];
    const r = cmp(a, b);
    const l = of(r, "loose_match");
    assert.strictEqual(l.length, 1);
    assert.strictEqual(l[0].count, 600);
  });
  it("#2 người tên 'Công' không bị coi là dòng tổng", () => {
    const r = cmp([["Tên", "Mã"], ["Công", "K9"], ["Lan", "K1"]], [["Tên", "Mã"], ["Lan", "K1"]]);
    assert.deepStrictEqual(of(r, "only_a").map((i) => i.key), ["K9"]);
  });
  it("#3 chỉ khác hoa thường: Excel vẫn tra khớp, không báo", () => {
    const r = cmp([["Mã HĐ", "Giá"], ["HD-001", 1], ["HD-002", 2]], [["Mã HĐ", "Giá"], ["hd-001", 1], ["HD-002", 2]]);
    assert.deepStrictEqual(r.issues, [], JSON.stringify(r.issues));
    assert.strictEqual(r.matched, 2);
  });
  it("#4 tiền lệch 1 đồng trên 1,2 tỷ vẫn là khác", () => {
    const r = cmp([["Mã HĐ", "Giá"], ["HD-001", 1200000000]], [["Mã HĐ", "Giá"], ["HD-001", 1200000001]]);
    assert.strictEqual(of(r, "diff").length, 1);
  });
  it("#5 Số tờ + Số thửa tự ghép thành khóa; khóa đơn mà mã lặp nhiều thì cảnh báo", () => {
    const a: Grid = [["Số tờ", "Số thửa", "Diện tích"], [3, 12, 100], [4, 12, 200], [3, 15, 150]];
    const b: Grid = [["Tờ bản đồ", "Thửa đất số", "Diện tích"], [3, 12, 100], [4, 12, 250], [3, 16, 90]];
    const r = cmp(a, b);
    assert.deepStrictEqual([r.keyA, r.keyB], [[0, 1], [0, 1]]);
    assert.deepStrictEqual(of(r, "diff").map((i) => i.cellA), ["C3"]);
    assert.deepStrictEqual(of(r, "only_a").map((i) => i.key), ["3 + 15"]);
    const lots: Grid = [["Số tờ", "Số thửa"], [1, 5], [2, 5], [1, 6], [2, 6], [1, 7]];
    const w = cmp(lots, lots, { keyA: [1], keyB: [1] });
    assert.ok(w.warnings.some((x) => /khóa có thể chưa đủ/.test(x)), JSON.stringify(w.warnings));
  });
  it("#6 dòng tên bảng trên dòng tiêu đề", () => {
    const a: Grid = [["BẢNG THEO DÕI HỢP ĐỒNG", "", ""], ["Mã HĐ", "Bên mua", "Giá"], ["HD-001", "An", 5], ["HD-002", "Bình", 6]];
    const b: Grid = [["Mã HĐ", "Bên mua", "Giá"], ["HD-001", "An", 5], ["HD-002", "Bình", 7]];
    const r = cmp(a, b);
    assert.strictEqual(r.headerA, 1);
    assert.deepStrictEqual(of(r, "diff").map((i) => [i.cellA, i.cellB]), [["C4", "C3"]]);
  });
  it("#7 không cột nào để so: không nói 'hai bảng khớp nhau'", () => {
    const r = cmp([["Mã", "Tên"], ["K1", "a"]], [["Mã", "Ngày"], ["K1", "x"]]);
    assert.strictEqual(compareBrief(r), "mã hai bảng khớp nhau (không so ô nào)");
  });
  it("#8 chọn cặp cột mã có nhiều mã chung nhất; ghép sai thì cảnh báo", () => {
    const a: Grid = [["Mã", "Hợp đồng", "Giá"], ...[1, 2, 3, 4, 5].map((i) => [`M${i}`, `HD-${i}`, i])];
    const b: Grid = [["Mã", "HĐ", "Tiền"], ...[1, 2, 3, 4, 5].map((i) => [`X${i}`, `HD-${i}`, i])];
    const r = cmp(a, b);
    assert.deepStrictEqual([r.keyA, r.keyB], [[1], [1]]);
    const w = cmp(a, b, { keyA: [0], keyB: [0] });
    assert.ok(w.warnings.some((x) => /ghép sai cột mã/.test(x)), JSON.stringify(w.warnings));
  });
  it("#9 cột STT không bao giờ là khóa", () => {
    const r = cmp([["STT", "Mã"], [1, "K1"], [2, "K2"], [3, "K3"]], [["STT", "Mã"], [1, "K3"], [2, "K1"], [3, "K9"]]);
    assert.deepStrictEqual(r.keyA, [1]);
    assert.deepStrictEqual(of(r, "only_b").map((i) => i.key), ["K9"]);
  });
  it("#11 khác bảng mã Unicode, ký tự ẩn trong mã: tra cứu trượt", () => {
    const zw = String.fromCharCode(0x200b);
    const r = cmp([["Mã", "Giá"], ["Nhà Hoà", 1], ["HD-7", 2]], [["Mã", "Giá"], ["Nhà Hoà".normalize("NFD"), 1], ["HD-7" + zw, 2]]);
    const l = of(r, "loose_match");
    assert.strictEqual(l.length, 2, JSON.stringify(l));
    assert.ok(/Unicode/.test(l[0].message) && /ký tự ẩn/.test(l[1].message), JSON.stringify(l));
  });
  it("#12 dòng có số liệu mà ô mã trống hoặc #N/A", () => {
    const r = cmp([["Mã", "Tiền"], ["K1", 10], ["", 20], ["#N/A", 30], ["K2", 5]], [["Mã", "Tiền"], ["K1", 10], ["K2", 5]]);
    const n = of(r, "no_key");
    assert.strictEqual(n.length, 1);
    assert.strictEqual(n[0].count, 2);
    assert.strictEqual(n[0].cellA, "A3");
  });
  it("#13 mỗi loại liệt kê tối đa 15 điểm, loại ít không bị che", () => {
    const a: Grid = [["Mã", "Tên"], ...Array.from({ length: 40 }, (_, i) => [`K${i + 1}`, `n${i}`])];
    const r = cmp(a, [["Mã", "Tên"], ["Z1", "x"]]);
    assert.strictEqual(of(r, "only_a").length, PER_KIND);
    assert.strictEqual(of(r, "only_b").length, 1);
    assert.strictEqual(r.counts.only_a, 40);
    assert.strictEqual(r.hidden, 40 - PER_KIND);
  });
  it("#14 ngày / phần trăm dạng chữ là cùng giá trị khác kiểu; trống với 0 là như nhau; nêu chữ hiển thị", () => {
    const serial = dateTextToSerial("05/03/2026")!;
    const a: Grid = [["Mã", "Ngày ký", "Tỷ lệ", "Phí"], ["K1", serial, 0.05, 0]];
    const ta: Grid = [["Mã", "Ngày ký", "Tỷ lệ", "Phí"], ["K1", "05/03/2026", "5%", "0"]];
    const b: Grid = [["Mã", "Ngày ký", "Tỷ lệ", "Phí"], ["K1", "05/03/2026", "5%", ""]];
    const r = compareRanges({ a: side(a, "HD!A1", 0, 0, ta), b: side(b, "TT!A1") });
    const t = of(r, "type_diff");
    assert.deepStrictEqual(t.map((i) => i.cellA), ["B2", "C2"]);
    assert.ok(/B2 “05\/03\/2026”/.test(t[0].message), t[0].message);
    assert.deepStrictEqual(of(r, "diff"), []);
  });
});
