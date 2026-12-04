/** Đối chiếu hai bảng Excel (src/core/rangecompare.ts) — lỗi cài sẵn phải bắt (dữ liệu bài đo B2), bảng khớp không được báo. */
import * as assert from "assert";
import { CompareKind, compareBrief, compareRanges } from "../../src/core/rangecompare";

type Grid = any[][];
const side = (values: Grid, name: string, row = 0, col = 0) => ({ values, name, origin: { row, col } });
const cmp = (a: Grid, b: Grid, extra: { keyA?: number; keyB?: number; hasHeaders?: boolean } = {}) => compareRanges({ a: side(a, "HD!A1"), b: side(b, "TT!A1"), ...extra });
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
    assert.deepStrictEqual([r.keyA, r.keyB], [0, 1]);
  });
  it("mã viết khác 'hd-002 ' — VLOOKUP/SUMIFS không khớp", () => {
    const i = of(r, "loose_match");
    assert.strictEqual(i.length, 1, JSON.stringify(i));
    assert.ok(i[0].cellA === "A3" && i[0].cellB === "B6", JSON.stringify(i[0]));
  });
  it("hợp đồng chưa thu lần nào / lần thu của mã không có hợp đồng", () => {
    assert.deepStrictEqual(of(r, "only_a").map((i) => i.key), ["HD-004"]);
    assert.deepStrictEqual(of(r, "only_b").map((i) => i.key), ["HD-009"]);
  });
  it("một hợp đồng nhiều lần thu: báo nhiều dòng (VLOOKUP chỉ lấy dòng đầu)", () => {
    const m = of(r, "multi").map((i) => i.key);
    assert.ok(m.includes("HD-001") && m.includes("HD-002"), JSON.stringify(m));
  });
  it("hai bảng khác cột (không cột chung ngoài mã) thì không so từng ô", () => {
    assert.deepStrictEqual(of(r, "diff"), []);
    assert.ok(/mã viết khác/.test(compareBrief(r.counts)));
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
    assert.strictEqual(compareBrief(r.counts), "hai bảng khớp nhau");
    assert.strictEqual(r.matched, 3);
  });
  it("bảng không tiêu đề: so theo vị trí từ cột khóa; dòng tổng bị bỏ", () => {
    const a: Grid = [["X1", 10, "a"], ["X2", 20, "b"], ["", "Tổng cộng", 30]];
    const b: Grid = [["X1", 10, "a"], ["X2", 21, "b"]];
    const r = cmp(a, b, { hasHeaders: false });
    assert.deepStrictEqual(r.issues.map((i) => [i.kind, i.cellA, i.cellB]), [["diff", "B2", "B2"]]);
  });
  it("CCCD lưu dạng số ở một bảng, dạng chữ ở bảng kia: khớp lỏng; số 0 đầu không bị coi là cùng mã", () => {
    const a: Grid = [["Số CCCD", "Tên"], ["123456789012", "A"], ["001085000001", "B"]];
    const b: Grid = [["Số CCCD", "Tên"], [123456789012, "A"], ["1085000001", "B"]];
    const r = cmp(a, b);
    assert.deepStrictEqual(of(r, "loose_match").map((i) => i.cellA), ["A2"]);
    assert.deepStrictEqual(of(r, "only_a").map((i) => i.key), ["001085000001"]);
  });
  it("địa chỉ ô theo vị trí vùng giữa sheet; cột khóa chỉ định", () => {
    const a: Grid = [["Tên", "Mã"], ["An", "K1"], ["Bình", "K2"]];
    const b: Grid = [["Tên", "Mã"], ["An", "K1"]];
    const r = compareRanges({ a: side(a, "S1!C5:D7", 4, 2), b: side(b, "S2!A1:B2"), keyA: 1, keyB: 1 });
    assert.deepStrictEqual(of(r, "only_a").map((i) => i.cellA), ["D7"]);
  });
});
