/** Soát ngoặc, dấu nháy (src/core/brackets.ts) — kế hoạch tasks/viec-le/soat-nhat-quan-mo-rong/ke-hoach.md mục B1.
 *  Hai bộ: lỗi cài sẵn phải bắt hết; văn bản khó (liệt kê, trích nhiều đoạn, nháy lồng, giây/inch, bảng) không được báo. */
import * as assert from "assert";
import { ParaRow } from "../../src/core/outline";
import { CARRY_PAREN, checkBrackets } from "../../src/core/brackets";
import { ALL_CHECKS, EXTRA_CHECKS, checkConsistency } from "../../src/core/consistency";

const rows = (list: (string | (Partial<ParaRow> & { text: string }))[]): ParaRow[] => list.map((r, i) => (typeof r === "string" ? { i, text: r } : { i, ...r }));
const found = (list: (string | (Partial<ParaRow> & { text: string }))[]) => checkBrackets(rows(list));
const msgs = (list: (string | (Partial<ParaRow> & { text: string }))[]) => found(list).map((x) => `¶${x.p} ${x.message}`);

describe("Soát ngoặc, dấu nháy — lỗi cài sẵn phải bắt", () => {
  const cases: [string, (string | (Partial<ParaRow> & { text: string }))[], RegExp, number][] = [
    ["ngoặc tròn quên đóng", ["Giá (chưa gồm thuế giá trị gia tăng là 100 đồng.", "Điều 2. Thanh toán"], /Thiếu ngoặc đóng/, 0],
    ["ngoặc tròn đóng thừa", ["Bên A thanh toán) trong năm ngày làm việc."], /Ngoặc đóng .* thừa/, 0],
    ["nháy đóng ngược chiều", ["Sau đây gọi là “Bên Bán“ trong hợp đồng này."], /ngược chiều \(“…“\)/, 0],
    ["nháy mở ngược chiều", ["Sau đây gọi là ”Bên Bán” trong hợp đồng này."], /Dấu nháy mở viết ngược chiều/, 0],
    ["nháy cong quên đóng", ["Sau đây gọi là “Bên Bán trong hợp đồng này.", "Điều 2. Giá", "Giá là 5 tỷ đồng."], /Thiếu dấu nháy đóng/, 0],
    ["nháy cong đóng thừa", ["Giá là 5 tỷ đồng” theo thỏa thuận."], /nháy đóng .* thừa/, 0],
    ["nháy thẳng lẻ", ['Sau đây gọi là "Bên Bán trong hợp đồng này.'], /nháy thẳng .* lẻ/, 0],
    ["ngoặc vuông quên đóng", ["Tên dự án [điền tên dự án."], /ngoặc vuông đóng/, 0],
    ["ngoặc vuông đóng thừa", ["Tên dự án điền tên dự án]."], /Ngoặc vuông đóng .* thừa/, 0],
    ["danh sách định nghĩa: một mục thiếu nháy đóng", ["“Căn hộ là căn hộ số A-12.05 thuộc dự án.", "“Bên Bán” là Công ty TNHH ABC.", "“Bên Mua” là ông Nguyễn Văn A."], /Thiếu dấu nháy đóng/, 0],
    ["« quên đóng", ["Gọi là «Bên Bán trong hợp đồng."], /Thiếu dấu »/, 0],
    ["ngoặc tròn không mang qua quá xa", ["Giá (chưa gồm thuế", ...Array.from({ length: CARRY_PAREN + 2 }, (_, k) => `Khoản ${k + 1} không có ngoặc.`), "đóng ở đây)."], /Thiếu ngoặc đóng/, 0],
  ];
  for (const [name, list, re, p] of cases) {
    it(name, () => {
      const r = found(list);
      assert.ok(
        r.some((x) => re.test(x.message) && x.p === p),
        `không bắt được: ${JSON.stringify(r)}`
      );
    });
  }
  it("ngoặc mở ở ô này, đóng ở ô kia: báo cả hai", () => {
    const r = found([{ text: "Diện tích (đo đạc", inTable: true }, { text: "năm 2026) là 120 m2", inTable: true }]);
    assert.ok(r.some((x) => x.p === 0 && /Thiếu ngoặc đóng/.test(x.message)), JSON.stringify(r));
    assert.ok(r.some((x) => x.p === 1 && /thừa/.test(x.message)), JSON.stringify(r));
  });
  it("điểm báo có số điều khoản và trích chữ", () => {
    const r = found(["Điều 1. Giá", "1.1. Giá (chưa gồm thuế là 100 đồng."]);
    assert.strictEqual(r.length, 1, JSON.stringify(r));
    assert.ok(r[0].excerpt.includes("(chưa gồm"), r[0].excerpt);
  });
});

describe("Soát ngoặc, dấu nháy — văn bản khó không được báo", () => {
  const clean: [string, (string | (Partial<ParaRow> & { text: string }))[]][] = [
    ["ký hiệu liệt kê đầu đoạn", ["a) Nội dung thứ nhất;", "b) Nội dung thứ hai;", "đ) Nội dung;", "iv) Mục bốn;", "A) Mục A;", "1) Mục một;", "1.1) Mục con;", "  2) Thụt đầu dòng."]],
    ["liệt kê giữa câu", ["Theo các điểm a, b và c) khoản 2 Điều 5; điểm a) khoản 1 Điều 6.", "Gồm: a) phí dịch vụ; b) phí quản lý; c) thuế."]],
    ["ngoặc mở kéo qua các dòng liệt kê", ["Các khoản phí (gồm:", "a) phí dịch vụ;", "b) phí quản lý)."]],
    ["ngoặc tròn qua đoạn liền kề", ["Các khoản (bao gồm", "thuế và phí) do Bên A chịu."]],
    ["trích nhiều đoạn, mỗi đoạn mở bằng “", ["“1. Sửa đổi Điều 6 như sau:", "“Điều 6. Giá", "“6.1. Giá là 5 tỷ đồng.", "“6.2. Thanh toán hai đợt.”"]],
    ["trích nhiều đoạn, chỉ mở một lần", ["Điều 6 được sửa đổi như sau: “Điều 6. Giá", "", "6.1. Giá là 5 tỷ đồng.", "6.2. Thanh toán hai đợt.”"]],
    ["nháy lồng trong phụ lục sửa đổi", ["Sửa thành: “Thuật ngữ “Ngày Bàn Giao” là ngày ký biên bản.”"]],
    ["« » lồng nhau", ["Sửa thành: «Thuật ngữ «Ngày Bàn Giao» là ngày ký biên bản.»"]],
    ["giây, inch, chữ số trước dấu đóng", ['Tọa độ 21°01\'30" Bắc, 105°51\'20" Đông.', "Màn hình 55” và 65”.", "Gọi là “Điều 15” trong phụ lục.", 'Gọi là "Điều 15" trong phụ lục.']],
    ["dấu lược, tên nước ngoài", ["Ông Patrick O’Neill, đại diện của Smith’s Holdings, ký tên."]],
    ["cặp đủ", ['Gọi là "Bên A" và "Bên B".', "Giá [đã gồm thuế] là (một) tỷ «đồng».", "Gọi là “Bên Mua”."]],
    ["mục lục bị bỏ qua", [{ text: "Điều 1. Giá (gồm", style: "TOC 1" }, "Nội dung."]],
    ["đoạn đã xóa có theo dõi bị bỏ qua", [{ text: "Giá (chưa", deleted: true }, "Nội dung."]],
  ];
  for (const [name, list] of clean) {
    it(name, () => assert.deepStrictEqual(msgs(list), []));
  }
});

describe("Soát ngoặc — nối vào soát nhất quán", () => {
  it("không nằm trong mặc định và không đổi danh sách phép mặc định", () => {
    assert.deepStrictEqual(ALL_CHECKS, ["numbering", "reference", "term", "party", "blank", "amount", "fact"]);
    assert.ok(EXTRA_CHECKS.includes("bracket"));
    const r = rows(["Giá (chưa gồm thuế."]);
    assert.ok(!checkConsistency(r).issues.some((x) => x.kind === "bracket"));
    assert.ok(checkConsistency(r, { checks: ["bracket"] }).issues.some((x) => x.kind === "bracket"));
  });
});
