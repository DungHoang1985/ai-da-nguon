/** Kiểu viết số chiếm đa số (src/core/numstyle.ts) — kế hoạch tasks/viec-le/soat-nhat-quan-mo-rong/ke-hoach.md mục A. */
import * as assert from "assert";
import { ParaRow } from "../../src/core/outline";
import { applyStyleFixes, checkNumberStyle, convertNumber, paragraphLanguage, scanNumbers, sepStyle, valueOf } from "../../src/core/numstyle";
import { checkConsistency } from "../../src/core/consistency";

type In = string | (Partial<ParaRow> & { text: string });
const rows = (list: In[]): ParaRow[] => list.map((r, i) => (typeof r === "string" ? { i, text: r } : { i, ...r }));
const run = (list: In[]) => checkNumberStyle(rows(list));
/** Năm đoạn tiếng Việt viết kiểu Việt (đủ phiếu) */
const VN5 = [
  "Giá chuyển nhượng là 1.250.000.000 đồng đã gồm thuế.",
  "Bên mua đặt cọc 250.000.000 đồng khi ký hợp đồng này.",
  "Đợt hai thanh toán 500.000.000 đồng trong vòng ba mươi ngày.",
  "Diện tích sử dụng là 75,5 m2 theo bản vẽ được duyệt.",
  "Phí bảo trì bằng 2% giá bán, tương đương 25.000.000 đồng.",
  "Phí quản lý là 15.000 đồng mỗi mét vuông mỗi tháng.",
];

describe("Kiểu số — nhận diện", () => {
  it("phân loại", () => {
    assert.strictEqual(sepStyle("1.000.000", false), "vn");
    assert.strictEqual(sepStyle("1,000,000", false), "en");
    assert.strictEqual(sepStyle("1.234,5", false), "vn");
    assert.strictEqual(sepStyle("1,234.5", false), "en");
    assert.strictEqual(sepStyle("1 000 000", false), "space");
    assert.strictEqual(sepStyle("1,500", true), null);
    assert.strictEqual(sepStyle("1.500", true), null);
    assert.strictEqual(sepStyle("12,75", true), "vn");
    assert.strictEqual(sepStyle("12,75", false), undefined, "thập phân không đơn vị: không bỏ phiếu");
    assert.strictEqual(sepStyle("1.234,567.8", true), undefined, "lẫn dấu: không đụng");
    assert.strictEqual(sepStyle("5 100", true), undefined, "một nhóm khoảng trắng: có thể là hai số");
  });
  it("đổi kiểu giữ giá trị", () => {
    assert.strictEqual(convertNumber("1,250,000.5", "vn"), "1.250.000,5");
    assert.strictEqual(convertNumber("1.250.000", "en"), "1,250,000");
    assert.strictEqual(convertNumber("1 250 000", "vn"), "1.250.000");
    assert.strictEqual(convertNumber("12.75", "vn"), "12,75");
    assert.strictEqual(convertNumber("1.234,567.8", "vn"), null);
    assert.strictEqual(valueOf("1.250.000,5", "vn"), 1250000.5);
  });
  it("ngôn ngữ đoạn", () => {
    assert.strictEqual(paragraphLanguage("Giá chuyển nhượng là một tỷ đồng."), "vi");
    assert.strictEqual(paragraphLanguage("The purchase price is one billion dong."), "en");
    assert.strictEqual(paragraphLanguage("1.250.000"), "");
  });
});

describe("Kiểu số — số được bảo vệ không bỏ phiếu, không bị sửa", () => {
  const protectedTexts = [
    "Số CCCD 001.085.012.345 do Cục Cảnh sát cấp.",
    "Tài khoản số 123.456.789.012 tại ngân hàng.",
    "Thửa đất số 1.234, tờ bản đồ số 12.",
    "Mã số thuế 0101.234.567-001.",
    "Bản đồ tỷ lệ 1:500 và 1:2.000.",
    "Điện thoại 0912.345.678, hotline 1900.123.456.",
    "Địa chỉ số 12/3/45 đường Láng.",
    "Theo Điều 1.234 và khoản 2.345 phụ lục.",
    "Tọa độ X = 2.345.678,123 Y = 567.890,456.",
    "Truy cập https://ex.com/1,234,567 hoặc a1,234,567@ex.com.",
  ];
  for (const t of protectedTexts) {
    it(t, () => {
      const sep = scanNumbers(t).filter((h) => h.axis === "sep" && h.style);
      assert.deepStrictEqual(sep, [], JSON.stringify(sep));
    });
  }
  it("văn bản kiểu Anh không sửa định danh nằm giữa", () => {
    const r = run([
      "The price is 1,250,000 VND per unit.",
      "The deposit is 250,000 VND upon signing.",
      "The second payment is 500,000 VND within thirty days.",
      "The maintenance fee is 25,000 VND per square metre.",
      "The management fee is 15,000 VND per month.",
      "Tài khoản số 123.456.789.012 tại ngân hàng Vietcombank chi nhánh Hà Nội.",
      "Số CCCD 001.085.012.345 do Cục Cảnh sát cấp cho ông Nguyễn Văn A.",
    ]);
    assert.deepStrictEqual(r.fixes, []);
  });
});

describe("Kiểu số — lệch đa số phải báo", () => {
  it("một chỗ viết kiểu Anh giữa văn bản kiểu Việt: báo và sửa được", () => {
    const list = [...VN5, "Tiền phạt chậm thanh toán là 10,000,000 đồng mỗi lần."];
    const r = run(list);
    assert.strictEqual(r.issues.length, 1, JSON.stringify(r.issues));
    assert.ok(/1,000,000\.5 \(phẩy ngăn nghìn\): ¶6/.test(r.issues[0].message), r.issues[0].message);
    assert.deepStrictEqual(r.fixes, [{ p: 6, at: list[6].indexOf("10,000,000"), len: 10, from: "10,000,000", to: "10.000.000" }]);
    assert.strictEqual(applyStyleFixes(list[6], r.fixes), "Tiền phạt chậm thanh toán là 10.000.000 đồng mỗi lần.");
  });
  it("không có đơn vị: chỉ báo, không sửa", () => {
    const r = run([...VN5, "Tổng cộng 10,000,000 theo bảng kê."]);
    assert.strictEqual(r.issues.length, 1);
    assert.ok(/Không có chỗ nào đủ chắc/.test(r.issues[0].message), r.issues[0].message);
    assert.deepStrictEqual(r.fixes, []);
  });
  it("dấu % lệch đa số", () => {
    const r = run(["Lãi 5% năm.", "Phạt 8% giá trị.", "Thuế 10% giá bán.", "Phí 2% giá bán.", "Chiết khấu 3% giá bán.", "Hoa hồng 1,5 % giá bán."]);
    assert.ok(r.issues.some((x) => /12 % \(cách\)/.test(x.message)), JSON.stringify(r.issues));
    assert.ok(r.fixes.some((f) => f.to === "1,5%"), JSON.stringify(r.fixes));
  });
  it("“1,500 đồng” trong văn bản kiểu Việt: báo số dễ đọc nhầm, không sửa", () => {
    const r = run([...VN5, "Phí gửi xe là 1,500 đồng mỗi lượt."]);
    assert.ok(r.issues.some((x) => /dễ đọc nhầm/.test(x.message)), JSON.stringify(r.issues));
    assert.ok(!r.fixes.some((f) => f.p === 6));
  });
});

describe("Kiểu số — lỗi do tác tử soát mã tìm ra (4/12)", () => {
  it("% số nguyên đổi “2%” → “2 %” không làm hỏng cả lệnh", () => {
    const list = ["Lãi 1 % năm.", "Phạt 3 % giá trị.", "Thuế 10 % giá bán.", "Phí 4 % giá bán.", "Chiết khấu 5 % giá bán.", "Phí bảo trì bằng 2% giá bán."];
    const r = run(list);
    const mine = r.fixes.filter((f) => f.p === 5);
    assert.strictEqual(applyStyleFixes(list[5], mine), "Phí bảo trì bằng 2 % giá bán.");
  });
  it("tọa độ không bị đổi", () => {
    const r = run([...VN5, "Tọa độ mốc M1: 1188123.45 m; 598765.12 m.", "Điểm mốc 1188123.45 m và 598765.12 m."]);
    assert.ok(!r.fixes.some((f) => f.p >= 6), JSON.stringify(r.fixes));
  });
  it("câu tiếng Anh có địa chỉ tiếng Việt vẫn là tiếng Anh", () => {
    assert.strictEqual(paragraphLanguage("The Apartment has a total area of 75.5 m2 located at Phường Thảo Điền, Thành phố Thủ Đức."), "en");
    const r = run([...VN5, "The Price is 1,250,000,000 VND (Purchaser: Nguyễn Văn Hùng, Phường Bến Nghé, Quận 1)."]);
    assert.ok(!r.fixes.some((f) => f.p === 6), JSON.stringify(r.fixes));
  });
  it("ô bảng ít chữ không tự sửa", () => {
    const r = run([...VN5, { text: "250,000,000 VND", inTable: true }]);
    assert.ok(!r.fixes.some((f) => f.p === 6), JSON.stringify(r.fixes));
  });
  it("lệch cả dấu phân cách lẫn % ở cùng một số: gộp một chỗ sửa", () => {
    const list = [...VN5, "Lãi 5% năm.", "Phạt 8% giá trị.", "Thuế 10% giá bán.", "Phạt 1,234.5 % giá trị hợp đồng."];
    const r = run(list);
    const k = list.length - 1;
    assert.strictEqual(applyStyleFixes(list[k], r.fixes.filter((f) => f.p === k)), "Phạt 1.234,5% giá trị hợp đồng.");
  });
  it("số điện thoại +84 không bỏ phiếu", () => {
    assert.deepStrictEqual(scanNumbers("Liên hệ +84 903 123 456.").filter((h) => h.style), []);
  });
  it("chữ đã khác lúc soát thì không sửa", () => {
    assert.strictEqual(applyStyleFixes("Phạt 9,000,000 đồng.", [{ p: 0, at: 5, len: 9, from: "1,000,000", to: "1.000.000" }]), "Phạt 9,000,000 đồng.");
  });
});

describe("Kiểu số — không báo nhầm", () => {
  it("dưới 5 phiếu hoặc dưới 70%: không báo", () => {
    assert.deepStrictEqual(run(["Giá 1.000.000 đồng.", "Cọc 200,000,000 đồng."]).issues, []);
    assert.deepStrictEqual(run(["Giá 1.000.000 đồng.", "Giá 2.000.000 đồng.", "Giá 3.000.000 đồng.", "Giá 1,000,000 đồng.", "Giá 2,000,000 đồng."]).issues, []);
  });
  it("hợp đồng song ngữ: mỗi ngôn ngữ một nhóm, không báo chéo", () => {
    const en = [
      "The purchase price is 1,250,000,000 VND including tax.",
      "The deposit is 250,000,000 VND upon signing this contract.",
      "The second payment is 500,000,000 VND within thirty days.",
      "The maintenance fee equals 25,000,000 VND in total.",
      "The management fee is 15,000 VND per square metre monthly.",
    ];
    assert.deepStrictEqual(run([...VN5, ...en]).issues, []);
  });
  it("bảng dài kiểu Anh không lật đa số của lời văn", () => {
    const table = Array.from({ length: 40 }, (_, k) => ({ text: `${k + 1},000,000`, inTable: true }));
    const r = run([...VN5, "Tiền phạt là 30.000.000 đồng.", "Bồi thường 40.000.000 đồng.", ...table]);
    assert.ok(r.majority.some((m) => m.lang === "vi" && m.axis === "sep" && m.style === "vn"), JSON.stringify(r.majority));
  });
  it("số đề mục, năm, giờ, ngày có chấm", () => {
    assert.deepStrictEqual(run([...VN5, "5.3. Thanh toán năm 2026 lúc 10.30 ngày 05.3.2026 theo mục 1.1."]).issues, []);
  });
});

describe("Kiểu số — nối vào soát nhất quán", () => {
  it("chỉ chạy khi được nêu tên", () => {
    const r = rows([...VN5, "Tiền phạt là 10,000,000 đồng."]);
    assert.ok(!checkConsistency(r).issues.some((x) => x.kind === "style"));
    assert.ok(checkConsistency(r, { checks: ["style"] }).issues.some((x) => x.kind === "style"));
  });
});
