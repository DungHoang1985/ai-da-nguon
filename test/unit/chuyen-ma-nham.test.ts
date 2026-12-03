import * as assert from "assert";
import { legacyToUnicode, plainUnicodeVietnamese, resolveLegacyEncoding } from "../../src/core/vn/vnlegacy";

// Chạy thật 3/12/2026 (Cohere, bảng bồi thường): model gọi convert_legacy cho A3:H8 kèm encoding "tcvn3" → hàng tiêu đề Unicode
// "Ghi chú" thành "Ghi chỳ". Bảng mã người gọi nêu chỉ áp cho ô có dấu hiệu mã cũ.
describe("Chuyển mã TCVN3: không đổi nhầm chữ Unicode khi model nêu encoding cho cả vùng (3/12/2026)", () => {
  it("Ca gốc: 'Ghi chú' phông Unicode + encoding tcvn3 → không đổi", () => {
    assert.strictEqual(resolveLegacyEncoding("tcvn3", "Aptos Narrow", "Ghi chú"), null);
    // Ca cố ý sai: cách cũ (bảng mã nêu ra áp cho mọi ô) làm hỏng chữ
    assert.strictEqual(legacyToUnicode("Ghi chú", "tcvn3"), "Ghi chỳ");
  });
  it("Chữ Unicode thường gặp khác cũng giữ nguyên", () => {
    for (const s of ["STT", "Họ và tên", "Số CCCD", "Diện tích (m2)", "đã nhận tiền", "Một trăm năm mươi triệu đồng", "Ghi chú", "Tổng cộng"])
      assert.strictEqual(resolveLegacyEncoding("tcvn3", "Times New Roman", s), null, s);
  });
  it("Chữ TCVN3 thật vẫn đổi: theo phông cũ, theo đoán chữ, hoặc có ký hiệu mã cũ khi model nêu encoding", () => {
    assert.strictEqual(resolveLegacyEncoding(undefined, ".VnTime", "Ghi chó"), "tcvn3");
    assert.strictEqual(resolveLegacyEncoding("tcvn3", "Aptos Narrow", "xãm §ång Lôa, x· T©n LËp"), "tcvn3");
    assert.strictEqual(resolveLegacyEncoding("vni", ".VnTime", "abc"), "vni", "bảng mã nêu ra thắng phông khi ô có phông cũ");
    assert.strictEqual(resolveLegacyEncoding("tcvn3", "Calibri", "Lª V¨n C­êng"), "tcvn3");
    assert.strictEqual(plainUnicodeVietnamese("Lª V¨n C­êng"), false);
    assert.strictEqual(plainUnicodeVietnamese("Nguyễn Văn An, “Đường” – 120,5"), true);
  });
  it("Không nêu encoding, không phông cũ, chữ Unicode → không đổi", () => {
    assert.strictEqual(resolveLegacyEncoding(undefined, "Calibri", "Ghi chú"), null);
  });
});
