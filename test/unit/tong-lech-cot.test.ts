import * as assert from "assert";
import { misalignedTotals } from "../../src/core/totalcheck";

// Chạy thật bộ bài Excel 3/12/2026 (bài ghép bảng, 4/5 lượt): dòng tổng ghi lệch một cột sang phải.
describe("Dòng tổng lệch cột (excel_write_range báo note_total)", () => {
  it("Ca gốc: ghi E8:G8 = TỔNG, =SUM(E2:E7), =SUM(F2:F7) → bắt cả hai ô", () => {
    const r = misalignedTotals([["TỔNG", "=SUM(E2:E7)", "=SUM(F2:F7)"]], 7, 4);
    assert.strictEqual(r.length, 2, r.join("\n"));
    assert.match(r[0], /^F8 =SUM\(E2:E7\) cộng cột E nhưng nằm ở cột F/);
  });
  it("Ghi đúng cột: D8:F8 = TỔNG, =SUM(E2:E7), =SUM(F2:F7) → không báo", () => {
    assert.deepStrictEqual(misalignedTotals([["TỔNG", "=SUM(E2:E7)", "=SUM(F2:F7)"]], 7, 3), []);
  });
  it("Không báo nhầm: tổng ngang, tham chiếu sheet khác, vùng nhiều cột, ô ở xa phía dưới", () => {
    assert.deepStrictEqual(misalignedTotals([["=SUM(B2:B2)"]], 1, 4), []); // cùng hàng (r2 không nhỏ hơn)
    assert.deepStrictEqual(misalignedTotals([["=SUM(B2:D2)"]], 1, 4), []); // nhiều cột
    assert.deepStrictEqual(misalignedTotals([["=SUM(GD!E2:E13)"]], 13, 5), []); // sheet khác: không khớp mẫu
    assert.deepStrictEqual(misalignedTotals([["=SUM(E2:E7)"]], 20, 5), []); // ô cách xa vùng (không phải dòng tổng ngay dưới)
  });
  it("SUBTOTAL(109, …) và $ tuyệt đối cũng bắt", () => {
    assert.strictEqual(misalignedTotals([["=SUBTOTAL(109,$C$2:$C$9)"]], 9, 3).length, 1);
  });
});
