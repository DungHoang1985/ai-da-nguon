/** Tiện ích chữ không AI (2/12/2026): phần thuần của excelText.ts (soát mã #13 — Excel tự đổi kiểu dữ liệu khi ghi lại chữ) */
import * as assert from "assert";
import { mayReinterpret } from "../../src/office/excelText";

describe("Tiện ích chữ — chữ Excel có thể tự đổi kiểu khi ghi vào ô", () => {
  it("Số, %, tiền âm trong ngoặc, giờ, ngày, đúng/sai, tên tháng tiếng Anh, công thức → giữ là chữ", () => {
    for (const s of ["001", "12%", "12 %", "(100)", "1:30", "05/03/2026", "1.500.000", "TRUE", "false", "Jan 5", "5-Jan", "=A1", "+84 912", "-5", "@x"]) {
      assert.strictEqual(mayReinterpret(s), true, s);
    }
  });
  it("Chữ thường có chữ cái → không cần đặt định dạng chữ", () => {
    for (const s of ["Nguyễn Văn An", "Hợp đồng", "Công ty A", "Điều 5", "ngày 5 tháng 3", "Truest"]) {
      assert.strictEqual(mayReinterpret(s), false, s);
    }
  });
});
