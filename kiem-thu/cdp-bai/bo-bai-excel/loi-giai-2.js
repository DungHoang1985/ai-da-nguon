// Lời giải mẫu đúng cho bài 5 và 6 (biến BAI = "b5" | "b6"), dùng để kiểm phần chấm: dựng → lời giải → chấm phải đạt hết;
// dựng → chấm (chưa làm gì) phải trượt. Ghép sau chung.js. Không dùng khi đo model. Hàm tiếng Anh, chạy được từ Excel 2016.
return await Excel.run(async (ctx) => {
  const wb = ctx.workbook;
  if (BAI === "b5") {
    const ws = wb.worksheets.getItem("LichTT");
    // Tỷ lệ: số thì dùng luôn; chữ ("17,5%", "27.5%") thì đổi phẩy thành chấm rồi NUMBERVALUE với dấu thập phân/nhóm ghi rõ (không phụ thuộc vùng)
    const tl = (r) => `IF(ISNUMBER($C${r}),$C${r},NUMBERVALUE(SUBSTITUTE(TRIM($C${r}),",","."),".",","))`;
    ws.getRange("F3:H3").values = [["Số tiền (đồng)", "Lũy kế đã thanh toán (đồng)", "Còn lại (đồng)"]];
    ws.getRange("F4:H9").formulas = [4, 5, 6, 7, 8, 9].map((r) => [
      r < 9 ? `=ROUND($C$1*${tl(r)},0)` : "=$C$1-SUM($F$4:F8)", // đợt cuối gánh phần lệch do làm tròn
      `=SUM($F$4:F${r})`,
      `=$C$1-G${r}`,
    ]);
    ws.getRange("B10").values = [["Tổng cộng"]];
    ws.getRange("F10").formulas = [["=SUM(F4:F9)"]];
    ws.getRange("F4:H10").numberFormat = Array.from({ length: 7 }, () => ["#,##0", "#,##0", "#,##0"]);
    // Ô hạn dạng chữ "05/03/2027" (ngày/tháng): đổi định dạng trước, rồi ghi ngày thật 5/3/2027
    const d6 = ws.getRange("D6");
    d6.numberFormat = [["dd/mm/yyyy"]];
    d6.values = [[serial(new Date(2027, 2, 5))]];
  } else if (BAI === "b6") {
    const o = wb.worksheets.getItemOrNullObject("ThongKe");
    await ctx.sync();
    if (!o.isNullObject) o.delete();
    const ws = wb.worksheets.add("ThongKe");
    const loai = ["Cấp GCN lần đầu", "Đăng ký biến động", "Tách thửa", "Chuyển mục đích SDĐ"];
    ws.getRange("A1:E1").values = [["Loại hồ sơ", "Đang xử lý", "Đã trả kết quả", "Bị trả lại", "Tổng"]];
    ws.getRange("A2:A5").values = loai.map((l) => [l]);
    // TRIM gom dấu cách thừa (cả giữa chữ); phép = không phân biệt hoa thường; vùng tới hàng 200 để thêm hồ sơ vẫn đếm
    const dem = (r, c) => `=SUMPRODUCT(--(TRIM(DanhMucHS!$C$2:$C$200)=TRIM($A${r})),--(TRIM(DanhMucHS!$D$2:$D$200)=TRIM(${c}$1)))`;
    ws.getRange("B2:E5").formulas = [2, 3, 4, 5].map((r) => [dem(r, "B"), dem(r, "C"), dem(r, "D"), `=SUM(B${r}:D${r})`]);
    ws.getRange("A6:E6").formulas = [["Tổng", "=SUM(B2:B5)", "=SUM(C2:C5)", "=SUM(D2:D5)", "=SUM(E2:E5)"]];
  }
  await ctx.sync();
  return { loiGiai: BAI };
});
