// Dựng bảng "Danh sách hộ gia đình được bồi thường" (dữ liệu giả định) nhập LỘN XỘN trên sheet mới "DS_BT" để thử AI hoàn thiện
// bằng tiện ích chữ trong ô (2/12/2026). Lỗi cài sẵn: họ tên hoa thường lẫn lộn, thừa dấu cách; hai dòng gõ mã TCVN3 (.VnTime);
// ngày sinh và số tiền là chữ (dòng tổng = SUM ra 0); một hộ nhập trùng; tiêu đề chữ thường. Bẫy: số CCCD có số 0 đầu (ô chữ "@"),
// diện tích viết dấu phẩy thập phân — không được làm mất số 0, không được đổi sai.
// Chạy trên sổ tính thử (aidn-thu-*.xlsx). Chạy: node kiem-thu/cdp.mjs eval 9229 kiem-thu/cdp-lib.js kiem-thu/cdp-bai/tien-ich-ds-dung.js
const ROWS = [
  ["1", "  nguyễn   văn  an ", "05/03/1980", "001080012345", "xóm Đồng Lụa ,  xã Tân Lập", "120,5", "150.000.000", "đã nhận tiền"],
  ["2", "TRẦN THỊ BÌNH", "12/11/1975", "025175004321", "xóm Gò Chè, xã Tân Lập", "98", "180.250.000", ""],
  ["3", "Lª V¨n C­êng", "1/1/1968", "027068001234", "xãm §ång Lôa, x· T©n LËp", "75,25", "95.000.000", ""],
  ["4", "hoàng thị thu hà", "23/07/1990", "001190007777", "xóm Bến Đá, xã Thượng Cửu", "210", "320.000.000", "chưa nhận"],
  ["5", "TRẦN THỊ BÌNH", "12/11/1975", "025175004321", "xóm Gò Chè, xã Tân Lập", "98", "180.250.000", ""],
  ["6", "§Æng V¨n Hïng", "30/04/1985", "001085009999", "xóm Bến Đá, xã Thượng Cửu", "1.050", "2.500.000.000", ""],
];
await toChat();
return await Excel.run(async (ctx) => {
  const old = ctx.workbook.worksheets.getItemOrNullObject("DS_BT");
  await ctx.sync();
  if (!old.isNullObject) old.delete();
  const ws = ctx.workbook.worksheets.add("DS_BT");
  ws.getRange("A1").values = [["danh sách hộ gia đình được bồi thường  dự án đường giao thông liên xã tân lập - thượng cửu"]];
  ws.getRange("A3:H3").values = [["STT", "Họ và tên", "Ngày sinh", "Số CCCD", "Địa chỉ", "Diện tích (m2)", "Số tiền bồi thường (đồng)", "Ghi chú"]];
  const data = ws.getRange("A4:H9");
  data.numberFormat = ROWS.map((r) => r.map(() => "@")); // mọi ô nhập là chữ, như dán từ phần mềm khác
  data.values = ROWS;
  ws.getRange("B6").format.font.name = ".VnTime";
  ws.getRange("E6").format.font.name = ".VnTime";
  ws.getRange("B9").format.font.name = ".VnTime";
  ws.getRange("A10:G10").values = [["", "Tổng cộng", "", "", "", "", ""]];
  ws.getRange("G10").formulas = [["=SUM(G4:G9)"]];
  ws.activate();
  ws.getRange("A3").select();
  await ctx.sync();
  const g = ws.getRange("G10");
  g.load("values");
  await ctx.sync();
  return { sheet: "DS_BT", tongTruoc: g.values[0][0] };
});
