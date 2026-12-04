// Soát bảng Excel (excel_check_table, 4/12/2026) trên trang Tiện ích: dựng bảng bồi thường nhập lộn xộn (giống tien-ich-ds-dung.js:
// số tiền, ngày dạng chữ, dòng trùng, thừa dấu cách) cộng ba lỗi cài thêm (CCCD mất số 0, STT nhảy, tên viết khác kiểu bỏ dấu),
// chọn một ô, bấm "Soát lỗi nhập liệu của bảng", đọc kết quả hiện ra và kiểm sổ tính không đổi.
// Chạy trên sổ tính thử (aidn-thu-*.xlsx): node kiem-thu/cdp.mjs eval 9229 kiem-thu/cdp-lib.js kiem-thu/cdp-bai/soat-bang-tien-ich.js
const SHEET = "AIDN_Thu_SoatBang";
const ROWS = [
  ["1", "  nguyễn   văn  an ", "05/03/1980", "001080012345", "xóm Đồng Lụa ,  xã Tân Lập", "120,5", "150.000.000", "đã nhận tiền"],
  ["2", "TRẦN THỊ BÌNH", "12/11/1975", "025175004321", "xóm Gò Chè, xã Tân Lập", "98", "180.250.000", ""],
  ["3", "Lê Văn Hòa", "1/1/1968", "027068001234", "xóm Đồng Lụa, xã Tân Lập", "75,25", "95.000.000", ""],
  ["5", "hoàng thị thu hà", "23/07/1990", "001190007777", "xóm Bến Đá, xã Thượng Cửu", "210", "320.000.000", "chưa nhận"],
  ["6", "TRẦN THỊ BÌNH", "12/11/1975", "025175004321", "xóm Gò Chè, xã Tân Lập", "98", "180.250.000", ""],
  ["7", "Lê văn Hoà", "30/04/1985", "001085009999", "xóm Bến Đá, xã Thượng Cửu", "1.050", "2.500.000.000", ""],
];
const out = {};
await toChat();
const snap = () =>
  Excel.run(async (ctx) => {
    const r = ctx.workbook.worksheets.getItem(SHEET).getRange("A1:H12");
    r.load("formulas,numberFormat");
    await ctx.sync();
    return JSON.stringify([r.formulas, r.numberFormat]);
  });
await Excel.run(async (ctx) => {
  const old = ctx.workbook.worksheets.getItemOrNullObject(SHEET);
  await ctx.sync();
  if (!old.isNullObject) old.delete();
  const ws = ctx.workbook.worksheets.add(SHEET);
  ws.getRange("A1").values = [["DANH SÁCH HỘ GIA ĐÌNH ĐƯỢC BỒI THƯỜNG (dữ liệu giả định)"]];
  ws.getRange("A3:H3").values = [["STT", "Họ và tên", "Ngày sinh", "Số CCCD", "Địa chỉ", "Diện tích (m2)", "Số tiền bồi thường (đồng)", "Ghi chú"]];
  const data = ws.getRange("A4:H9");
  data.numberFormat = ROWS.map((r) => r.map(() => "@"));
  data.values = ROWS;
  // CCCD mất số 0: ô D7 nhập như số
  ws.getRange("D7").numberFormat = [["General"]];
  ws.getRange("D7").values = [[1190007777]];
  ws.getRange("A10:G10").values = [["", "Tổng cộng", "", "", "", "", ""]];
  ws.getRange("G10").formulas = [["=SUM(G4:G9)"]];
  ws.activate();
  ws.getRange("B5").select();
  await ctx.sync();
});
out.truoc = await snap();
btn(/Tiện ích/).click();
for (let i = 0; i < 40 && !btn(/Soát lỗi nhập liệu của bảng/); i++) await sleep(300);
btn(/Soát lỗi nhập liệu của bảng/).click();
for (let i = 0; i < 100 && !/Soát bảng:/.test(document.body.innerText); i++) await sleep(300);
const txt = document.body.innerText;
const i0 = txt.indexOf("Soát bảng:");
out.ketQua = txt.slice(i0, i0 + 2600);
out.coDu = {
  soDangChu: /số lưu dạng chữ/.test(out.ketQua),
  ngayDangChu: /ngày lưu dạng chữ/.test(out.ketQua),
  matSo0: /D7.*mã lưu dạng số|mã lưu dạng số.*D7/.test(out.ketQua),
  dongTrung: /dòng 8 trùng dòng 5/.test(out.ketQua),
  stt: /nhảy từ 3 lên 5/.test(out.ketQua),
  khoangTrang: /dấu cách/.test(out.ketQua),
  tenVietKhac: /Lê Văn Hòa.*Lê văn Hoà|Lê văn Hoà.*Lê Văn Hòa/.test(out.ketQua),
};
out.soTinhKhongDoi = (await snap()) === out.truoc;
delete out.truoc;
out.dat = Object.values(out.coDu).every(Boolean) && out.soTinhKhongDoi;
return out;
