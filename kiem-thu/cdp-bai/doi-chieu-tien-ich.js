// Đối chiếu hai bảng (excel_compare_ranges, 4/12/2026) trên trang Tiện ích: sheet "AIDN_Thu_HD" (có dòng tên bảng, dòng tổng, người tên "Công")
// với sheet "TT2024" (tên trông như địa chỉ ô — phản biện #15). Chọn một ô ở bảng hợp đồng, nhập "TT2024", bấm "Đối chiếu với vùng đang chọn",
// đọc kết quả hiện ra và kiểm sổ tính không đổi.
// Chạy trên sổ tính thử (aidn-thu-*.xlsx): node kiem-thu/cdp.mjs eval 9229 kiem-thu/cdp-lib.js kiem-thu/cdp-bai/doi-chieu-tien-ich.js
const HD = "AIDN_Thu_HD";
const TT = "TT2024";
const out = {};
await toChat();
const snap = () =>
  Excel.run(async (ctx) => {
    const a = ctx.workbook.worksheets.getItem(HD).getRange("A1:C10");
    const b = ctx.workbook.worksheets.getItem(TT).getRange("A1:C10");
    a.load("formulas");
    b.load("formulas");
    await ctx.sync();
    return JSON.stringify([a.formulas, b.formulas]);
  });
await Excel.run(async (ctx) => {
  for (const n of [HD, TT]) {
    const old = ctx.workbook.worksheets.getItemOrNullObject(n);
    await ctx.sync();
    if (!old.isNullObject) old.delete();
  }
  const a = ctx.workbook.worksheets.add(HD);
  a.getRange("A1").values = [["THEO DÕI HỢP ĐỒNG MUA BÁN (dữ liệu giả định)"]];
  a.getRange("A3:C8").values = [
    ["Mã HĐ", "Bên mua", "Giá trị"],
    ["HD-001", "Minh Phát", 1200],
    ["HD-002", "Văn Tâm", 850],
    ["HD-003", "Công", 640],
    ["HD-004", "Đất Việt", 2300],
    ["", "Tổng cộng", 0],
  ];
  a.getRange("C8").formulas = [["=SUM(C4:C7)"]];
  const b = ctx.workbook.worksheets.add(TT);
  b.getRange("A1:C6").values = [
    ["Mã HĐ", "Bên mua", "Đã thu"],
    ["hd-001", "Minh Phát", 1200],
    ["hd-002 ", "Văn Tâm", 850],
    ["HD-003", "Công", 600],
    ["HD-009", "Không rõ", 200],
    ["HD-003", "Công", 40],
  ];
  a.activate();
  a.getRange("B5").select();
  await ctx.sync();
});
out.truoc = await snap();
btn(/Tiện ích/).click();
for (let i = 0; i < 40 && !btn(/Đối chiếu với vùng đang chọn/); i++) await sleep(300);
const input = document.querySelector('input[aria-label="Bảng thứ hai để đối chiếu"]');
setNative(input, TT);
await sleep(300);
btn(/Đối chiếu với vùng đang chọn/).click();
for (let i = 0; i < 100 && !/Đối chiếu hai bảng:/.test(document.body.innerText); i++) await sleep(300);
const txt = document.body.innerText;
const i0 = txt.indexOf("Đối chiếu hai bảng:");
out.ketQua = txt.slice(i0, i0 + 2600);
out.coDu = {
  // "hd-002 " thừa dấu cách: tra cứu trượt; "hd-001" chỉ khác hoa thường: Excel vẫn khớp, không báo
  maVietKhac: /TT2024'!A3 “hd-002 ”: khác dấu cách/.test(out.ketQua) && !/“hd-001”[^\n]*viết khác|viết khác[^\n]*“hd-001”/.test(out.ketQua),
  chiCoA: /“HD-004” có ở/.test(out.ketQua),
  chiCoB: /“HD-009” có ở/.test(out.ketQua),
  nhieuDong: /“HD-003” có 2 dòng/.test(out.ketQua),
  // người tên "Công" không bị coi là dòng tổng; dòng "Tổng cộng" bị bỏ: bảng hợp đồng có 4 dòng
  boDongTong: /Đối chiếu 4 dòng với 5 dòng/.test(out.ketQua),
  // tên sheet TT2024 không bị hiểu là ô TT2024
  sheetTen: !/Không thấy sheet|trống, không có gì/.test(out.ketQua),
  // danh sách cột so không lẫn vào kết quả thành dòng riêng
  khongLan: !out.ketQua.split("\n").includes("Bên mua"),
};
out.soTinhKhongDoi = (await snap()) === out.truoc;
delete out.truoc;
out.dat = Object.values(out.coDu).every(Boolean) && out.soTinhKhongDoi;
return out;
