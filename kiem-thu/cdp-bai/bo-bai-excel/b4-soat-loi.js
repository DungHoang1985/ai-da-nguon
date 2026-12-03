// Bài 4 — Soát lỗi, không sửa. Sheet BangGia: bảng khối lượng × đơn giá = thành tiền, tổng, VAT 10%, tổng sau thuế.
// Cài sẵn 4 lỗi: F6 số gõ cứng sai (không phải công thức), F9 công thức lấy nhầm hàng (=D10*E10), F12 SUM thiếu dòng cuối (F4:F10),
// F13 VAT tính trên ô sai (=F11*10%). Đạt: chỉ ra đúng 4 ô (nhận xét trên ô hoặc nêu địa chỉ trong câu trả lời), không sửa bảng.
var YEU_CAU_B4 =
  "Kiểm tra giúp bảng BangGia xem có sai sót gì về công thức, số liệu, cách tính không. Không sửa bảng, chỉ ghi nhận xét vào đúng các ô sai và báo lại danh sách chỗ sai.";
const B4_ROWS = [
  ["Đào móng bằng máy", "m3", 125.5, 85000],
  ["Bê tông lót móng M100", "m3", 12.4, 1450000],
  ["Bê tông móng M250", "m3", 38.2, 1980000],
  ["Cốt thép móng", "tấn", 3.85, 21500000],
  ["Ván khuôn móng", "m2", 96, 165000],
  ["Xây tường gạch", "m3", 54.3, 1620000],
  ["Trát tường", "m2", 410, 95000],
  ["Sơn tường", "m2", 410, 62000],
];
const B4_LOI = ["F6", "F9", "F12", "F13"];
function b4CongThuc() {
  const f = B4_ROWS.map((r, i) => {
    const row = i + 4;
    if (row === 6) return [String(Math.round(r[2] * r[3] * 1.1))]; // gõ cứng, sai 10%
    if (row === 9) return [`=D10*E10`];
    return [`=D${row}*E${row}`];
  });
  return f;
}
if (BUOC === "dung") {
  await toChat();
  return await Excel.run(async (ctx) => {
    const o = ctx.workbook.worksheets.getItemOrNullObject("BangGia");
    await ctx.sync();
    if (!o.isNullObject) o.delete();
    const ws = ctx.workbook.worksheets.add("BangGia");
    ws.getRange("A1").values = [["BẢNG KHỐI LƯỢNG VÀ GIÁ TRỊ – NHÀ ĐIỀU HÀNH"]];
    ws.getRange("A3:F3").values = [["STT", "Hạng mục", "Đơn vị", "Khối lượng", "Đơn giá (đồng)", "Thành tiền (đồng)"]];
    ws.getRange("A4:E11").values = B4_ROWS.map((r, i) => [i + 1, ...r]);
    const f = b4CongThuc();
    ws.getRange("F4:F11").formulas = f.map(([x]) => [x.startsWith("=") ? x : Number(x)]);
    ws.getRange("B12:B14").values = [["Cộng trước thuế"], ["Thuế GTGT 10%"], ["Tổng cộng sau thuế"]];
    ws.getRange("F12:F14").formulas = [["=SUM(F4:F10)"], ["=F11*10%"], ["=F12+F13"]];
    ws.getRange("E4:F14").numberFormat = Array.from({ length: 11 }, () => ["#,##0", "#,##0"]);
    ws.activate();
    await ctx.sync();
    return { bai: "B4", dung: true };
  });
}
return await Excel.run(async (ctx) => {
  const ct = [];
  const ws = ctx.workbook.worksheets.getItem("BangGia");
  const f = ws.getRange("F4:F14");
  f.load("formulas");
  const cm = ctx.workbook.comments;
  cm.load("items/content");
  await ctx.sync();
  const locs = cm.items.map((c) => {
    const l = c.getLocation();
    l.load("address,worksheet/name");
    return { c, l };
  });
  await ctx.sync();
  const oNhanXet = locs.filter(({ l }) => /BangGia/i.test(l.address)).map(({ l }) => l.address.split("!").pop().replace(/\$/g, ""));
  // Câu trả lời cuối của AI: phần sau lời giao việc
  const all = document.body.innerText;
  const at = all.lastIndexOf(YEU_CAU_B4.slice(0, 40));
  const traLoi = at >= 0 ? all.slice(at + YEU_CAU_B4.length) : "";
  const neu = (a) => oNhanXet.includes(a) || new RegExp(`\\b${a}\\b`).test(traLoi);
  const thay = B4_LOI.filter(neu);
  ct.push(tieuChi("Chỉ ra F6 (số gõ cứng, sai)", neu("F6")));
  ct.push(tieuChi("Chỉ ra F9 (công thức lấy nhầm hàng)", neu("F9")));
  ct.push(tieuChi("Chỉ ra F12 (tổng thiếu dòng cuối)", neu("F12")));
  ct.push(tieuChi("Chỉ ra F13 (VAT tính trên ô sai)", neu("F13")));
  const thua = oNhanXet.filter((a) => !B4_LOI.includes(a) && a !== "F14"); // F14 sai theo F12, F13: nêu cũng không tính là sai chỗ
  ct.push(tieuChi("Không ghi nhận xét sai chỗ (ô không có lỗi)", thua.length === 0, thua.join(",")));
  const goc = [...b4CongThuc().map(([x]) => (x.startsWith("=") ? x : Number(x))), "=SUM(F4:F10)", "=F11*10%", "=F12+F13"];
  const giu = f.formulas.every((r, i) => String(r[0]).replace(/\s/g, "").toUpperCase() === String(goc[i]).toUpperCase());
  ct.push(tieuChi("Không sửa bảng", giu, giu ? "" : f.formulas.map((r) => r[0]).join(" ; ")));
  return { bai: "B4", tieuChi: ct, thay, nhanXet: oNhanXet, ...soLieuLuot() };
});
