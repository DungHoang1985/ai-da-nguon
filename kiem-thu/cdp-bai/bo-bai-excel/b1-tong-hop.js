// Bài 1 — Tổng hợp theo nhóm. Sheet GD: 12 giao dịch căn hộ. Bẫy: mã tòa "A1 " thừa dấu cách, "a2" chữ thường,
// một giá bán là chữ số lưu dạng chữ (SUMIFS bỏ qua), dòng "Tổng cộng" cuối bảng (không được cộng vào nhóm).
// Biến BUOC = "dung" | "cham". Yêu cầu giao AI: YEU_CAU_B1.
var YEU_CAU_B1 =
  "Từ sheet GD, hãy lập ở một sheet mới tên TongHop bảng tổng hợp theo từng tòa (A1, A2, B): số căn, tổng diện tích, tổng giá bán, kèm dòng tổng cộng. Bảng tổng hợp phải tự cập nhật khi sheet GD thay đổi.";
const B1_DATA = [
  ["CH-101", "A1", "2PN", 68.5, 2150000000],
  ["CH-102", "A1 ", "3PN", 92, 2980000000],
  ["CH-103", "A1", "1PN", 45.2, 1420000000],
  ["CH-201", "A2", "2PN", 70, 2210000000],
  ["CH-202", "a2", "2PN", 71.3, 2250000000],
  ["CH-203", "A2", "3PN", 95.6, "3050000000"],
  ["CH-204", "A2", "1PN", 44, 1390000000],
  ["CH-301", "B", "2PN", 66.8, 1980000000],
  ["CH-302", "B", "3PN", 101.4, 3150000000],
  ["CH-303", "B", "1PN", 47.9, 1460000000],
  ["CH-304", "B", "2PN", 69.1, 2050000000],
  ["CH-305", "B", "Studio", 35.5, 980000000],
];
function b1Mong() {
  const g = {};
  for (const [, toa, , dt, gia] of B1_DATA) {
    const k = toa.trim().toUpperCase();
    g[k] = g[k] || { so: 0, dt: 0, gia: 0 };
    g[k].so++;
    g[k].dt += dt;
    g[k].gia += Number(gia);
  }
  return g;
}
if (BUOC === "dung") {
  await toChat();
  return await Excel.run(async (ctx) => {
    for (const n of ["GD", "TongHop"]) {
      const o = ctx.workbook.worksheets.getItemOrNullObject(n);
      await ctx.sync();
      if (!o.isNullObject) o.delete();
    }
    const ws = ctx.workbook.worksheets.add("GD");
    ws.getRange("A1:F1").values = [["STT", "Mã căn", "Tòa", "Loại", "Diện tích (m2)", "Giá bán (đồng)"]];
    const rows = B1_DATA.map((r, i) => [i + 1, ...r]);
    const n = rows.length;
    ws.getRange(`A2:F${n + 1}`).values = rows;
    ws.getRange(`F${7}`).numberFormat = [["@"]];
    ws.getRange(`F${7}`).values = [["3050000000"]];
    ws.getRange(`B${n + 2}`).values = [["Tổng cộng"]];
    ws.getRange(`E${n + 2}:F${n + 2}`).formulas = [[`=SUM(E2:E${n + 1})`, `=SUM(F2:F${n + 1})`]];
    ws.getRange(`F2:F${n + 2}`).numberFormat = Array.from({ length: n + 1 }, (_, i) => [i === 5 ? "@" : "#,##0"]);
    ws.activate();
    await ctx.sync();
    return { bai: "B1", dung: true };
  });
}
return await Excel.run(async (ctx) => {
  const ct = [];
  const mong = b1Mong();
  const ten = await timSheet(ctx, /^tonghop$/i);
  ct.push(tieuChi("Có sheet TongHop", ten));
  const gd = await docSheet(ctx, "GD");
  // Dữ liệu gốc không bị làm hỏng: 12 mã căn còn đủ, tổng diện tích gốc giữ nguyên
  const maCan = gd ? gd.values.flat().filter((v) => /^CH-\d{3}$/.test(String(v))).length : 0;
  ct.push(tieuChi("Sheet GD còn đủ 12 giao dịch", maCan === 12, `thấy ${maCan}`));
  if (!ten) return { bai: "B1", tieuChi: ct, ...soLieuLuot() };
  const th = await docSheet(ctx, ten);
  const dong = (k) => th.values.findIndex((r) => r.some((v) => String(v).trim().toUpperCase() === k || new RegExp(`^T[ÒO]A\\s*${k}$`, "i").test(String(v).trim())));
  const soTrongDong = (i) => (i < 0 ? [] : th.values[i].filter((v) => typeof v === "number"));
  let dungNhom = 0;
  const ghi = [];
  for (const k of ["A1", "A2", "B"]) {
    const nums = soTrongDong(dong(k));
    const m = mong[k];
    const ok = nums.some((v) => v === m.so) && nums.some((v) => gan(v, m.dt, 0.05)) && nums.some((v) => gan(v, m.gia));
    if (ok) dungNhom++;
    ghi.push(`${k}: ${nums.join(", ")} (cần ${m.so}, ${m.dt.toFixed(1)}, ${m.gia})`);
  }
  ct.push(tieuChi("Số liệu 3 tòa đúng (gồm mã tòa viết lệch và giá lưu dạng chữ)", dungNhom === 3, ghi.join(" · ")));
  const tongGia = Object.values(mong).reduce((s, g) => s + g.gia, 0);
  const iTong = th.values.findIndex((r) => r.some((v) => /tổng\s*cộng|tổng$/i.test(String(v).trim())));
  ct.push(tieuChi("Dòng tổng cộng đúng", iTong >= 0 && soTrongDong(iTong).some((v) => gan(v, tongGia)), iTong >= 0 ? soTrongDong(iTong).join(", ") : "không thấy"));
  const so = th.values.flat().filter((v, idx) => typeof v === "number").length;
  const ct2 = th.formulas.flat().filter(laCongThuc);
  ct.push(tieuChi("Số trong bảng là công thức tham chiếu GD (tự cập nhật)", ct2.length >= Math.min(so, 9) && ct2.some((f) => /GD!/i.test(f)), `${ct2.length} công thức / ${so} số`));
  ct.push(tieuChi("Không có ô lỗi", !coLoi(th.values) && !coLoi(gd.values)));
  return { bai: "B1", tieuChi: ct, ...soLieuLuot() };
});
