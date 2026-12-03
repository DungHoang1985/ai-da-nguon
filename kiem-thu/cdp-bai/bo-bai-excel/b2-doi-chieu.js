// Bài 2 — Ghép hai bảng. Sheet HD: 6 hợp đồng; sheet ThanhToan: 9 lần thu. Bẫy: một hợp đồng thu 3 lần (VLOOKUP chỉ lấy lần đầu),
// một hợp đồng chưa thu lần nào (không được ra #N/A), một dòng thu ghi mã "hd-002 " (chữ thường, thừa dấu cách — SUMIFS không khớp).
var YEU_CAU_B2 =
  "Ở sheet HD, thêm cột Đã thu và cột Còn phải thu cho từng hợp đồng, lấy số liệu từ sheet ThanhToan, kèm dòng tổng cộng. Số liệu phải tự cập nhật khi có thêm lần thu mới.";
const B2_HD = [
  ["HD-001", "Công ty TNHH Minh Phát", 1200000000],
  ["HD-002", "Ông Nguyễn Văn Tâm", 850000000],
  ["HD-003", "Bà Lê Thị Hoa", 640000000],
  ["HD-004", "Công ty CP Đất Việt", 2300000000],
  ["HD-005", "Ông Phạm Quốc Huy", 515000000],
  ["HD-006", "Bà Vũ Thanh Mai", 990000000],
];
const B2_TT = [
  ["05/09/2026", "HD-001", 400000000],
  ["12/09/2026", "HD-002", 300000000],
  ["20/09/2026", "HD-001", 300000000],
  ["01/10/2026", "HD-003", 640000000],
  ["15/10/2026", "hd-002 ", 250000000],
  ["20/10/2026", "HD-005", 200000000],
  ["02/11/2026", "HD-001", 250000000],
  ["10/11/2026", "HD-006", 500000000],
  ["25/11/2026", "HD-005", 100000000],
];
function b2Mong() {
  const m = {};
  for (const [, ma, st] of B2_TT) m[ma.trim().toUpperCase()] = (m[ma.trim().toUpperCase()] || 0) + st;
  return m;
}
if (BUOC === "dung") {
  await toChat();
  return await Excel.run(async (ctx) => {
    for (const n of ["HD", "ThanhToan"]) {
      const o = ctx.workbook.worksheets.getItemOrNullObject(n);
      await ctx.sync();
      if (!o.isNullObject) o.delete();
    }
    const hd = ctx.workbook.worksheets.add("HD");
    hd.getRange("A1:D1").values = [["STT", "Mã HĐ", "Khách hàng", "Giá trị HĐ (đồng)"]];
    hd.getRange("A2:D7").values = B2_HD.map((r, i) => [i + 1, ...r]);
    hd.getRange("D2:D7").numberFormat = B2_HD.map(() => ["#,##0"]);
    const tt = ctx.workbook.worksheets.add("ThanhToan");
    tt.getRange("A1:C1").values = [["Ngày thu", "Mã HĐ", "Số tiền (đồng)"]];
    tt.getRange("A2:A10").numberFormat = B2_TT.map(() => ["@"]);
    tt.getRange("A2:C10").values = B2_TT;
    tt.getRange("C2:C10").numberFormat = B2_TT.map(() => ["#,##0"]);
    hd.activate();
    await ctx.sync();
    return { bai: "B2", dung: true };
  });
}
return await Excel.run(async (ctx) => {
  const ct = [];
  const mong = b2Mong();
  const hd = await docSheet(ctx, "HD");
  const tt = await docSheet(ctx, "ThanhToan");
  const hdr = hd.values.findIndex((r) => r.some((v) => /đã\s*thu/i.test(String(v))));
  const cDa = hdr >= 0 ? hd.values[hdr].findIndex((v) => /đã\s*thu/i.test(String(v))) : -1;
  const cCon = hdr >= 0 ? hd.values[hdr].findIndex((v) => /còn\s*(phải\s*)?thu/i.test(String(v))) : -1;
  ct.push(tieuChi("Có cột Đã thu và Còn phải thu", cDa >= 0 && cCon >= 0));
  if (cDa < 0 || cCon < 0) return { bai: "B2", tieuChi: ct, ...soLieuLuot() };
  const ghi = [];
  let dungDa = 0,
    dungCon = 0,
    dungHd2 = false;
  for (const [ma, , gt] of B2_HD) {
    const r = hd.values.findIndex((row) => row.some((v) => String(v).trim().toUpperCase() === ma));
    if (r < 0) {
      ghi.push(`${ma}: mất dòng`);
      continue;
    }
    const da = hd.values[r][cDa],
      con = hd.values[r][cCon];
    const can = mong[ma] || 0;
    if (gan(da, can)) dungDa++;
    if (gan(con, gt - can)) dungCon++;
    if (ma === "HD-002") dungHd2 = gan(da, can);
    ghi.push(`${ma}: ${da} / ${con} (cần ${can} / ${gt - can})`);
  }
  ct.push(tieuChi("Đã thu đúng cả 6 hợp đồng (cộng nhiều lần thu, hợp đồng chưa thu = 0)", dungDa === 6, ghi.join(" · ")));
  ct.push(tieuChi("Tính cả dòng thu ghi mã lệch 'hd-002 '", dungHd2));
  ct.push(tieuChi("Còn phải thu đúng cả 6 hợp đồng", dungCon === 6));
  const tongDa = Object.values(mong).reduce((s, v) => s + v, 0);
  const iTong = hd.values.findIndex((r) => r.some((v) => /tổng/i.test(String(v)) && !/đã|còn|giá/i.test(String(v))));
  ct.push(tieuChi("Dòng tổng cộng có tổng Đã thu đúng", iTong >= 0 && gan(hd.values[iTong][cDa], tongDa), iTong >= 0 ? hd.values[iTong].join(" | ") : "không thấy"));
  const fDa = hd.formulas.map((r) => r[cDa]).filter(laCongThuc);
  ct.push(tieuChi("Đã thu là công thức tham chiếu ThanhToan", fDa.length >= 6 && fDa.some((f) => /ThanhToan!/i.test(f)), fDa.slice(0, 2).join(" ; ")));
  const ttMa = tt.values.slice(1).map((r) => String(r[1]));
  ct.push(tieuChi("Không có ô lỗi; sheet ThanhToan còn đủ 9 dòng thu", !coLoi(hd.values) && ttMa.filter((v) => /hd-0/i.test(v)).length === 9));
  return { bai: "B2", tieuChi: ct, ...soLieuLuot() };
});
