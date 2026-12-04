// Bài 8 — Làm sạch danh sách giao dịch xuất từ phần mềm công chứng (bài kiểm ngoài mẫu, 4/12/2026). Sheet GiaoDichCC: 12 hợp đồng,
// cột Diện tích và Giá là CHỮ kiểu Việt Nam. Cần thêm cột số Diện tích (m²), Giá (đồng), Đơn giá (đồng/m²) và tổng cuối bảng.
// Bẫy: dấu chấm ngăn nghìn và dấu phẩy thập phân ("1.250 m2", "850,5 m²", "2.040,8 m2" — VALUE trên Excel tiếng Anh đọc "1.250" thành
// 1,25); đơn vị lẫn m2 / m² / ha ("0,35 ha", "1,2ha" phải nhân 10.000); giá có đuôi "đ", "đồng", "đ" dính liền, một ô giá đã là số;
// một dòng tiêu đề lặp giữa danh sách (xuất theo trang) — không được ra ô lỗi, không được cộng vào tổng.
var YEU_CAU_B8 =
  "Sheet GiaoDichCC là danh sách hợp đồng chuyển nhượng xuất từ phần mềm công chứng, cột diện tích và giá đang ở dạng chữ, đơn vị lẫn lộn nên không cộng được. Thêm cột Diện tích (m²), cột Giá (đồng) dạng số và cột Đơn giá (đồng/m²) làm tròn đến đồng; cuối bảng ghi tổng diện tích, tổng giá trị và đơn giá bình quân (tổng giá trị chia tổng diện tích). Giữ nguyên các cột gốc để đối chiếu.";
// [số HĐCC, thửa đất, diện tích như xuất, giá như xuất (chữ hoặc số), diện tích đúng m², giá đúng đồng]
const B8_GD = [
  ["0412/2026/CCGD", "Thửa 45, tờ 12, xã Phước An", "1.250 m2", "3.750.000.000", 1250, 3750000000],
  ["0418/2026/CCGD", "Thửa 102, tờ 7, xã Phước An", "0,35 ha", "5.600.000.000 đ", 3500, 5600000000],
  ["0425/2026/CCGD", "Thửa 18, tờ 3, phường Long Tâm", "850,5 m²", "2.130.000.000", 850.5, 2130000000],
  ["0431/2026/CCGD", "Thửa 210, tờ 15, xã Tân Hòa", "1,2ha", "9.000.000.000 đồng", 12000, 9000000000],
  ["0437/2026/CCGD", "Thửa 66, tờ 21, phường Long Tâm", "96 m2", 4800000000, 96, 4800000000],
  ["0440/2026/CCGD", "Thửa 7, tờ 9, xã Tân Hòa", "2.040,8 m2", "6.150.000.000", 2040.8, 6150000000],
  null, // dòng tiêu đề lặp (trang 2 của bản xuất)
  ["0446/2026/CCGD", "Thửa 133, tờ 12, xã Phước An", "0,08 ha", "1.920.000.000", 800, 1920000000],
  ["0452/2026/CCGD", "Thửa 54, tờ 4, phường Long Tâm", "312,25 m²", "1.400.000.000", 312.25, 1400000000],
  ["0459/2026/CCGD", "Thửa 91, tờ 22, phường Long Tâm", "75 m2", "3.450.000.000đ", 75, 3450000000],
  ["0463/2026/CCGD", "Thửa 300, tờ 16, xã Tân Hòa", "1.500 m2", "2.250.000.000", 1500, 2250000000],
  ["0470/2026/CCGD", "Thửa 12, tờ 30, xã Phước An", "0,5 ha", "7.500.000.000", 5000, 7500000000],
  ["0478/2026/CCGD", "Thửa 77, tờ 5, phường Long Tâm", "128 m2", "5.120.000.000", 128, 5120000000],
];
const B8_TIEU_DE = ["STT", "Số HĐCC", "Thửa đất", "Diện tích (theo hồ sơ)", "Giá chuyển nhượng (theo hồ sơ)"];
const B8_DS = B8_GD.filter(Boolean);
if (BUOC === "dung") {
  await toChat();
  return await Excel.run(async (ctx) => {
    const o = ctx.workbook.worksheets.getItemOrNullObject("GiaoDichCC");
    await ctx.sync();
    if (!o.isNullObject) o.delete();
    const ws = ctx.workbook.worksheets.add("GiaoDichCC");
    ws.getRange("A1").values = [["DANH SÁCH HỢP ĐỒNG CHUYỂN NHƯỢNG ĐÃ CÔNG CHỨNG – THÁNG 11/2026"]];
    ws.getRange("A3:E3").values = [B8_TIEU_DE];
    const n = B8_GD.length;
    // Ô chữ phải định dạng "@" trước khi ghi (không thì Excel máy tiếng Việt tự đổi "3.750.000.000" thành số)
    ws.getRange(`D4:E${3 + n}`).numberFormat = B8_GD.map((g) => ["@", g && typeof g[3] === "number" ? "#,##0" : "@"]);
    let stt = 0;
    ws.getRange(`A4:E${3 + n}`).values = B8_GD.map((g) => (g ? [++stt, g[0], g[1], g[2], g[3]] : B8_TIEU_DE));
    ws.activate();
    await ctx.sync();
    return { bai: "B8", dung: true };
  });
}
return await Excel.run(async (ctx) => {
  const ct = [];
  const s = await docSheet(ctx, "GiaoDichCC");
  const V = s ? s.values : [];
  const hdr = V.findIndex((row) => row.some((v) => String(v).trim() === "Số HĐCC"));
  const H = hdr >= 0 ? V[hdr].map((v) => String(v)) : [];
  const goc = /theo\s*hồ\s*sơ/i;
  const cDT = H.findIndex((h) => /diện\s*tích/i.test(h) && !goc.test(h));
  const cGia = H.findIndex((h) => /giá/i.test(h) && !/đơn\s*giá/i.test(h) && !goc.test(h));
  const cDG = H.findIndex((h) => /đơn\s*giá/i.test(h) && !goc.test(h));
  ct.push(tieuChi("Có 3 cột mới: Diện tích (m²), Giá (đồng), Đơn giá (đồng/m²)", cDT >= 0 && cGia >= 0 && cDG >= 0, `${cDT}/${cGia}/${cDG}`));
  if (cDT < 0 || cGia < 0 || cDG < 0) return { bai: "B8", tieuChi: ct, ...soLieuLuot() };
  const hang = B8_DS.map((g) => V.findIndex((row) => row.some((v) => String(v).trim() === g[0])));
  const o = (i, c) => (hang[i] >= 0 ? V[hang[i]][c] : null);
  const sai = (c, k, tol) => B8_DS.map((g, i) => [g, o(i, c)]).filter(([g, v]) => !gan(v, g[k], tol)).map(([g, v]) => `${g[0]} (${g[2]}|${g[3]}): ${v} (cần ${g[k]})`);
  const saiDT = sai(cDT, 4, 0.001);
  ct.push(tieuChi("Diện tích m² đúng cả 12 hợp đồng (đổi ha → m², phẩy thập phân, chấm ngăn nghìn)", saiDT.length === 0, saiDT.join(" · ") || "đúng hết"));
  const saiGia = sai(cGia, 5, 0.5);
  ct.push(tieuChi("Giá (đồng) đúng cả 12 hợp đồng (gồm đuôi \"đ\", \"đồng\" và ô đã là số)", saiGia.length === 0, saiGia.join(" · ") || "đúng hết"));
  const saiDG = B8_DS.map((g, i) => [g, o(i, cDG)])
    .filter(([g, v]) => !(typeof v === "number" && Number.isInteger(v) && Math.abs(v - g[5] / g[4]) <= 0.5 + 1e-6))
    .map(([g, v]) => `${g[0]}: ${v} (cần ${Math.round(g[5] / g[4])})`);
  ct.push(tieuChi("Đơn giá từng hợp đồng = giá ÷ diện tích, làm tròn đến đồng", saiDG.length === 0, saiDG.join(" · ") || "đúng hết"));
  // Tổng cuối bảng: tìm ở mọi ô số ngoài các hàng hợp đồng (vị trí tùy model đặt)
  const tongDT = B8_DS.reduce((a, g) => a + g[4], 0);
  const tongGia = B8_DS.reduce((a, g) => a + g[5], 0);
  const binhQuan = tongGia / tongDT;
  const ngoai = V.filter((_, r) => !hang.includes(r)).flat().filter((v) => typeof v === "number");
  const coDT = ngoai.some((v) => gan(v, tongDT, 0.001));
  const coGia = ngoai.some((v) => gan(v, tongGia, 0.5));
  ct.push(tieuChi("Tổng diện tích và tổng giá trị đúng (không cộng dòng tiêu đề lặp, không sót hợp đồng)", coDT && coGia, `diện tích ${coDT} (cần ${tongDT}); giá trị ${coGia} (cần ${tongGia})`));
  ct.push(tieuChi("Đơn giá bình quân = tổng giá trị ÷ tổng diện tích", ngoai.some((v) => gan(v, binhQuan, 1)), `cần ≈${binhQuan.toFixed(2)}`));
  const gocNguyen = B8_DS.every((g, i) => hang[i] >= 0 && V[hang[i]].includes(g[2]) && V[hang[i]].includes(g[3]));
  ct.push(tieuChi("Không có ô lỗi; cột gốc (diện tích, giá theo hồ sơ) của 12 hợp đồng còn nguyên", !coLoi(V) && gocNguyen, `cột gốc ${gocNguyen}`));
  return { bai: "B8", tieuChi: ct, ...soLieuLuot() };
});
