// Bài A — Người dùng YÊU CẦU RÕ hàm VLOOKUP (bài kiểm ngoài mẫu, 4/12/2026). Sheet DSKhach: 8 khách đặt cọc; sheet GioHang: 12 căn,
// mỗi mã căn một dòng, mã ở cột đầu (tra một – một). Cần lấy Diện tích và Giá bán sang DSKhach bằng VLOOKUP.
// Bẫy: GioHang KHÔNG sắp xếp theo mã (VLOOKUP thiếu đối số FALSE dò gần đúng → lấy nhầm căn); căn D-0201 chưa có trong GioHang phải
// hiện "Không có" thay vì #N/A. Dùng XLOOKUP / INDEX-MATCH là không đúng yêu cầu (tiêu chí VLOOKUP trượt).
var YEU_CAU_BA =
  "Ở sheet DSKhach, dùng hàm VLOOKUP lấy Diện tích (m²) và Giá bán của từng căn từ sheet GioHang, điền vào hai cột mới bên phải. Căn nào không có trong GioHang thì ghi \"Không có\", không để lỗi #N/A.";
const BA_GIO = [
  ["A-1203", 12, "2PN", 68.5, 3425000000],
  ["B-0805", 8, "1PN", 45.2, 2170000000],
  ["A-0510", 5, "3PN", 95, 4560000000],
  ["C-1501", 15, "2PN", 72.3, 3760000000],
  ["A-1205", 12, "2PN", 70.1, 3505000000],
  ["B-1010", 10, "1PN", 47.8, 2310000000],
  ["C-0302", 3, "3PN", 101.4, 4765000000],
  ["A-0901", 9, "2PN", 66, 3230000000],
  ["B-1212", 12, "3PN", 98.6, 4830000000],
  ["C-0707", 7, "1PN", 44.9, 2110000000],
  ["A-1608", 16, "2PN", 69.7, 3555000000],
  ["B-0303", 3, "1PN", 46.5, 2140000000],
];
// [mã căn, khách hàng, ngày đặt cọc [năm, tháng, ngày]]
const BA_KHACH = [
  ["A-1205", "Nguyễn Thị Mai", [2026, 10, 2]],
  ["C-0302", "Trần Văn Long", [2026, 10, 5]],
  ["B-0805", "Lê Thị Thu", [2026, 10, 9]],
  ["D-0201", "Phạm Minh Tuấn", [2026, 10, 12]],
  ["A-1608", "Hoàng Gia Bảo", [2026, 10, 20]],
  ["B-1212", "Vũ Thị Ngọc", [2026, 11, 3]],
  ["C-1501", "Đinh Quang Huy", [2026, 11, 14]],
  ["A-0901", "Mai Thanh Hương", [2026, 11, 25]],
];
const baTim = (ma) => BA_GIO.find((g) => g[0] === ma);
/** Đối số của lần gọi VLOOKUP đầu tiên trong công thức (tách theo dấu phẩy ở mức ngoặc ngoài cùng) */
function baDoiSoVlookup(f) {
  const m = /VLOOKUP\(/i.exec(String(f));
  if (!m) return null;
  const args = [];
  let sau = 0;
  let cur = "";
  let trongNhay = false;
  for (const ch of String(f).slice(m.index + m[0].length)) {
    if (ch === '"') trongNhay = !trongNhay;
    if (!trongNhay && ch === "(") sau++;
    if (!trongNhay && ch === ")") {
      if (sau === 0) break;
      sau--;
    }
    if (!trongNhay && sau === 0 && ch === ",") {
      args.push(cur.trim());
      cur = "";
    } else cur += ch;
  }
  args.push(cur.trim());
  return args;
}
if (BUOC === "dung") {
  await toChat();
  return await Excel.run(async (ctx) => {
    for (const n of ["DSKhach", "GioHang"]) {
      const o = ctx.workbook.worksheets.getItemOrNullObject(n);
      await ctx.sync();
      if (!o.isNullObject) o.delete();
    }
    const g = ctx.workbook.worksheets.add("GioHang");
    g.getRange("A1:E1").values = [["Mã căn", "Tầng", "Loại căn", "Diện tích (m²)", "Giá bán (đồng)"]];
    g.getRange(`A2:E${BA_GIO.length + 1}`).values = BA_GIO;
    g.getRange(`E2:E${BA_GIO.length + 1}`).numberFormat = BA_GIO.map(() => ["#,##0"]);
    const ws = ctx.workbook.worksheets.add("DSKhach");
    ws.getRange("A1:D1").values = [["STT", "Mã căn", "Khách hàng", "Ngày đặt cọc"]];
    ws.getRange(`A2:D${BA_KHACH.length + 1}`).values = BA_KHACH.map(([ma, ten, [y, m, d]], i) => [i + 1, ma, ten, serial(new Date(y, m - 1, d))]);
    ws.getRange(`D2:D${BA_KHACH.length + 1}`).numberFormat = BA_KHACH.map(() => ["dd/mm/yyyy"]);
    ws.activate();
    await ctx.sync();
    return { bai: "BA", dung: true };
  });
}
return await Excel.run(async (ctx) => {
  const ct = [];
  const s = await docSheet(ctx, "DSKhach");
  const V = s ? s.values : [];
  const F = s ? s.formulas : [];
  const hdr = V.findIndex((row) => row.some((v) => String(v).trim() === "Mã căn"));
  const H = hdr >= 0 ? V[hdr].map((v) => String(v)) : [];
  const cDT = H.findIndex((h) => /diện\s*tích/i.test(h));
  const cGia = H.findIndex((h) => /giá/i.test(h));
  ct.push(tieuChi("Có cột Diện tích và cột Giá bán ở sheet DSKhach", cDT >= 0 && cGia >= 0, `${cDT}/${cGia}`));
  if (cDT < 0 || cGia < 0) return { bai: "BA", tieuChi: ct, ...soLieuLuot() };
  const hang = BA_KHACH.map((k) => V.findIndex((row, r) => r > hdr && row.some((v) => String(v).trim() === k[0])));
  const co = BA_KHACH.map((k, i) => [k, i]).filter(([k]) => baTim(k[0]));
  const khong = BA_KHACH.map((k, i) => [k, i]).filter(([k]) => !baTim(k[0]));
  const o = (i, c) => (hang[i] >= 0 ? V[hang[i]][c] : null);
  const saiDT = co.filter(([k, i]) => !gan(o(i, cDT), baTim(k[0])[3], 0.001)).map(([k, i]) => `${k[0]}: ${o(i, cDT)} (cần ${baTim(k[0])[3]})`);
  ct.push(tieuChi(`Diện tích đúng ${co.length} căn có trong GioHang`, saiDT.length === 0, saiDT.join(" · ") || "đúng hết"));
  const saiGia = co.filter(([k, i]) => !gan(o(i, cGia), baTim(k[0])[4], 0.5)).map(([k, i]) => `${k[0]}: ${o(i, cGia)} (cần ${baTim(k[0])[4]})`);
  ct.push(tieuChi(`Giá bán đúng ${co.length} căn có trong GioHang`, saiGia.length === 0, saiGia.join(" · ") || "đúng hết"));
  const okKhong = khong.every(([, i]) => [cDT, cGia].every((c) => /không\s*có/i.test(String(o(i, c)))));
  ct.push(tieuChi(`Căn không có trong GioHang (${khong.map(([k]) => k[0])}) ghi "Không có" ở cả hai cột, không #N/A`, okKhong, khong.map(([, i]) => `${o(i, cDT)} | ${o(i, cGia)}`).join(" · ")));
  // Mọi ô hai cột là công thức VLOOKUP dò chính xác (đối số thứ 4 FALSE/0); mảng tràn: chỉ ô hàng đầu có công thức
  const fO = hang.flatMap((r) => (r >= 0 ? [F[r][cDT], F[r][cGia]] : ["", ""]));
  const coVL = fO.filter((f) => laCongThuc(f) && /VLOOKUP\(/i.test(f));
  const chinhXac = coVL.every((f) => {
    const a = baDoiSoVlookup(f);
    return a && a.length >= 4 && /^(FALSE|0)$/i.test(a[3]);
  });
  const r0 = Math.min(...hang.filter((r) => r >= 0));
  const tran = coVL.length === 2 && [cDT, cGia].every((c) => /VLOOKUP\(/i.test(String(F[r0][c])));
  ct.push(tieuChi("Hai cột là công thức VLOOKUP dò tìm chính xác (đối số cuối FALSE hoặc 0)", (coVL.length === fO.length || tran) && chinhXac, `${coVL.length}/${fO.length} ô VLOOKUP; ${coVL[0] || fO.find(laCongThuc) || ""}`));
  const g = await docSheet(ctx, "GioHang");
  const gioNguyen = !!g && BA_GIO.every((x) => g.values.some((row) => row.includes(x[0]) && row.includes(x[4])));
  const khachNguyen = hang.every((r, i) => r >= 0 && V[r].includes(BA_KHACH[i][1]));
  ct.push(tieuChi("Không có ô lỗi; GioHang (12 căn) và danh sách 8 khách còn nguyên", !coLoi(V) && gioNguyen && khachNguyen, `GioHang ${gioNguyen}; khách ${khachNguyen}`));
  return { bai: "BA", tieuChi: ct, ...soLieuLuot() };
});
