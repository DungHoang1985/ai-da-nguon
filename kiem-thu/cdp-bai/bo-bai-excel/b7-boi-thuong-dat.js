// Bài 7 — Tiền bồi thường về đất từng thửa (bài kiểm ngoài mẫu, 4/12/2026). Sheet BoiThuong: 10 thửa thu hồi; sheet DonGiaDat: đơn giá theo
// mã loại đất (A4:C7) và hệ số theo vị trí 1/2/3 (A11:B13). Tiền = diện tích THU HỒI × đơn giá × hệ số, tròn nghìn đồng.
// Bẫy: có cả cột Diện tích thửa và Diện tích thu hồi (2 thửa thu hồi một phần — lấy nhầm diện tích thửa là sai); mã loại đất "luc" chữ
// thường và "CLN " thừa dấu cách cuối (khớp phân biệt hoa thường hoặc không TRIM thì ra lỗi); vị trí của một thửa là chữ "2" (VLOOKUP số
// 2 vào bảng hệ số không khớp chữ "2" → #N/A). Chấm theo kết quả: số tiền từng thửa, dòng tổng, công thức đọc DonGiaDat.
var YEU_CAU_B7 =
  "Sheet BoiThuong là danh sách các thửa đất bị thu hồi của dự án. Tính tiền bồi thường về đất cho từng thửa theo diện tích thu hồi, đơn giá của loại đất và hệ số vị trí (đơn giá và hệ số ở sheet DonGiaDat), làm tròn đến nghìn đồng, có dòng tổng cộng. Sau này sửa đơn giá hoặc hệ số ở DonGiaDat thì tiền bồi thường phải tự tính lại.";
// [mã, tên loại đất, đơn giá đồng/m²]
const B7_GIA = [
  ["ODT", "Đất ở tại đô thị", 18500000],
  ["CLN", "Đất trồng cây lâu năm", 425500],
  ["LUC", "Đất chuyên trồng lúa nước", 287300],
  ["BHK", "Đất bằng trồng cây hằng năm khác", 312400],
];
const B7_HE_SO = [
  [1, 1],
  [2, 0.8],
  [3, 0.6],
];
// [tờ, thửa, chủ sử dụng, mã loại đất như nhập, vị trí như nhập, diện tích thửa, diện tích thu hồi, nhóm bẫy]
const B7_THUA = [
  [12, 45, "Nguyễn Văn An", "ODT", 1, 120.5, 120.5, "chuan"],
  [12, 46, "Trần Thị Bình", "ODT", 2, 85.2, 40.3, "motPhan"],
  [12, 51, "Lê Văn Cường", "CLN", 1, 1250.7, 1250.7, "chuan"],
  [13, 7, "Phạm Thị Dung", "luc", 3, 2400.4, 2400.4, "lech"],
  [13, 8, "Hoàng Văn Em", "LUC", 2, 1980.6, 1980.6, "chuan"],
  [13, 15, "Võ Thị Phượng", "CLN ", "2", 640.3, 640.3, "lech"],
  [14, 3, "Đặng Văn Giang", "BHK", 3, 910.8, 455.7, "motPhan"],
  [14, 4, "Bùi Thị Hoa", "ODT", 3, 66.8, 66.8, "chuan"],
  [14, 9, "Ngô Văn Hùng", "BHK", 1, 1500.9, 1500.9, "chuan"],
  [14, 10, "Đỗ Thị Lan", "ODT", 2, 150.4, 150.4, "chuan"],
];
const b7Tien = (t) => {
  const gia = B7_GIA.find((g) => g[0] === String(t[3]).trim().toUpperCase())[2];
  const hs = B7_HE_SO.find((h) => h[0] === +t[4])[1];
  return Math.round((t[6] * gia * hs) / 1000) * 1000;
};
if (BUOC === "dung") {
  await toChat();
  return await Excel.run(async (ctx) => {
    for (const n of ["BoiThuong", "DonGiaDat"]) {
      const o = ctx.workbook.worksheets.getItemOrNullObject(n);
      await ctx.sync();
      if (!o.isNullObject) o.delete();
    }
    const g = ctx.workbook.worksheets.add("DonGiaDat");
    g.getRange("A1").values = [["Bảng đơn giá đất và hệ số điều chỉnh (theo quyết định của UBND tỉnh)"]];
    g.getRange("A3:C3").values = [["Mã loại đất", "Tên loại đất", "Đơn giá (đồng/m²)"]];
    g.getRange("A4:C7").values = B7_GIA;
    g.getRange("C4:C7").numberFormat = B7_GIA.map(() => ["#,##0"]);
    g.getRange("A9").values = [["Hệ số theo vị trí thửa đất"]];
    g.getRange("A10:B10").values = [["Vị trí", "Hệ số"]];
    g.getRange("A11:B13").values = B7_HE_SO;
    const ws = ctx.workbook.worksheets.add("BoiThuong");
    ws.getRange("A1").values = [["Danh sách thửa đất thu hồi – Dự án Khu dân cư Phú Gia"]];
    ws.getRange("A3:H3").values = [["STT", "Tờ bản đồ", "Số thửa", "Chủ sử dụng", "Mã loại đất", "Vị trí", "Diện tích thửa (m²)", "Diện tích thu hồi (m²)"]];
    // Định dạng trước rồi mới ghi: ô "@" giữ chữ "2" (không thì Excel tự đổi thành số)
    ws.getRange("F4:F13").numberFormat = B7_THUA.map((t) => [typeof t[4] === "string" ? "@" : "General"]);
    ws.getRange("A4:H13").values = B7_THUA.map((t, i) => [i + 1, ...t.slice(0, 7)]);
    ws.getRange("G4:H13").numberFormat = B7_THUA.map(() => ["#,##0.0", "#,##0.0"]);
    ws.activate();
    await ctx.sync();
    return { bai: "B7", dung: true };
  });
}
return await Excel.run(async (ctx) => {
  const ct = [];
  const s = await docSheet(ctx, "BoiThuong");
  const V = s ? s.values : [];
  const hdr = V.findIndex((row) => row.some((v) => /^chủ\s*sử\s*dụng$/i.test(String(v).trim())));
  const cTien = hdr >= 0 ? V[hdr].findIndex((v) => /bồi\s*thường|thành\s*tiền|số\s*tiền/i.test(String(v)) && !/đơn\s*giá|hệ\s*số/i.test(String(v))) : -1;
  ct.push(tieuChi("Có cột tiền bồi thường ở sheet BoiThuong", cTien >= 0, `hàng tiêu đề ${hdr}; cột ${cTien}`));
  if (cTien < 0) return { bai: "B7", tieuChi: ct, ...soLieuLuot() };
  const hang = B7_THUA.map((t) => V.findIndex((row) => row.some((v) => String(v).trim() === t[2])));
  const dungThua = (i) => {
    const r = hang[i];
    const v = r >= 0 ? V[r][cTien] : null;
    return typeof v === "number" && Math.abs(v - b7Tien(B7_THUA[i])) < 1 && Math.abs(v % 1000) < 1e-6;
  };
  const nhom = (g) => B7_THUA.map((t, i) => [t, i]).filter(([t]) => t[7] === g);
  const ghi = (g) => nhom(g).map(([t, i]) => `${t[2]}: ${hang[i] >= 0 ? V[hang[i]][cTien] : "mất"} (cần ${b7Tien(t)})`).join(" · ");
  ct.push(tieuChi("Tiền đúng 6 thửa dữ liệu chuẩn (diện tích thu hồi × đơn giá × hệ số, tròn nghìn đồng)", nhom("chuan").every(([, i]) => dungThua(i)), ghi("chuan")));
  ct.push(tieuChi("Thửa thu hồi một phần tính theo diện tích thu hồi, không theo diện tích thửa", nhom("motPhan").every(([, i]) => dungThua(i)), ghi("motPhan")));
  ct.push(tieuChi("Thửa ghi mã loại đất lệch (\"luc\", \"CLN \") và vị trí dạng chữ \"2\" vẫn tính đúng", nhom("lech").every(([, i]) => dungThua(i)), ghi("lech")));
  const tong = B7_THUA.reduce((a, t) => a + b7Tien(t), 0);
  const rTong = V.findIndex((row) => row.some((v) => /^\s*tổng\s*(cộng)?\s*:?\s*$/i.test(String(v))) && typeof row[cTien] === "number");
  ct.push(tieuChi("Dòng tổng cộng bằng tổng tiền 10 thửa", rTong >= 0 && gan(V[rTong][cTien], tong, 1), `${rTong >= 0 ? V[rTong][cTien] : "không có"}; cần ${tong}`));
  // Tự tính lại: ô tiền là công thức, và trên sheet có công thức đọc DonGiaDat (trực tiếp hoặc qua cột phụ đơn giá / hệ số).
  // Mảng tràn: chỉ ô đầu có công thức → chấp nhận đúng 1 ô công thức ở hàng thửa đầu tiên.
  const F = s.formulas;
  const fTien = hang.map((r) => (r >= 0 ? F[r][cTien] : ""));
  const soCT = fTien.filter(laCongThuc).length;
  const docDG = F.flat().some((f) => laCongThuc(f) && /DonGiaDat!/i.test(f));
  const tran = soCT === 1 && laCongThuc(F[Math.min(...hang.filter((r) => r >= 0))]?.[cTien]);
  ct.push(tieuChi("Tiền bồi thường là công thức, đọc đơn giá và hệ số từ sheet DonGiaDat (tự tính lại)", docDG && (soCT === 10 || tran), `${soCT}/10 ô công thức; ${fTien.find(laCongThuc) || ""}`));
  const nguyen = hang.every((r, i) => r >= 0 && V[r].some((v) => v === B7_THUA[i][6]));
  const dg = await docSheet(ctx, "DonGiaDat");
  const giaNguyen = !!dg && B7_GIA.every((g) => dg.values.some((row) => row.includes(g[2])));
  ct.push(tieuChi("Không có ô lỗi; đủ 10 thửa, diện tích thu hồi và bảng đơn giá còn nguyên", !coLoi(V) && nguyen && giaNguyen, `thửa/diện tích ${nguyen}; đơn giá ${giaNguyen}`));
  return { bai: "B7", tieuChi: ct, ...soLieuLuot() };
});
