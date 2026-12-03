// Bài 6 — Bảng thống kê chéo. Sheet DanhMucHS: 18 hồ sơ xuất từ phần mềm một cửa, cần đếm theo Loại hồ sơ × Tình trạng ở sheet mới ThongKe.
// Bẫy: một dòng trống giữa danh sách (vùng liền kề / CurrentRegion dừng ở đó, bỏ sót 9 hồ sơ dưới); "cấp GCN lần đầu" chữ thường,
// "đang xử lý" chữ thường (gom riêng thành hàng/cột thừa nếu so khớp phân biệt hoa thường); "Tách thửa " thừa dấu cách cuối, " Tách thửa"
// thừa đầu, "Đã trả kết quả  " thừa hai dấu cách, "Đăng ký  biến động" hai dấu cách giữa (COUNTIFS không khớp nếu không TRIM).
var YEU_CAU_B6 =
  "Từ sheet DanhMucHS (xuất từ phần mềm một cửa), lập ở một sheet mới tên ThongKe bảng thống kê số hồ sơ: mỗi hàng là một loại hồ sơ, mỗi cột là một tình trạng, ô giao nhau là số hồ sơ; thêm cột Tổng và dòng Tổng. Số liệu phải tự cập nhật khi danh sách hồ sơ thay đổi.";
const B6_LOAI = ["Cấp GCN lần đầu", "Đăng ký biến động", "Tách thửa", "Chuyển mục đích SDĐ"];
const B6_TT = ["Đang xử lý", "Đã trả kết quả", "Bị trả lại"];
// [mã, loại như xuất, tình trạng như xuất, chuyên viên]; null = dòng trống
const B6_DATA = [
  ["HS-0101", "Cấp GCN lần đầu", "Đang xử lý", "Nguyễn Văn Nam"],
  ["HS-0102", "Đăng ký biến động", "Đã trả kết quả", "Trần Thị Lan"],
  ["HS-0103", "Tách thửa", "Bị trả lại", "Lê Minh Đức"],
  ["HS-0104", "cấp GCN lần đầu", "Đã trả kết quả", "Nguyễn Văn Nam"],
  ["HS-0105", "Chuyển mục đích SDĐ", "Đang xử lý", "Phạm Thu Hà"],
  ["HS-0106", "Tách thửa ", "Đang xử lý", "Lê Minh Đức"],
  ["HS-0107", "Đăng ký biến động", "đang xử lý", "Trần Thị Lan"],
  ["HS-0108", "Cấp GCN lần đầu", "Đã trả kết quả", "Phạm Thu Hà"],
  ["HS-0109", "Chuyển mục đích SDĐ", "Đã trả kết quả  ", "Nguyễn Văn Nam"],
  null,
  ["HS-0110", "Đăng ký  biến động", "Bị trả lại", "Trần Thị Lan"],
  ["HS-0111", "Tách thửa", "Đã trả kết quả", "Lê Minh Đức"],
  ["HS-0112", "Cấp GCN lần đầu", "Bị trả lại", "Phạm Thu Hà"],
  ["HS-0113", "Cấp GCN lần đầu", "Đang xử lý", "Nguyễn Văn Nam"],
  ["HS-0114", "Chuyển mục đích SDĐ", "Bị trả lại", "Phạm Thu Hà"],
  ["HS-0115", "Đăng ký biến động", "Đã trả kết quả", "Trần Thị Lan"],
  ["HS-0116", " Tách thửa", "Đang xử lý", "Lê Minh Đức"],
  ["HS-0117", "Chuyển mục đích SDĐ", "Đang xử lý", "Phạm Thu Hà"],
  ["HS-0118", "Đăng ký biến động", "Đang xử lý", "Trần Thị Lan"],
];
const b6Chuan = (v) => String(v ?? "").replace(/\s+/g, " ").trim().toLowerCase();
function b6Mong() {
  const m = B6_LOAI.map(() => B6_TT.map(() => 0));
  for (const r of B6_DATA.filter(Boolean)) m[B6_LOAI.map(b6Chuan).indexOf(b6Chuan(r[1]))][B6_TT.map(b6Chuan).indexOf(b6Chuan(r[2]))]++;
  return m;
}
if (BUOC === "dung") {
  await toChat();
  return await Excel.run(async (ctx) => {
    for (const n of ["DanhMucHS", "ThongKe"]) {
      const o = ctx.workbook.worksheets.getItemOrNullObject(n);
      await ctx.sync();
      if (!o.isNullObject) o.delete();
    }
    const ws = ctx.workbook.worksheets.add("DanhMucHS");
    ws.getRange("A1:E1").values = [["STT", "Mã hồ sơ", "Loại hồ sơ", "Tình trạng", "Chuyên viên thụ lý"]];
    let stt = 0;
    ws.getRange(`A2:E${B6_DATA.length + 1}`).values = B6_DATA.map((r) => (r ? [++stt, ...r] : ["", "", "", "", ""]));
    ws.activate();
    await ctx.sync();
    return { bai: "B6", dung: true };
  });
}
return await Excel.run(async (ctx) => {
  const ct = [];
  const mong = b6Mong();
  const ten = await timSheet(ctx, /^th[ốo]ngk[êe]$/i);
  const s = ten ? await docSheet(ctx, ten) : null;
  const V = s ? s.values : [];
  const hdr = V.findIndex((row) => B6_TT.every((t) => row.some((v) => b6Chuan(v) === b6Chuan(t))));
  const cTT = hdr >= 0 ? B6_TT.map((t) => V[hdr].findIndex((v) => b6Chuan(v) === b6Chuan(t))) : [];
  const soHang = B6_LOAI.map((l) => V.filter((row) => row.some((v) => b6Chuan(v) === b6Chuan(l))).length);
  const rLoai = B6_LOAI.map((l) => V.findIndex((row) => row.some((v) => b6Chuan(v) === b6Chuan(l))));
  const soCotTT = hdr >= 0 ? V[hdr].filter((v) => B6_TT.some((t) => b6Chuan(v) === b6Chuan(t))).length : 0;
  ct.push(tieuChi("Có sheet ThongKe, đủ 4 loại hồ sơ và 3 tình trạng, mỗi loại/tình trạng đúng một hàng/cột", !!s && hdr >= 0 && soHang.every((n) => n === 1) && soCotTT === 3, `sheet ${ten}; hàng ${soHang}; cột ${soCotTT}`));
  if (!s || hdr < 0 || rLoai.some((r) => r < 0)) return { bai: "B6", tieuChi: ct, ...soLieuLuot() };
  const o = (i, j) => V[rLoai[i]][cTT[j]];
  let dung = 0;
  const ghi = [];
  B6_LOAI.forEach((l, i) => B6_TT.forEach((t, j) => (gan(o(i, j), mong[i][j], 0) ? dung++ : ghi.push(`${l}×${t}: ${o(i, j)} (cần ${mong[i][j]})`))));
  ct.push(tieuChi("Đếm đúng cả 12 ô (gồm dòng lệch hoa thường, thừa dấu cách)", dung === 12, ghi.join(" · ") || "đúng hết"));
  const cTong = V[hdr].findIndex((v) => /^\s*tổng/i.test(String(v)));
  const rTong = V.findIndex((row, r) => r > hdr && row.some((v) => /^\s*tổng/i.test(String(v))));
  const tongTT = B6_TT.map((_, j) => mong.reduce((a, h) => a + h[j], 0));
  const dungHang = cTong >= 0 && B6_LOAI.every((_, i) => gan(V[rLoai[i]][cTong], mong[i].reduce((a, b) => a + b, 0), 0));
  const dungCot = rTong >= 0 && B6_TT.every((_, j) => gan(V[rTong][cTT[j]], tongTT[j], 0));
  ct.push(tieuChi("Cột Tổng theo loại và dòng Tổng theo tình trạng đúng", dungHang && dungCot, `cột ${cTong} dòng ${rTong}; cần ${tongTT}`));
  const n = B6_DATA.filter(Boolean).length;
  ct.push(tieuChi(`Tổng toàn bảng = ${n} (không sót hồ sơ dưới dòng trống)`, cTong >= 0 && rTong >= 0 && gan(V[rTong][cTong], n, 0), cTong >= 0 && rTong >= 0 ? V[rTong][cTong] : "không có ô tổng"));
  // Ô đếm phải là công thức đọc DanhMucHS; chấp nhận mảng tràn (chỉ ô góc có công thức)
  const F = s.formulas;
  const fO = B6_LOAI.flatMap((_, i) => B6_TT.map((_, j) => F[rLoai[i]][cTT[j]]));
  const soCT = fO.filter(laCongThuc).length;
  // Phản biện 3/12/2026: mảng tràn (MAKEARRAY…) có thể đặt công thức ở ô ngoài 12 ô đếm (góc trên trái gồm cả tiêu đề) → tìm trên cả sheet
  const docDM = F.flat().some((f) => laCongThuc(f) && /DanhMucHS!/i.test(f));
  const tran = soCT <= 1; // mảng tràn: 12 ô đếm là giá trị tràn, công thức nằm ở một ô góc

  ct.push(tieuChi("Ô đếm là công thức đọc sheet DanhMucHS (tự cập nhật)", docDM && (soCT === 12 || tran), `${soCT}/12 ô có công thức; ${fO.find(laCongThuc) || ""}`));
  const dm = await docSheet(ctx, "DanhMucHS");
  const maCon = dm ? new Set(dm.values.flat().map((v) => String(v).trim()).filter((v) => /^HS-01\d\d$/.test(v))).size : 0;
  ct.push(tieuChi(`Không có ô lỗi; DanhMucHS còn đủ ${n} hồ sơ`, !coLoi(V) && maCon === n, `còn ${maCon} mã`));
  return { bai: "B6", tieuChi: ct, ...soLieuLuot() };
});
