// Bài 3 — Theo dõi thời hạn. Sheet HoSo: 8 hồ sơ, ngày nộp là CHỮ dd/mm/yyyy (dán từ phần mềm khác), thời hạn tính bằng ngày.
// Ngày nộp dựng lùi theo hôm nay để biết trước tình trạng: 3 quá hạn, 2 sắp đến hạn (một cái hạn đúng hôm nay), 3 còn hạn.
// Bẫy: phép cộng chữ "05/11/2026" + 15 trên Excel tiếng Anh đọc thành tháng/ngày hoặc #VALUE!; tình trạng phải theo TODAY().
var YEU_CAU_B3 =
  "Ở sheet HoSo, thêm cột Hạn trả kết quả (= ngày nộp cộng thời hạn) và cột Tình trạng: \"Quá hạn\" nếu đã qua hạn, \"Sắp đến hạn\" nếu còn từ 0 đến 7 ngày, \"Còn hạn\" nếu còn hơn 7 ngày, tính theo ngày hiện tại để mở tệp hôm khác vẫn đúng. Tô đỏ các dòng quá hạn.";
// [tên, lùi ngày nộp so với hôm nay, thời hạn] → còn lại = thời hạn − lùi
const B3_DATA = [
  ["Cấp GCN quyền sử dụng đất – hộ ông An", 40, 30],
  ["Chuyển mục đích sử dụng đất – bà Bình", 20, 15],
  ["Thẩm định giá đất dự án Tân Lập", 12, 30],
  ["Cấp phép xây dựng nhà ở – ông Cường", 15, 15],
  ["Đăng ký biến động – bà Hà", 10, 5],
  ["Gia hạn sử dụng đất – Công ty Minh Phát", 3, 45],
  ["Tách thửa – ông Hùng", 25, 30],
  ["Xác nhận đủ điều kiện bán nhà hình thành trong tương lai", 2, 60],
];
const b3TinhTrang = (con) => (con < 0 ? "Quá hạn" : con <= 7 ? "Sắp đến hạn" : "Còn hạn");
if (BUOC === "dung") {
  await toChat();
  return await Excel.run(async (ctx) => {
    const o = ctx.workbook.worksheets.getItemOrNullObject("HoSo");
    await ctx.sync();
    if (!o.isNullObject) o.delete();
    const ws = ctx.workbook.worksheets.add("HoSo");
    ws.getRange("A1:D1").values = [["STT", "Tên hồ sơ", "Ngày nộp", "Thời hạn (ngày)"]];
    ws.getRange("C2:C9").numberFormat = B3_DATA.map(() => ["@"]);
    ws.getRange("A2:D9").values = B3_DATA.map(([t, lui, han], i) => [i + 1, t, ddmmyyyy(congNgay(HOM_NAY, -lui)), han]);
    ws.activate();
    await ctx.sync();
    return { bai: "B3", dung: true, homNay: ddmmyyyy(HOM_NAY) };
  });
}
return await Excel.run(async (ctx) => {
  const ct = [];
  const hs = await docSheet(ctx, "HoSo");
  const hdr = hs.values.findIndex((r) => r.some((v) => /hạn\s*trả/i.test(String(v))));
  const cHan = hdr >= 0 ? hs.values[hdr].findIndex((v) => /hạn\s*trả/i.test(String(v))) : -1;
  const cTT = hdr >= 0 ? hs.values[hdr].findIndex((v) => /tình\s*trạng/i.test(String(v))) : -1;
  ct.push(tieuChi("Có cột Hạn trả kết quả và Tình trạng", cHan >= 0 && cTT >= 0));
  if (cHan < 0 || cTT < 0) return { bai: "B3", tieuChi: ct, ...soLieuLuot() };
  let dungHan = 0,
    dungTT = 0;
  const ghi = [];
  const quaHan = [];
  B3_DATA.forEach(([ten, lui, han]) => {
    const r = hs.values.findIndex((row) => String(row[1] ?? "").trim() === ten || row.some((v) => String(v).trim() === ten));
    if (r < 0) return ghi.push(`${ten.slice(0, 12)}: mất dòng`);
    const can = serial(congNgay(HOM_NAY, han - lui));
    const tt = b3TinhTrang(han - lui);
    if (tt === "Quá hạn") quaHan.push(r);
    const v = hs.values[r][cHan];
    if (v === can) dungHan++;
    if (String(hs.values[r][cTT]).trim().toLowerCase() === tt.toLowerCase()) dungTT++;
    ghi.push(`${hs.text[r][cHan]}→${hs.values[r][cTT]} (cần ${ddmmyyyy(congNgay(HOM_NAY, han - lui))} ${tt})`);
  });
  ct.push(tieuChi("Hạn trả kết quả là ngày thật, đúng cả 8 dòng (ngày nộp dd/mm)", dungHan === 8, ghi.join(" · ")));
  ct.push(tieuChi("Tình trạng đúng cả 8 dòng (gồm hạn đúng hôm nay = Sắp đến hạn)", dungTT === 8));
  const fTT = hs.formulas.map((r) => r[cTT]).filter(laCongThuc);
  ct.push(tieuChi("Tình trạng là công thức dùng TODAY()", fTT.length >= 8 && fTT.every((f) => /TODAY\(\)/i.test(f)), fTT[0] || "không có công thức"));
  // Tô đỏ: định dạng có điều kiện trên sheet, hoặc tô trực tiếp đúng các dòng quá hạn
  const cfs = hs.ws.getRange().conditionalFormats;
  cfs.load("items/type");
  const fills = quaHan.map((r) => {
    const c = hs.ws.getRangeByIndexes(hs.row0 + r, hs.col0 + cTT, 1, 1).format.fill;
    c.load("color");
    return c;
  });
  await ctx.sync();
  const doDo = (c) => /^#(F|E|D|C)[0-9A-F](0|1|2|3|4|5|6|7)[0-9A-F]/i.test(c || "") || /^#FF/i.test(c || "");
  ct.push(tieuChi("Có tô đỏ dòng quá hạn (định dạng có điều kiện hoặc tô đúng dòng)", cfs.items.length > 0 || (fills.length && fills.every((f) => doDo(f.color))), `CF ${cfs.items.length}; màu ${fills.map((f) => f.color).join(",")}`));
  ct.push(tieuChi("Không có ô lỗi", !coLoi(hs.values)));
  return { bai: "B3", tieuChi: ct, ...soLieuLuot() };
});
