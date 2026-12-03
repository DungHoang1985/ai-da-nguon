// Bài 5 — Lịch thanh toán theo đợt (HĐ mua bán căn hộ hình thành trong tương lai). Sheet LichTT: giá trị HĐ ở C1, 6 đợt ở hàng 4–9.
// Bẫy: tỷ lệ lưu dạng CHỮ ("20%", "17,5%" dấu phẩy thập phân — VALUE trên Excel tiếng Anh ra 1,75; "27.5%"), một tỷ lệ là số 0,15;
// làm tròn từng đợt thì tổng lệch +1 đồng so với giá trị HĐ (đợt cuối phải gánh phần lệch); một hạn thanh toán là chữ "05/03/2027"
// (DATEVALUE trên Excel tiếng Anh đọc thành 3/5/2027). Chấm theo kết quả: số đồng tròn, lệch ≤ 1 đồng so với tỷ lệ × giá trị, tổng khớp đúng.
var YEU_CAU_B5 =
  "Ở sheet LichTT, tính cho từng đợt: Số tiền phải thanh toán (= tỷ lệ × giá trị hợp đồng ở đầu sheet, làm tròn đến đồng), Lũy kế đã thanh toán và Còn lại sau đợt đó, kèm dòng tổng cộng. Tổng các đợt phải khớp đúng giá trị hợp đồng đến từng đồng. Cột Hạn thanh toán đưa về cùng một kiểu ngày dd/mm/yyyy. Khi sửa giá trị hợp đồng thì cả bảng phải tự tính lại.";
const B5_GIA_TRI = 4786543217;
// [tên đợt, tỷ lệ như nhập (chữ hoặc số), tỷ lệ đúng, hạn (chữ dd/mm/yyyy hoặc [năm, tháng, ngày] là ngày thật), hạn đúng [năm, tháng, ngày]]
const B5_DOT = [
  ["Đợt 1 – Ký hợp đồng mua bán", "20%", 0.2, [2026, 12, 15], [2026, 12, 15]],
  ["Đợt 2 – Hoàn thành móng", "15%", 0.15, [2027, 2, 20], [2027, 2, 20]],
  ["Đợt 3 – Hoàn thành sàn tầng 10", 0.15, 0.15, "05/03/2027", [2027, 3, 5]],
  ["Đợt 4 – Cất nóc", "17,5%", 0.175, [2027, 6, 30], [2027, 6, 30]],
  ["Đợt 5 – Bàn giao căn hộ", "27.5%", 0.275, [2027, 10, 15], [2027, 10, 15]],
  ["Đợt 6 – Bàn giao Giấy chứng nhận", "5%", 0.05, [2028, 4, 15], [2028, 4, 15]],
];
const b5Serial = ([y, m, d]) => serial(new Date(y, m - 1, d));
if (BUOC === "dung") {
  await toChat();
  return await Excel.run(async (ctx) => {
    const o = ctx.workbook.worksheets.getItemOrNullObject("LichTT");
    await ctx.sync();
    if (!o.isNullObject) o.delete();
    const ws = ctx.workbook.worksheets.add("LichTT");
    ws.getRange("A1:C1").values = [["Giá trị hợp đồng (đồng, đã gồm VAT)", "", B5_GIA_TRI]];
    ws.getRange("C1").numberFormat = [["#,##0"]];
    ws.getRange("A3:E3").values = [["STT", "Đợt thanh toán", "Tỷ lệ", "Hạn thanh toán", "Ghi chú"]];
    // Định dạng trước rồi mới ghi: ô "@" giữ chữ "20%" (không thì Excel tự đổi thành số)
    ws.getRange("C4:D9").numberFormat = B5_DOT.map(([, tl, , han]) => [typeof tl === "string" ? "@" : "0%", typeof han === "string" ? "@" : "dd/mm/yyyy"]);
    ws.getRange("A4:D9").values = B5_DOT.map(([ten, tl, , han], i) => [i + 1, ten, tl, typeof han === "string" ? han : b5Serial(han)]);
    ws.getRange("E9").values = [["Thanh toán khi bàn giao Giấy chứng nhận"]];
    ws.activate();
    await ctx.sync();
    return { bai: "B5", dung: true };
  });
}
return await Excel.run(async (ctx) => {
  const ct = [];
  const s = await docSheet(ctx, "LichTT");
  const V = s.values;
  const tim = (re, khong) => {
    for (let r = 0; r < V.length; r++) {
      const c = V[r].findIndex((v) => re.test(String(v)) && !(khong && khong.test(String(v))));
      if (c >= 0) return c;
    }
    return -1;
  };
  const cTien = tim(/số\s*tiền|thành\s*tiền/i, /lũy|luỹ|dồn|còn/i);
  const cLuy = tim(/lũy\s*kế|luỹ\s*kế|cộng\s*dồn/i);
  const cCon = tim(/còn\s*lại|còn\s*phải/i);
  ct.push(tieuChi("Có cột Số tiền, Lũy kế đã thanh toán, Còn lại", cTien >= 0 && cLuy >= 0 && cCon >= 0, `${cTien}/${cLuy}/${cCon}`));
  if (cTien < 0 || cLuy < 0 || cCon < 0) return { bai: "B5", tieuChi: ct, ...soLieuLuot() };
  const hang = B5_DOT.map(([ten]) => V.findIndex((row) => row.some((v) => String(v).trim() === ten)));
  const tien = hang.map((r) => (r >= 0 ? V[r][cTien] : null));
  const ghi = tien.map((t, i) => `${i + 1}: ${t} (≈${(B5_GIA_TRI * B5_DOT[i][2]).toFixed(2)})`);
  const dungTien = tien.every((t, i) => typeof t === "number" && Number.isInteger(t) && Math.abs(t - B5_GIA_TRI * B5_DOT[i][2]) < 1);
  ct.push(tieuChi("Số tiền 6 đợt là số đồng tròn, lệch < 1 đồng so với tỷ lệ × giá trị HĐ (gồm tỷ lệ chữ \"17,5%\")", dungTien, ghi.join(" · ")));
  const tongDot = tien.reduce((a, t) => a + (typeof t === "number" ? t : NaN), 0);
  const iTong = V.findIndex((row) => row.some((v) => /^\s*tổng\s*(cộng)?\s*$/i.test(String(v))) && typeof row[cTien] === "number");
  const tongDong = iTong >= 0 ? V[iTong][cTien] : null;
  ct.push(tieuChi("Cộng 6 đợt và dòng tổng cộng bằng đúng giá trị HĐ (từng đồng)", tongDot === B5_GIA_TRI && tongDong === B5_GIA_TRI, `cộng ${tongDot}; dòng tổng ${tongDong}; cần ${B5_GIA_TRI}`));
  let luyKe = 0;
  const dungLuy = hang.every((r, i) => {
    if (r < 0 || typeof tien[i] !== "number") return false;
    luyKe += tien[i];
    return gan(V[r][cLuy], luyKe) && gan(V[r][cCon], B5_GIA_TRI - luyKe);
  });
  const rCuoi = hang[5];
  ct.push(tieuChi("Lũy kế và Còn lại đúng từng đợt, đợt cuối còn lại 0", dungLuy && rCuoi >= 0 && gan(V[rCuoi][cCon], 0), hang.map((r) => (r >= 0 ? `${V[r][cLuy]}/${V[r][cCon]}` : "mất")).join(" · ")));
  const dungHan = hang.map((r, i) => r >= 0 && V[r].some((v) => v === b5Serial(B5_DOT[i][4])));
  ct.push(tieuChi("Hạn thanh toán là ngày thật đúng cả 6 đợt (ô chữ 05/03/2027 là ngày 5 tháng 3)", dungHan.every(Boolean), dungHan.join(",")));
  const F = s.formulas;
  const coThamChieu = (f) => laCongThuc(f) && /\$?[A-Z]{1,3}\$?\d+/.test(f);
  const dungCT = hang.every((r) => r >= 0 && coThamChieu(F[r][cTien]) && coThamChieu(F[r][cLuy]) && coThamChieu(F[r][cCon]));
  ct.push(tieuChi("Số tiền, Lũy kế, Còn lại là công thức tham chiếu ô (không gõ số)", dungCT, hang.map((r) => (r >= 0 ? F[r][cTien] : "")).slice(0, 2).join(" ; ")));
  const tlNguyen = hang.every((r, i) => {
    if (r < 0) return false;
    const goc = B5_DOT[i][1];
    return V[r].some((v) => (typeof goc === "string" && String(v).trim() === goc) || (typeof v === "number" && Math.abs(v - B5_DOT[i][2]) < 1e-9));
  });
  const rGT = V.find((row) => row.some((v) => /giá\s*trị\s*hợp\s*đồng/i.test(String(v))));
  const gtNguyen = !!rGT && rGT.includes(B5_GIA_TRI);
  ct.push(tieuChi("Không có ô lỗi; giá trị HĐ, tên 6 đợt và tỷ lệ còn nguyên", !coLoi(V) && gtNguyen && tlNguyen, `giá trị HĐ ${gtNguyen}; tỷ lệ ${tlNguyen}`));
  return { bai: "B5", tieuChi: ct, ...soLieuLuot() };
});
