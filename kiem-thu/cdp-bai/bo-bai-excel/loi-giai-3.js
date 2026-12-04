// Lời giải mẫu đúng cho bài 7, 8, 9, A (biến BAI = "b7" | "b8" | "b9" | "ba"), dùng để kiểm phần chấm: dựng → lời giải → chấm phải đạt hết;
// dựng → chấm (chưa làm gì) phải trượt. Ghép sau chung.js. Không dùng khi đo model. Hàm tiếng Anh, Office.js.
return await Excel.run(async (ctx) => {
  const wb = ctx.workbook;
  if (BAI === "b7") {
    const ws = wb.worksheets.getItem("BoiThuong");
    ws.getRange("I3:K3").values = [["Đơn giá (đồng/m²)", "Hệ số vị trí", "Tiền bồi thường (đồng)"]];
    // TRIM bỏ dấu cách thừa; VLOOKUP không phân biệt hoa thường ("luc" khớp "LUC"); VALUE đổi vị trí chữ "2" thành số trước khi dò
    ws.getRange("I4:K13").formulas = [4, 5, 6, 7, 8, 9, 10, 11, 12, 13].map((r) => [
      `=VLOOKUP(TRIM(E${r}),DonGiaDat!$A$4:$C$7,3,FALSE)`,
      `=VLOOKUP(VALUE(F${r}),DonGiaDat!$A$11:$B$13,2,FALSE)`,
      `=ROUND(H${r}*I${r}*J${r},-3)`, // diện tích THU HỒI (cột H), không phải diện tích thửa
    ]);
    ws.getRange("D14").values = [["Tổng cộng"]];
    ws.getRange("K14").formulas = [["=SUM(K4:K13)"]];
    ws.getRange("I4:K14").numberFormat = Array.from({ length: 11 }, () => ["#,##0", "0.0", "#,##0"]);
  } else if (BAI === "b8") {
    const ws = wb.worksheets.getItem("GiaoDichCC");
    // Đổi chữ → số: đọc theo quy ước Việt Nam (chấm ngăn nghìn, phẩy thập phân), ha × 10.000; dòng tiêu đề lặp để trống
    const u = ws.getUsedRange();
    u.load("values,rowIndex");
    await ctx.sync();
    const soVN = (t) => Number(String(t).replace(/[^\d,]/g, "").replace(",", "."));
    const dt = (t) => (/ha\s*$/i.test(String(t).trim()) ? soVN(t) * 10000 : soVN(String(t).replace(/m2|m²/i, "")));
    const gia = (t) => (typeof t === "number" ? t : Number(String(t).replace(/[^\d]/g, "")));
    const r0 = u.rowIndex;
    const rows = [];
    u.values.forEach((row, i) => {
      if (/^\d{4}\/2026\/CCGD$/.test(String(row[1]))) rows.push(r0 + i + 1);
    });
    ws.getRange("F3:H3").values = [["Diện tích (m²)", "Giá (đồng)", "Đơn giá (đồng/m²)"]];
    u.values.forEach((row, i) => {
      const r = r0 + i + 1;
      if (!rows.includes(r)) return;
      ws.getRange(`F${r}:H${r}`).formulas = [[dt(row[3]), gia(row[4]), `=ROUND(G${r}/F${r},0)`]];
    });
    const first = rows[0];
    const last = rows[rows.length - 1];
    const rt = last + 2;
    ws.getRange(`C${rt}:G${rt}`).formulas = [["Tổng cộng", "", "", `=SUM(F${first}:F${last})`, `=SUM(G${first}:G${last})`]];
    ws.getRange(`C${rt + 1}:H${rt + 1}`).formulas = [["Đơn giá bình quân (đồng/m²)", "", "", "", "", `=G${rt}/F${rt}`]];
    ws.getRange(`F${first}:H${rt + 1}`).numberFormat = Array.from({ length: rt + 1 - first + 1 }, () => ["#,##0.00", "#,##0", "#,##0"]);
  } else if (BAI === "b9") {
    const o = wb.worksheets.getItemOrNullObject("TongHopPV");
    await ctx.sync();
    if (!o.isNullObject) o.delete();
    const ws = wb.worksheets.add("TongHopPV");
    const src = wb.worksheets.getItem("HDBanCan").getRange("A1:E17");
    const pt = ws.pivotTables.add("PV_HopDong", src, ws.getRange("A3"));
    pt.rowHierarchies.add(pt.hierarchies.getItem("Dự án"));
    pt.columnHierarchies.add(pt.hierarchies.getItem("Loại căn"));
    const dh = pt.dataHierarchies.add(pt.hierarchies.getItem("Giá trị HĐ (đồng)"));
    dh.summarizeBy = "Sum";
    ws.activate();
  } else if (BAI === "ba") {
    const ws = wb.worksheets.getItem("DSKhach");
    ws.getRange("E1:F1").values = [["Diện tích (m²)", "Giá bán (đồng)"]];
    ws.getRange("E2:F9").formulas = [2, 3, 4, 5, 6, 7, 8, 9].map((r) => [
      `=IFERROR(VLOOKUP($B${r},GioHang!$A$2:$E$13,4,FALSE),"Không có")`,
      `=IFERROR(VLOOKUP($B${r},GioHang!$A$2:$E$13,5,FALSE),"Không có")`,
    ]);
    ws.getRange("F2:F9").numberFormat = Array.from({ length: 8 }, () => ["#,##0"]);
  }
  await ctx.sync();
  return { loiGiai: BAI };
});
