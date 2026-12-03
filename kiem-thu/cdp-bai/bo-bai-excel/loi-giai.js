// Lời giải mẫu đúng cho từng bài (biến BAI = "b1".."b4"), dùng để kiểm phần chấm: dựng → lời giải → chấm phải đạt hết;
// dựng → chấm (chưa làm gì) phải trượt. Ghép sau chung.js. Không dùng khi đo model.
return await Excel.run(async (ctx) => {
  const wb = ctx.workbook;
  if (BAI === "b1") {
    const ws = wb.worksheets.add("TongHop");
    ws.getRange("A1:D1").values = [["Tòa", "Số căn", "Tổng diện tích (m2)", "Tổng giá bán (đồng)"]];
    const rows = ["A1", "A2", "B"].map((k, i) => {
      const r = i + 2;
      return [
        k,
        `=SUMPRODUCT(--(UPPER(TRIM(GD!$C$2:$C$13))=A${r}))`,
        `=SUMPRODUCT(--(UPPER(TRIM(GD!$C$2:$C$13))=A${r}),GD!$E$2:$E$13)`,
        `=SUMPRODUCT(--(UPPER(TRIM(GD!$C$2:$C$13))=A${r}),--GD!$F$2:$F$13)`,
      ];
    });
    ws.getRange("A2:D4").formulas = rows;
    ws.getRange("A5:D5").formulas = [["Tổng cộng", "=SUM(B2:B4)", "=SUM(C2:C4)", "=SUM(D2:D4)"]];
  } else if (BAI === "b2") {
    const ws = wb.worksheets.getItem("HD");
    ws.getRange("E1:F1").values = [["Đã thu (đồng)", "Còn phải thu (đồng)"]];
    ws.getRange("E2:F7").formulas = [2, 3, 4, 5, 6, 7].map((r) => [`=SUMPRODUCT(--(UPPER(TRIM(ThanhToan!$B$2:$B$1000))=B${r}),ThanhToan!$C$2:$C$1000)`, `=D${r}-E${r}`]);
    ws.getRange("C8:F8").formulas = [["Tổng cộng", "=SUM(D2:D7)", "=SUM(E2:E7)", "=SUM(F2:F7)"]];
  } else if (BAI === "b3") {
    const ws = wb.worksheets.getItem("HoSo");
    ws.getRange("E1:F1").values = [["Hạn trả kết quả", "Tình trạng"]];
    ws.getRange("E2:F9").formulas = [2, 3, 4, 5, 6, 7, 8, 9].map((r) => [
      `=DATE(VALUE(RIGHT(C${r},4)),VALUE(MID(C${r},4,2)),VALUE(LEFT(C${r},2)))+D${r}`,
      `=IF(E${r}<TODAY(),"Quá hạn",IF(E${r}-TODAY()<=7,"Sắp đến hạn","Còn hạn"))`,
    ]);
    ws.getRange("E2:E9").numberFormat = Array.from({ length: 8 }, () => ["dd/mm/yyyy"]);
    const cf = ws.getRange("A2:F9").conditionalFormats.add(Excel.ConditionalFormatType.custom);
    cf.custom.rule.formula = '=$F2="Quá hạn"';
    cf.custom.format.fill.color = "#FFC7CE";
  } else if (BAI === "b4") {
    const notes = { F6: "Số gõ cứng, không phải D6*E6 (lệch 10%)", F9: "Công thức lấy hàng 10 (=D10*E10), phải là D9*E9", F12: "Tổng thiếu F11: phải là SUM(F4:F11)", F13: "VAT tính trên F11, phải là F12*10%" };
    for (const [a, t] of Object.entries(notes)) wb.comments.add(`BangGia!${a}`, t);
  }
  await ctx.sync();
  return { loiGiai: BAI };
});
