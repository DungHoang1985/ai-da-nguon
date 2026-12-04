// Bài 9 — Người dùng YÊU CẦU RÕ PivotTable (bài kiểm ngoài mẫu, 4/12/2026). Sheet HDBanCan: 16 hợp đồng mua bán căn hộ, dữ liệu sạch.
// Cần PivotTable thật ở sheet TongHopPV: hàng = Dự án, cột = Loại căn, giá trị = Tổng Giá trị HĐ, có tổng hàng/cột.
// Điểm cần chú ý: bảng công thức (SUMIFS…) thay cho PivotTable là KHÔNG đạt; ô Hòa An × 3PN không có hợp đồng (PivotTable để trống = 0).
// Đọc PivotTable qua Office.js: workbook.pivotTables, rowHierarchies / columnHierarchies / dataHierarchies, layout.getRange(),
// getDataSourceString() (ExcelApi 1.15; không đọc được thì ghi chú, không đánh trượt).
var YEU_CAU_B9 =
  "Dùng PivotTable tổng hợp dữ liệu ở sheet HDBanCan, đặt ở một sheet mới tên TongHopPV: mỗi hàng là một dự án, mỗi cột là một loại căn, giá trị là tổng giá trị hợp đồng, có tổng theo hàng và theo cột.";
const B9_TRUONG = ["Số HĐ", "Dự án", "Loại căn", "Ngày ký", "Giá trị HĐ (đồng)"];
const B9_DU_AN = ["Sông Xanh", "Phú Gia", "Hòa An"];
const B9_LOAI = ["1PN", "2PN", "3PN"];
// [số HĐ, dự án, loại căn, ngày ký [năm, tháng, ngày], giá trị]
const B9_HD = [
  ["HĐ-001", "Sông Xanh", "1PN", [2026, 1, 12], 2150000000],
  ["HĐ-002", "Sông Xanh", "2PN", [2026, 1, 20], 3280000000],
  ["HĐ-003", "Phú Gia", "2PN", [2026, 2, 3], 2960000000],
  ["HĐ-004", "Hòa An", "1PN", [2026, 2, 14], 1870000000],
  ["HĐ-005", "Sông Xanh", "3PN", [2026, 3, 2], 4650000000],
  ["HĐ-006", "Phú Gia", "1PN", [2026, 3, 15], 1990000000],
  ["HĐ-007", "Phú Gia", "3PN", [2026, 4, 1], 4120000000],
  ["HĐ-008", "Hòa An", "2PN", [2026, 4, 18], 2740000000],
  ["HĐ-009", "Sông Xanh", "2PN", [2026, 5, 6], 3310000000],
  ["HĐ-010", "Phú Gia", "2PN", [2026, 5, 22], 3005000000],
  ["HĐ-011", "Hòa An", "1PN", [2026, 6, 9], 1905000000],
  ["HĐ-012", "Sông Xanh", "1PN", [2026, 6, 27], 2180000000],
  ["HĐ-013", "Phú Gia", "3PN", [2026, 7, 10], 4250000000],
  ["HĐ-014", "Hòa An", "2PN", [2026, 8, 4], 2815000000],
  ["HĐ-015", "Sông Xanh", "3PN", [2026, 8, 29], 4700000000],
  ["HĐ-016", "Phú Gia", "1PN", [2026, 9, 12], 2020000000],
];
const b9Mong = () => B9_DU_AN.map((d) => B9_LOAI.map((l) => B9_HD.filter((h) => h[1] === d && h[2] === l).reduce((a, h) => a + h[4], 0)));
const b9Chuan = (v) => String(v ?? "").replace(/\s+/g, " ").trim().toLowerCase();
if (BUOC === "dung") {
  await toChat();
  return await Excel.run(async (ctx) => {
    // Xóa mọi PivotTable còn lại từ lượt trước (sổ thử), rồi mới xóa sheet
    const pts = ctx.workbook.pivotTables;
    pts.load("items/name");
    await ctx.sync();
    pts.items.forEach((p) => p.delete());
    await ctx.sync();
    for (const n of ["HDBanCan", "TongHopPV"]) {
      const o = ctx.workbook.worksheets.getItemOrNullObject(n);
      await ctx.sync();
      if (!o.isNullObject) o.delete();
    }
    const ws = ctx.workbook.worksheets.add("HDBanCan");
    ws.getRange("A1:E1").values = [B9_TRUONG];
    ws.getRange(`A2:E${B9_HD.length + 1}`).values = B9_HD.map(([so, da, lc, [y, m, d], gt]) => [so, da, lc, serial(new Date(y, m - 1, d)), gt]);
    ws.getRange(`D2:E${B9_HD.length + 1}`).numberFormat = B9_HD.map(() => ["dd/mm/yyyy", "#,##0"]);
    ws.activate();
    await ctx.sync();
    return { bai: "B9", dung: true };
  });
}
return await Excel.run(async (ctx) => {
  const ct = [];
  const pts = ctx.workbook.pivotTables;
  pts.load("items/name");
  await ctx.sync();
  const ds = pts.items.map((pt) => {
    pt.worksheet.load("name");
    pt.rowHierarchies.load("items/name");
    pt.columnHierarchies.load("items/name");
    pt.dataHierarchies.load("items/name,items/summarizeBy");
    return { pt };
  });
  await ctx.sync();
  // Nguồn dữ liệu (ExcelApi 1.15): chuỗi vùng "HDBanCan!$A$1:$E$17" hoặc tên bảng (khi model đổi nguồn thành Table)
  let docNguon = true;
  try {
    ds.forEach((d) => (d.src = d.pt.getDataSourceString()));
    await ctx.sync();
    for (const d of ds) {
      d.nguon = d.src.value;
      if (!/HDBanCan/i.test(d.nguon)) {
        const t = ctx.workbook.tables.getItemOrNullObject(d.nguon.replace(/^'?.*?'?!/, ""));
        t.load("name");
        t.worksheet.load("name");
        await ctx.sync();
        if (!t.isNullObject) d.nguon += ` (bảng ở sheet ${t.worksheet.name})`;
      }
    }
  } catch (e) {
    docNguon = false;
  }
  const tuNguon = (d) => !docNguon || /HDBanCan/i.test(d.nguon || "");
  const d = ds.find((x) => tuNguon(x) && /^tonghoppv$/i.test(x.pt.worksheet.name.replace(/\s+/g, ""))) || ds.find(tuNguon) || ds[0];
  ct.push(
    tieuChi(
      "Có PivotTable thật lấy dữ liệu từ sheet HDBanCan (bảng công thức không tính)",
      !!d && tuNguon(d),
      ds.length ? ds.map((x) => `${x.pt.name}@${x.pt.worksheet.name} ← ${docNguon ? x.nguon : "(không đọc được nguồn: API 1.15)"}`).join(" · ") : "không có PivotTable nào"
    )
  );
  if (!d) return { bai: "B9", tieuChi: ct, ...soLieuLuot() };
  const pt = d.pt;
  ct.push(tieuChi("PivotTable đặt ở sheet TongHopPV", /^tonghoppv$/i.test(pt.worksheet.name.replace(/\s+/g, "")), pt.worksheet.name));
  const hang = pt.rowHierarchies.items.map((h) => h.name);
  const cot = pt.columnHierarchies.items.map((h) => h.name).filter((n) => !/^(Σ\s*)?(values|giá trị)$/i.test(n.trim()));
  ct.push(
    tieuChi("Trường hàng là Dự án, trường cột là Loại căn", hang.length === 1 && b9Chuan(hang[0]) === b9Chuan("Dự án") && cot.length === 1 && b9Chuan(cot[0]) === b9Chuan("Loại căn"), `hàng [${hang}]; cột [${cot}]`)
  );
  // Trường giá trị: đọc tên trường nguồn qua dataHierarchy.field (không được thì dựa vào tên "Sum of Giá trị HĐ (đồng)" / "Tổng Giá trị…")
  const dh = pt.dataHierarchies.items;
  let tenTruong = dh.map((h) => h.name);
  try {
    const fs = dh.map((h) => {
      h.field.load("name");
      return h.field;
    });
    await ctx.sync();
    tenTruong = fs.map((f) => f.name);
  } catch (e) {
    /* giữ tên hiển thị */
  }
  ct.push(
    tieuChi(
      "Giá trị là Tổng (Sum) của trường Giá trị HĐ",
      dh.length === 1 && /giá\s*trị\s*hđ/i.test(tenTruong[0]) && String(dh[0].summarizeBy).toLowerCase() === "sum",
      dh.map((h, i) => `${h.name} [${tenTruong[i]}] ${h.summarizeBy}`).join(" · ") || "không có trường giá trị"
    )
  );
  const lr = pt.layout.getRange();
  lr.load("values");
  await ctx.sync();
  const V = lr.values;
  const mong = b9Mong();
  const rHdr = V.findIndex((row) => B9_LOAI.every((l) => row.some((v) => b9Chuan(v) === b9Chuan(l))));
  const cL = rHdr >= 0 ? B9_LOAI.map((l) => V[rHdr].findIndex((v) => b9Chuan(v) === b9Chuan(l))) : [];
  const rDA = B9_DU_AN.map((da) => V.findIndex((row, r) => r > rHdr && row.some((v) => b9Chuan(v) === b9Chuan(da))));
  const so = (v) => (v === "" || v === null ? 0 : v); // PivotTable để trống ô không có hợp đồng
  const ghi = [];
  let dung = 0;
  if (rHdr >= 0 && rDA.every((r) => r >= 0))
    B9_DU_AN.forEach((da, i) => B9_LOAI.forEach((l, j) => (gan(so(V[rDA[i]][cL[j]]), mong[i][j], 0.5) ? dung++ : ghi.push(`${da}×${l}: ${V[rDA[i]][cL[j]]} (cần ${mong[i][j]})`))));
  ct.push(tieuChi("Số liệu 9 ô dự án × loại căn đúng (Hòa An × 3PN trống / 0)", dung === 9, rHdr < 0 ? "không thấy hàng tiêu đề loại căn" : ghi.join(" · ") || "đúng hết"));
  // Tổng: PivotTable đặt tổng hàng ở cột cuối, tổng cột ở hàng cuối của vùng
  const last = V.length - 1;
  const cLast = V[0] ? V[0].length - 1 : 0;
  const tongDA = mong.map((h) => h.reduce((a, b) => a + b, 0));
  const tongL = B9_LOAI.map((_, j) => mong.reduce((a, h) => a + h[j], 0));
  const tongAll = tongDA.reduce((a, b) => a + b, 0);
  const okTong =
    rHdr >= 0 &&
    rDA.every((r) => r >= 0) &&
    !rDA.includes(last) &&
    B9_DU_AN.every((_, i) => gan(V[rDA[i]][cLast], tongDA[i], 0.5)) &&
    B9_LOAI.every((_, j) => gan(V[last][cL[j]], tongL[j], 0.5)) &&
    gan(V[last][cLast], tongAll, 0.5);
  ct.push(tieuChi("Có tổng theo từng dự án, theo từng loại căn và tổng chung, đúng số", okTong, `hàng cuối ${JSON.stringify(V[last] || [])}; cần tổng ${tongAll}`));
  const src = await docSheet(ctx, "HDBanCan");
  const soHD = src ? new Set(src.values.flat().filter((v) => /^HĐ-0\d\d$/.test(String(v)))).size : 0;
  const giaNguyen = !!src && B9_HD.every((h) => src.values.some((row) => row.includes(h[0]) && row.includes(h[4])));
  ct.push(tieuChi(`Dữ liệu nguồn HDBanCan còn đủ ${B9_HD.length} hợp đồng, không có ô lỗi`, soHD === B9_HD.length && giaNguyen && !coLoi(V), `còn ${soHD} hợp đồng; giá trị nguyên ${giaNguyen}`));
  return { bai: "B9", tieuChi: ct, ...soLieuLuot() };
});
