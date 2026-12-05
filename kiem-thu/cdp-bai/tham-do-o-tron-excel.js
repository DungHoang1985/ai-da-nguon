// Thăm dò ô trộn Excel cho bản sửa theo phản biện Gemini (N9, V6), 5/12/2026. Chỉ đọc / ghi trên sheet thử riêng, xóa khi xong.
// Chạy trên sổ thử trống: node kiem-thu/cdp.mjs eval 9229 kiem-thu/cdp-bai/tham-do-o-tron-excel.js
// Cần biết: (1) nguồn nào cho đúng độ rộng vùng trộn: areas.items[i].rowCount/columnCount, địa chỉ cả RangeAreas, hay dò từng ô;
// (2) địa chỉ RangeAreas khi tên sheet có dấu phẩy và nháy; (3) dò từng ô bên trong vùng trộn trả gì (ô đầu? null?);
// (4) vùng trộn rộng hơn 40 cột; (5) cách căn đọc ra của vùng trộn chỉ merge (không đặt căn) và của "Merge & Center" (merge + Center),
// đọc qua format.horizontalAlignment lẫn getCellProperties (ô đầu và ô thứ hai).
const out = { sets: {}, buoc: {} };
for (const v of ["1.7", "1.9", "1.13"]) out.sets["ExcelApi " + v] = Office.context.requirements.isSetSupported("ExcelApi", v);
const SHEET = "thamdo, o 'tron' 1"; // Excel cấm dấu nháy đơn ở đầu hoặc cuối tên sheet
const step = async (name, fn) => { try { out.buoc[name] = await Excel.run(fn); } catch (e) { out.buoc[name] = { LOI: (e && e.message) || String(e), o: e && e.debugInfo && e.debugInfo.errorLocation }; } };
await step("1. dựng vùng trộn", async (ctx) => {
  const ws = ctx.workbook.worksheets.add(SHEET);
  ws.getRange("A1").values = [["Tên bảng căn giữa"]];
  ws.getRange("A3").values = [["Chỉ trộn, không đặt căn"]];
  ws.getRange("F1").values = [["Căn phải"]];
  ws.getRange("A5").values = [[123]];
  ws.getRange("A1:D1").merge(false); ws.getRange("A1:D1").format.horizontalAlignment = "Center";
  ws.getRange("A3:D3").merge(false);
  ws.getRange("F1:H1").merge(false); ws.getRange("F1:H1").format.horizontalAlignment = "Right";
  ws.getRange("A5:A8").merge(false);
  ws.getRange("A10:AX10").merge(false); // 50 cột, rộng hơn PROBE_SPAN = 40
  await ctx.sync();
  return "ok";
});
await step("2. getMergedAreasOrNullObject trên vùng đã dùng: địa chỉ, rowCount, columnCount từng vùng", async (ctx) => {
  const ws = ctx.workbook.worksheets.getItem(SHEET);
  const m = ws.getRange("A1:AX12").getMergedAreasOrNullObject();
  m.load("address,areaCount,cellCount");
  await ctx.sync();
  if (m.isNullObject) return "null";
  m.areas.load("items/address,items/rowCount,items/columnCount,items/cellCount,items/rowIndex,items/columnIndex");
  await ctx.sync();
  return { whole: m.address, areaCount: m.areaCount, cellCount: m.cellCount, items: m.areas.items.map((a) => ({ address: a.address, rowIndex: a.rowIndex, columnIndex: a.columnIndex, rowCount: a.rowCount, columnCount: a.columnCount, cellCount: a.cellCount })) };
});
await step("3. dò từng ô: B1 (trong A1:D1), D1 (cuối), E1 (ngoài), A6 (trong A5:A8), AX10 (cuối vùng 50 cột)", async (ctx) => {
  const ws = ctx.workbook.worksheets.getItem(SHEET);
  const cells = ["A1", "B1", "D1", "E1", "A6", "AX10"].map((c) => { const x = ws.getRange(c).getMergedAreasOrNullObject(); x.load("address,areaCount"); return [c, x]; });
  await ctx.sync();
  return Object.fromEntries(cells.map(([c, x]) => [c, x.isNullObject ? null : { address: x.address, areaCount: x.areaCount }]));
});
await step("4. cách căn đọc ra (format và getCellProperties, ô đầu và ô thứ hai)", async (ctx) => {
  const ws = ctx.workbook.worksheets.getItem(SHEET);
  const res = {};
  const all = [];
  for (const a of ["A1:D1", "A3:D3", "F1:H1", "A5:A8"]) {
    const r = ws.getRange(a);
    r.format.load("horizontalAlignment");
    const p = r.getCellProperties({ format: { horizontalAlignment: true } });
    r.load("values");
    all.push([a, r, p]);
  }
  await ctx.sync();
  for (const [a, r, p] of all) res[a] = { format: r.format.horizontalAlignment, props: p.value.map((row) => row.map((c) => c.format.horizontalAlignment)), values: r.values };
  return res;
});
await step("5. bỏ trộn A3:D3 (chỉ trộn) và F1:H1 (căn phải): căn lề sau khi bỏ trộn", async (ctx) => {
  const ws = ctx.workbook.worksheets.getItem(SHEET);
  ws.getRange("A3:D3").unmerge(); ws.getRange("F1:H1").unmerge();
  const a = ws.getRange("A3"); const f = ws.getRange("F1");
  a.format.load("horizontalAlignment"); f.format.load("horizontalAlignment");
  await ctx.sync();
  return { A3: a.format.horizontalAlignment, F1: f.format.horizontalAlignment };
});
await step("dọn", async (ctx) => { ctx.workbook.worksheets.getItem(SHEET).delete(); await ctx.sync(); return "ok"; });
return out;
