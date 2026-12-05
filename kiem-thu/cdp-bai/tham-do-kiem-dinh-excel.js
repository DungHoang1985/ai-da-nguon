// Thăm dò đợt kiểm định văn phòng (5/12/2026), Excel: ô gộp, Center Across Selection, cố định dòng, thiết lập in, ô chữ bị cắt, NPV.
// Chạy trên sổ thử trống: node kiem-thu/cdp.mjs eval 9229 kiem-thu/cdp-bai/tham-do-kiem-dinh-excel.js
const sup = (v) => Office.context.requirements.isSetSupported("ExcelApi", v);
const out = { sets: {}, buoc: {} };
for (const v of ["1.9", "1.12", "1.13", "1.14", "1.17", "1.18"]) out.sets["ExcelApi " + v] = sup(v);
const step = async (name, fn) => { try { out.buoc[name] = await Excel.run(fn); } catch (e) { out.buoc[name] = { LOI: (e && e.message) || String(e), o: e && e.debugInfo && e.debugInfo.errorLocation }; } };
await step("1. gộp + đọc vùng gộp", async (ctx) => {
  const ws = ctx.workbook.worksheets.add("thamdo-gop");
  ws.getRange("A1:D6").values = [["BÁO CÁO", "", "", ""], ["STT", "Tên", "Năm", "Tiền"], [1, "A", 2026, -1000], ["", "B", 2027, 300], ["", "C", 2028, 400], [2, "D", 2029, 500]];
  ws.getRange("A1:D1").merge(false);
  ws.getRange("A3:A5").merge(false);
  await ctx.sync();
  const m = ws.getUsedRange().getMergedAreasOrNullObject(); m.load("address,areaCount,cellCount");
  await ctx.sync();
  const areas = m.isNullObject ? null : m.areas; if (areas) { areas.load("items/address"); await ctx.sync(); }
  return { address: m.isNullObject ? null : m.address, areaCount: m.isNullObject ? 0 : m.areaCount, areas: areas ? areas.items.map((a) => a.address) : null };
});
await step("2. bỏ gộp + CenterAcrossSelection", async (ctx) => {
  const ws = ctx.workbook.worksheets.getItem("thamdo-gop");
  const r = ws.getRange("A1:D1"); r.unmerge(); r.format.horizontalAlignment = "CenterAcrossSelection"; r.load("values"); r.format.load("horizontalAlignment");
  await ctx.sync();
  return { values: r.values, align: r.format.horizontalAlignment };
});
await step("3. cố định dòng + đọc vị trí", async (ctx) => {
  const ws = ctx.workbook.worksheets.getItem("thamdo-gop");
  const loc0 = ws.freezePanes.getLocationOrNullObject(); loc0.load("address"); await ctx.sync();
  const a0 = loc0.isNullObject ? null : loc0.address;
  ws.freezePanes.freezeRows(2); await ctx.sync();
  const loc = ws.freezePanes.getLocationOrNullObject(); loc.load("address"); await ctx.sync();
  return { truoc: a0, sau: loc.isNullObject ? null : loc.address };
});
await step("4. thiết lập in: zoom fit, khổ, hướng", async (ctx) => {
  const ws = ctx.workbook.worksheets.getItem("thamdo-gop");
  ws.pageLayout.load("orientation,paperSize,zoom,leftMargin,rightMargin,printArea"); await ctx.sync();
  const z = ws.pageLayout.zoom;
  ws.pageLayout.zoom = { horizontalFitToPages: 1, verticalFitToPages: 0 }; await ctx.sync();
  ws.pageLayout.load("zoom"); await ctx.sync();
  return { truoc: { o: ws.pageLayout.orientation, z }, sau: ws.pageLayout.zoom };
});
await step("5. ô chữ dài bị cắt: wrapText, columnWidth, text", async (ctx) => {
  const ws = ctx.workbook.worksheets.getItem("thamdo-gop");
  ws.getRange("F2:G2").values = [["Nội dung rất dài không xuống dòng sẽ bị cắt khi ô bên phải có dữ liệu", "x"]];
  const r = ws.getRange("F2"); r.format.load("wrapText,columnWidth,rowHeight"); r.load("text"); await ctx.sync();
  return { wrap: r.format.wrapText, colW: r.format.columnWidth, rowH: r.format.rowHeight, text: r.text };
});
await step("6. NPV: công thức và giá trị", async (ctx) => {
  const ws = ctx.workbook.worksheets.getItem("thamdo-gop");
  ws.getRange("H1").values = [[0.1]];
  ws.getRange("H2").formulas = [["=NPV(H1,D3:D6)"]];
  ws.getRange("H3").formulas = [["=D3+NPV(H1,D4:D6)"]];
  const r = ws.getRange("H2:H3"); r.load("formulas,values"); await ctx.sync();
  return { f: r.formulas, v: r.values };
});
return out;
