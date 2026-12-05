// Thăm dò Excel cho kiểm định văn phòng nhóm 2 (5/12/2026): cố định dòng tiêu đề, cột tràn trang in, chữ bị cắt. Đã chạy 5/12/2026, kết quả ở docs/quy-tac/excel.md mục "Nhóm 2".
// Chạy trên sổ thử trống: node kiem-thu/cdp.mjs eval 9229 kiem-thu/cdp-bai/tham-do-nhom2-excel.js
// Cần biết (mã đang giả định, ghi ở docs/quy-tac/excel.md mục "Nhóm 2"):
// (1) freezePanes.getLocationOrNullObject() sau freezeColumns(2), freezeAt("B3"), freezeRows(1): địa chỉ dạng gì (frozenRowsOf đọc
//     "1:2", "A:B", "A1:B2");
// (2) pageLayout đọc lại: paperSize ("A4"?), orientation ("Portrait"?), leftMargin/rightMargin (pt?), zoom sau khi đặt scale 100 và sau
//     khi đặt fit 1 trang ngang (zoom.scale có còn không);
// (3) độ rộng cột ẩn đọc qua getEntireColumn().format.columnWidth (0?);
// (4) getCellProperties: shrinkToFit, horizontalAlignment, font.size của ô chưa đặt gì; range.text của ô chữ dài bị cắt (giữ nguyên chữ?).
const out = { buoc: {} };
const SHEET = "thamdo nhom2";
const step = async (name, fn) => { try { out.buoc[name] = await Excel.run(fn); } catch (e) { out.buoc[name] = { LOI: (e && e.message) || String(e), o: e && e.debugInfo && e.debugInfo.errorLocation }; } };
await step("0. dựng sheet", async (ctx) => {
  const ws = ctx.workbook.worksheets.add(SHEET);
  ws.getRange("A1:C3").values = [["STT", "Họ và tên", "Ghi chú"], [1, "Nguyễn Thị Phương Thảo", "x"], [2, "An", ""]];
  ws.getRange("B:B").format.columnWidth = 30;
  ws.getRange("C2").format.shrinkToFit = true;
  await ctx.sync();
  return "ok";
});
const loc = async (ctx) => { const ws = ctx.workbook.worksheets.getItem(SHEET); const l = ws.freezePanes.getLocationOrNullObject(); l.load("address"); await ctx.sync(); return l.isNullObject ? null : l.address; };
await step("1a. freezeColumns(2)", async (ctx) => { const ws = ctx.workbook.worksheets.getItem(SHEET); ws.freezePanes.unfreeze(); ws.freezePanes.freezeColumns(2); await ctx.sync(); return await loc(ctx); });
await step("1b. freezeAt(B3)", async (ctx) => { const ws = ctx.workbook.worksheets.getItem(SHEET); ws.freezePanes.unfreeze(); ws.freezePanes.freezeAt(ws.getRange("B3")); await ctx.sync(); return await loc(ctx); });
await step("1c. freezeRows(1)", async (ctx) => { const ws = ctx.workbook.worksheets.getItem(SHEET); ws.freezePanes.unfreeze(); ws.freezePanes.freezeRows(1); await ctx.sync(); return await loc(ctx); });
const page = async (ctx) => { const pl = ctx.workbook.worksheets.getItem(SHEET).pageLayout; pl.load("paperSize,orientation,leftMargin,rightMargin,zoom"); await ctx.sync(); return { paper: pl.paperSize, orientation: pl.orientation, left: pl.leftMargin, right: pl.rightMargin, zoom: pl.zoom }; };
await step("2a. trang mặc định", page);
await step("2b. A4, scale 100", async (ctx) => { const pl = ctx.workbook.worksheets.getItem(SHEET).pageLayout; pl.paperSize = "A4"; pl.zoom = { scale: 100 }; await ctx.sync(); return await page(ctx); });
await step("2c. fit 1 trang ngang", async (ctx) => { const pl = ctx.workbook.worksheets.getItem(SHEET).pageLayout; pl.zoom = { horizontalFitToPages: 1, verticalFitToPages: 0 }; await ctx.sync(); return await page(ctx); });
await step("3. cột ẩn", async (ctx) => { const ws = ctx.workbook.worksheets.getItem(SHEET); ws.getRange("C:C").columnHidden = true; const c = ws.getRange("C1").getEntireColumn(); c.load("format/columnWidth"); await ctx.sync(); const w = c.format.columnWidth; ws.getRange("C:C").columnHidden = false; await ctx.sync(); return w; });
await step("4. getCellProperties và text", async (ctx) => {
  const r = ctx.workbook.worksheets.getItem(SHEET).getRange("A1:C3");
  r.load("text");
  const p = r.getCellProperties({ format: { wrapText: true, shrinkToFit: true, horizontalAlignment: true, font: { size: true } } });
  await ctx.sync();
  return { text: r.text, props: p.value.map((row) => row.map((c) => c.format)) };
});
await step("9. dọn", async (ctx) => { ctx.workbook.worksheets.getItem(SHEET).delete(); await ctx.sync(); return "ok"; });
return out;
