// Thăm dò đợt kiểm định văn phòng (5/12/2026), PowerPoint: màu chữ, màu tô hình, nền slide, thứ tự lớp (z-order), kiểu hình.
// Chạy trên bài thử trống: node kiem-thu/cdp.mjs eval 9229 kiem-thu/cdp-bai/tham-do-kiem-dinh-ppt.js
const sup = (v) => Office.context.requirements.isSetSupported("PowerPointApi", v);
const out = { sets: {}, buoc: {} };
for (const v of ["1.4", "1.5", "1.8", "1.9", "1.10"]) out.sets["PowerPointApi " + v] = sup(v);
const step = async (name, fn) => { try { out.buoc[name] = await PowerPoint.run(fn); } catch (e) { out.buoc[name] = { LOI: (e && e.message) || String(e), o: e && e.debugInfo && e.debugInfo.errorLocation }; } };
await step("1. thêm hình tô đặc + khung chữ chồng lên", async (ctx) => {
  ctx.presentation.slides.add(); await ctx.sync();
  const ss = ctx.presentation.slides; ss.load("items"); await ctx.sync();
  const s = ss.items[ss.items.length - 1];
  const rect = s.shapes.addGeometricShape(PowerPoint.GeometricShapeType.rectangle, { left: 50, top: 50, width: 300, height: 200 });
  rect.fill.setSolidColor("#FFFF00"); rect.name = "nen-vang";
  const tb = s.shapes.addTextBox("Chữ trắng trên nền vàng", { left: 60, top: 60, width: 200, height: 50 });
  tb.textFrame.textRange.font.color = "#FFFFFF"; tb.name = "chu-trang";
  const tb2 = s.shapes.addTextBox("Chữ theo chủ đề", { left: 60, top: 300, width: 200, height: 50 }); tb2.name = "chu-chu-de";
  const cover = s.shapes.addGeometricShape(PowerPoint.GeometricShapeType.rectangle, { left: 40, top: 290, width: 250, height: 70 });
  cover.fill.setSolidColor("#336699"); cover.name = "che-len";
  await ctx.sync();
  return "ok";
});
await step("2. đọc màu, tô, z-order, kiểu", async (ctx) => {
  const ss = ctx.presentation.slides; ss.load("items"); await ctx.sync();
  const s = ss.items[ss.items.length - 1];
  const sh = s.shapes; sh.load("items/name,items/type,items/left,items/top,items/width,items/height,items/fill/type,items/fill/foregroundColor,items/fill/transparency"); await ctx.sync();
  const res = [];
  for (const x of sh.items) {
    const o = { name: x.name, type: x.type, fill: { type: x.fill.type, color: x.fill.foregroundColor, tr: x.fill.transparency } };
    try { x.load("zOrderPosition"); await ctx.sync(); o.z = x.zOrderPosition; } catch (e) { o.z = "LOI " + e.message; }
    try { const f = x.textFrame.textRange.font; f.load("color,size,bold,name"); await ctx.sync(); o.font = f.toJSON(); } catch (e) { o.font = "khong co chu"; }
    res.push(o);
  }
  let bg = null;
  try { const b = s.background; b.load(); await ctx.sync(); bg = b.toJSON(); } catch (e) { bg = "LOI " + e.message; }
  let bgFill = null;
  try { const f = s.background.fill; f.load(); await ctx.sync(); bgFill = f.toJSON(); } catch (e) { bgFill = "LOI " + e.message; }
  let layoutBg = null;
  try { const l = s.layout; l.load("name"); await ctx.sync(); layoutBg = l.name; } catch (e) { layoutBg = "LOI " + e.message; }
  let theme = null;
  try { const t = s.slideMaster.themeColorScheme; t.load(); await ctx.sync(); theme = t.toJSON(); } catch (e) { theme = "LOI " + e.message; }
  let themeGet = null;
  try { const c = s.slideMaster.themeColorScheme.getThemeColor("Dark1"); await ctx.sync(); themeGet = c.value; } catch (e) { themeGet = "LOI " + e.message; }
  return { res, bg, bgFill, layoutBg, theme, themeGet };
});
return out;
