// Thăm dò cho bản sửa N10 (soát Gemini, 5/12/2026), phép kiểm tương phản của ppt_check_deck:
//  - đọc được hình của bố cục / mẫu (slide.layout.shapes, slide.slideMaster.shapes, PowerPointApi 1.3) không, kiểu và khung ra sao;
//    ô giữ chỗ của bố cục có đọc ra type "Placeholder" không; hình thêm vào bố cục có lẫn vào slide.shapes không
//  - đọc cả lô như readContrastData (zOrderPosition + nền tô + hình bố cục / mẫu + nền slide) trong MỘT lần sync có lỗi không
//  - ô giữ chỗ trên slide: placeholderFormat.type, containedType, nền tô
//  - một đoạn lẫn hai màu / lẫn đậm: font.color, font.bold đọc ra gì (giả định null hoặc "")
// Chạy trên bài thử trống: node kiem-thu/cdp.mjs eval 9229 kiem-thu/cdp-bai/tham-do-tuong-phan-bo-cuc-ppt.js
// Tự dọn: xóa slide thử và hình thử đã thêm vào bố cục.
const sup = (v) => Office.context.requirements.isSetSupported("PowerPointApi", v);
const out = { sets: {}, buoc: {} };
for (const v of ["1.3", "1.4", "1.8", "1.10"]) out.sets["PowerPointApi " + v] = sup(v);
const step = async (name, fn) => {
  try {
    out.buoc[name] = await PowerPoint.run(fn);
  } catch (e) {
    out.buoc[name] = { LOI: (e && e.message) || String(e), o: e && e.debugInfo && e.debugInfo.errorLocation };
  }
};
const BOX = "items/name,items/type,items/left,items/top,items/width,items/height";
const last = async (ctx) => {
  const ss = ctx.presentation.slides;
  ss.load("items");
  await ctx.sync();
  return ss.items[ss.items.length - 1];
};
const boxes = (c) => c.items.map((x) => ({ name: x.name, type: x.type, box: [x.left, x.top, x.width, x.height].map((n) => Math.round(n)) }));

await step("1. thêm slide thử (bố cục mặc định) + khung chữ lẫn màu / lẫn đậm", async (ctx) => {
  ctx.presentation.slides.add();
  await ctx.sync();
  const s = await last(ctx);
  const tb = s.shapes.addTextBox("Đỏ và đen", { left: 60, top: 300, width: 300, height: 50 });
  tb.name = "AIDN-lan-mau";
  await ctx.sync();
  const r = tb.textFrame.textRange.getSubstring(0, 2);
  r.font.color = "#FF0000";
  r.font.bold = true;
  await ctx.sync();
  return "ok";
});

await step("2. hình của bố cục và mẫu (layout.shapes, slideMaster.shapes)", async (ctx) => {
  const s = await last(ctx);
  s.layout.load("name");
  const lay = s.layout.shapes;
  lay.load(BOX);
  const mas = s.slideMaster.shapes;
  mas.load(BOX);
  await ctx.sync();
  return { layout: s.layout.name, layoutShapes: boxes(lay), masterShapes: boxes(mas) };
});

await step("3. thêm hình trang trí vào BỐ CỤC: có lẫn vào slide.shapes không, đọc lại kiểu / khung", async (ctx) => {
  const s = await last(ctx);
  const deco = s.layout.shapes.addGeometricShape(PowerPoint.GeometricShapeType.rectangle, { left: 0, top: 280, width: 960, height: 100 });
  deco.name = "AIDN-trang-tri-bo-cuc";
  deco.fill.setSolidColor("#002060");
  await ctx.sync();
  const lay = s.layout.shapes;
  lay.load(BOX);
  const mine = s.shapes;
  mine.load(BOX);
  await ctx.sync();
  return { layoutShapes: boxes(lay), slideShapes: boxes(mine) };
});

await step("4. đọc cả lô như readContrastData trong MỘT sync", async (ctx) => {
  const s = await last(ctx);
  const sh = s.shapes;
  sh.load("items/id,items/name,items/type");
  await ctx.sync();
  const texty = sh.items.filter((x) => ["GeometricShape", "TextBox", "Placeholder", "Callout"].includes(String(x.type)));
  sh.items.forEach((x) => x.load("zOrderPosition"));
  texty.forEach((x) => x.fill.load("type,foregroundColor,transparency"));
  const lay = s.layout.shapes;
  lay.load("items/type,items/left,items/top,items/width,items/height");
  const mas = s.slideMaster.shapes;
  mas.load("items/type,items/left,items/top,items/width,items/height");
  let bg = null;
  if (sup("1.10")) {
    const f = s.background.fill;
    f.load("type");
    const solid = f.getSolidFillOrNullObject();
    solid.load("color,transparency");
    bg = { f, solid };
  }
  await ctx.sync();
  return {
    shapes: sh.items.map((x) => ({ name: x.name, type: x.type, z: x.zOrderPosition, fill: texty.includes(x) ? { type: x.fill.type, color: x.fill.foregroundColor, tr: x.fill.transparency } : "khong doc" })),
    layoutCount: lay.items.length,
    masterCount: mas.items.length,
    bg: bg ? { type: bg.f.type, isNull: bg.solid.isNullObject, color: bg.solid.isNullObject ? null : bg.solid.color, tr: bg.solid.isNullObject ? null : bg.solid.transparency } : "khong ho tro 1.10",
  };
});

await step("5. ô giữ chỗ trên slide: loại, containedType, khung chữ, nền tô (từng hình, lỗi riêng)", async (ctx) => {
  const s = await last(ctx);
  const sh = s.shapes;
  sh.load("items/name,items/type");
  await ctx.sync();
  const res = [];
  for (const x of sh.items.filter((y) => String(y.type) === "Placeholder")) {
    const o = { name: x.name };
    try {
      x.placeholderFormat.load("type,containedType");
      await ctx.sync();
      o.type = x.placeholderFormat.type;
      o.containedType = x.placeholderFormat.containedType;
    } catch (e) {
      o.placeholderFormat = "LOI " + e.message;
    }
    try {
      const t = x.textFrame.textRange;
      t.load("text");
      await ctx.sync();
      o.text = t.text;
    } catch (e) {
      o.text = "LOI " + e.message;
    }
    try {
      x.fill.load("type,foregroundColor,transparency");
      await ctx.sync();
      o.fill = { type: x.fill.type, color: x.fill.foregroundColor, tr: x.fill.transparency };
    } catch (e) {
      o.fill = "LOI " + e.message;
    }
    res.push(o);
  }
  return res;
});

await step("6. đoạn lẫn màu / lẫn đậm: font.color, font.bold của cả khung và từng khúc", async (ctx) => {
  const s = await last(ctx);
  const sh = s.shapes;
  sh.load("items/name");
  await ctx.sync();
  const x = sh.items.find((y) => y.name === "AIDN-lan-mau");
  if (!x) return "khong thay khung thu";
  const whole = x.textFrame.textRange.font;
  whole.load("color,bold,size,name");
  const a = x.textFrame.textRange.getSubstring(0, 2).font;
  a.load("color,bold");
  const b = x.textFrame.textRange.getSubstring(3, 6).font;
  b.load("color,bold");
  await ctx.sync();
  return { caKhung: whole.toJSON(), khucDo: a.toJSON(), khucDen: b.toJSON() };
});

await step("7. dọn: xóa hình thử của bố cục và slide thử", async (ctx) => {
  const s = await last(ctx);
  const lay = s.layout.shapes;
  lay.load("items/name");
  await ctx.sync();
  lay.items.filter((x) => x.name === "AIDN-trang-tri-bo-cuc").forEach((x) => x.delete());
  await ctx.sync();
  const s2 = await last(ctx);
  const sh = s2.shapes;
  sh.load("items/name");
  await ctx.sync();
  if (sh.items.some((x) => x.name === "AIDN-lan-mau")) s2.delete();
  await ctx.sync();
  return "da don";
});
return out;
