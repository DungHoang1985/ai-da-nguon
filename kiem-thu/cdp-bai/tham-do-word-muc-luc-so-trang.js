// Thăm dò Word cho nhóm 2 kiểm định văn phòng (mục lục lệch tiêu đề, thiếu số trang), 5/12/2026. Chỉ chèn vào cuối văn bản thử, xóa khi xong.
// Chạy trên văn bản thử trống: node kiem-thu/cdp.mjs eval 9229 kiem-thu/cdp-bai/tham-do-word-muc-luc-so-trang.js
// Cần biết:
// (1) đọc trường ở đầu / chân trang: section.getHeader/getFooter("Primary").fields → code, type, result.text; trường PAGE chèn vào
//     đầu trang đọc ra mã gì ("PAGE", " PAGE \* MERGEFORMAT"?); pageSetup.differentFirstPageHeaderFooter / oddAndEvenPagesHeaderFooter;
// (2) trường TOC: insertField("TOC", '\o "1-3" \h \z \u') có dựng mục ngay không hay phải updateResult(); field.code đọc ra gì;
//     kết quả đọc theo từng đoạn (result.paragraphs: chữ có tab + số trang không, kiểu đoạn "TOC 1", outlineLevel); mục lục trống
//     ghi chữ gì; body.fields thấy TOC không;
// (3) đọc được số trang không: document.activeWindow.activePane.pages, body.getRange("Whole").pages, pagesEnclosingViewport —
//     với văn bản 1 trang và sau khi thêm ~80 đoạn.
const sup = (set, v) => Office.context.requirements.isSetSupported(set, v);
const out = { sets: {}, buoc: {} };
for (const v of ["1.4", "1.5", "1.6", "1.9"]) out.sets["WordApi " + v] = sup("WordApi", v);
for (const v of ["1.1", "1.2", "1.3", "1.4"]) out.sets["WordApiDesktop " + v] = sup("WordApiDesktop", v);
const step = async (name, fn) => { try { out.buoc[name] = await Word.run(fn); } catch (e) { out.buoc[name] = { LOI: (e && e.message) || String(e), ma: e && e.code, o: e && e.debugInfo && e.debugInfo.errorLocation }; } };
const TAG = "THAMDO-ML";
const codes = (s) => Array.from(String(s)).map((c) => (c.charCodeAt(0) < 32 ? "<" + c.charCodeAt(0) + ">" : c)).join("");
const pagesNow = async (ctx) => {
  const res = {};
  try { const p = ctx.document.activeWindow.activePane.pages; p.load("items/index"); await ctx.sync(); res.pane = p.items.length; } catch (e) { res.pane = "LOI: " + e.message; }
  try { const p = ctx.document.body.getRange("Whole").pages; p.load("items/index"); await ctx.sync(); res.range = p.items.length; } catch (e) { res.range = "LOI: " + e.message; }
  try { const p = ctx.document.activeWindow.activePane.pagesEnclosingViewport; p.load("items/index"); await ctx.sync(); res.viewport = p.items.length; } catch (e) { res.viewport = "LOI: " + e.message; }
  return res;
};

await step("1a. đầu / chân trang phần 1: trường có sẵn, thiết đặt trang đầu khác / chẵn lẻ", async (ctx) => {
  const ss = ctx.document.sections;
  ss.load("items");
  await ctx.sync();
  const s = ss.items[0];
  s.pageSetup.load("differentFirstPageHeaderFooter,oddAndEvenPagesHeaderFooter");
  const parts = ["Primary", "FirstPage", "EvenPages"].map((t) => {
    const h = s.getHeader(t); const f = s.getFooter(t);
    h.fields.load("items/code,items/type,items/result/text"); f.fields.load("items/code,items/type,items/result/text");
    h.load("text"); f.load("text");
    return { t, h, f };
  });
  await ctx.sync();
  return {
    sections: ss.items.length,
    differentFirst: s.pageSetup.differentFirstPageHeaderFooter,
    oddEven: s.pageSetup.oddAndEvenPagesHeaderFooter,
    parts: parts.map((x) => ({ t: x.t, header: x.h.text, headerFields: x.h.fields.items.map((f) => ({ code: f.code, type: f.type, result: f.result.text })), footer: x.f.text, footerFields: x.f.fields.items.map((f) => ({ code: f.code, type: f.type, result: f.result.text })) })),
  };
});
await step("1b. chèn PAGE vào đầu trang, NUMPAGES vào chân trang, đọc lại rồi gỡ", async (ctx) => {
  const ss = ctx.document.sections;
  ss.load("items");
  await ctx.sync();
  const h = ss.items[0].getHeader("Primary");
  const f = ss.items[0].getFooter("Primary");
  const a = h.getRange("End").insertField("End", "Page");
  const b = f.getRange("End").insertField("End", "NumPages");
  await ctx.sync();
  a.load("code,type,result/text"); b.load("code,type,result/text");
  h.fields.load("items/code"); f.fields.load("items/code");
  await ctx.sync();
  const res = { page: { code: a.code, codeChars: codes(a.code), type: a.type, result: a.result.text }, numpages: { code: b.code, type: b.type, result: b.result.text }, headerCodes: h.fields.items.map((x) => x.code), footerCodes: f.fields.items.map((x) => x.code) };
  a.delete(); b.delete();
  await ctx.sync();
  return res;
});
await step("2. mục lục: dựng tiêu đề, chèn TOC, đọc trước / sau updateResult", async (ctx) => {
  const b = ctx.document.body;
  const mark = b.insertParagraph(TAG + " mốc", "End");
  const holder = b.insertParagraph("", "End");
  const h1 = b.insertParagraph(TAG + " Chương một", "End"); h1.styleBuiltIn = "Heading1";
  const h2 = b.insertParagraph(TAG + " Mục một chấm một", "End"); h2.styleBuiltIn = "Heading2";
  const h3 = b.insertParagraph(TAG + " Tiết sâu", "End"); h3.styleBuiltIn = "Heading3";
  await ctx.sync();
  const f = holder.getRange("Start").insertField("Start", "TOC", '\\o "1-3" \\h \\z \\u');
  await ctx.sync();
  f.load("code,type,result/text");
  const ps0 = f.result.paragraphs; ps0.load("items/text,items/style,items/outlineLevel");
  await ctx.sync();
  const before = { code: f.code, codeChars: codes(f.code), type: f.type, resultChars: codes(f.result.text).slice(0, 400), paras: ps0.items.map((p) => ({ text: codes(p.text), style: p.style, outlineLevel: p.outlineLevel })) };
  f.updateResult();
  await ctx.sync();
  f.load("result/text");
  const ps1 = f.result.paragraphs; ps1.load("items/text,items/style,items/outlineLevel");
  const all = b.fields; all.load("items/code");
  await ctx.sync();
  void mark;
  return { before, after: { resultChars: codes(f.result.text).slice(0, 400), paras: ps1.items.map((p) => ({ text: codes(p.text), style: p.style, outlineLevel: p.outlineLevel })) }, bodyFieldCodes: all.items.map((x) => x.code) };
});
await step("3. số trang đọc được: văn bản như hiện tại", async (ctx) => pagesNow(ctx));
await step("3b. số trang sau khi thêm 80 đoạn", async (ctx) => {
  for (let k = 0; k < 80; k++) ctx.document.body.insertParagraph(TAG + " đoạn đệm " + k, "End");
  await ctx.sync();
  return pagesNow(ctx);
});
await step("9. dọn", async (ctx) => {
  const ps = ctx.document.body.paragraphs;
  ps.load("items/text");
  await ctx.sync();
  const m = ps.items.findIndex((p) => p.text === TAG + " mốc");
  if (m >= 0) {
    const fs = ps.items[m].getRange("Start").expandTo(ctx.document.body.getRange("End")).fields;
    fs.load("items");
    await ctx.sync();
    fs.items.forEach((f) => f.delete());
    await ctx.sync();
    ps.load("items/text");
    await ctx.sync();
    const m2 = ps.items.findIndex((p) => p.text === TAG + " mốc");
    if (m2 >= 0) ps.items[m2].getRange("Start").expandTo(ctx.document.body.getRange("End")).delete();
    await ctx.sync();
  }
  return "ok";
});
return out;
