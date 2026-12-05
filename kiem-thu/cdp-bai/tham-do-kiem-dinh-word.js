// Thăm dò đợt kiểm định văn phòng (5/12/2026), Word: khoảng trắng không ngắt, bảng (độ rộng, dòng tiêu đề lặp, cantSplit), ảnh, trường (TOC, PAGE), thuộc tính đoạn.
// Chạy trên văn bản thử trống: node kiem-thu/cdp.mjs eval 9229 kiem-thu/cdp-bai/tham-do-kiem-dinh-word.js
const sup = (set, v) => Office.context.requirements.isSetSupported(set, v);
const out = { sets: {}, buoc: {} };
for (const v of ["1.3", "1.4", "1.5", "1.6", "1.7", "1.8", "1.9"]) out.sets["WordApi " + v] = sup("WordApi", v);
for (const v of ["1.1", "1.2", "1.3", "1.4"]) out.sets["WordApiDesktop " + v] = sup("WordApiDesktop", v);
const NB = String.fromCharCode(160);
const step = async (name, fn) => { try { out.buoc[name] = await Word.run(fn); } catch (e) { out.buoc[name] = { LOI: (e && e.message) || String(e), o: e && e.debugInfo && e.debugInfo.errorLocation }; } };
const codes = (s) => Array.from(String(s)).map((c) => c.charCodeAt(0)).filter((c) => c > 126 || c < 32);

await step("1. NBSP trong text/getText/search", async (ctx) => {
  const p = ctx.document.body.insertParagraph("Giá 100" + NB + "tỷ đồng, tỷ lệ 25" + NB + "%, Điều 5 và năm 2026.", "End");
  const t = p.getText();
  p.load("text");
  const s1 = p.search("100" + NB + "tỷ", { matchCase: true });
  const s2 = p.search("100 tỷ", { matchCase: true });
  const s3 = p.search("^s", { matchWildcards: false });
  s1.load("items"); s2.load("items"); s3.load("items");
  await ctx.sync();
  return { text: p.text, codesText: codes(p.text), codesGetText: codes(t.value), searchNB: s1.items.length, searchSpace: s2.items.length, searchCaretS: s3.items.length };
});
await step("2. chèn NBSP bằng insertText thay khoảng trắng", async (ctx) => {
  const p = ctx.document.body.insertParagraph("Diện tích 120 m2 tại Điều 7.", "End");
  const r = p.search("120 m2", { matchCase: true }); r.load("items"); await ctx.sync();
  const sp = r.items[0].search(" "); sp.load("items"); await ctx.sync();
  sp.items[0].insertText(NB, "Replace");
  const t = p.getText(); await ctx.sync();
  return { codes: codes(t.value), value: t.value };
});
await step("3. bảng: width, headerRowCount, OOXML cantSplit", async (ctx) => {
  const p = ctx.document.body.insertParagraph("Bảng thử", "End");
  const tb = p.insertTable(3, 3, "After", [["STT", "Nội dung", "Số tiền"], ["1", "a", "1.000"], ["2", "b", "2.000"]]);
  tb.load("width,headerRowCount,rowCount,alignment");
  await ctx.sync();
  const w0 = tb.width;
  tb.headerRowCount = 1; tb.width = 700;
  tb.load("width,headerRowCount"); await ctx.sync();
  const ox = tb.getRange().getOoxml(); await ctx.sync();
  const x = ox.value;
  const row = tb.rows.getFirst(); row.load("preferredHeight,isHeader"); await ctx.sync().catch(() => 0);
  return { w0, w1: tb.width, header: tb.headerRowCount, rows: tb.rowCount, align: tb.alignment, tblHeader: /<w:tblHeader\b/.test(x), cantSplit: /<w:cantSplit\b/.test(x), tblW: (x.match(/<w:tblW [^>]*>/) || [""])[0], gridCols: (x.match(/<w:gridCol [^>]*>/g) || []).slice(0, 4), rowProps: (() => { try { return { h: row.preferredHeight, isHeader: row.isHeader }; } catch (e) { return String(e.message); } })() };
});
await step("4. ảnh inline: width/height/lockAspectRatio", async (ctx) => {
  const png = "iVBORw0KGgoAAAANSUhEUgAAAAIAAAABCAYAAAD0In+KAAAAEUlEQVR42mP8z8DwnwEIGAEAHgQC/0Ym8XUAAAAASUVORK5CYII=";
  const p = ctx.document.body.insertParagraph("", "End");
  const pic = p.insertInlinePictureFromBase64(png, "Start");
  pic.load("width,height,lockAspectRatio"); await ctx.sync();
  const a = { w: pic.width, h: pic.height, lock: pic.lockAspectRatio };
  pic.width = 900; pic.load("width,height"); await ctx.sync();
  const all = ctx.document.body.inlinePictures; all.load("items/width"); await ctx.sync();
  return { truoc: a, sau: { w: pic.width, h: pic.height }, soAnh: all.items.length };
});
await step("5. pageSetup vùng in", async (ctx) => {
  const s = ctx.document.sections.getFirst(); s.pageSetup.load("pageWidth,leftMargin,rightMargin,topMargin,bottomMargin"); await ctx.sync();
  return s.pageSetup.toJSON();
});
await step("6. trường: TOC, PAGE, body.fields", async (ctx) => {
  const h = ctx.document.body.insertParagraph("Đề mục 1", "End"); h.styleBuiltIn = Word.Style.heading1;
  const h3 = ctx.document.body.insertParagraph("Đề mục nhảy cấp 3", "End"); h3.styleBuiltIn = Word.Style.heading3;
  const tp = ctx.document.body.insertParagraph("", "Start");
  let toc = null;
  try { const f = tp.getRange().insertField("Start", Word.FieldType.toc); f.load("code,result,type"); await ctx.sync(); toc = { code: f.code, type: f.type, result: f.result && f.result.text }; } catch (e) { toc = { LOI: e.message }; }
  const fs = ctx.document.body.fields; fs.load("items/code,items/type"); await ctx.sync();
  const hdr = ctx.document.sections.getFirst().getHeader("Primary"); const hf = hdr.fields; hf.load("items/code"); await ctx.sync();
  const ps = ctx.document.body.paragraphs; ps.load("items/text,items/styleBuiltIn,items/outlineLevel,items/lineSpacing,items/lineUnitAfter,items/spaceAfter,items/firstLineIndent,items/alignment,items/tableNestingLevel"); await ctx.sync();
  return { toc, bodyFields: fs.items.map((f) => ({ code: f.code, type: f.type })), headerFields: hf.items.length, paras: ps.items.slice(-4).map((p) => ({ t: p.text.slice(0, 30), sb: p.styleBuiltIn, ol: p.outlineLevel, ls: p.lineSpacing, sa: p.spaceAfter, fi: p.firstLineIndent, al: p.alignment, tn: p.tableNestingLevel })) };
});
await step("7. font của đoạn: bold/italic/size/allCaps", async (ctx) => {
  const p = ctx.document.body.insertParagraph("CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM", "End");
  p.font.bold = true; p.font.size = 13;
  p.load("text"); p.font.load("bold,italic,size,name,allCaps"); await ctx.sync();
  return p.font.toJSON();
});
return out;
