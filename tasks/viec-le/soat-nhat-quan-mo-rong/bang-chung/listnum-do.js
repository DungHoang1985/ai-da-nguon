// Thân hàm async chạy trong khung add-in (cdp.mjs eval): đo các đường đọc số của trường LISTNUM / AUTONUM.
return await Word.run(async (ctx) => {
  const out = {};
  const ps = ctx.document.body.paragraphs;
  ps.load("items/text");
  await ctx.sync();
  // Đường A: getOoxml cả thân văn bản (chuỗi Flat OPC, không phải zip)
  const t0 = Date.now();
  const ox = ctx.document.body.getOoxml();
  await ctx.sync();
  const x = ox.value;
  out.ooxml = {
    ms: Date.now() - t0,
    len: x.length,
    head: x.slice(0, 120),
    laFlatOpc: /<pkg:package/.test(x),
    instr: (x.match(/<w:instrText[^>]*>[^<]*<\/w:instrText>/g) || []).map((s) => s.replace(/<[^>]+>/g, "")),
    fldSimple: (x.match(/<w:fldSimple[^>]*>/g) || []),
    separate: (x.match(/fldCharType="separate"/g) || []).length,
    coNumbering: /pkg:name="\/word\/numbering.xml"/.test(x),
    coStyles: /pkg:name="\/word\/styles.xml"/.test(x),
  };
  // Đường B: listFormat (WordApiDesktop 1.3) từng đoạn
  const rows = [];
  for (let i = 0; i < ps.items.length; i++) {
    const p = ps.items[i];
    const r = { i, text: p.text.slice(0, 50) };
    try {
      const lf = p.getRange().listFormat;
      lf.load("listString,listLevelNumber,listValue,listType");
      await ctx.sync();
      r.lf = `${JSON.stringify(lf.listString)} lvl${lf.listLevelNumber} val${lf.listValue} ${lf.listType}`;
    } catch (e) {
      r.lf = "LỖI " + e.message;
    }
    rows.push(r);
  }
  out.rows = rows;
  // Đường C: Field API (WordApi 1.4/1.5)
  try {
    const fs = ctx.document.body.fields;
    fs.load("items/code,items/type");
    await ctx.sync();
    const res = fs.items.map((f) => f.result);
    res.forEach((r) => r.load("text"));
    await ctx.sync();
    out.fields = fs.items.map((f, k) => `${f.type}: ${f.code.trim()} → ${JSON.stringify(res[k].text)}`);
  } catch (e) {
    out.fields = "LỖI " + e.message;
  }
  return out;
});
