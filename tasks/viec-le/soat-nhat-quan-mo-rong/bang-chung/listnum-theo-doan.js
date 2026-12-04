return await Word.run(async (ctx) => {
  const t0 = Date.now();
  const ps = ctx.document.body.paragraphs; ps.load("items"); await ctx.sync();
  const fs = ps.items.map((p) => { const f = p.fields; f.load("items/code,items/type"); return f; });
  await ctx.sync();
  return { ms: Date.now() - t0, rows: fs.map((f, i) => i + ": " + f.items.map((x) => x.type + "|" + x.code.trim()).join(" ; ")).filter((s) => !/: $/.test(s)) };
});
