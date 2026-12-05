// Thăm dò Word cho bản sửa theo rà soát Gemini nhóm 1 (N2, N6, V4, Hoàn tác ảnh), 5/12/2026. Chỉ chèn vào cuối văn bản thử, xóa khi xong.
// Chạy trên văn bản thử trống: node kiem-thu/cdp.mjs eval 9229 kiem-thu/cdp-bai/tham-do-word-bang-anh-hoan-tac.js
// Cần biết:
// (1) V4: sau khi ghi cell.columnWidth (thu 0,5 lần) thì table.width, bề rộng ô đọc lại, tblW / gridCol trong OOXML ra sao — bảng có hẹp
//     lại thật (gridCol đổi) hay chỉ đổi tcW;
// (2) N6: bảng lồng ở ô (0,0) — đoạn đầu của bảng ngoài (getRange("Whole").paragraphs.getFirst()) có nằm trong bảng lồng không;
//     parentTableOrNullObject của đoạn đó, rồi parentTableOrNullObject của bảng lồng trả nestingLevel bao nhiêu;
// (3) N6: getParagraphByUniqueLocalId với định danh của đoạn đã xóa: lỗi gì (mã, chữ) — và có hàm ...OrNullObject không;
// (4) N2: paragraph.outlineLevel đọc ra kiểu gì (số hay chuỗi "OutlineLevel1") ở đoạn Heading 1 và đoạn thường;
// (5) Hoàn tác ảnh: lockAspectRatio = false thì ghi width có đổi height không; = true thì height theo tỷ lệ.
const sup = (set, v) => Office.context.requirements.isSetSupported(set, v);
const out = { sets: {}, buoc: {} };
for (const v of ["1.3", "1.6", "1.9"]) out.sets["WordApi " + v] = sup("WordApi", v);
for (const v of ["1.1", "1.3", "1.4"]) out.sets["WordApiDesktop " + v] = sup("WordApiDesktop", v);
const step = async (name, fn) => { try { out.buoc[name] = await Word.run(fn); } catch (e) { out.buoc[name] = { LOI: (e && e.message) || String(e), ma: e && e.code, o: e && e.debugInfo && e.debugInfo.errorLocation }; } };
const TAG = "THAMDO-BANG-ANH";
const xmlInfo = (xml) => ({
  tblW: (xml.match(/<w:tblW [^>]*>/) || [""])[0],
  gridCol: (xml.match(/<w:gridCol [^>]*>/g) || []).slice(0, 6),
  tcW: (xml.match(/<w:tcW [^>]*>/g) || []).slice(0, 6),
  tblLayout: (xml.match(/<w:tblLayout [^>]*>/) || [""])[0],
});
const readTable = async (ctx, t) => {
  t.load("width,rowCount,nestingLevel");
  t.rows.load("items");
  const xml = t.getRange("Whole").getOoxml();
  await ctx.sync();
  const cs = t.rows.items.map((r) => { r.cells.load("items/columnWidth"); return r.cells; });
  await ctx.sync();
  const cells = cs.map((c) => c.items.map((x) => Math.round(x.columnWidth * 10) / 10));
  return { width: t.width, cells, sum: Math.max(...cells.map((r) => r.reduce((a, b) => a + b, 0))), xml: xmlInfo(xml.value) };
};
const findTag = async (ctx) => {
  const ps = ctx.document.body.paragraphs;
  ps.load("items/text");
  await ctx.sync();
  return ps.items.find((p) => p.text.startsWith(TAG));
};

await step("0. dựng: đoạn mốc, bảng 3x3 có viền", async (ctx) => {
  const end = ctx.document.body.insertParagraph(TAG + " mốc", "End");
  const t = end.insertTable(3, 3, "After", [[TAG + "-T1", "b", "c"], ["d", "e", "f"], ["g", "h", "i"]]);
  await ctx.sync();
  return readTable(ctx, t);
});
await step("1. V4: thu mọi ô 0,5 lần rồi đọc lại table.width, ô, OOXML", async (ctx) => {
  const m = await findTag(ctx);
  const t = m.getNextOrNullObject().parentTableOrNullObject;
  t.rows.load("items");
  await ctx.sync();
  const cs = t.rows.items.map((r) => { r.cells.load("items/columnWidth"); return r.cells; });
  await ctx.sync();
  cs.forEach((c) => c.items.forEach((x) => (x.columnWidth = x.columnWidth * 0.5)));
  await ctx.sync();
  return readTable(ctx, t);
});
await step("2. N6: bảng lồng ở ô (0,0) — đoạn đầu, bảng cha", async (ctx) => {
  const m = await findTag(ctx);
  const outer = m.getNextOrNullObject().parentTableOrNullObject;
  outer.getCell(0, 0).body.insertTable(2, 2, "Start", [["lồng a", "lồng b"], ["lồng c", "lồng d"]]);
  await ctx.sync();
  const first = outer.getRange("Whole").paragraphs.getFirst();
  first.load("text,tableNestingLevel,uniqueLocalId");
  const t1 = first.parentTableOrNullObject;
  t1.load("isNullObject,nestingLevel");
  await ctx.sync();
  const res = { firstText: first.text, firstNesting: first.tableNestingLevel, parentNesting: t1.isNullObject ? null : t1.nestingLevel };
  if (!t1.isNullObject) {
    const up = t1.parentTableOrNullObject;
    up.load("isNullObject,nestingLevel");
    await ctx.sync();
    res.upIsNull = up.isNullObject;
    res.upNesting = up.isNullObject ? null : up.nestingLevel;
  }
  const byId = ctx.document.getParagraphByUniqueLocalId(first.uniqueLocalId).parentTableOrNullObject;
  byId.load("isNullObject,nestingLevel");
  await ctx.sync();
  res.byIdNesting = byId.isNullObject ? null : byId.nestingLevel;
  return res;
});
await step("3. N6: tìm đoạn đã xóa theo định danh", async (ctx) => {
  const p = ctx.document.body.insertParagraph(TAG + " sẽ xóa", "End");
  p.load("uniqueLocalId");
  await ctx.sync();
  const id = p.uniqueLocalId;
  p.delete();
  await ctx.sync();
  const res = { hasOrNull: typeof ctx.document.getParagraphByUniqueLocalIdOrNullObject };
  try {
    const q = ctx.document.getParagraphByUniqueLocalId(id);
    q.load("text");
    await ctx.sync();
    res.lookup = { text: q.text };
  } catch (e) {
    res.lookup = { LOI: (e && e.message) || String(e), ma: e && e.code };
  }
  return res;
});
await step("4. N2: outlineLevel đọc ra", async (ctx) => {
  const h = ctx.document.body.insertParagraph(TAG + " tiêu đề", "End");
  h.styleBuiltIn = "Heading1";
  const n = ctx.document.body.insertParagraph(TAG + " thường", "End");
  n.styleBuiltIn = "Normal";
  h.load("outlineLevel");
  n.load("outlineLevel");
  await ctx.sync();
  return { heading: { value: h.outlineLevel, type: typeof h.outlineLevel }, normal: { value: n.outlineLevel, type: typeof n.outlineLevel } };
});
await step("5. Hoàn tác ảnh: lockAspectRatio false / true", async (ctx) => {
  const PNG = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==";
  const p = ctx.document.body.insertParagraph(TAG + " ảnh ", "End");
  const pic = p.insertInlinePictureFromBase64(PNG, "End");
  pic.lockAspectRatio = false;
  pic.width = 200;
  pic.height = 100;
  await ctx.sync();
  pic.width = 100;
  pic.load("width,height,lockAspectRatio");
  await ctx.sync();
  const unlocked = { width: pic.width, height: pic.height, lock: pic.lockAspectRatio };
  pic.lockAspectRatio = true;
  pic.width = 50;
  pic.load("width,height,lockAspectRatio");
  await ctx.sync();
  return { unlocked_afterWidth100: unlocked, locked_afterWidth50: { width: pic.width, height: pic.height, lock: pic.lockAspectRatio } };
});
await step("9. dọn", async (ctx) => {
  const ps = ctx.document.body.paragraphs;
  ps.load("items/text");
  await ctx.sync();
  const m = ps.items.find((p) => p.text.startsWith(TAG));
  if (m) {
    let t = m.getNextOrNullObject().parentTableOrNullObject;
    t.load("isNullObject,nestingLevel");
    await ctx.sync();
    // đoạn sau mốc nằm trong bảng lồng ở ô (0,0): đi lên bảng ngoài rồi mới xóa
    while (!t.isNullObject && t.nestingLevel > 1) {
      t = t.parentTableOrNullObject;
      t.load("isNullObject,nestingLevel");
      await ctx.sync();
    }
    if (!t.isNullObject) t.delete();
  }
  ps.items.filter((p) => p.text.startsWith(TAG)).forEach((p) => p.delete());
  await ctx.sync();
  return "ok";
});
return out;
