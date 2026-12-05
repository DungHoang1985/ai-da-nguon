// Tiện ích chữ PowerPoint (không AI, 5/12/2026) bấm qua trang Tiện ích: thêm một slide thử có khung chữ (chữ đậm đỏ giữa câu, có "ư"),
// bảng, khung TCVN3; chọn khung chữ + bảng → "Hình đang chọn" → Chuẩn hóa chữ: Xem trước → Áp dụng; Soát chính tả; Hoàn tác.
// Đếm yêu cầu mạng ra ngoài khung trong lúc bấm (phải 0). Xóa slide thử khi xong.
// Chạy trên bài thử (aidn-thu-*.pptx): node kiem-thu/cdp.mjs eval 9229 kiem-thu/cdp-lib.js kiem-thu/cdp-bai/tien-ich-chu-ppt.js
const ngoai = () => performance.getEntriesByType("resource").filter((e) => !e.name.startsWith(location.origin)).map((e) => e.name.replace(/\?.*$/, ""));
const cho = async (re, ms = 60000) => {
  const t0 = Date.now();
  while (!re.test(document.body.innerText) && Date.now() - t0 < ms) await sleep(300);
  return re.test(document.body.innerText);
};
const theCo = (re) => [...document.querySelectorAll("div")].filter((d) => re.test(d.innerText || "")).sort((a, b) => a.innerText.length - b.innerText.length)[0];
const RAW = "Bên  thuê trả tiền ,giá thuê   cố định";
const out = {};
const ids = await PowerPoint.run(async (ctx) => {
  ctx.presentation.slides.add();
  await ctx.sync();
  const sl = ctx.presentation.slides;
  sl.load("items/id");
  await ctx.sync();
  const s = sl.items[sl.items.length - 1];
  const a = s.shapes.addTextBox(RAW, { left: 40, top: 60, width: 520, height: 40 });
  const t = s.shapes.addTable(2, 2, { values: [["Hạng  mục", "Tiền"], ["Thuê  nhà", "100"]], left: 40, top: 140, width: 400, height: 60 });
  [a, t].forEach((x) => x.load("id"));
  await ctx.sync();
  const r = a.textFrame.textRange.getSubstring(RAW.indexOf("trả"), 3);
  r.font.bold = true;
  r.font.color = "#C00000";
  await ctx.sync();
  ctx.presentation.setSelectedSlides([s.id]);
  await ctx.sync();
  s.setSelectedShapes([a.id, t.id]);
  await ctx.sync();
  return { slide: s.id, a: a.id, t: t.id };
});
const doc = () =>
  PowerPoint.run(async (ctx) => {
    const sh = ctx.presentation.slides.getItem(ids.slide).shapes;
    const tr = sh.getItem(ids.a).textFrame.textRange;
    tr.load("text");
    const tb = sh.getItem(ids.t).getTable();
    tb.load("values");
    await ctx.sync();
    const at = tr.text.indexOf("trả");
    const d = tr.getSubstring(at, 3);
    d.font.load("bold,color");
    await ctx.sync();
    return { text: tr.text, dam: d.font.bold === true && d.font.color === "#C00000", bang: tb.values };
  });
out.truoc = await doc();
await toChat();
btn(/^Tiện ích$/).click();
await cho(/Chuẩn hóa chữ/);
const mangTruoc = ngoai().length;
const card = theCo(/^Chuẩn hóa chữ[\s\S]*Xem trước/);
const sel = card.querySelector("select");
setNative(sel, "selection");
sel.dispatchEvent(new Event("change", { bubbles: true }));
await sleep(300);
[...card.querySelectorAll("button")].find((b) => /^Xem trước$/.test(label(b))).click();
out.coXem = await cho(/Sẽ đổi \d+ khung chữ/);
const the = theCo(/Sẽ đổi \d+ khung chữ[\s\S]*Áp dụng/);
out.xemTruoc = the ? the.innerText.slice(0, 600) : "";
out.saukhiXem = (await doc()).text === RAW;
[...(the?.querySelectorAll("button") || [])].find((b) => /^Áp dụng$/.test(label(b)))?.click();
out.xong = await cho(/Chuẩn hóa chữ: đã sửa/);
out.sau = await doc();
const st = document.body.innerText;
out.ketQua = st.slice(st.indexOf("Chuẩn hóa chữ: đã sửa"), st.indexOf("Chuẩn hóa chữ: đã sửa") + 200);
// Soát chính tả cả bài (chỉ đọc)
const sp = theCo(/^Soát chính tả[\s\S]*Soát/);
[...sp.querySelectorAll("button")].find((b) => /^Soát$/.test(label(b))).click();
out.soat = await cho(/Soát chính tả: (Thấy|Không thấy)/);
// Hoàn tác
btn(/^Hoàn tác:/)?.click();
out.hoanTac = await cho(/Đã hoàn tác/);
out.sauHoanTac = await doc();
out.mangRaNgoai = ngoai().slice(mangTruoc);
await PowerPoint.run(async (ctx) => {
  ctx.presentation.slides.getItem(ids.slide).delete();
  await ctx.sync();
});
await toChat();
out.dat =
  out.coXem && out.saukhiXem && out.xong &&
  out.sau.text === "Bên thuê trả tiền, giá thuê cố định" && out.sau.dam &&
  out.sau.bang[0][0] === "Hạng mục" && out.sau.bang[1][0] === "Thuê nhà" &&
  out.soat && out.hoanTac && out.sauHoanTac.text === RAW && out.sauHoanTac.dam && out.sauHoanTac.bang[0][0] === "Hạng  mục" &&
  out.mangRaNgoai.length === 0;
return out;
