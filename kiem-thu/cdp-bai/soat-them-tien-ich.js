// Soát thêm 4.21 trên trang Tiện ích (Word): tích ba ô, bấm "Soát nhất quán", bấm "Đến", "Sửa kiểu số chắc chắn" → Áp dụng → đọc lại → Hoàn tác.
// Chạy trên văn bản thử (aidn-thu-*.docx): node kiem-thu/cdp.mjs eval 9229 kiem-thu/cdp-lib.js kiem-thu/cdp-bai/soat-them-tien-ich.js
const TAG = "STT" + Date.now().toString(36).toUpperCase();
const P = [
  `Giá ${TAG} là 1.250.000.000 đồng đã gồm thuế.`,
  `Đặt cọc ${TAG} là 250.000.000 đồng khi ký.`,
  `Đợt hai ${TAG} là 500.000.000 đồng trong ba mươi ngày.`,
  `Phí bảo trì ${TAG} là 25.000.000 đồng.`,
  `Phí quản lý ${TAG} là 15.000.000 đồng mỗi năm.`,
  `Tiền phạt ${TAG} là 10,000,000 đồng (chưa gồm thuế mỗi lần.`,
  `Bên B nộp HSKTQ cho Bên A ${TAG}.`,
];
const textOf = () => Word.run(async (ctx) => {
  const ps = ctx.document.body.paragraphs;
  ps.load("items");
  await ctx.sync();
  const cur = ps.items.map((p) => p.getText ? p.getText() : null);
  await ctx.sync();
  return cur.map((x) => (x ? x.value : ""));
});
const revCount = () => Word.run(async (ctx) => {
  const tc = ctx.document.body.getTrackedChanges();
  tc.load("items");
  await ctx.sync();
  return tc.items.length;
});
const out = {};
await toChat();
await Word.run(async (ctx) => {
  ctx.document.load("changeTrackingMode");
  await ctx.sync();
  const mode = ctx.document.changeTrackingMode;
  ctx.document.changeTrackingMode = "Off";
  for (const t of P) ctx.document.body.insertParagraph(t, "End");
  await ctx.sync();
  ctx.document.changeTrackingMode = mode;
  await ctx.sync();
});
out.revTruoc = await revCount();
btn(/Tiện ích/).click();
for (let i = 0; i < 40 && !btn(/^Soát nhất quán$/); i++) await sleep(300);
for (const lab of ["Kiểu viết số", "Ngoặc, dấu nháy", "Chữ viết tắt"]) {
  const l = [...document.querySelectorAll("label")].find((x) => x.innerText.trim() === lab);
  const inp = l && document.getElementById(l.htmlFor);
  if (inp && !inp.checked) inp.click();
}
await sleep(300);
btn(/^Soát nhất quán$/).click();
for (let i = 0; i < 100 && !/Soát nhất quán:/.test(document.body.innerText); i++) await sleep(300);
const items = [...document.querySelectorAll("li")].map((li) => li.innerText).filter((x) => x.includes(TAG) || /HSKTQ|kiểu viết số|Ngoặc/.test(x));
out.diemCuaBai = items.map((x) => x.slice(0, 220));
out.coBaLoai = { kieuSo: items.some((x) => /Kiểu viết số không thống nhất/.test(x)), ngoac: items.some((x) => /Thiếu ngoặc đóng/.test(x)), vietTat: items.some((x) => /HSKTQ/.test(x)) };
// Bấm "Đến" ở điểm kiểu số rồi đọc đoạn đang chọn
const li = [...document.querySelectorAll("li")].find((x) => /Kiểu viết số không thống nhất/.test(x.innerText));
const den = li && [...li.querySelectorAll("button")].find((b) => /Đến/.test(b.innerText));
if (den) {
  den.click();
  await sleep(1200);
  out.den = await Word.run(async (ctx) => {
    const s = ctx.document.getSelection();
    s.load("text");
    await ctx.sync();
    return s.text.slice(0, 80);
  });
}
// Sửa kiểu số chắc chắn → xem trước → Áp dụng (→ Đồng ý nếu có hỏi)
btn(/^Sửa kiểu số chắc chắn$/).click();
for (let i = 0; i < 60 && ![...document.querySelectorAll("button")].filter((b) => /^Áp dụng$/.test(b.innerText.trim())).length; i++) await sleep(300);
await sleep(500);
out.xemTruoc = (document.body.innerText.match(/Sẽ sửa[^\n]*/) || [""])[0];
// Nút "Áp dụng" của khung xem trước đứng TRƯỚC nút "Áp dụng" của thể thức trang
const ap = [...document.querySelectorAll("button")].filter((b) => /^Áp dụng$/.test(b.innerText.trim()))[0];
ap.click();
await sleep(1500);
const dy = btn(/^Đồng ý, làm$/);
if (dy) {
  out.hoi = true;
  dy.click();
}
for (let i = 0; i < 60 && !/Thống nhất kiểu viết số:/.test(document.body.innerText); i++) await sleep(300);
out.ketQua = (document.body.innerText.match(/Thống nhất kiểu viết số:[^\n]*/) || [""])[0];
let txt = await textOf();
out.sau = txt.find((x) => x.includes(`Tiền phạt ${TAG}`));
out.revSau = await revCount();
// Hoàn tác
const hoan = btn(/^Hoàn tác: Thống nhất kiểu viết số/);
if (hoan) {
  hoan.click();
  for (let i = 0; i < 60 && !/Đã hoàn tác/.test(document.body.innerText); i++) await sleep(300);
}
txt = await textOf();
out.sauHoanTac = txt.find((x) => x.includes(`Tiền phạt ${TAG}`));
out.revSauHoanTac = await revCount();
// Dọn: gỡ các đoạn thử (không theo dõi)
await Word.run(async (ctx) => {
  ctx.document.load("changeTrackingMode");
  await ctx.sync();
  const mode = ctx.document.changeTrackingMode;
  ctx.document.changeTrackingMode = "Off";
  const ps = ctx.document.body.paragraphs;
  ps.load("items/text");
  await ctx.sync();
  ps.items.filter((p) => p.text.includes(TAG)).forEach((p) => p.delete());
  await ctx.sync();
  ctx.document.changeTrackingMode = mode;
  await ctx.sync();
});
await toChat();
return out;
