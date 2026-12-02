// Mức 3 (4.17.0) Chạy thật: nhờ AI dựng bài báo cáo tiến độ 4 slide có một biểu đồ cần nhấn cột, rồi đo bằng mã:
// tiêu đề (câu kết luận có số, ≤ 15 từ, không chấm cuối, không trùng), văn phong (biểu tượng cảm xúc, lời trao đổi), biểu đồ có chèn,
// cảnh báo style_warnings / spec_notes có hiện trên thẻ bước. Chụp ảnh từng slide mới (window.__anhM3), xong xóa slide thử.
// Đổi nguồn / model: window.__aidnCb = { nguon, model } hoặc { mienPhi: true } (đã chuyển chế độ Miễn phí bằng dot-9-chon.js). Không đọc kho lưu của khung.
// Chạy: node kiem-thu/cdp.mjs eval 9229 kiem-thu/cdp-lib.js kiem-thu/cdp-bai/muc3-ppt-chay-that.js
const ids = () =>
  PowerPoint.run(async (ctx) => {
    const s = ctx.presentation.slides;
    s.load("items/id");
    await ctx.sync();
    return s.items.map((x) => x.id);
  });
for (let i = 0; i < 60 && !btn(/^Model đang dùng/); i++) await sleep(300);
if (busy()) {
  btn(/^Dừng$/)?.click();
  for (let i = 0; i < 60 && busy(); i++) await sleep(500);
}
await toChat();
const cb = window.__aidnCb || {};
delete window.__aidnCb;
// cb.mienPhi: chế độ Miễn phí — không chọn model tay (vòng xoay tự chọn), chỉ ghi model đang dùng
const pk = cb.mienPhi ? { daChon: label(btn(/^Model đang dùng/)) } : await pick(cb.nguon || "openrouter", new RegExp(cb.model || "nemotron-3-ultra", "i"));
document.body.click();
await sleep(300);
if (pk.loi) return { loi: "Không chọn được model", chiTiet: pk };
btn(/^Hội thoại mới/)?.click();
await sleep(600);
const truoc = new Set(await ids());
const de =
  "Dựng bài trình chiếu 4 slide báo cáo tiến độ dự án nhà ở Hòa Bình cho ban giám đốc: (1) tổng quan; (2) pháp lý: đã có chủ trương đầu tư, chờ giao đất; " +
  "(3) biểu đồ cột doanh thu bán hàng theo quý năm 2026: Q1 12, Q2 30, Q3 18, Q4 22 (tỷ đồng), nhấn quý 2 là quý cao nhất, nguồn: Phòng Kinh doanh; " +
  "(4) vướng mắc và bước tiếp theo. Làm luôn vào bài đang mở.";
const r = await send(de, { tail: 3000, timeout: 420000 });
const moi = (await ids()).filter((id) => !truoc.has(id));
const out = { model: pk.daChon, giay: r.giay, hoi: r.asked, slideMoi: moi.length };
// Đọc từng slide mới: tiêu đề (ô chữ đầu), các chữ khác, có biểu đồ không, ảnh
const anh = [];
await PowerPoint.run(async (ctx) => {
  const slides = moi.map((id) => ctx.presentation.slides.getItem(id));
  slides.forEach((s) => s.shapes.load("items/type,items/name"));
  await ctx.sync();
  const texts = [];
  for (const s of slides) {
    const tx = s.shapes.items.filter((x) => !/Chart|Picture|Table|Unsupported/.test(String(x.type)));
    tx.forEach((x) => x.textFrame.textRange.load("text"));
    texts.push(tx);
  }
  await ctx.sync();
  out.slides = slides.map((s, i) => ({
    hinh: s.shapes.items.map((x) => String(x.type)),
    chu: texts[i].map((x) => x.textFrame.textRange.text).filter((t) => t.trim()),
  }));
  for (const s of slides) {
    const img = s.getImageAsBase64({ width: 960 });
    await ctx.sync();
    anh.push(img.value);
  }
});
window.__anhM3 = anh;
const tieuDe = out.slides.map((s) => s.chu[0] || "");
const tu = (t) => t.trim().split(/\s+/).filter(Boolean).length;
out.tieuDe = tieuDe;
out.do = {
  tieuDeCoSo: tieuDe.filter((t) => /\d/.test(t)).length,
  tieuDeQua15Tu: tieuDe.filter((t) => tu(t) > 15).length,
  tieuDeChamCuoi: tieuDe.filter((t) => /\.$/.test(t.trim())).length,
  tieuDeTrung: tieuDe.length - new Set(tieuDe.map((t) => t.toLowerCase().trim())).size,
  bieuTuongCamXuc: out.slides.some((s) => s.chu.some((t) => /\p{Extended_Pictographic}/u.test(t.replace(/[©®™]/g, "")))),
  loiTraoDoi: out.slides.some((s) => s.chu.some((t) => /theo (góp ý|yêu cầu) của|như (bạn|anh) yêu cầu|tôi đã/i.test(t))),
  coBieuDo: out.slides.some((s) => s.hinh.includes("Chart")),
  coNguon: out.slides.some((s) => s.chu.some((t) => /^Nguồn:/i.test(t.trim()))),
};
// Thẻ bước: có hiện cảnh báo văn phong / đặc tả không (detail của bước là message; cảnh báo nằm trong kết quả gửi model)
out.buoc = (document.body.innerText.match(/[✅❌⚠️] [^\n]{0,140}/g) || []).slice(-14);
out.khung = r.khung ? r.khung.slice(-1200) : tail(1200);
// Dọn: xóa slide mới
await PowerPoint.run(async (ctx) => {
  moi.forEach((id) => ctx.presentation.slides.getItem(id).delete());
  await ctx.sync();
});
return out;
