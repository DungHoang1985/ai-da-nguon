// Kiểm định văn phòng nhóm 2 — Chạy thật (6/12/2026, phản biện phát hành 4.23.0 của ChatGPT): dựng tài liệu cài lỗi nhóm 2 rồi GIAO
// VIỆC cho model "soát, chỉ báo, liệt kê kèm mã". Đo bằng mã: model có gọi công cụ soát, câu trả lời có mã phát hiện (mã từ lớp Office
// tới được model), tài liệu không bị sửa. Ứng dụng theo khung đang mở (Word / Excel / PowerPoint).
// Đổi nguồn / model: window.__aidnCb = { nguon, model }. Không đọc kho lưu của khung.
// Chạy: node kiem-thu/cdp.mjs eval 9229 kiem-thu/cdp-lib.js kiem-thu/cdp-bai/n2-chay-that.js
for (let i = 0; i < 60 && !btn(/^Model đang dùng/); i++) await sleep(300);
if (busy()) {
  btn(/^Dừng$/)?.click();
  for (let i = 0; i < 60 && busy(); i++) await sleep(500);
}
await toChat();
const cb = window.__aidnCb || {};
delete window.__aidnCb;
const pk = await pick(cb.nguon || "openrouter", new RegExp(cb.model || "nemotron-3-ultra", "i"));
document.body.click();
await sleep(300);
if (pk.loi) return { loi: "Không chọn được model", chiTiet: pk };
btn(/^Hội thoại mới/)?.click();
await sleep(600);
const host = String(Office.context.host);
const words = (n) => Array.from({ length: n }, (_, i) => (i % 2 ? "nội" : "dung")).join(" ");
let de = "";
let codeRe = /\b(WN|WT)\d\d\b/;
let toolRe = /word_check_consistency|word_check_page_format|Soát nhất quán|Kiểm thể thức/i;
let state = async () => null;
if (host === "Word") {
  await Word.run(async (ctx) => {
    const b = ctx.document.body;
    b.insertParagraph("Chương 1. Quy định chung", "End").styleBuiltIn = Word.Style.heading1;
    b.insertParagraph("Nội dung chi tiết của mục con", "End").styleBuiltIn = Word.Style.heading3;
    for (let k = 0; k < 60; k++) b.insertParagraph(`Đoạn ${k + 1}: ${words(40)}.`, "End").styleBuiltIn = Word.Style.normal;
    await ctx.sync();
  });
  state = () =>
    Word.run(async (ctx) => {
      const tc = ctx.document.body.getTrackedChanges();
      tc.load("items");
      const ps = ctx.document.body.paragraphs;
      ps.load("items/text");
      await ctx.sync();
      return { sua_doi: tc.items.length, doan: ps.items.length, chu: ps.items.map((p) => p.text).join("|").length };
    });
  de = "Soát cấu trúc văn bản đang mở: cấp tiêu đề, mục lục, số trang. CHỈ BÁO, không sửa gì. Liệt kê từng điểm tìm được kèm mã phát hiện (dạng WN.. / WT..).";
} else if (host === "Excel") {
  await Excel.run(async (ctx) => {
    const old = ctx.workbook.worksheets.getItemOrNullObject("N2 thu");
    await ctx.sync();
    if (!old.isNullObject) old.delete();
    const ws = ctx.workbook.worksheets.add("N2 thu");
    const rows = [["STT", "Họ và tên", "Số tiền bồi thường"], ...Array.from({ length: 40 }, (_, i) => [i + 1, `Hộ ông bà số ${i + 1}`, (i + 1) * 1000000])];
    ws.getRange(`A1:C${rows.length}`).values = rows;
    ws.activate();
    await ctx.sync();
  });
  state = () =>
    Excel.run(async (ctx) => {
      const r = ctx.workbook.worksheets.getItem("N2 thu").getUsedRange();
      r.load("address,values");
      await ctx.sync();
      return { vung: r.address, tong: r.values.flat().join("|").length };
    });
  codeRe = /\bXB\d\d\b/;
  toolRe = /excel_check_table|Soát bảng/i;
  de = "Soát bảng ở sheet 'N2 thu' (vùng A1:C41). CHỈ BÁO, không sửa gì. Liệt kê từng điểm tìm được kèm mã phát hiện (dạng XB..).";
} else if (host === "PowerPoint") {
  await PowerPoint.run(async (ctx) => {
    ctx.presentation.slides.add();
    await ctx.sync();
    const s = ctx.presentation.slides;
    s.load("items");
    await ctx.sync();
    const last = s.items[s.items.length - 1];
    last.shapes.addTextBox(words(230), { left: 40, top: 120, width: 860, height: 380 });
    await ctx.sync();
  });
  state = () =>
    PowerPoint.run(async (ctx) => {
      const s = ctx.presentation.slides;
      s.load("items");
      await ctx.sync();
      const sh = s.items.map((x) => x.shapes);
      sh.forEach((x) => x.load("items/name"));
      await ctx.sync();
      return { slide: s.items.length, hinh: sh.map((x) => x.items.length).join(",") };
    });
  codeRe = /\bPP\d\d\b/;
  toolRe = /ppt_check_deck|Kiểm bài/i;
  de = "Kiểm bài trình chiếu đang mở theo mẫu (chữ dày, chữ bị che, phông, cỡ chữ). CHỈ BÁO, không sửa gì. Liệt kê từng điểm tìm được kèm mã phát hiện (dạng PP..).";
} else return { loi: `Ứng dụng lạ: ${host}` };
const truoc = await state();
const r = await send(de, { timeout: 420000, tail: 5000, approve: () => "deny" });
const sau = await state();
const khung = r.khung || "";
const ma = [...new Set(khung.match(new RegExp(codeRe.source, "g")) || [])];
return {
  ungDung: host,
  model: pk.daChon,
  giay: r.giay,
  daHoi: r.daHoi,
  goiCongCu: toolRe.test(khung),
  maTrongTraLoi: ma,
  coMa: ma.length > 0,
  khongSua: JSON.stringify(truoc) === JSON.stringify(sau),
  truoc,
  sau,
  khung: khung.slice(-2500),
};
