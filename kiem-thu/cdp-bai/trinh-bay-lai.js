// Trình bày lại văn bản hành chính bằng nút trên trang Tiện ích (không AI, 2/12/2026): Xem trước → Áp dụng → Đồng ý.
// Đếm yêu cầu mạng ra ngoài khung trong lúc bấm (phải 0: tiện ích chạy bằng mã). Lưu chữ văn bản trước khi ghi vào
// window.__tblTruoc để trinh-bay-lai-hoan-tac.js so lại sau Hoàn tác.
// Chạy sau tien-ich-qd-dung.js: node kiem-thu/cdp.mjs eval 9229 kiem-thu/cdp-lib.js kiem-thu/cdp-bai/trinh-bay-lai.js
const chu = () =>
  Word.run(async (ctx) => {
    const ps = ctx.document.body.paragraphs;
    ps.load("items");
    await ctx.sync();
    const t = ps.items.map((p) => p.getText());
    await ctx.sync();
    return t.map((x) => String(x.value || "").replace(/[\r\u0007]+$/, "")).filter((x) => x.trim());
  });
const ngoai = () => performance.getEntriesByType("resource").filter((e) => !e.name.startsWith(location.origin)).map((e) => e.name.replace(/\?.*$/, ""));
const cho = async (re, ms = 60000) => {
  const t0 = Date.now();
  while (!re.test(document.body.innerText) && Date.now() - t0 < ms) await sleep(300);
  return re.test(document.body.innerText);
};
const theCo = (re) => [...document.querySelectorAll("div")].filter((d) => re.test(d.innerText || "")).sort((a, b) => a.innerText.length - b.innerText.length)[0];

await toChat();
if (!btn(/^Tiện ích$/)) return { loi: "Không thấy nút Tiện ích" };
btn(/^Tiện ích$/).click();
await sleep(1200);
window.__tblTruoc = await chu();
const mangTruoc = ngoai().length;
const card = theCo(/Trình bày lại văn bản hành chính \(NĐ30\)[\s\S]*Xem trước/);
const xem = card && [...card.querySelectorAll("button")].find((b) => /^Xem trước$/.test(label(b)));
if (!xem) return { loi: "Không thấy nút Xem trước của thẻ Trình bày lại" };
xem.click();
const coXem = await cho(/Xem trước trình bày lại:|Xem trước — Trình bày lại văn bản:/);
const the = theCo(/Xem trước trình bày lại:[\s\S]*Áp dụng/);
const xemTruoc = the ? the.innerText : document.body.innerText.slice(-1500);
const ad = the && [...the.querySelectorAll("button")].find((b) => /^Áp dụng$/.test(label(b)));
if (!coXem || !ad) return { loi: "Xem trước không ra thẻ Áp dụng", xemTruoc };
ad.click();
await sleep(800);
const hoi = theCo(/Đồng ý, làm/);
const cauHoi = hoi ? hoi.innerText.slice(0, 400) : "(không hỏi)";
btn(/^Đồng ý, làm$/)?.click();
const xong = await cho(/Trình bày lại văn bản hành chính: /, 120000);
await sleep(500);
const sau = await chu();
const st = document.body.innerText;
const at = st.indexOf("Trình bày lại văn bản hành chính: ");
return {
  xong,
  xemTruoc: xemTruoc.slice(0, 2500),
  cauHoi,
  ketQua: at >= 0 ? st.slice(at, at + 900) : st.slice(-900),
  mangRaNgoai: ngoai().slice(mangTruoc),
  doanTruoc: window.__tblTruoc.length,
  doanSau: sau.length,
  nutHoanTac: label(btn(/^Hoàn tác:/) || document.body).slice(0, 80),
};
