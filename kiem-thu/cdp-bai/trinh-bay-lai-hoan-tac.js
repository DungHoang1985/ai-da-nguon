// Bấm Hoàn tác của trang Tiện ích sau trinh-bay-lai.js; so chữ văn bản (bản hiện tại) với lúc trước khi trình bày lại,
// đếm sửa đổi chờ duyệt còn lại (phải 0 như lúc đầu).
// Chạy: node kiem-thu/cdp.mjs eval 9229 kiem-thu/cdp-lib.js kiem-thu/cdp-bai/trinh-bay-lai-hoan-tac.js
const truoc = window.__tblTruoc;
if (!truoc) return { loi: "Chưa chạy trinh-bay-lai.js trong phiên khung này" };
const u = btn(/^Hoàn tác:/);
if (!u) return { loi: "Không thấy nút Hoàn tác" };
const nhan = label(u);
u.click();
const t0 = Date.now();
while (!/Đã hoàn tác|Không hoàn tác hết/.test(document.body.innerText) && Date.now() - t0 < 120000) await sleep(400);
await sleep(800);
return await Word.run(async (ctx) => {
  const ps = ctx.document.body.paragraphs;
  ps.load("items");
  const tc = ctx.document.body.getTrackedChanges();
  tc.load("items");
  await ctx.sync();
  const t = ps.items.map((p) => p.getText());
  await ctx.sync();
  const sau = t.map((x) => String(x.value || "").replace(/[\r\u0007]+$/, "")).filter((x) => x.trim());
  const khac = [];
  for (let i = 0; i < Math.max(sau.length, truoc.length); i++) if (sau[i] !== truoc[i]) khac.push({ i, truoc: (truoc[i] || "").slice(0, 70), sau: (sau[i] || "").slice(0, 70) });
  const st = document.body.innerText;
  return { nhan, yNguyen: khac.length === 0, khac: khac.slice(0, 8), doanTruoc: truoc.length, doanSau: sau.length, suaDoiConLai: tc.items.length, doanRong: ps.items.length - sau.length, trangThai: st.slice(st.search(/Hoàn tác|Đã hoàn tác/), st.search(/Hoàn tác|Đã hoàn tác/) + 300) };
});
