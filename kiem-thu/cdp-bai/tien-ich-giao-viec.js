// Giao một việc cho AI trong khung (hội thoại mới), tự bấm "Cho phép hết lần này" và "Làm tiếp" (tối đa 4 lần),
// trả về toàn bộ chữ của hội thoại (thẻ công cụ, câu trả lời, số lần gọi AI, token) để đối chiếu công cụ AI đã dùng.
// Lời giao việc đặt trong biến toàn cục YEU_CAU bằng một tệp .js ghép trước tệp này (xem tien-ich-qd-yeu-cau.js).
// Chạy: node kiem-thu/cdp.mjs eval 9229 kiem-thu/cdp-lib.js <tệp yêu cầu> kiem-thu/cdp-bai/tien-ich-giao-viec.js
await toChat();
btn(/^Hội thoại mới$/)?.click();
await sleep(800);
const model = label(btn(/^Model đang dùng/) || document.body).replace(/\s+/g, " ");
const t0 = Date.now();
const daHoi = [];
const r = await send(YEU_CAU, { timeout: 480000, tail: 200 });
daHoi.push(...(r.daHoi || []));
let lamTiep = 0;
for (; lamTiep < 4; lamTiep++) {
  const go = btn(/^Làm tiếp$/);
  if (!go) break;
  go.click();
  await sleep(800);
  const t1 = Date.now();
  while (busy() && Date.now() - t1 < 480000) {
    const allow = btn(/^Cho phép hết lần này$/) || btn(/^Cho phép$/);
    if (allow) {
      daHoi.push(allow.parentElement.parentElement.innerText.replace(/\n+/g, " | ").slice(0, 200));
      allow.click();
    }
    await sleep(400);
  }
  await sleep(1000);
}
// Chữ của khung chat: bỏ phần đầu khung (thanh trên) bằng cách cắt từ lời giao việc
const all = document.body.innerText;
const at = all.indexOf(YEU_CAU.slice(0, 40));
return { model, giay: Math.round((Date.now() - t0) / 1000), lamTiep, daHoi, hoiThoai: at >= 0 ? all.slice(at) : all.slice(-6000) };
