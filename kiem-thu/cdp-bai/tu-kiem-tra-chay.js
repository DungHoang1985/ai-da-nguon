// Bấm "Chạy tự kiểm tra" ở trang Cài đặt rồi chờ xong, trả tổng kết và các bước (ứng dụng đang mở: Word, Excel hoặc PowerPoint).
// Không đọc kho lưu của khung. Chạy trên tài liệu thử: node kiem-thu/cdp.mjs eval 9229 kiem-thu/cdp-lib.js kiem-thu/cdp-bai/tu-kiem-tra-chay.js
// Lọc bước theo tên: window.__aidnTk = { loc: "Soát bảng" } (chỉ ảnh hưởng phần trả về, bộ tự kiểm tra vẫn chạy đủ).
const cfg = window.__aidnTk || {};
delete window.__aidnTk;
await toChat();
const caiDat = btn(/Cài đặt/);
caiDat.click();
for (let i = 0; i < 40 && !btn(/^Chạy tự kiểm tra$/); i++) await sleep(300);
btn(/^Chạy tự kiểm tra$/).click();
const t0 = Date.now();
await sleep(1500);
for (let i = 0; i < 1200 && !/\d+\/\d+ bước đạt/.test(document.body.innerText); i++) await sleep(500);
const text = document.body.innerText;
const tong = (text.match(/(Tất cả đạt|\d+ lỗi) · \d+\/\d+ bước đạt/) || [""])[0];
const buoc = (text.match(/[✅❌➖] [^\n]+/g) || []).map((x) => x.slice(0, 400));
const loi = buoc.filter((x) => x.startsWith("❌"));
await toChat();
return { tong, giay: Math.round((Date.now() - t0) / 1000), loi, chon: cfg.loc ? buoc.filter((x) => x.includes(cfg.loc)) : undefined, soBuoc: buoc.length };
