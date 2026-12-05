// 5/12/2026: chạy `cdp.mjs serve` trước khi Office mở khung thì serve thoát ngay ("fetch failed") và bài thử lặng lẽ chạy bản ĐÃ PHÁT HÀNH
// (lần hai sau bài học "serve tắt theo Word"). cdp.mjs eval so số phiên bản ở đầu khung với package.json; khác thì không chạy bài.
// Chữ "v4.21" ở đầu khung: bản x.y.0 hiện "x.y", bản khác hiện đủ (src/core/version.ts displayVersion).
export function hienThi(v) {
  const m = /^(\d+)\.(\d+)\.(\d+)(.*)$/.exec(String(v).trim());
  if (!m) return String(v);
  return m[3] === "0" && !m[4] ? `${m[1]}.${m[2]}` : String(v);
}

/** Trả câu lỗi khi khung chạy bản khác mã đang dựng; null khi khớp hoặc không đọc được số trong khung. */
export function kiemPhienBan(chuKhung, banGoi) {
  const m = /AI Đa Nguồn\s*v(\d+\.\d+(?:\.\d+)?\S*)/.exec(String(chuKhung || ""));
  if (!m) return null;
  const mongDoi = hienThi(banGoi);
  return m[1] === mongDoi
    ? null
    : `Khung đang chạy v${m[1]}, mã đang dựng là v${mongDoi}: chưa nạp bản cục bộ (chạy lại "cdp.mjs serve" SAU khi Office mở khung, rồi tải lại). Muốn thử chính bản khác này thì thêm --ban-khac.`;
}
