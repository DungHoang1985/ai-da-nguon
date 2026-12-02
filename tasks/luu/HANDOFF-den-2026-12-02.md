# HANDOFF — các mục chuyển ra ngày 2/12/2026 (trạng thái 4.13.2 → 4.16.0 và bước tiếp theo cũ)

Chuyển nguyên văn từ 	asks/HANDOFF.md để giữ tệp đó dưới 15 KB.

## Trạng thái (mục 1 cũ)

- 4.13.2 = mức 2 việc 5 phần Excel: `excel_format_range` trả chữ hiển thị (`display_preview`) và cảnh báo ô số có thể hiện "####" (ước theo cỡ chữ vì Office.js không trả "####" — đã đo) → coi như đã đọc lại. Chạy thật Trả phí (Claude Sonnet 5.5): AI thấy cảnh báo, tự giãn cột, không còn ô "####" (`tasks/viec-le/rea-claude-chinh-thuc/` mục 10).
- Nhóm 2 rà soát kiến trúc (`tasks/viec-le/ra-soat-kien-truc/ke-hoach-nhom-2.md`). **Nhóm 2 xong, phát hành ở 4.15.0** (gộp theo ý anh): bước 1 B9 `quirks`; 2a/2b tách `wordTools.ts` (2.482 → 853 dòng: `wordCore`, `wordRead`, `wordEdit`, `wordComments`); 4a/4b phần thuần của lượt ra `core/turnPrep.ts` và `prepareFreeRotation`, B5 chụp tài liệu chỉ khi có khung khác mở. Golden y nguyên; kiểm thử máy 1.072/1.072; bản cục bộ: Tự kiểm tra Word 43/43, Excel 44/44, PowerPoint 27/27; Chạy thật Trả phí (tệp đính kèm), Miễn phí (OpenRouter), ghi chéo và đọc chéo Excel ↔ Word đạt. Bước 3 (B8): anh quyết không làm.
- 4.13.3 = nhóm 3 rà soát kiến trúc: B10 mã Tự kiểm tra nạp khi bấm nút (gói khung 1.294 → 1.145 KB); B16 bỏ babel-loader + 6 gói thừa; B18 `Rich` / `Linked` ghi nhớ, `onNav` ổn định; B15 `eslint.config.mjs` riêng, `npm run lint` 0 lỗi / 285 cảnh báo Office.js, CI chặn khi có lỗi lint. tác tử phản biện: không lỗi nghiêm trọng, đã làm các điểm nên làm. Để lại: tách công cụ theo ứng dụng (phần còn lại của B10, cần nạp công cụ bất đồng bộ trong `Chat.tsx`).
- **Nhóm 4 bảo mật nhỏ (27/11, phát hành 4.16.0; Tự kiểm tra bản cục bộ 27/11 trên desktop ẩn: Word 43/43, Excel 44/44, PowerPoint 27/27, không có vi phạm CSP, CDP vẫn nối sau B21):** B11 `db.ts` báo xong ở `oncomplete`, `update()` đọc–sửa–ghi một giao dịch (mục lục hội thoại), mở IndexedDB lỗi → `FallbackKV` chuyển bộ nhớ tạm và khung chat báo; B17 CSP chèn lúc build (`csp-plugin.js`, mã băm script nội tuyến tính trên HTML đã rút gọn); B19 `tracked()` đòi WordApi 1.6; B20 bỏ đường dẫn máy trong kho + kiểm thử máy chặn tái phát, kế hoạch nội bộ chuyển ra `_luu-cuc-bo/ke-hoach-noi-bo/`; B21 `--remote-allow-origins` chỉ 127.0.0.1/localhost; B22 nguồn tự khai nạp ở hàm dựng `Storage` và sau khôi phục. B12: chỉ kho `ai-da-nguon` bật Pages (kiểm 27/11) — không bật Pages cho kho khác. Kiểm thử máy 1.086/1.086, lint 0 lỗi. Phản biện (tác tử phụ): đã sửa lỗi `fn` ném trong `update`, bỏ coi `onblocked` là hỏng, build dừng khi trang thiếu `<meta charset>`; để lại: CSP còn cho `*.microsoft.com` và `connect-src *` (cần thu hẹp sau khi đo trong Office), `untracked()` của wordAdmin (định dạng trang, không thuộc Hoàn tác) và `insertComment` không chặn dưới 1.6 (cố ý). Kiểm thêm dưới CSP: trang đăng nhập (mã nội tuyến, Office.js), worker pdf.js, đính kèm PDF đều đạt.

## Bước tiếp theo (mục 5 cũ)

0. Mức 3 xong (4.17.0): PowerPoint storyboard + văn phong (việc 10), biểu đồ theo đặc tả (việc 11). Để lại: chưa Chạy thật với model xem AI có ghi key_message và sửa theo style_warnings không (Miễn phí làm được, không tốn tiền); bỏ `sort` của biểu đồ (AI tự sắp số liệu). Một lần `npm test` trượt 1 ca ngay sau `git commit -am` (27/11), chạy lại 5 lần đều đạt, chưa rõ ca nào — gặp lại thì ghi tên ca. Chọn tiếp theo mục 1. Từ 27/11 anh giao tự triển khai và tự quyết phát hành; chỉ hỏi khi đổi kiến trúc, đụng tiền, mật khẩu, lộ thông tin.
1. Rà soát kiến trúc 20/11 đã xong hết (trừ B8 không làm, B14 giữ nguyên). Chọn tiếp: buổi kiểm bù (mục 2) hoặc việc tùy chọn (mục 3). Để lại từ 4.18.0: `gateCut` vẫn tính trong hàm cập nhật trạng thái React (như cũ, an toàn vì runTurn chờ mạng); bộ công cụ Word của khung chat và của Tự kiểm tra là hai bản riêng (như trước), chỉ chặn chạy cùng lúc bằng `aiBusy`. Còn để sau: khối `onEvent` của `Chat.tsx`, tách công cụ theo ứng dụng (B10 phần 2). 4.13.3 đã phát hành, Tự kiểm tra đạt. 4.13.2 xong (phát hành, Tự kiểm tra, Chạy thật đạt). 4.13.1 xong (Tự kiểm tra đạt; Chạy thật Trả phí 26/11, Anthropic · Claude Sonnet 5.5: AI tự soát trước khi ghi, căn cứ chưa kiểm được nói rõ; 6/6 tiêu chí — `tasks/viec-le/rea-claude-chinh-thuc/` mục 9). Chọn tiếp: mức 2 của báo cáo, hoặc nhóm 3 rà soát kiến trúc (khung mở nhanh hơn), hoặc lập kế hoạch nhóm 2.

## Bảng phiên bản 4.13.2 → 4.15.0 (chuyển từ HANDOFF 2/12/2026)

| Bản | Ngày | Nội dung | Chi tiết |
|---|---|---|---|
| 4.15.0 | 26/11 | Nhóm 2: B9 quirks, tách wordTools.ts, phần thuần của lượt ra lõi, B5. Golden y nguyên | `tasks/viec-le/ra-soat-kien-truc/ke-hoach-nhom-2.md` |
| 4.13.4 | 26/11 | Nhóm 2 bước 0: vá lệnh ghi chéo chen ngang; golden 75 ca giữ nguyên thứ gửi model | `tasks/viec-le/ra-soat-kien-truc/ke-hoach-nhom-2.md` |
| 4.13.3 | 26/11 | Nhóm 3 rà soát kiến trúc: gói khung −148 KB (Tự kiểm tra tách riêng), bỏ babel, ghi nhớ khung chat, lint chạy được và vào CI | `tasks/viec-le/ra-soat-kien-truc/` |
| 4.13.2 | 26/11 | Excel: lệnh định dạng trả chữ hiển thị và cảnh báo ô số bị "####" (ước theo số đo tự giãn cột). Kiểm thử máy 967/967, Tự kiểm tra Excel 44/44 | `docs/quy-tac/excel.md` |

## Bài học chuyển từ HANDOFF (2/12/2026)

- (25/11/2026) Gói `pivot.claude.ai/m-addin` (9,8 MB, một tệp) làm REA `analyze_javascript_application` chạm trần trạng thái bí danh; `recover_javascript_sources` cần Linux. Cách chạy được: phân tích cú pháp bằng `acorn` (không chạy mã) và trích chuỗi dài — lời nhắc hệ thống từng ứng dụng nằm nguyên văn trong gói. Script ở `_luu-cuc-bo/rea-claude-office-2026-11-25/strings.cjs`.

## Dòng phiên bản chuyển từ HANDOFF (2/12/2026)

| Bản | Ngày | Nội dung | Chi tiết |
|---|---|---|---|
| 4.16.0 | 27/11 | Nhóm 4 bảo mật nhỏ: B11 lưu hội thoại an toàn, B17 CSP, B19 Word dưới 1.6 không ghi, B20 bỏ đường dẫn máy, B21, B22 | `tasks/viec-le/ra-soat-kien-truc/ra-soat-kien-truc-2026-11-20.md` |
| 4.17.0 | 27/11 | Mức 3 PowerPoint: storyboard (key_message, đọc lại tiêu đề), soát văn phong / cỡ chữ / tiêu đề bằng mã trong kết quả công cụ (`pptStyle.ts`), biểu đồ theo đặc tả (unit, source, highlight). Chặn lỗi `\b` sát chữ có dấu bằng kiểm thử máy | `tasks/viec-le/rea-claude-chinh-thuc/` mục 6–7 |
