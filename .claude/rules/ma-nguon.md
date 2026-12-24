---
paths:
  - "src/**"
  - "test/**"
  - "kiem-thu/**"
---
## Quy tắc kỹ thuật khi sửa mã

- Thêm hoặc sửa công cụ Office: thêm bước vào `src/office/selftest*.ts`.
- Tài liệu nhà cung cấp và Office.js đổi nhanh: đối chiếu tài liệu chính thức hiện hành trước khi viết mã gọi API.

## Cấu trúc

Chỉ ghi chỗ tên tệp chưa nói đủ; danh sách đầy đủ thì liệt kê thư mục.

```
src/core/                lõi không phụ thuộc Office, kiểm thử bằng npm test
  agent/                 turn.ts (điều phối một lượt; giao diện chỉ gọi runTurn) · loop.ts (vòng tác tử, lịch sử chỉ thêm)
                         llm.ts (gom 3 kiểu API OpenAI / Anthropic / Gemini, thử lại, bộ nhớ đệm, khối suy nghĩ)
                         compaction.ts (tự tóm tắt) · history.ts (chuẩn hóa lịch sử khi đổi nguồn)
                         rotation.ts (xoay vòng nguồn miễn phí) · thinking.ts (Suy nghĩ kỹ)
  nguồn, model, chế độ   providers.ts (dialect, keyFrom, nguồn tự khai) · errors.ts (maskSecrets)
                         toolgroups.ts (nạp công cụ theo việc) · inputsize.ts (đo token)
  Word                   outline.ts (mục lục điều khoản) · worddiff.ts (sửa đoạn, Hoàn tác)
                         adminDoc.ts (văn bản hành chính, hợp đồng) · docxparas.ts (tệp .docx đính kèm)
  chung                  skillpack.ts (kỹ năng dựng sẵn) · crossapp.ts (ghi chéo)
  vn/                    xử lý chữ tiếng Việt
src/office/              công cụ Office.js, tên tệp theo ứng dụng (word…, excel…, ppt…)
                         tools.ts (chọn bộ công cụ theo ứng dụng) · excelTrail.ts (bọc nhật ký) · selftest*.ts (Tự kiểm tra)
src/taskpane/components/ giao diện khung bên
src/dialog/              dang-nhap.html/.ts — trang hộp thoại đăng nhập
test/unit/               mocha (dữ liệu mẫu ở test/fixtures/)
kiem-thu/                kiểm trong Office bằng mã (cdp.mjs, cdp-bai/, tệp thử, desktop ẩn)
cai-dat/                 tệp .cmd cài và gỡ add-in (registry WEF\Developer)
docs/                    quy-tac/ (quy tắc theo phần), bai-hoc.md, kiem-thu-office.md, so-sanh-claude-chinh-thuc.md
tasks/                   HANDOFF.md · ke-hoach-v4.md · dot/ · viec-le/ · luu/
```
