---
paths:
  - "src/**"
  - "test/**"
  - "kiem-thu/**"
---
## Quy tắc kỹ thuật khi sửa mã

- Thêm hoặc sửa công cụ Office: thêm bước vào `src/office/selftest*.ts`.
- Thao tác rủi ro (ghi đè ô có dữ liệu, xóa ô/đoạn/slide/sheet, chấp nhận hoặc từ chối tất cả sửa đổi) luôn hỏi người dùng kèm lý do. Word luôn ghi Track Changes.
- Lịch sử hội thoại gửi model là **chỉ thêm**: không sửa, không cắt tin nhắn cũ giữa hai lần tóm tắt; lời nhắc hệ thống không chứa thứ hay đổi (ngày giờ, trạng thái tài liệu). Sửa khác đi là mất bộ nhớ đệm (tốn tiền) — kiểm thử chặn ở `test/unit/dot0b.test.ts`.
- Tài liệu nhà cung cấp và Office.js đổi nhanh: đối chiếu tài liệu chính thức hiện hành trước khi viết mã gọi API.

## Cấu trúc

```
src/core/                lõi không phụ thuộc Office, kiểm thử bằng npm test
  agent/                 turn.ts (điều phối một lượt; giao diện chỉ gọi runTurn) · loop.ts (vòng tác tử, lịch sử chỉ thêm)
                         llm.ts (gom 3 kiểu API OpenAI / Anthropic / Gemini, thử lại, bộ nhớ đệm, khối suy nghĩ)
                         prompt.ts · compaction.ts (tự tóm tắt) · history.ts (chuẩn hóa lịch sử khi đổi nguồn)
                         rotation.ts (xoay vòng nguồn miễn phí) · thinking.ts (Suy nghĩ kỹ) · types.ts
  nguồn, model, chế độ   providers.ts (dialect, keyFrom, nguồn tự khai) · models.ts · catalog.ts · modes.ts
                         toolgroups.ts (nạp công cụ theo việc) · inputsize.ts (đo token) · providerCheck.ts
                         oauth.ts · credits.ts · errors.ts (maskSecrets) · sse.ts
  Word                   outline.ts (mục lục điều khoản) · worddiff.ts (sửa đoạn, Hoàn tác) · consistency.ts
                         compare.ts · pageformat.ts · formfill.ts · adminDoc.ts (văn bản hành chính, hợp đồng)
                         docxparas.ts (tệp .docx đính kèm) · claims.ts · textcheck.ts · legalcheck.ts
  Excel                  auditlog.ts · formularisk.ts · modelaudit.ts · goalseek.ts · datetext.ts · table.ts
  PowerPoint             deckcheck.ts · tablefit.ts · imagefit.ts
  chung                  memory.ts · skills.ts · skillpack.ts (kỹ năng dựng sẵn) · crossapp.ts (ghi chéo)
                         attachedFiles.ts · attachments.ts · pdfPages.ts · pdfRender.ts
                         conversations.ts · db.ts · storage.ts · backup.ts · share.ts · refs.ts · keys.ts · version.ts
src/office/              công cụ Office.js
  Word                   wordTools.ts · wordReview.ts · wordAdmin.ts · wordForm.ts · selftestWord.ts
  Excel                  excelTools.ts · excelCore.ts · excelAdvanced.ts · excelModel.ts · excelTrail.ts (bọc nhật ký) · selftestExcel.ts
  PowerPoint             pptTools.ts · pptCore.ts · pptAdvanced.ts · pptDesign.ts
  chung                  tools.ts (chọn bộ công cụ theo ứng dụng) · common.ts · crossExec.ts · host.ts · navigate.ts
                         dialog.ts · util.ts · selftest.ts · selftestPdf.ts
src/taskpane/components/ App.tsx · Chat.tsx · Settings.tsx · ModelPicker.tsx · SignInCard.tsx · ProviderCheck.tsx · BackupCard.tsx
src/dialog/              dang-nhap.html/.ts — trang hộp thoại đăng nhập
test/unit/               mocha (dữ liệu mẫu ở test/fixtures/)
kiem-thu/                kiểm trong Office bằng mã (cdp.mjs, cdp-bai/, tệp thử, desktop ẩn)
cai-dat/                 tệp .cmd cài và gỡ add-in (registry WEF\Developer)
docs/                    quy-tac/ (quy tắc theo phần), bai-hoc.md, kiem-thu-office.md, so-sanh-claude-chinh-thuc.md
tasks/                   HANDOFF.md · ke-hoach-v4.md · dot/ · viec-le/ · luu/
```
