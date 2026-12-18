# Đối chiếu làm gọn tệp hướng dẫn tác tử — 18/12/2026

> Viết lại 18/12/2026 sau đợt kiểm mù và «sửa gốc» (anh Dũng chốt 18/12). Phiên sau kiểm lại trạng thái thật (`python tools/dong_bo_agents.py --kiem`, `python tools/doi_chieu_huong_dan.py`) trước khi làm tiếp. Kỹ năng nên gọi: không có. Chưa gộp nhánh chính, chưa push.

## Kết luận

Quy tắc trước 70 · sau 70 (không tính 0 dòng BO, 2 dòng THEM) · lỗi 0.

**Luật mới, máy kiểm:** quy tắc an toàn (không chiếm màn hình, không đẩy/phát hành, bí mật/mật khẩu/khóa API, chi phí, xóa/khó đảo ngược, chống câu lệnh chèn trong dữ liệu, không đưa dữ liệu ra ngoài, git), quy tắc theo lời hội thoại và lệnh git/gh luôn ở CLAUDE.md gốc. Dòng có từ khóa (`TU_KHOA`) mà nằm trong rule có `paths:` thì `--kiem` trượt; dòng chỉ mô tả thì ghi nguyên văn kèm lý do ở `NGOAI_LE`.

**Đã chuyển về gốc:** 2 quy tắc: hỏi trước thao tác rủi ro (ghi đè, xóa) và lịch sử gửi model chỉ thêm (tốn tiền).

## Đo (LF)

| Tệp | Gốc (@f2a1cf6) | Sau làm gọn lần 1 | Sau sửa gốc |
| --- | --- | --- | --- |
| CLAUDE.md | 94 dòng / 9.240 byte | 57 dòng / 5.547 byte | 59 dòng / 6.100 byte |
| AGENTS.md | 96 dòng / 9.458 byte | 104 dòng / 10.035 byte | 104 dòng / 10.035 byte |
| `.claude/rules/ma-nguon.md` | không có | 46 dòng / 3.997 byte | 44 dòng / 3.444 byte |

## Điểm kiểm mù đã xử lý

| Điểm | Xử lý |
| --- | --- |
| VỪA: xóa tệp rule vẫn qua; chưa gắn `npm test`/CI | `RULE_BAT_BUOC`; 2 ca mocha trong `npm test` (CI chạy `npm test`). |
| NHẸ: `THEM` chỉ so tiền tố; thiếu ca xóa rule; `khop()` sai `**/` | THEM ghim nguyên dòng và tệp; có ca xóa rule; `**/` khớp cả cấp trực tiếp. |

## Phép kiểm

| Lệnh | Bắt gì |
| --- | --- |
| `python tools/dong_bo_agents.py --kiem` | AGENTS.md lệch hoặc quá 32 KiB; thiếu/thừa tệp rule; khung hỏng; `paths:` lệch danh sách ghim hoặc glob không khớp tệp thật; luật an toàn; mã nội dòng cắt đôi |
| `python tools/dong_bo_agents.py --tu-kiem` | bản chép nguyên phải đạt; xóa từng tệp rule, sai `paths:`, từng nhóm từ khóa an toàn, sửa tay AGENTS.md… đều phải trượt đúng lý do |
| `python tools/doi_chieu_huong_dan.py` | so mọi dòng không trống với bản @f2a1cf6; số dòng từng tệp; khối ``` liền mạch; gọi luôn `--kiem` |
| `python tools/doi_chieu_huong_dan.py --tu-kiem` | xóa, sửa, thêm (kể cả sau dấu `>`) ở TỪNG dòng; xóa từng tệp rule; thay dòng 3; chuyển dòng sang rule |
| `npm test` | `test/unit/huong-dan-tac-tu.test.ts`: chạy `--kiem` và `--tu-kiem` |

Phép đối chiếu là bằng chứng của đợt làm gọn: sửa quy tắc về sau thì phép kiểm thường trực là `--kiem`; muốn đối chiếu vẫn đạt thì khai thêm vào `BO`/`THEM`/`SO_DONG`.

## Giới hạn còn lại

- Luật an toàn dựa trên từ khóa: quy tắc an toàn viết bằng chữ khác thì máy không nhận ra. Thêm rule mới vẫn phải đọc bằng mắt.
- Chưa mở phiên đo `/context` để xác nhận Claude Code thực sự nạp đúng rule theo `paths:`.
- Chạy mocha riêng `tai-lieu.test.ts` và `huong-dan-tac-tu.test.ts`, `tsc --noEmit -p .`, eslint tệp mới (qua liên kết tạm tới `node_modules` của `D:\ADD IN`, đã gỡ); không chạy cả `npm test`.
- Test mới gọi Python và git: máy chạy `npm test` cần có cả hai (máy CI `ubuntu-latest` có sẵn, chưa chạy thử trên CI vì không push).

## Bảng dòng cũ → chỗ mới

| Dòng cũ (CLAUDE.md @f2a1cf6) | Chỗ mới |
| --- | --- |
| 1–20 | `CLAUDE.md` dòng 1–20 |
| 22–38 | `CLAUDE.md` dòng 23–39 |
| 40–72 | `.claude/rules/ma-nguon.md` dòng 12–44 |
| 74–86 | `CLAUDE.md` dòng 41–53 |
| 87 | `.claude/rules/ma-nguon.md` dòng 9 |
| 88–89 | `CLAUDE.md` dòng 54–55 |
| 90 | `.claude/rules/ma-nguon.md` dòng 10 |
| 91–94 | `CLAUDE.md` dòng 56–59 |

Dòng cũ không còn y nguyên (BO):

| Dòng cũ | Lý do |
| --- | --- |

Dòng mới (THEM):

| Tệp | Dòng |
| --- | --- |
| `CLAUDE.md` | 4. Sơ đồ mã và quy tắc kỹ thuật khi sửa mã: `.claude/rules/ma-nguon.md` (Claude Code tự nạp khi đọc tệp trong `src/`, `test/`, `kiem-thu/`; cần sớm hơn thì đọc thẳng). |
| `.claude/rules/ma-nguon.md` | ## Quy tắc kỹ thuật khi sửa mã |
