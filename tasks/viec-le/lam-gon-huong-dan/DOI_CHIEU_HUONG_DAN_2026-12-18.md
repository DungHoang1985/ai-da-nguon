# Đối chiếu làm gọn tệp hướng dẫn tác tử — 18/12/2026

> Viết 18/12/2026 (ngày theo phiên làm việc) trên nhánh `DungHoang1985/gon-huong-dan`, mốc trước khi sửa `f2a1cf6` (`main`). Phiên sau kiểm lại trạng thái thật (`python tools/doi_chieu_huong_dan.py`, `python tools/dong_bo_agents.py --kiem`) trước khi làm tiếp. Kỹ năng nên gọi: không có.

## Kết quả

| Tệp | Trước | Sau |
| --- | --- | --- |
| `CLAUDE.md` (Claude Code nạp mọi phiên) | 94 dòng / 9.240 byte | 57 dòng / 5.547 byte |
| `.claude/rules/ma-nguon.md` (nạp khi đọc `src/`, `test/`, `kiem-thu/`) | — | 46 dòng / 3.997 byte |
| `AGENTS.md` (Codex, agy nạp mọi phiên) | 96 dòng / 9.458 byte | 104 dòng / 10.035 byte |

Byte đo theo dấu xuống dòng LF (như trong git). 70 quy tắc trước, 70 sau, không dòng nào đổi chữ; thêm 1 dòng chỉ đường trong `CLAUDE.md`. Codex không tiết kiệm được vì phải nhận bản đủ.

- Chuyển sang `.claude/rules/ma-nguon.md`: 4 quy tắc kỹ thuật (selftest cho công cụ Office, hỏi trước thao tác rủi ro, lịch sử chỉ thêm, đối chiếu tài liệu trước khi viết mã gọi API) và sơ đồ "Cấu trúc".
- Giữ ở gốc: bảng đọc `docs/quy-tac/` (đã là cách tách theo mảng có sẵn của dự án, không đụng), lệnh, nguồn mã, quy tắc làm việc, ba mức bằng chứng, không máy chủ riêng, kho công khai, tài khoản, thư mục `Wef` (xóa nhầm có thể xảy ra từ dòng lệnh mà không đọc tệp mã nào).
- `AGENTS.md`: lời "bản chép, hai tệp phải giống nhau" được thay bằng dòng "SINH TỰ ĐỘNG".

## Phép kiểm

- `python tools/doi_chieu_huong_dan.py`: 70 = 70, 0 lỗi. `--tu-kiem`: 5 ca cố ý sai đều trượt.
- `python tools/dong_bo_agents.py --kiem`: khớp (gồm glob `paths:` khớp tệp thật, mã nội dòng, trần 32 KiB). `--tu-kiem`: 8 ca cố ý sai đều trượt.
- Phép kiểm chạy tay, chưa gắn vào `npm test` hay CI (ngoài ranh giới việc này).

## Phạm vi nạp

- Quy tắc theo mảng chỉ nạp khi Claude Code đọc tệp khớp `paths:`. Phiên chỉ chạy lệnh tìm kiếm, hoặc chỉ tạo tệp mới, có thể không nạp; dòng 4 mục "Đọc khi mở phiên" chỉ đường đọc thẳng.
- `CLAUDE.md` thư mục cha/con của dự án: không thấy (đã tìm ở `D:/`, `C:/`, `C:/Users/Admin`, `C:/Users/Admin/orca` và các thư mục cha của worktree; tệp theo dõi trên `main` chỉ có một `CLAUDE.md` ở gốc). `C:/Users/Admin/.claude/CLAUDE.md` (toàn máy) vẫn nạp kèm, có ý trùng phần "không chiếm màn hình"; không sửa.

## Bảng dòng cũ → chỗ mới

| Dòng cũ (CLAUDE.md @f2a1cf6) | Chỗ mới | Ghi chú |
| --- | --- | --- |
| 3 | `CLAUDE.md` dòng 3 | y nguyên |
| 7–20 | `CLAUDE.md` dòng 7–20 | y nguyên |
| 24–26 | `CLAUDE.md` dòng 25–27 | y nguyên |
| 30–38 | `CLAUDE.md` dòng 31–39 | y nguyên |
| 42–72 | `.claude/rules/ma-nguon.md` dòng 16–46 | y nguyên |
| 76–82 | `CLAUDE.md` dòng 43–49 | y nguyên |
| 86 | `CLAUDE.md` dòng 53 | y nguyên |
| 87–90 | `.claude/rules/ma-nguon.md` dòng 9–12 | y nguyên |
| 91–94 | `CLAUDE.md` dòng 54–57 | y nguyên |
