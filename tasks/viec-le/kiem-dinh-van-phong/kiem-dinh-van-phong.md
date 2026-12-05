# Kiểm định văn phòng: 12 phép kiểm tài liệu (5–6/12/2026, bản 4.23.0)

Nhánh `dot-kiem-dinh-van-phong`. Các phép kiểm này **chỉ báo** (trừ vài chỗ sửa có Hoàn tác đã có từ nhóm 1) và ưu tiên **không báo nhầm**. Quy tắc từng phần ghi ở `docs/quy-tac/word.md`, `excel.md`, `powerpoint.md`. Sổ mã phát hiện ghi ở `docs/quy-tac/ma-phat-hien.md` (sinh từ `src/core/findingcodes.ts`).

Bản chọn phương án Q1–Q12, gói gửi kiểm toán và câu trả lời của AI nằm ở `_luu-cuc-bo/phoi-hop-ai/` trên máy, ngoài Git. Trong đó, `2026-12-05-phuong-an-kiem-dinh/XU-LY.md` là bảng chốt phương án.

## Nhóm 1 (commit `0902fc6`, sửa theo kiểm toán `dc2ff5c`)

- **Word:** dấu cách không ngắt (`nonbreak.ts`); kiểm thể thức NĐ30 trên văn bản có sẵn (`nd30check.ts`, chỉ tự chạy với văn bản hành chính); bảng và ảnh tràn vùng in, lặp hàng tiêu đề (`pageobjects.ts`, `wordObjects.ts`).
- **Excel:** NPV chiết khấu cả năm 0 (`modelaudit.ts`); ô trộn và Căn giữa qua vùng chọn (`mergedcells.ts`).
- **PowerPoint:** tương phản màu chữ và nền (`deckcheck.ts`).

## Nhóm 2 (commit `1925757`, `dcfc6a7`, `af63ed4`)

- **Word** (`docstructure.ts`): tiêu đề nhảy cấp; mục lục lệch tiêu đề; thiếu số trang hoặc số trang đặt ở chân trang (NĐ30).
- **Excel:**
  - `tablecheck.ts`: bảng dài chưa cố định dòng tiêu đề (`not_frozen`), chữ bị cắt (`clipped_text`).
  - `printcheck.ts`: cột tràn trang in thứ 2.
- **PowerPoint** (`deckcheck.ts`): slide quá 200 tiếng, chuỗi từ 3 slide dày chữ, chữ bị hình che.
- **Sổ mã phát hiện dùng chung** (Q10 C): PP, XB, XM, WN, WT.

## Kiểm toán nhóm 2 (6/12/2026)

- **Bên kiểm:**
  - Gemini qua antigravity (`hoi_ai.py`): 5 Nặng, 10 Vừa, 4 Nhẹ.
  - ChatGPT web, chia 2 phần (lý do: Codex CLI hết hạn mức): 1 Nặng, 10 Vừa.
- **Bảng chốt:** `_luu-cuc-bo/phoi-hop-ai/2026-12-06-kiem-toan-nhom-2/XU-LY.md`, đã đối chiếu mã thật cho từng điểm.
- **Năm điểm Nặng đã sửa:**
  1. Mã XB, XM, PP bị rơi ở lớp Office của cả ba công cụ. Nay ánh xạ qua hàm lõi có kiểm thử; Tự kiểm tra khẳng định mọi điểm có mã.
  2. Danh mục bảng, hình (TOC `\c`, `\a`) bị coi là mục lục.
  3. Văn bản NĐ30 một trang bị báo "số trang ở chân trang".
  4. Hoàn tác Word dừng giữa chừng khi một bước lỗi.
  5. `frozenRowsOf` hiểu sai địa chỉ một ô. Đo trong Excel thật bằng COM: `freezeAt(B3)` giữ chính hàng 3.
- **Điểm Vừa và Nhẹ:** 21 điểm nhận, 7 điểm bác kèm lý do trong `XU-LY.md`. Một điểm để đợt sau: nhóm mã XP cho mọi điểm của phép soát bản in Excel.
- **Kiểm:**
  - `npm test`: 1.707 đạt; tsc 0 lỗi; lint 0 lỗi.
  - Tự kiểm tra bản cục bộ v4.23 trên desktop ẩn: Word 48/48, Excel 53/53, PowerPoint 30/30.
- **Còn để lại:**
  - Ô giữ chỗ Content chứa ảnh, bảng nằm trên khung chữ chưa tính là che.
  - Hình tô chuyển sắc, hoa văn, nhóm không tính là che (cố ý, để không báo nhầm).
  - `textOrientation` mới qua được Tự kiểm tra (phép kiểm chữ bị cắt vẫn chạy); chưa đo riêng ô xoay chữ.

## Phản biện quyết định phát hành 4.23.0 (6/12/2026)

- **Kết luận hai bên:**
  - Gemini: "Phát hành được" (0 Nặng).
  - ChatGPT web: "Chưa phát hành", chặn ở 2 điểm Nặng: chưa Chạy thật với model; Hoàn tác Word chưa thử gây lỗi.
- **Bảng xử lý:** `_luu-cuc-bo/phoi-hop-ai/2026-12-06-phat-hanh-4-23/XU-LY.md`.
- **Đã làm:**
  - Chạy thật (bài `kiem-thu/cdp-bai/n2-chay-that.js`, OpenRouter · Nemotron 3 Ultra, giao việc "soát, chỉ báo, kèm mã"):

    | Ứng dụng | Mã trong câu trả lời | Tài liệu sau khi soát |
    |---|---|---|
    | Word | WN11, WT01 | 0 sửa đổi |
    | Excel | XB14, XB15 | Vùng không đổi |
    | PowerPoint | PP10, PP01 | Slide không đổi |

  - Tự kiểm tra Word gây lỗi Hoàn tác: xóa bảng giữa lệnh đổi lề kèm thu bảng, rồi Hoàn tác. Lề vẫn về như cũ, có báo bảng không trả được. Ca cố ý sai (vòng Hoàn tác cũ) trượt.
  - Ca âm tính mới:
    - Excel: ô xoay chữ 90° không báo cắt chữ; `freezeAt("A1")` không báo chưa cố định.
    - Word: chân trang chỉ có NUMPAGES không báo "số trang ở chân trang". PAGE ở chân trang, đầu trang chỉ có NUMPAGES thì báo WT02.
  - Sửa nhỏ theo Gemini:
    - Đầu trang chỉ có NUMPAGES không còn che lỗi PAGE ở chân trang (`headerPage`).
    - Câu báo che chữ ghi "dưới 1%" thay cho "0%".
  - Chặn bằng máy lỗi "khung còn chạy gói build trước" trong `cdp.mjs eval`.
- **Kiểm sau sửa:**
  - `npm test`: 1.709 đạt; tsc 0 lỗi; lint 0 lỗi.
  - Tự kiểm tra bản cục bộ: Word 48/48, Excel 53/53, PowerPoint 30/30.
- **Vòng 2:** gửi bằng chứng trên cho ChatGPT trong cùng chat. Kết luận: "Phát hành được", 0 Nặng. Để đợt sau: Chạy thật luồng sửa (Track Changes, hỏi trước khi ghi, Hoàn tác) và thử thêm model, nhà cung cấp khác.
- **Phát hành:**
  - `main@1137012` → `gh-pages@a5625d5`; CI xanh trên đúng commit đó.
  - Pages phục vụ `taskpane.cebbf018.js`, trùng với bản build cục bộ.
  - Tự kiểm tra trên bản đã phát hành (`--ban-khac`, vì gói `react` của CI khác mã băm bản cục bộ; số phiên bản v4.23 tự kiểm trong bài): Word 48/48, Excel 53/53, PowerPoint 30/30.
