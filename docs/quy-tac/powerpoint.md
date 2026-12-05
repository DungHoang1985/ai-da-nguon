# Quy tắc PowerPoint — đọc trước khi sửa mã PowerPoint

Đã thăm dò trong Office; **không làm trái**.

## Bảng (thăm dò 22/11/2026, `tasks/viec-le/sua-22-11/sua-22-11.md`)

- Cỡ chữ bảng đặt bằng `cell.font.size` từng ô SAU khi thêm (PowerPointApi 1.9) — `uniformCellProperties` làm mất kiểu bảng.
- Không gán tên phông cho ô bảng (để theo chủ đề của mẫu).
- Chiều cao thật của bảng là `shape.height` (đọc ngay sau `sync`); `rowHeight` chỉ là mức tối thiểu.
- `ppt_add_table` tự co chữ tới 10 pt cho vừa slide và báo `box`, `fits`.

## Xóa và ghi đè (4.11.13)

- Xóa slide / hình chỉ khi đã xuất được slide để Hoàn tác (`exportSlide`); không xuất được thì dừng trước lệnh `delete()` (có kiểm thử chặn).
- Ghi đè chữ (anh chọn 25/11/2026): chỉ hỏi khi THAY hoặc XÓA chữ dài đang có — hình trên 200 ký tự, ô bảng trên 100 ký tự (`longOverwrite` trong `src/office/util.ts`); chữ ngắn, hoặc chữ mới vẫn chứa nguyên chữ cũ, thì không hỏi.

## Giới hạn API (Đợt 3, bảng ở `tasks/dot/dot-3/dot-3.md`)

- Không có API cho ghi chú diễn giả, số liệu của biểu đồ đã có, phông chủ đề (đọc từ gói của slide xuất ra), xóa bố cục.
- Hình trùng tên phải chỉ bằng số thứ tự.
- Số đo đưa cho AI phải sát với cái mắt thấy (so vùng chữ, không so khung rỗng).

## Xem lại sau khi sửa bố cục (4.12.0, `tasks/viec-le/rea-claude-chinh-thuc/`)

- Lệnh làm đổi bố cục mang cờ `needsLook` (danh sách `PPT_NEEDS_LOOK` trong `pptTools.ts`); `ppt_get_slide_image` và `ppt_check_deck` mang cờ `look`. Thêm công cụ ghi đổi bố cục mới thì thêm vào danh sách (kiểm thử chặn tên lạ).
- Danh sách lỗi khách quan khi nhìn ảnh (`SLIDE_CHECKLIST`, `pptDesign.ts`) đi trong KẾT QUẢ công cụ, không trong lời nhắc hệ thống (giữ trần ký tự). Chỉ lỗi khách quan, không chấm thẩm mỹ; tối đa 3 vòng sửa cho cùng một lỗi rồi hỏi.

## Sửa chữ có sẵn giữ định dạng — tiện ích chữ (thăm dò 5/12/2026, `src/office/pptText.ts`)

- `textRange.getSubstring(at, len).text = x` thay đúng khúc đó; chữ quanh đó giữ định dạng (đậm, màu), chữ mới nhận định dạng của khúc bị thay. Sửa chữ có sẵn thì chỉ thay các khúc khác đi (`planTextEdits`, từ phải sang trái), không ghi lại cả khung.
- Ô bảng không có `textFrame`: chỉ có `text`, `textRuns`, `font`. `textRuns` của ô thường đọc ra null; ô nhiều khúc định dạng đọc ra mất cờ đậm, nên ghi lại sẽ mất định dạng — ô loại này bỏ qua và báo.
- Đổi phông theo từng dòng thì dấu cuối đoạn vẫn giữ phông cũ, phông cả khung đọc ra null. Cả khung một phông (chuyển mã .VnTime, Hoàn tác) thì đặt phông cho cả khung.
- Chọn nhiều hình (khung chữ + bảng) thì `getSelectedTextRange` vẫn trả cả chữ của khung chữ: chỉ coi là "bôi đen chữ" khi đang chọn đúng một hình.

## Tương phản chữ / nền trong `ppt_check_deck` (5/12/2026, `src/core/deckcheck.ts`)

- Loại điểm `contrast`, chỉ báo kèm gợi ý màu chữ (màu chủ đề Dark1/Dark2/Light1/Light2 tương phản cao nhất nếu đạt, không thì đen / trắng); KHÔNG tự đổi màu. Ngưỡng WCAG 2.x: chữ thường ≥ 4,5:1; chữ ≥ 18 pt hoặc ≥ 14 pt đậm ≥ 3:1; không rõ cỡ / đậm thì chỉ báo khi dưới 3:1.
- Nền của chữ: nền tô đặc của chính hình → hình tô đặc trên cùng nằm dưới nó (`zOrderPosition` nhỏ hơn) có khung chứa tâm khung chữ (hình NoFill thì nhìn xuyên qua, đường kẻ bỏ qua) → nền slide tô đặc. Gặp chuyển sắc, ảnh, hoa văn, nửa trong, ảnh / biểu đồ / bảng / nhóm phía sau, hoặc không đọc được thì BỎ QUA — không bao giờ đoán nền đen hay trắng. Đoạn có màu chữ đọc ra rỗng (lẫn nhiều màu) thì bỏ qua đoạn đó.
- Đã đo 5/12/2026 (PowerPointApi 1.4–1.10): `textRange.font.color` trả hex, kể cả màu kế thừa chủ đề đã quy ra (chữ mặc định "#000000"); hình không có chữ vẫn đọc ra màu chữ ("#FFFFFF") nên chỉ xét hình có chữ. `fill.type` ("Solid", "NoFill"…), `fill.foregroundColor`, `fill.transparency` (đặc 0; khung chữ NoFill đọc 1 hoặc −1). `zOrderPosition` đọc được (0 = dưới cùng). `slide.background.fill.type` + `getSolidFillOrNullObject()` → `color`, `transparency` (slide mặc định "Solid" #FFFFFF, kể cả khi theo nền của mẫu).
- Đọc dữ liệu: thứ tự vẽ + nền tô của hình loại chữ + nền slide của CẢ bài trong MỘT lần `sync` (`readContrastData`, `pptDesign.ts`); lô hỏng thì đọc lại từng slide, slide vẫn hỏng thì bỏ qua phép kiểm này. Cần PowerPointApi 1.8 (`zOrderPosition`); nền slide cần 1.10 (máy cũ hơn chỉ dùng nền tô của hình).
- Chưa đo: màu đọc ra khi một đoạn lẫn nhiều màu (giả định null / ""), `font.bold` của chữ kế thừa đậm từ mẫu, nền chuyển sắc / ảnh của slide, nền bố cục / mẫu khi `isMasterBackgroundFollowed`, ô giữ chỗ đang chứa ảnh / bảng / biểu đồ (loại hình vẫn là "Placeholder").
