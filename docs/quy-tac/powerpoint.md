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

## Tương phản chữ / nền trong `ppt_check_deck` (5/12/2026, sửa theo soát Gemini N10; `src/core/deckcheck.ts`)

- Loại điểm `contrast`, chỉ báo kèm gợi ý màu chữ (màu chủ đề Dark1/Dark2/Light1/Light2 tương phản cao nhất nếu đạt, không thì đen / trắng); KHÔNG tự đổi màu. Ngưỡng WCAG 2.x: chữ thường ≥ 4,5:1; chữ ≥ 18 pt hoặc ≥ 14 pt đậm ≥ 3:1; không rõ cỡ thì chỉ báo khi dưới 3:1; 14–18 pt mà không rõ đậm (đoạn lẫn đậm / thường) thì tính như chữ thường và câu báo ghi "không rõ đậm".
- Nền của chữ (`backgroundBehind`), soát ChatGPT 5/12/2026: TRƯỚC HẾT xét có xác định được không, như nhau cho khung chữ tự tô hay không tô — cần thứ tự vẽ của khung chữ và mọi hình chạm khung; hình nằm TRÊN chạm khung mà có tô (kể cả nửa trong, chuyển sắc) hoặc không đọc được nền tô (ảnh, bảng, biểu đồ, nhóm) → BỎ QUA (che quá 25% vùng chữ thì có thêm `covered_text`); hình trên không tô, đường kẻ thì bỏ qua. SAU ĐÓ tính màu: nền tô đặc của chính hình → các hình nằm dưới (`zOrderPosition` nhỏ hơn) CHẠM khung chữ, từ trên xuống: không tô thì nhìn xuyên qua, đường kẻ bỏ qua; tô đặc và CHỨA TRỌN khung chữ (sai số 2 pt) thì lấy màu đó; còn lại (tô che một phần, chuyển sắc, ảnh, hoa văn, nửa trong, ảnh / biểu đồ / bảng / nhóm, ô giữ chỗ không có khung chữ) → BỎ QUA → hết hình trên slide: hình trang trí của bố cục / mẫu (trừ ô giữ chỗ, đường kẻ) chạm khung chữ, hoặc không đọc được → BỎ QUA; không có thì lấy nền slide tô đặc. Không bao giờ đoán nền đen hay trắng. Đoạn có màu chữ đọc ra rỗng (lẫn nhiều màu) thì bỏ qua đoạn đó.
- Nền tô chỉ đọc cho hình có khung chữ thật (`contrastFillOk`, `pptDesign.ts`): ô giữ chỗ còn trống chỉ khi là loại chỉ chứa chữ (Title, Body, Subtitle…); ô Content / Picture / Chart / Table trống có thể đang chứa ảnh, bảng, biểu đồ → nền không biết.
- Đã đo 5/12/2026 (PowerPointApi 1.4–1.10): `textRange.font.color` trả hex, kể cả màu kế thừa chủ đề đã quy ra (chữ mặc định "#000000"); hình không có chữ vẫn đọc ra màu chữ ("#FFFFFF") nên chỉ xét hình có chữ. `fill.type` ("Solid", "NoFill"…), `fill.foregroundColor`, `fill.transparency` (đặc 0; khung chữ NoFill đọc 1 hoặc −1). `zOrderPosition` đọc được (0 = dưới cùng). `slide.background.fill.type` + `getSolidFillOrNullObject()` → `color`, `transparency` (slide mặc định "Solid" #FFFFFF).
- Đọc dữ liệu: thứ tự vẽ + nền tô + hình của bố cục / mẫu (`layout.shapes`, `slideMaster.shapes`, PowerPointApi 1.3) + nền slide của CẢ bài trong MỘT lần `sync` (`readContrastData`); lô hỏng thì đọc lại từng slide, slide vẫn hỏng thì bỏ qua phép kiểm này. Cần PowerPointApi 1.8 (`zOrderPosition`); nền slide cần 1.10.
- Chưa đo (bài thăm dò `kiem-thu/cdp-bai/tham-do-tuong-phan-bo-cuc-ppt.js`): đọc `layout.shapes` / `slideMaster.shapes` trong Office thật (kiểu, khung, ô giữ chỗ đọc ra "Placeholder"); màu / đậm đọc ra khi một đoạn lẫn nhiều màu / lẫn đậm (giả định null / ""); ô giữ chỗ đang chứa ảnh. Giới hạn đã biết: slide bật "Ẩn đồ họa nền" vẫn bị coi là có hình của bố cục / mẫu (bỏ qua nhiều hơn cần, không báo sai); nền chuyển sắc / ảnh của bố cục / mẫu khi slide theo nền mẫu chưa đo.

## Chữ dày, chuỗi dày, chữ bị che trong `ppt_check_deck` (5/12/2026, nhóm 2, quyết định Q9: chỉ cảnh báo, không chặn)

- Đếm tiếng (`countSyllables`): cụm cách nhau bằng khoảng trắng CÓ chữ cái; cụm chỉ gồm số / dấu ("2026", "1.000", "%") không đếm — ngưỡng đặt cho lời văn phải đọc, bảng số liệu không phải "nhiều chữ". Tính mọi hình có chữ (cả tiêu đề) và ô bảng (`getTable().values`, một lần `sync` riêng cho cả bài, hỏng thì bỏ qua bảng); ô giữ chỗ trống không có chữ nên không tính; không đọc ghi chú diễn giả (không có API).
- `dense_text`: slide quá 200 tiếng. Gợi ý tách slide (`ppt_add_slide`) hoặc rút gọn; phần giải thích dài thì người dùng tự chép vào ghi chú diễn giả (add-in không ghi được ghi chú).
- `dense_run`: từ 3 slide LIỀN NHAU (số slide liên tiếp trong phạm vi kiểm), mỗi slide quá 150 tiếng → MỘT điểm cho cả chuỗi "Slide a–b", không mỗi slide một điểm. Slide quá 200 tiếng nằm trong chuỗi vẫn có điểm `dense_text` riêng.
- `covered_text`: khung chữ nằm DƯỚI (`zOrderPosition` nhỏ hơn) một hình che được — ảnh, bảng, biểu đồ, hoặc tô Solid độ trong dưới 0,5 — và phần bị che quá 25% vùng chữ ƯỚC LƯỢNG (như `overlap`: so vùng chữ, không so khung rỗng). Không tính hình không tô, đường kẻ, khung chữ trống không tô, nhóm, ô giữ chỗ không đọc được nền tô, hình chưa có thứ tự vẽ. Hình của bố cục / mẫu không nằm trong `slide.shapes` (đã đo 5/12) nên không tính.
- Tách với `overlap`: `overlap` chỉ còn cho chữ đè chữ (khung trên không che được). Cặp đã báo `covered_text` thì không báo `overlap` (so theo đối tượng hình, không theo tên — tên có thể trùng). `ppt_get_slide_image` đưa `covered_text` vào số đo bố cục.
- Chưa đo: ô giữ chỗ Content đang chứa ảnh / bảng / biểu đồ nằm trên khung chữ (loại hình vẫn là "Placeholder", không đọc nền tô) → chưa coi là che.
- Kiểm toán nhóm 2 (6/12/2026): tỷ lệ che là DIỆN TÍCH HỢP phần giao của mọi hình che với vùng chữ (`unionArea`; hai hình 15% không chồng nhau = 30% → báo; hai hình chồng cùng chỗ không đếm trùng). Mức `covered_text` (PP12) là **cảnh báo**, không phải lỗi: vùng chữ là ước lượng và ảnh PNG có vùng trong suốt vẫn tính là che. Hình tô chuyển sắc, hoa văn, ảnh làm nền tô, nhóm KHÔNG tính là che (chưa biết độ trong) — chấp nhận bỏ sót để không báo nhầm.
- `ppt_check_deck` trả mỗi điểm kèm `code` (PPxx) qua `deckIssuesOut` (deckcheck.ts) — lớp Office không tự dựng lại đối tượng (từng làm rơi mã). `readTableCells`: lô đọc bảng cả bài hỏng thì đọc lại từng bảng.
