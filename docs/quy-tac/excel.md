# Quy tắc Excel — đọc trước khi sửa mã Excel

Đã thăm dò trong Office; **không làm trái**. Bảng thăm dò ở `tasks/dot/dot-4/dot-4.md` và `tasks/dot/dot-12/dot-12.md`.

## Ngày (Đợt 12, thăm dò 22/11/2026)

- Office.js đọc chữ "05/03/2026" ghi vào ô thường theo kiểu Mỹ (tháng/ngày) — công cụ ghi phải tự đổi chữ dạng ngày thành số ngày theo ngày/tháng/năm (`src/core/datetext.ts`).
- "dd/mm/yyyy" trùng kiểu ngày ngắn của Windows thì Excel lưu thành định dạng dựng sẵn (đọc ra "m/d/yyyy") → đặt "dd/mm/yyyy;@".
- Hoàn tác trả định dạng số TRƯỚC rồi mới ghi nội dung.

## Nhật ký và bộ công cụ (Đợt 4)

- Nhật ký và tô sáng **mặc định tắt**; lúc bật phải có câu cảnh báo sheet đi theo tệp.
- Mọi chữ ghi vào sheet "Nhật ký AI" phải qua `logText` (không bao giờ thành công thức).
- AI không ghi, sửa, đổi tên sheet nhật ký (lớp chặn so tên SAU khi làm sạch và tính cả lệnh không nêu sheet); chỉ được xóa cả sheet khi người dùng nhờ.
- Nhật ký không vào lịch sử gửi model.
- Bộ công cụ Excel chỉ dùng qua `getHostTools` (đã bọc `withAuditTrail`, gỡ `__trail` khỏi kết quả).
- `excel_what_if` luôn trả ô đầu vào về nội dung gốc và không tự ghi kết quả.
- `excel_protect` không bao giờ đặt mật khẩu.
- Phép kiểm rủi ro của công cụ ghi phải chạy trên dữ liệu đã chuẩn hóa bằng đúng hàm công cụ dùng (`normalize2D`).
- Tự kiểm tra Excel chạy với nhật ký tắt và sheet nhật ký thử riêng.

## Câu hỏi trước thao tác ghi (4.11.13)

- Câu hỏi chỉ nói "(có thể Hoàn tác)" khi vùng không quá 10.000 ô (`MAX_UNDO_CELLS`, `undoNote` trong `src/office/util.ts` — cùng ngưỡng với `snapshot`); vùng lớn hơn phải nói KHÔNG hoàn tác được, và kết quả công cụ thêm `noUndoSuffix`.
- Sắp xếp vùng trên 10.000 ô phải hỏi (vùng nhỏ có Hoàn tác thì không hỏi).
- Không đọc được vùng đích để kiểm ghi đè / đếm ô / đọc bố trí khóa thì **hỏi** (`OVERWRITE_UNCHECKED`), không `.catch(() => null)` cho chạy im lặng.

## Kiểm toán mô hình và công thức cần hỏi

- `modelaudit.ts` và `formularisk.ts` ưu tiên không báo nhầm: thêm mẫu phải kèm kiểm thử cho cả ca phải bắt và ca dễ báo nhầm (tham chiếu bảng `[2024]`, hàng số nhập tay xen công thức, gạch đầu dòng "- …").

## Câu hỏi ghi đè (4.12.0)

- Câu hỏi trước khi ghi đè nêu tối đa 5 ô sẽ mất kèm giá trị / công thức đang có (`excelRisk`, `excelAdvanced.ts`); Tự kiểm tra có bước kiểm dạng câu này.

## Chữ hiển thị sau khi định dạng (4.13.2, đo 26/11/2026)

- Office.js `range.text` trả chữ đã định dạng theo vùng của máy ("1.234,50") nhưng **không bao giờ trả "####"** khi cột hẹp (cột 12pt vẫn ra "123.456.789"). Muốn biết ô số bị "####" phải ước: `estimateWidth` (`src/core/exceldisplay.ts`), hệ số lấy từ số đo "tự giãn cột"; đổi hệ số phải đo lại và sửa bảng số đo trong kiểm thử.
- `excel_format_range` trả `display_preview` và câu cảnh báo ô số có thể hiện "####" chỉ khi lệnh làm đổi cách hiện (định dạng số, độ rộng cột, tự giãn, cỡ chữ); chỉ xét ô có giá trị là số (chữ dài tràn sang ô bên, không hiện "####").

## Tiện ích chữ trong ô (2/12/2026, `excelText.ts`, lõi `src/core/vn/`)

- `excel_text_tools` dùng cho cả trang Tiện ích và AI (Miễn phí: nhóm `chu_o`; kỹ năng chuẩn hóa bảng tính kéo theo). AI không tự ghi lại từng ô cho các việc này.
- Đổi tại chỗ (normalize, change_case, convert_legacy, retone, text_to_date, text_to_number) không đụng ô công thức và ô con của mảng tràn (ExcelApi 1.12); chuẩn hóa cắt cả dấu cách đầu ô; chữ mới Excel có thể tự đổi kiểu (số, %, "(100)", giờ, ngày, TRUE, "Jan 5", = + - @) thì đặt "@" trước khi ghi (`mayReinterpret`); trả `__trail` cho nhật ký; `text_to_date` đặt "dd/mm/yyyy;@"; `text_to_number` đọc kiểu Việt (dấu chấm nghìn, dấu phẩy thập phân; `decimal: "dot"` thì ngược lại), KHÔNG đổi chữ số có số 0 đầu (CCCD, mã số) và số quá 15 chữ số, đặt "#,##0" hoặc "#,##0.00…" theo số chữ số thập phân lớn nhất của cột để in không làm tròn (Chạy thật 2/12/2026: model tự đặt "#,##0.0" làm 75,25 in ra 75,3). Ghi sang phải (split_name, join_name, number_to_words) chỉ một cột nguồn (trừ join_name), mặc định cột kế bên hoặc từ ô `output`; cột đích có dữ liệu thì hỏi ghi đè. `convert_legacy` đặt phông Unicode nhiều nhất của vùng, không có thì phông kiểu Normal, phông đó cũng là phông cũ thì Times New Roman (đặt cứng Times New Roman làm bảng in lẫn phông). `excel_format_range` báo ô bị làm tròn khi hiện (`roundingNote`); `remove_duplicates` báo địa chỉ dòng trống Excel để lại cuối vùng.
- Hoàn tác bằng bản chụp (≤ 10.000 ô); vùng lớn hơn thì câu hỏi nói rõ không Hoàn tác được.

## Soát bản in (4.20.0, đo 3/12/2026)

- Office.js `format.autofitColumns()` giãn theo **cả cột**, không theo vùng (tự giãn A3:C5 mà A1 có tiêu đề dài → cột A 493pt). `excel_format_range` tự giãn xong thì thu cột về vừa chữ trong vùng (`shrinkTo`, dư 15% + 6pt); không thu khi vùng trộn cỡ chữ hoặc chỉ đọc được một phần.
- `getCellProperties` và `format.font.color` đọc chữ trắng của kiểu Table Medium / Dark là `#000000`, và không đọc được nền do kiểu bảng tô. Đặt `font.color` trực tiếp thì đè được kiểu bảng (đã in thử). Ô trong bảng không tô trực tiếp thì không xét tương phản; Hoàn tác không trả lại được màu chữ "theo kiểu bảng".
- `excel_page_setup` chạy `runPrintCheck` (`src/office/excelPrintCheck.ts`, lõi `src/core/printcheck.ts`) sau khi đặt. Chỉ tự sửa khi sheet có vùng in; không có vùng in thì chỉ báo. Tự sửa: mở vùng in lên dòng tiêu đề ngay trên (mọi hàng phía trên chỉ có một ô chữ, cách ≤ 2 hàng trống); thu cột rộng quá mức (bỏ qua cột có ô xuống dòng, cột trống quá nửa); đổi chữ khó đọc (tương phản < 3:1) sang đen / trắng; thêm chữ số thập phân cho định dạng đơn giản khi số ≤ 2 chữ số lẻ và không phải ô công thức. Chỉ báo: ô công thức / nhiều chữ số lẻ bị làm tròn, định dạng riêng, chữ TCVN3/VNI và phông cũ. Tính hết thao tác (kể cả giá trị cũ) rồi mới xếp lệnh; lỗi soát không làm hỏng lệnh thiết lập in.
- Chuyển mã (`resolveLegacyEncoding`, Excel và Word): bảng mã model nêu ra chỉ áp cho ô có phông cũ, chữ đoán ra mã cũ, hoặc có ký tự ngoài tập chữ tiếng Việt Unicode; chữ như "Ghi chú" (không có ký tự riêng của Unicode) giữ nguyên.
- Xóa hàng / cột (`excel_insert_delete`): câu hỏi và kết quả nêu nội dung các hàng / cột sắp xóa (`lineSummary`, tối đa 3 dòng × 6 ô).


## NPV năm 0 và ô trộn (5/12/2026, kiểm định văn phòng Q4–Q5)

Đo trong Excel thật 5/12/2026 (ExcelApi tới 1.18):
- `range.getMergedAreasOrNullObject()` (ExcelApi 1.13): `areas.items[i]` trả ĐÚNG `rowIndex`, `columnIndex`, `rowCount`, `columnCount`, `cellCount` của từng vùng trộn (cả vùng 50 cột A10:AX10); `address` của từng vùng chỉ ra ô trên-trái; địa chỉ cả RangeAreas nhân đôi nháy trong tên sheet ("'thamdo, o ''tron'' 1'!A1,…"). `getMergedAreasOrNullObject()` của một ô: ô đầu vùng trộn trả vùng; ô bên trong vùng (không phải ô đầu) và ô ngoài vùng đều trả null — không dò từng ô được. Đo 5/12/2026 bằng `kiem-thu/cdp-bai/tham-do-o-tron-excel.js` (Excel không cho tên sheet bắt đầu / kết thúc bằng nháy đơn).
- `range.unmerge()` rồi `format.horizontalAlignment = "CenterAcrossSelection"`: giá trị ở lại ô đầu, hình thức như cũ.
- Công thức đọc được nguyên dạng (`=NPV(H1,D3:D6)`); D3 = −1000: `=NPV(H1,D3:D6)` ra −19,12, `=D3+NPV(H1,D4:D6)` ra −21,04.
- `freezePanes.getLocationOrNullObject()` trả null khi chưa cố định, "'Sheet'!1:2" sau `freezeRows(2)`. `pageLayout.zoom = { horizontalFitToPages: 1, verticalFitToPages: 0 }` chạy được.

Quy tắc:
- `excel_audit_model` loại `npv_year0` (chỉ báo, kèm `suggestion`; sửa theo phản biện Gemini N7, N8, V7): báo khi NPV có đúng một đối số dòng tiền là một vùng liền một hàng hoặc một cột ≥ 2 ô đọc được giá trị (cùng sheet — so tên không phân biệt hoa thường — trong vùng soát), ô đầu là số âm, ngoài lời gọi NPV công thức **không có phép + - * / ^ nào** và không nhắc ô nào khác ngoài lãi suất (cộng năm 0 riêng, cộng hằng số, nhân (1+r), (1+r)^0,5, (1+r/2), *số, /số đều không báo). Nhãn kỳ: một HÀNG phía trên (dòng tiền ngang) / CỘT bên trái (dòng tiền dọc) có dãy số kỳ liền nhau dọc theo đúng vùng ("Năm 0, Năm 1…", 0, 1…, 2025, 2026…); ô dữ liệu kề bên (hàng "Thuế TNDN" toàn 0) không phải nhãn. Dãy từ kỳ 0 → báo; từ kỳ 1 trở lên → không báo; năm dương lịch hoặc không có dãy → chỉ báo khi các kỳ sau đều ≥ 0 (có kỳ dương) và |ô đầu| ≥ 2 × kỳ lớn nhất. Một ô có nhiều lời gọi sai → một điểm, gợi ý sửa tất cả. Gợi ý giữ đúng chiều: dọc `=B5+NPV(r,B6:B15)`, ngang `=B5+NPV(r,C5:L5)`; dòng tiền không đều kỳ thì nhắc XNPV (không dò ngày).
- `excel_check_table` loại `merged_cells` (vùng trộn chạm tới dòng dữ liệu đầu tiên trở xuống — chỉ báo; trộn dọc / khối: cảnh báo bỏ trộn rồi chép xuống làm SUM cộng trùng, KHÔNG gợi ý sửa tự động) và `merged_header` (trộn ngang một hàng ở dòng tên bảng / tiêu đề — sửa được). Trộn dọc bắt đầu ở dòng tiêu đề (tiêu đề hai tầng, STT A1:A2) nới phần tiêu đề xuống hết vùng đó (tối đa 3 dòng), không báo. Ô trộn ở dòng tổng ("Tổng", "Cộng", "Tổng cộng", cả dòng cộng nhóm giữa bảng) không báo.
- Độ rộng vùng trộn lấy thẳng từ chỉ số của từng vùng (`mergeAreasFromItems`, `src/office/excelMerge.ts`); vùng đọc không ra số hoặc ra dưới 2 ô thì KHÔNG xác định: chỉ nêu trong `note`, `center_across` không tự bỏ trộn.
- `excel_format_range` `center_across: true`: chỉ bỏ trộn vùng trộn ngang MỘT hàng nằm trọn trong vùng; chỉ vùng vốn căn giữa (Center) mới đặt "Căn giữa qua vùng chọn" (hình thức như cũ); vùng căn trái / phải / General chỉ bỏ trộn, giữ căn lề (câu kết quả nói rõ; căn phải thì chữ dời về mép ô đầu). Vùng trộn dọc / khối từ chối, vùng vượt ra ngoài bỏ qua. Chụp các vùng trộn trong một lần đồng bộ (`snapshotMany`); Hoàn tác trả nội dung, định dạng rồi trộn lại trong MỘT Excel.run (`restoreThenMerge`). Chỉ bỏ trộn mà tổng ô các vùng trộn > 10.000 thì từ chối; kèm định dạng khác: chụp cả vùng, vùng > 10.000 ô thì hỏi trước (`excelRisk`).
- Cách căn đọc ra (đo 5/12/2026): trộn + Center đọc "Center" (cả `format` và `getCellProperties`, mọi ô); chỉ trộn đọc "General"; căn phải đọc "Right"; trộn dọc A5:A8 đọc "General". Bỏ trộn xong ô đầu giữ nguyên căn (General vẫn General, Right vẫn Right) — đúng giả định chỉ vùng Center mới đặt Căn giữa qua vùng chọn.

## Địa chỉ của vùng đang trộn (đo 5/12/2026)

- Vùng trùng khít một vùng trộn (vd. `getRangeByIndexes` 1×4 trên A1:D1 đang trộn) đọc `range.address` chỉ ra ô đầu ("A1"), trong khi `formulas`, `numberFormat` vẫn là mảng 1×4. Không dựng lại vùng từ `address` của vùng có thể đang trộn: `snapshot` (`excelCore.ts`) tính địa chỉ từ `rowIndex`, `columnIndex`, `rowCount`, `columnCount`. Lỗi này làm Hoàn tác của `center_across` báo "kích thước mảng không khớp" ở Tự kiểm tra lần đầu.

## Nhóm 2: cố định tiêu đề, tràn trang in, chữ bị cắt (5/12/2026, chỉ báo — quyết định Q8)

Ngưỡng là ước lượng; không tự sửa.

Đo trong Excel 5/12/2026 (`kiem-thu/cdp-bai/tham-do-nhom2-excel.js`):
- `freezePanes.getLocationOrNullObject()`: chưa cố định → null; `freezeRows(1)` → "'S'!1:1"; `freezeColumns(2)` → "'S'!A:B"; `freezeAt(B3)` → "'S'!B3" (MỘT ô). Số hàng thật đo bằng COM `ActiveWindow` (6/12/2026): khung cố định chứa CHÍNH hàng và cột của ô — B3: SplitRow 1, SplitColumn 1, ScrollRow 4 (chỉ hàng 3 đứng yên, hàng 1–2 cuộn khuất); A1 → hàng 1; `freezeAt(A1:B3)` → "'S'!A1:B3", 3 hàng, 2 cột. Ghi chú cũ "cố định các hàng TRÊN B3" là suy luận, sai.
- Sheet mới: `pageLayout.paperSize` đọc **null** (chưa đặt — trường hợp phổ biến), `orientation` "Portrait", lề trái / phải 50,4 (pt), `zoom` {scale: 100, horizontalFitToPages: null}. Đặt A4 → "A4". Co vừa 1 trang ngang → horizontalFitToPages 1, `scale` **null**.
- Cột ẩn: `getEntireColumn().format.columnWidth` = 0.
- `getCellProperties` đọc đúng `shrinkToFit`, `wrapText`, `horizontalAlignment` (ô chưa đặt: "General"), `font.size`.

Quy tắc:
- `excel_check_table` `not_frozen`: có dòng tiêu đề, hơn 30 dòng dữ liệu, dòng tiêu đề ở trên hàng 16, và hàng cuối vùng cố định (`frozenRowsOf`: null → 0; "1:1" → 1; "A:B" → 0; "B3" → 3 (hàng cuối của vùng cố định, đo 6/12); dạng vùng "A1:B2" → 2; đọc không ra → không xét) không nằm trong phần tiêu đề (gồm tiêu đề nhiều tầng do trộn dọc) → gợi ý `excel_sheet freeze_rows`.
- `excel_check_table` `clipped_text` (vùng ≤ 20.000 ô): ô CHỮ từ dòng tiêu đề trở xuống, không xuống dòng, không co chữ, không trong vùng trộn, `estimateWidth` > độ rộng cột + 3 ký tự (0,55 × cỡ chữ), ô phía chữ tràn sang có dữ liệu (kể cả công thức trả ""): General / Left → ô phải; Right → ô trái; Center → một trong hai; Căn giữa qua vùng chọn, Fill, Justify không xét; ô sát mép vùng soát bỏ qua.
- Soát bản in (`excel_page_setup`) cảnh báo cột tràn sang trang in thứ 2 (`columnSpill`): khổ trong `PAPER_PT` (khổ chưa đặt — null — tính theo A4, câu báo ghi "khổ giấy chưa đặt, tính theo A4"; khổ lạ thì không xét), hướng, lề trái / phải (pt), `zoom.scale`; đã co vừa trang (ngang hoặc chỉ theo chiều cao; lúc đó `scale` null) hoặc thiếu hướng / lề / tỷ lệ thì không xét. Tính theo độ rộng SAU khi thu cột rộng quá mức; dung sai 2pt; cột rộng 0 (ẩn) không in. Gợi ý: xoay ngang (nói rõ có vừa không), thu cột, co vừa 1 trang ngang kèm tỷ lệ co ước tính (dưới 75% thì cảnh báo chữ in rất nhỏ).

## Phản biện vòng 2 (Gemini, ChatGPT — 5/12/2026)

- `center_across` kèm `horizontal_alignment`: cách căn người dùng chọn thắng (`alignAfterUnmerge(align, userAlign)`).
- Câu kết quả bỏ trộn tách: căn trái / General chứa chữ; căn phải; General chứa SỐ (số nằm bên phải, bỏ trộn xong vẫn căn phải ở mép ô đầu — cần `values` của `snapshotMany`); không đọc được căn cũ.
- Tiêu đề nhiều tầng: vùng trộn dọc nới phần tiêu đề, tối đa thêm 3 dòng so với mép tiêu đề GỐC (chuỗi A1:A3, B3:B5, C5:C7 không kéo xuống thân bảng; A1:A2 rồi B2:B3 vẫn là tiêu đề — xem mục kiểm toán nhóm 2 dưới).
- `restoreThenMerge`: từng bản chụp một lần đồng bộ; chỉ trộn lại vùng đã trả được nội dung (`remergePlan`); chưa trọn thì ném "Hoàn tác một phần: …" nêu đúng vùng (khung chat hiện thành lỗi Hoàn tác).
- `excelRisk` xét cả mục trong `more` (`centerAcrossRiskItems`); ngưỡng 10.000 ô so theo từng vùng (mỗi vùng có bản chụp và Hoàn tác riêng), trong một vùng so TỔNG ô các vùng trộn (`centerAcrossTooBig`).
- `npv_year0`: gợi ý giữ `$` từng phần (`=NPV($H$1,$D$4:$D$9)` → `=$D$4+NPV($H$1,$D$5:$D$9)`). Dãy số trơn 1, 2, 3… chỉ là nhãn kỳ khi ô tiêu đề (≤ 3 ô trước dãy) có Năm / Kỳ / Tháng / Quý / Year…, hoặc dãy từ 0, hoặc là năm dương lịch; không thì coi như cột STT. Chỉ đoán theo độ lớn (không có nhãn kỳ 0) → `level: "possible"`, câu hỏi "có thể … kiểm tra lại"; nhãn năm dương lịch thì nói "không rõ kỳ 0".

## Kiểm toán nhóm 2 (6/12/2026)

- Kết quả `excel_check_table` / `excel_audit_model` ánh xạ qua `tableFindingsOut` / `modelFindingsOut` (hàm thuần, giữ `code` XB/XM ngay sau `kind`); lớp Office không tự map lại. Tự kiểm tra khẳng định mọi phát hiện có mã.
- Phần tiêu đề nới theo vùng trộn dọc bắt đầu trong phần tiêu đề ĐÃ NỚI (A1:A2 rồi B2:B3), duyệt theo hàng đến khi ổn định; trần tổng thêm 3 dòng so với mép gốc.
- `clipped_text`: căn giữa thì một bên có dữ liệu là bị cắt (kể cả bên kia là mép vùng); ô xoay chữ (`textOrientation` khác 0, CellPropertiesFormat ExcelApi 1.9 — chưa đo trong Excel) không xét.
- `columnSpill`: cột cuối là cột cuối CÓ IN; co vừa trang tối đa 100%; cột tự nó rộng hơn bề ngang in được → câu riêng, chỉ báo.
- Câu hỏi rủi ro nêu địa chỉ qua `sheetPrefixed` (không ghép tên sheet hai lần).
- Câu kết quả bỏ trộn: chỉ Left và General chứa chữ / trống là "căn trái"; Justify, Distributed, Fill, General chứa TRUE/FALSE hay mã lỗi → "căn kiểu khác … giữ cách căn cũ".
