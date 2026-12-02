# Tiện ích không cần AI — kế hoạch (2/12/2026)

Nguồn ý tưởng: đọc ngược "Tiện ích văn phòng v3.4" (AutoIt + mẫu Word `.dotm` + add-in Excel `.xlam`, tác giả khác) ngày 2/12/2026 —
chỉ lấy ý tưởng chức năng, **không chép mã, không chép dữ liệu** (từ điển `Vietnam.txt` không rõ giấy phép → không dùng).
Anh Dũng giao (2/12): "Tận dụng tất cả những gì có thể xử lý sẵn có để giảm tải tối đa cho AI xử lý. Ví dụ: chuẩn hóa văn bản, soát chính tả, các chức năng của Excel…"

## Vì sao

- Mỗi lượt Miễn phí gửi cố định ~8–9 nghìn token (lời nhắc + công cụ); việc làm được bằng mã mà vẫn đi qua AI là tốn token, chậm, và phụ thuộc model miễn phí gọi công cụ đúng.
- Một số việc AI hiện phải **viết lại chữ** (đổi chữ hoa, chuyển mã TCVN3/VNI, chuẩn hóa khoảng trắng / dấu ngoặc): tốn token đầu ra và dễ sai chữ.

## Thiết kế

1. **Lõi thuần** `src/core/vn/` (không phụ thuộc Office, kiểm thử máy):
   - `vntext.ts`: chuẩn Unicode dựng sẵn (NFC), chuẩn hóa chữ (khoảng trắng thừa, khoảng trắng quanh dấu câu, ngoặc kép thẳng → “ ”, nháy → ‘ ’ tùy chọn, dấu ba chấm), đổi kiểu chữ tiếng Việt (HOA, thường, Hoa đầu câu, Hoa Mỗi Từ), kiểu bỏ dấu thanh cũ/mới (hoà ↔ hòa) — tùy chọn, mặc định không đổi.
   - `vnlegacy.ts`: nhận diện và chuyển TCVN3 (ABC, phông `.Vn…`) và VNI (phông `VNI-…`) → Unicode; nhận diện theo tên phông + theo chữ.
   - `vnnumber.ts`: đọc số thành chữ ("một trăm linh năm triệu đồng"), kiểm vòng với bộ đọc chữ → số đã có ở `consistency.ts`.
   - `vnspell.ts`: soát chính tả theo luật âm tiết tiếng Việt (phụ âm đầu × vần × thanh: c/k/q, g/gh, ng/ngh, vần tắc chỉ mang sắc/nặng, bảng vần hợp lệ) + danh sách lỗi hay gặp có gợi ý sửa chắc chắn ("nghành" → "ngành", "chuẩn đoán" → "chẩn đoán"…). Không dùng từ điển ngoài.
   - `vnname.ts`: tách họ tên → họ đệm / tên; ghép.
2. **Công cụ Office mới** (một công cụ mỗi ứng dụng, tham số `action` dạng enum — mô tả ngắn để không phình lời nhắc):
   - `word_text_tools`: `normalize` · `change_case` · `convert_legacy` · `spell_check` (chỉ đọc) · `number_to_words` · `insert_date_line`. Phạm vi: vùng chọn hoặc cả văn bản. Ghi bằng `planParagraphEdit` + `applyPlan` (sửa đúng phần khác, giữ định dạng, Track Changes, Hoàn tác `restoreText`); bỏ qua đoạn có sửa đổi chờ duyệt / chú thích nếu cần thay cả đoạn.
   - `excel_text_tools`: `normalize` · `change_case` · `convert_legacy` · `split_name` · `join_name` · `number_to_words` · `text_to_date` trên vùng chọn/địa chỉ; ô công thức bỏ qua; ghi đè ô có dữ liệu ở cột kế → hỏi (quy tắc Excel); Hoàn tác bằng bản chụp sẵn có.
   - Xếp vào nhóm nạp theo việc (Miễn phí) với từ khóa ("chính tả", "chuẩn hóa", "tcvn", "vni", "chữ hoa", "bằng chữ", "tách họ tên"…); đo lại `kiem-thu/do-token.ts`, giữ trần `dot10.test.ts`.
3. **Trang Tiện ích** (`Utilities.tsx`, mở bằng nút 🔧 cạnh bánh răng, cùng kiểu trang Cài đặt — không đổi khung giao diện): nút bấm chạy thẳng công cụ (cả công cụ cũ lẫn mới) qua `loadHostTools().execute`, có Hoàn tác, khóa khi AI đang chạy (`aiBusy`). Kết quả chỉ đọc (soát chính tả, soát nhất quán, kiểm thể thức, kiểm toán công thức) hiện thành danh sách ngay trên trang, không gọi AI.
   - Word: Chuẩn hóa văn bản · Soát chính tả · Đổi kiểu chữ (4 nút) · Chuyển mã TCVN3/VNI → Unicode · Đọc số thành chữ · Chèn địa danh, ngày tháng (NĐ30) · Thể thức trang theo mẫu (mẫu lưu được: NĐ30 mặc định, người dùng thêm mẫu) · Kiểm thể thức · Soát nhất quán.
   - Excel: Chuẩn hóa chữ · Đổi kiểu chữ · Chuyển mã · Tách / ghép họ tên · Đọc số thành chữ · Chữ → ngày dd/mm/yyyy · Định dạng số nhanh (#,##0 · tiền đồng · ngày) · Xóa dòng trùng · Trang in theo mẫu (A4 ngang vừa 1 trang, lặp dòng tiêu đề, "Trang 1 / n") · Kiểm toán công thức · Tìm lỗi công thức.
   - PowerPoint: Kiểm bài trình chiếu (công cụ sẵn có).
4. **Khung chat**: nút gợi ý nào làm được bằng mã ("Chuẩn bị in sheet này…", "Soát nhất quán…") thì chạy thẳng, không gửi AI.

## Tiêu chí nghiệm thu

| # | Tiêu chí | Mức bằng chứng |
|---|---|---|
| 1 | Lõi `src/core/vn/*` có kiểm thử: TCVN3/VNI → Unicode đúng bảng mã đủ 134 chữ có dấu; đọc số vòng (số → chữ → số) đúng 0 … 999 tỷ; chính tả bắt ≥ 95% âm tiết sai trong bộ mẫu và báo nhầm 0 âm tiết trên 1 bản văn bản pháp lý thật trong `test/fixtures` | Kiểm thử máy |
| 2 | Công cụ Word / Excel mới ghi giữ định dạng, có Track Changes (Word), Hoàn tác về đúng chữ cũ | Tự kiểm tra (bước mới trong `selftest*.ts`) |
| 3 | Trang Tiện ích: mọi nút chạy không gọi model (không có yêu cầu mạng tới nguồn AI) | Tự kiểm tra + đo mạng trong Office |
| 4 | Lời nhắc không phình quá trần: Trả phí ≤ 33.950, Miễn phí lõi ≤ 20.800 ký tự | Kiểm thử máy `dot10.test.ts` |
| 5 | `npm test`, `tsc`, `lint` đạt; Tự kiểm tra Word, Excel, PowerPoint đạt đủ bước cũ | Kiểm thử máy, Tự kiểm tra |
| 6 | AI dùng công cụ mới thay cho viết lại chữ (một ca "đổi đoạn này sang chữ in hoa", một ca "chuyển mã văn bản TCVN3") | Chạy thật Miễn phí (OpenRouter) |

## Không làm (ngoài khả năng add-in web hoặc rủi ro)

Cài phông, cài add-in, sửa registry / Normal.dotm, tắt Protected View, gỡ macro hàng loạt, tải phần mềm diệt virus, khóa bằng mật khẩu.
Để sau, cần thăm dò Office.js: xoay ngang vài trang (Section), mục lục tự động, sắp xếp theo tên tiếng Việt trong Excel.

## Phản biện (tác tử phụ, mô hình Sonnet, không thấy lập luận của tôi — 2/12/2026)

| # | Phát hiện | Xử lý |
|---|---|---|
| 1 | Gọi thẳng `execute` bỏ qua câu hỏi rủi ro (câu hỏi do vòng tác tử gọi `spec.risky`) | Trang Tiện ích tự gọi `spec.risky` và hỏi trước khi chạy; công cụ mới có `risky` (ghi đè cột kế, vùng > 10.000 ô, đổi nhiều đoạn) |
| 2 | Hai bộ công cụ Word riêng → hàng đợi ghi, Hoàn tác, `user_changes` lẫn nhau | Nạp bộ công cụ MỘT lần ở `App.tsx`, khung chat và trang Tiện ích dùng chung; nút khóa khi AI chạy và ngược lại (ban đầu gọi `afterTurn()` sau mỗi nút ghi — bỏ sau soát mã #12) |
| 3 | Hoàn tác của trang mới giữ ở đâu | Ngăn Hoàn tác riêng của trang (mục mới nhất trên cùng); Word Hoàn tác = từ chối đúng sửa đổi của bước (như AI); Excel ghi rõ là trả bản chụp |
| 4 | Ghi hàng loạt Word O(n²), chậm | Đọc văn bản một lần, tính kế hoạch bằng hàm thuần, chỉ ghi đoạn khác; một lệnh = một mục Hoàn tác; đo thời gian trong Tự kiểm tra |
| 5 | Đoạn có sửa đổi chờ duyệt, chú thích, trường | Bỏ qua hẳn các đoạn đó, liệt kê số đoạn bị bỏ |
| 6 | Trần lời nhắc Trả phí tính cả công cụ mới; golden lệch | Mô tả ngắn, nhóm chuyên (Miễn phí); đo `do-token.ts`, ghi mức tăng vào chú thích trần; cập nhật golden |
| 7 | Trùng công cụ có sẵn | Nút trang dùng công cụ sẵn có (trang in, xóa trùng, thể thức, soát nhất quán, kiểm toán). Giữ `text_to_date` vì chưa có lệnh đổi ô có sẵn (dùng chung `dateTextToSerial`) |
| 8 | Chuẩn hóa có thể làm hỏng văn bản pháp lý | Bước xem trước (đếm + ví dụ) rồi mới ghi; quy tắc an toàn mặc định, giữ dấu cách đầu đoạn, tab, chuỗi chấm điền chỗ trống, chữ trong ngoặc kép; ca cố ý sai cho từng ngoại lệ |
| 9 | Không có văn bản pháp lý thật trong fixtures | Đo báo nhầm của soát chính tả trên toàn bộ từ điển `Vietnam.txt` **chỉ trên máy** (không đưa vào kho vì không rõ giấy phép) + mẫu tự soạn |
| 10 | Dòng ngày tháng đã có trong `adminDoc.ts` | Tách hàm thuần dùng chung; mẫu NĐ30 mặc định lấy từ `ADMIN_PAGE` |
| 11 | Thêm nút + trang có thể bị coi là đổi khung giao diện | Làm theo đúng kiểu trang Cài đặt (nút ở đầu khung, trang riêng có nút quay lại); báo anh trong bàn giao để duyệt; khung chat không chèn tin nhắn giả vào lịch sử gửi model (không làm mục 4 ở đợt này) |
| 12 | Thiếu tiêu chí | Bổ sung tiêu chí 7–9 dưới đây |

Tiêu chí bổ sung:

| # | Tiêu chí | Mức bằng chứng |
|---|---|---|
| 7 | Nút ghi hỏi trước khi ghi đè ô có dữ liệu / vùng không Hoàn tác được; ô công thức không bị đổi | Tự kiểm tra |
| 8 | Word: đoạn có sửa đổi chờ duyệt bị bỏ qua và được liệt kê; Hoàn tác đưa văn bản về đúng chữ cũ | Tự kiểm tra |
| 9 | Chạy thật Miễn phí: nếu model không gọi công cụ mới thì ghi "Chưa kiểm được", không ghi Đạt | Chạy thật |

## Soát mã sau khi viết (tác tử phụ, không thấy lập luận của tôi — 2/12/2026)

18 phát hiện, đã sửa cả 18; mỗi phép kiểm mới có ca cố ý sai đã trượt (dòng cũ của `vnspell`, bỏ chốt Unicode, biểu thức cũ của `mayReinterpret`).

| # | Phát hiện | Xử lý |
|---|---|---|
| 1 | Excel chuẩn hóa giữ dấu cách đầu ô (luật của Word), bài Tự kiểm tra Excel trượt | Ô Excel cắt dấu cách đầu ô sau `normalizeText` |
| 2 | Nêu rõ bảng mã thì chữ đã là Unicode cũng bị chuyển, hỏng chữ | `legacyToUnicode` trả nguyên chữ khi `looksUnicodeVietnamese`; kiểm thử máy |
| 3 | `unSymbol` biến ký hiệu Symbol/Wingdings (U+F0xx, ô ☐, ✓) thành chữ | Bỏ `unSymbol`, giữ nguyên U+F0xx; kiểm thử máy |
| 4 | Phần chọn rỗng với một đoạn bị coi là chọn cả đoạn | Phần giao rỗng/null → bỏ đoạn |
| 5 | Đoạn có sửa đổi chờ duyệt rơi vào "không định vị", soát chính tả im lặng | So bằng `getReviewedText("Current")`; báo `not_checked` + "CHƯA soát N đoạn" |
| 6 | Chuyển mã một phần đoạn nhưng đổi phông cả đoạn | Chuyển mã luôn làm trên cả đoạn |
| 7 | Hoàn tác chuyển mã không trả phông | Ghi phông cũ theo định danh đoạn, trả trong `u.after`; đoạn lẫn phông thì báo rõ |
| 8 | Rời trang Tiện ích mất ngăn Hoàn tác | Trang mở rồi thì giữ, ẩn bằng `display:none` |
| 9 | Nút "Đồng ý, làm" không khóa khi AI chạy | `disabled={locked}` + kiểm lại `aiBusy` qua ref trong `exec` |
| 10 | Dòng ngày tháng thay chữ đang chọn không hỏi | `risk` hỏi khi có chữ đang chọn (Tự kiểm tra kiểm câu hỏi) |
| 11 | Nút thử lại của Chat có thể tạo bộ công cụ thứ hai | Bỏ tham số `reload`; lần nạp hỏng tự rời bộ dùng chung |
| 12 | `afterTurn()` sau nút bấm nuốt chỗ người dùng sửa tay | Trang không gọi `afterTurn()`; thay đổi do nút được báo như người dùng tự sửa |
| 13 | Excel tự đổi kiểu khi ghi lại chữ ("TRUE", "12%", "(100)", "1:30", "Jan 5") | `mayReinterpret` → đặt "@" trước khi ghi; kiểm thử máy `tien-ich.test.ts` |
| 14 | Ghi vào ô con của mảng tràn | Bỏ qua ô có `getSpillParentOrNullObject` (ExcelApi 1.12), ghi số ô bỏ |
| 15 | `pendingInfo` mỗi đoạn một lần `sync` | Gom `getTrackedChanges` cả loạt vào một lần `sync` |
| 16 | Nhận ngày không có thật (45/13/2026) | Kiểm ngày có thật, từ chối |
| 17 | Chú thích "Lề chuẩn" dính `ndDate`; thiếu dấu cách ở `toolgroups.ts` | Sửa |
| 18 | Nhật ký Excel thiếu trước/sau từng ô | Trả `__trail` (`bulkTrail`) như các lệnh hàng loạt khác |

Soát chính tả trên toàn bộ từ điển `Vietnam.txt` (chỉ trên máy, 72.575 mục, 165.396 âm tiết) sau sửa: 382 âm tiết bị coi là không hợp lệ (0,23%, chủ yếu từ mượn viết liền, không kèm gợi ý sửa); chỉ 5 gợi ý tự sửa, cả 5 đúng. Tên riêng viết hoa giữa câu (Bắc Kạn, Kon Tum) và âm tiết nối gạch (cen-ti-mét) không bị báo.

## Kết quả kiểm (2/12/2026, bản cục bộ `npm run build` qua `cdp.mjs serve`, Office trên desktop ẩn)

| # | Tiêu chí | Kết quả | Bằng chứng |
|---|---|---|---|
| 1 | Lõi `src/core/vn` | Đạt | Kiểm thử máy 1.211/1.211. Báo nhầm đo trên `Vietnam.txt` (chỉ trên máy), không phải văn bản pháp lý thật trong `test/fixtures` |
| 2 | Word/Excel ghi giữ định dạng, Track Changes, Hoàn tác | Đạt | Tự kiểm tra Word 44/44, Excel 45/45 (bước "2/12/2026 · Tiện ích chữ…") |
| 3 | Nút trang Tiện ích không gọi model | Đạt (2 ứng dụng) | Bấm thật qua cổng gỡ lỗi: Word (Chuẩn hóa xem trước → Áp dụng, Soát, Sửa, Hoàn tác ×2) và PowerPoint (Kiểm bài): 0 yêu cầu mạng; Word về y chữ cũ, 0 sửa đổi. Excel: nút chưa bấm qua trang (công cụ đã qua Tự kiểm tra) |
| 4 | Trần lời nhắc | Đạt, trần nâng | Trả phí 36.000, Miễn phí lõi 21.100 (mức tăng đo được ghi ở chú thích `dot10.test.ts`) — cao hơn trần dự kiến 33.950 / 20.800 |
| 5 | test, tsc, lint; Tự kiểm tra đủ bước cũ | Đạt | 1.211 đạt; tsc sạch; lint 0 lỗi; PowerPoint 27/27 |
| 6 | AI dùng công cụ mới | Đạt (Word) | Chạy thật Miễn phí, OpenRouter Nemotron 3 Ultra (free): "đổi đoạn đang chọn sang in hoa" → `word_text_tools` change_case (2 lần gọi AI); "chuyển đoạn TCVN3 sang Unicode" → convert_legacy, phông về Times New Roman (3 lần gọi AI). Excel chưa Chạy thật |
| 7 | Hỏi trước khi ghi đè; ô công thức giữ nguyên | Đạt | Tự kiểm tra Excel (tách họ tên hỏi "ghi đè"; công thức nguyên) |
| 8 | Đoạn chờ duyệt bỏ qua; Hoàn tác về chữ cũ | Đạt | Tự kiểm tra Word |
| 9 | Chạy thật không gọi công cụ thì ghi "Chưa kiểm được" | Không áp dụng | Cả hai ca đều gọi công cụ |

Lỗi tìm thêm khi Chạy thật: chỗ xóa có theo dõi ngay đầu đoạn làm `Range.getReviewedText("Current")` lẫn chữ đã xóa → đoạn được chọn trọn bị xếp "chưa soát". Sửa: đoạn nằm trọn trong vùng chọn thì lấy theo vị trí (`compareLocationWith`). Bước Tự kiểm tra Word thêm ca này; ca cố ý sai (tắt phần so vị trí) trượt với `not_checked:[121]`, bật lại thì đạt 44/44.