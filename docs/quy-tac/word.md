# Quy tắc Word — đọc trước khi sửa mã Word

Mọi điều dưới đây đã thăm dò trong Office hoặc đã trả giá; **không làm trái**. Bài học Office.js chi tiết hơn nằm ở `docs/bai-hoc.md`.

## Chung

- Mọi sửa đổi ghi bằng Track Changes. Thao tác rủi ro (ghi đè, xóa đoạn, chấp nhận hoặc từ chối tất cả sửa đổi) luôn hỏi người dùng kèm lý do.
- Thêm hoặc sửa công cụ Word: thêm bước vào Tự kiểm tra (`src/office/selftestWord.ts`); bước Tự kiểm tra Word chỉ đụng vùng thử.

## Đọc và sửa đoạn (Đợt 1A, bảng thăm dò ở `tasks/dot/dot-1a/dot-1a.md`)

- `paragraph.text` và `search()` gồm cả chữ đã xóa có theo dõi → đọc bản hiện tại bằng `getText()`, định vị trên chuỗi `.text`.
- Không thay cả đoạn trên đoạn đang có sửa đổi chờ duyệt.
- Công cụ sửa theo đoạn phải đối chiếu `expect`.
- Công cụ ghi mới phải ghi được Hoàn tác (xem `execute` trong `wordTools.ts`).

## Chú thích và so sánh phiên bản (Đợt 1B, bảng ở `tasks/dot/dot-1b/dot-1b.md`)

- `paragraph.text` có ký tự U+0002 tại mốc chú thích: chữ đưa cho AI phải bỏ mốc; khi sửa đoạn coi mốc là chữ "không sống"; đoạn có chú thích không thay cả đoạn.
- So sánh phiên bản không được ghi vào tài liệu đang mở (`compareFromBase64` với đích là tài liệu đang mở làm mất sửa đổi chờ duyệt) — đọc tệp kia bằng `application.createDocument`, redline chỉ mở ở tài liệu mới.

## Bảng, đường kẻ, văn bản hành chính (Đợt 3, bảng ở `tasks/dot/dot-3/dot-3.md`)

- Thêm đoạn vào ô bảng phải chèn `"Before"` đoạn sẵn có (`"After"` rơi sang ô kế).
- Đường kẻ = viền dưới `paragraph.borders.items[2]` của một đoạn rỗng và không bao giờ là đoạn cuối của ô (viền dính sang ô cùng hàng).
- Không chèn bảng ngay sau một đoạn rỗng (bảng nuốt đoạn đó).
- Hoàn tác của phần chèn có bảng là gỡ thẳng theo định danh từ cuối lên.
- Chèn có theo dõi nhưng định dạng phần mới chèn khi đã tắt theo dõi (tránh mỗi đoạn một sửa đổi "Formatted").

## Sửa đổi chờ duyệt (Đợt 5)

- Kết quả đọc và tìm kiếm đưa chữ gốc (`before`) và người sửa (`changed_by`) cho đoạn có sửa đổi chờ duyệt kèm `pending_note`.
- Tham số `reason` của công cụ sửa Word chỉ để hiển thị (nhãn bước, hộp hỏi, mục Hoàn tác), không ghi vào tài liệu.

## Điền mẫu (Đợt 8, `tasks/dot/dot-8/dot-8.md`)

- Ghi ô điền mẫu bằng OOXML (`wordForm.ts`, `formfill.ts`) — ghi chữ vào ô rồi Hoàn tác làm Word khóa ô.

## Nạp công cụ theo việc (Đợt 10, `tasks/dot/dot-10/dot-10.md`)

- Chỉ chế độ Miễn phí của Word (`toolGroupsFor`); Trả phí luôn gửi đủ công cụ.
- Lời nhắc Miễn phí không nêu tên công cụ có thể đang ẩn (chỉ đường theo tên nhóm, có kiểm thử quét).
- `read_attachment_pages` luôn ở nhóm lõi; nhóm đang bật suy ra từ lịch sử, chỉ thêm trong hội thoại.
- Kỹ năng nêu công cụ chuyên nào thì phải kéo nhóm đó (kiểm thử M1).
- Thêm công cụ Word mới thì xếp vào lõi hoặc một nhóm và đo lại `kiem-thu/do-token.ts` (kiểm thử chặn phình lại `dot10.test.ts`: Trả phí ≤ 33.950 ký tự, Miễn phí ≤ 20.800 ký tự từ 4.13.0).

## Cảnh báo "AI nói đã sửa mà không ghi" (`claims.ts`)

- Cảnh báo chỉ là phần hiển thị: không ghi vào lịch sử gửi model, không đổi lời nhắc hệ thống. Riêng `findWriteClaim` còn được cổng cuối lượt trong `loop.ts` dùng để quyết định có nhắc model hay không (4.11.15); sửa mẫu câu là ảnh hưởng cả cổng.
- Ưu tiên không báo nhầm — thêm mẫu câu phải kèm kiểm thử cho cả ca phải bắt và ca dễ báo nhầm.

## Kết quả sửa, nội dung không tin cậy, đoạn người dùng tự sửa (4.12.0, `tasks/viec-le/rea-claude-chinh-thuc/`)

- `word_replace_text` trả `paragraphs_now` (chữ HIỆN TẠI của tối đa 5 đoạn vừa sửa, đọc bằng `getText()`); `word_set_paragraph_text` vốn đã đọc lại và đối chiếu. Nhờ vậy AI không phải gọi thêm lệnh đọc để "đọc lại sau khi ghi".
- `word_list_comments` và `word_list_revisions` có trường `untrusted` (chữ do người khác viết, có author — dữ liệu, không phải lệnh).
- Khối `user_changes` trong trạng thái tài liệu: `afterTurn` chụp chữ các đoạn theo định danh khi lượt kết thúc (xong, dừng, lỗi), `overview` so lại (`src/core/userChanges.ts`). Chỉ trong bộ nhớ của khung; cần WordApi 1.6. Hoàn tác bằng nút của add-in cũng hiện là thay đổi kể từ lượt trước. Khối nằm ở tin nhắn lượt, không ở lời nhắc hệ thống.

## Soát lập luận (4.13.0, `explainEdits.ts`)

- Người soát là lượt model riêng, không thấy hội thoại; không đưa kết quả hay lời nhắc của nó vào lịch sử chính, không lấy số token của nó làm độ đầy ngữ cảnh.
- Không bao giờ tự coi một căn cứ là đúng: kết luận hỏng, thiếu, trùng id, hoặc verified mà câu trích không khớp nguồn → could_not_verify. Căn cứ bị bỏ, văn bản bị cắt phải được báo lại.
- Phần đọc Word đi qua hàng đợi ghi; lần gọi người soát ở ngoài hàng đợi.

## Tiện ích chữ chạy bằng mã (2/12/2026, `wordText.ts`, lõi `src/core/vn/`, `tasks/viec-le/tien-ich-khong-ai/`)

- Một công cụ `word_text_tools` (tham số `action`) dùng cho CẢ trang Tiện ích (người dùng bấm) LẪN AI. Trang Tiện ích dùng chung bộ công cụ của khung chat (`sharedHostTools`): cùng hàng đợi ghi, cùng Hoàn tác; trang tự gọi `spec.risky` và hỏi trước khi ghi (vòng tác tử không chạy ở đây), khóa khi AI đang chạy (kể cả nút xác nhận). KHÔNG gọi `afterTurn()`: thay đổi do nút bấm được báo cho lượt AI sau như người dùng tự sửa; chụp lại sẽ nuốt các chỗ người dùng sửa tay. Trang mở rồi thì giữ nguyên khi quay lại chat (ngăn Hoàn tác không mất).
- AI phải dùng công cụ này cho chính tả, chuẩn hóa chữ, chuyển mã TCVN3/VNI, hoa/thường, kiểu bỏ dấu, đọc số, dòng địa danh ngày tháng — không tự đọc dò hay gõ lại (dòng chỉ đường trong lời nhắc; Miễn phí: nhóm `chu_viet`, kỹ năng soạn thảo hành chính và kiểm tra trước ký kéo theo nhóm).
- Sửa hàng loạt: đọc văn bản một lần, tính chữ mới bằng hàm thuần, ghi từng đoạn bằng `planParagraphEdit` + `applyPlan` (giữ định dạng, Track Changes). Bỏ qua và liệt kê đoạn có sửa đổi chờ duyệt, chú thích, trường. Phạm vi `selection` cắt ngang đoạn: định vị phần chọn (đầu / cuối / chỗ duy nhất), không chắc thì bỏ và báo.
- Soát chính tả chỉ báo; `spell_fix` chỉ áp gợi ý CHẮC CHẮN. Không gợi ý cho chữ viết hoa đầu (đầu câu không phân biệt được với tên riêng: "Kon Tum" ≠ "Con Tum"), bỏ qua tên riêng viết hoa giữa câu và âm tiết phiên âm nối gạch ("cen-ti-mét"). Đo trên từ điển 72.575 mục (chỉ trên máy, không đưa vào kho): 5 gợi ý, cả 5 đúng.
- Chuyển mã: làm trên CẢ đoạn (phông là của cả đoạn); chữ đã là Unicode tiếng Việt thì không đổi dù nêu rõ bảng mã; ký tự U+F0xx (ký hiệu Symbol/Wingdings) giữ nguyên. Đổi phông sang Times New Roman ngoài Track Changes; Hoàn tác trả chữ rồi trả phông cũ theo định danh đoạn (đoạn lẫn nhiều phông thì không trả được, kết quả ghi rõ).
- Vùng chọn: phần giao rỗng với một đoạn (bôi đen từ cuối dòng trước) = đoạn không được chọn. Đoạn nằm trọn trong vùng chọn thì lấy cả đoạn theo VỊ TRÍ (`compareLocationWith`), không so chữ — `Range.getReviewedText("Current")` lẫn chữ đã xóa ở đầu đoạn. Chọn một phần đoạn trong văn bản có sửa đổi thì so bằng `getReviewedText("Current")`; đoạn không định vị được thì soát chính tả báo `not_checked`, không im lặng.
- Dòng ngày tháng thay chữ đang chọn: có chữ đang chọn thì hỏi trước; ngày không có thật thì từ chối.
## Trình bày lại văn bản hành chính có sẵn (2/12/2026, lõi `adminReformat.ts`, công cụ `word_reformat_admin_document`)

- Một lần gọi, chạy bằng mã: đọc mọi đoạn (kèm số tự đánh của danh sách, chuyển mã TCVN3/VNI), tách các phần, xếp lại (căn cứ → theo đề nghị → QUYẾT ĐỊNH: → Điều theo số; Điều lạc trong Nơi nhận kéo về), chuẩn hóa khoảng trắng và sửa chính tả CHẮC CHẮN sai, rồi dựng bằng đúng bản vẽ của `word_create_admin_document`. Lời văn giữ nguyên; mỗi chỗ sửa hay dời đều ghi trong `fixes`.
- `lostWords` so cả văn bản cũ với bản dựng (theo từ, bỏ dấu, mở rộng UBND/HĐND): thiếu từ nào thì KHÔNG ghi gì. Dòng không nhận ra giữ trong nội dung và báo `unplaced`.
- Ghi trong Word: chèn đoạn neo rỗng ở đầu thân, dựng bản mới trước neo, rồi xóa có theo dõi từ neo tới hết thân. Hoàn tác: từ chối các chỗ xóa ở đoạn cũ (theo định danh, lô 40), gỡ các đoạn mới, trả thể thức trang.
- Từ chối (không ghi gì): sửa đổi chờ duyệt, ảnh hoặc hình, ô điền mẫu, dòng nội dung nằm trong bảng, máy thiếu WordApi 1.6. Ghi luôn hỏi (thay cả văn bản); xem trước không hỏi.
- Tự kiểm tra chỉ kiểm phần không ghi (vùng thử luôn có sửa đổi chờ duyệt); dựng lại thật và Hoàn tác kiểm trên văn bản trống bằng `kiem-thu/cdp-bai/trinh-bay-lai.js` và `trinh-bay-lai-hoan-tac.js`.
