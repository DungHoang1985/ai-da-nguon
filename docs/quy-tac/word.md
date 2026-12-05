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

## Đợt kiểm định văn phòng (5/12/2026): dấu cách không ngắt, thành phần NĐ30, bảng và ảnh tràn lề

- **Dấu cách không ngắt** (`src/core/vn/nonbreak.ts`): MỘT bảng chung cho báo (`word_check_consistency` trả `nonbreak`: số chỗ thiếu + 3 ví dụ, không thêm loại điểm), sửa (`word_text_tools` action `nonbreak`, nút ở trang Tiện ích) và chuẩn hóa (normalize GIỮ U+00A0 ở chỗ bảng nói, U+202F / U+2007 ở đó đổi thành U+00A0, chỗ khác vẫn thành dấu cách). Nối từng cặp: số – đơn vị đầu tiên ("100 tỷ đồng" chỉ nối 100–tỷ), nhãn – số (Điều, khoản, điểm + một chữ cái, Chương / Mục / Phần / Phụ lục + số La Mã, ngày, tháng, năm, Lô, Thửa, Tờ). Không có "%". Không đụng: dải số ("2024-2030", "5 - 10", "- 5"), số dính "/" (số hiệu, ngày viết số), giờ "10:30", từ 9 chữ số liền, nhóm số cách nhau bằng dấu cách, địa chỉ web, email; trường do lớp Office bỏ qua.
- Trong mã KHÔNG viết U+00A0 thật: dùng `String.fromCharCode(160)` hoặc chuỗi thoát. Sửa tệp bằng Python thì dùng chuỗi raw: chuỗi thường biến chuỗi thoát U+0007, CR LF thành ký tự thật (gặp lại 5/12/2026; `tai-lieu.test.ts` bắt ký tự điều khiển).
- **Thành phần thể thức NĐ30 trên văn bản có sẵn** (`src/core/nd30check.ts`, trong `word_check_page_format`, tham số `nd30`; tự chạy với văn bản hành chính, xem `nd30Auto` bên dưới): chỉ CẢNH BÁO (`warnings`: thành phần, hiện tại, nên, số đoạn), không đổi `conforms`. Đoạn đọc ra thuộc tính null (lẫn nhiều kiểu) thì bỏ qua. Không đo độ dài đường kẻ. Quốc hiệu một dòng chỉ ƯỚC LƯỢNG (`estimateWidthMm` so với bề rộng ô, báo khi vượt 5%). Căn cứ chỉ xét khi sau đó có "QUYẾT ĐỊNH:" / "QUYẾT NGHỊ:" / "Điều 1." ("QUYẾT ĐỊNH" không hai chấm là tên loại). Đoạn nội dung thường = ngoài bảng, danh sách, tiêu đề, khối đầu, khối ký, Nơi nhận, Kính gửi; từ 40 ký tự, không in hoa, không đậm / nghiêng cả đoạn, không canh giữa / phải. Lùi đầu dòng chấp nhận 26,5–37,5 pt; cách đoạn = spaceAfter + spaceBefore của đoạn sau, tối thiểu 5,9 pt (đoạn sau rỗng thì thôi); giãn dòng chỉ báo khi dưới 11,5 pt hoặc từ 23,5 pt (không đọc được kiểu Exactly / Multiple; dòng đơn 12 và 1,5 dòng 18 đều đúng). Tiêu đề "Title Case" chỉ báo khi từ 6 từ, có ít nhất 2 từ chức năng viết hoa và không từ chức năng nào viết thường (tiêu đề hợp đồng có thuật ngữ viết hoa không bị báo). Văn bản do `word_create_admin_document` dựng không bị báo (kiểm thử).
- **Bảng, ảnh tràn lề** (`src/core/pageobjects.ts`, `src/office/wordObjects.ts`): vùng trình bày = pageWidth − lề trái − lề phải của chính phần chứa đối tượng (`Range.sections`); bề rộng bảng = tổng `cell.columnWidth` của hàng rộng nhất (KHÔNG dùng `table.width`); sai số 2 pt. Không xét bảng không viền (6 viền `getBorder(...).type` đều None), bảng lồng, ảnh trong ô bảng, ảnh nổi (chỉ đếm `body.shapes` để báo). Bảng có viền từ 10 hàng mà OOXML (`table.getRange().getOoxml()`, chỉ đọc cho bảng ứng viên, một lần sync) không có `<w:tblHeader/>` ở bảng ngoài cùng → cảnh báo; đọc OOXML lỗi thì không báo. KHÔNG dùng `headerRowCount` để biết có lặp hay không (xem số đo dưới). Không kiểm cantSplit (không có API).
- **Sửa**: `word_set_page_format` `fit_objects=true` — thu ảnh cùng dòng về bề rộng vùng trình bày (giữ tỷ lệ), nhân bề rộng mọi ô của bảng tràn với cùng hệ số, đặt `headerRowCount = max(1, giá trị đọc ra)` cho bảng dài; ghi khi Theo dõi thay đổi TẮT (như thể thức trang); Hoàn tác trả đúng bề rộng, chiều cao theo định danh đoạn; hàng tiêu đề chỉ tắt lại (`= 0`) khi kiểu dáng "hàng đầu" (tblLook firstRow) vốn tắt, còn lại GIỮ lặp và lời báo lúc sửa nói rõ ("giữ lặp hàng tiêu đề… Office.js không tắt riêng được") (đoạn đầu của bảng qua `parentTableOrNullObject`; ảnh theo thứ tự trong đoạn). Chỉ nêu `fit_objects` thì không đổi lề, khổ giấy và không hỏi. `from` / `to` (không công bố) giới hạn theo số đoạn cho Tự kiểm tra.
- Số đo Office.js 5/12/2026 (WordApi 1.9, WordApiDesktop 1.4): `paragraph.text`, `getText()` giữ U+00A0; `paragraph.search("100 tỷ")` với dấu cách thường CŨNG khớp bản có U+00A0 → định vị theo vị trí trong chữ, không theo kết quả tìm (`applyPlan` đối chiếu vị trí `start` khi số kết quả lệch); thay một dấu cách bằng `insertText` U+00A0 kiểu "Replace" được. `table.width` trả bề rộng ưa thích cũ (tblW 700 pt khi các ô cộng lại 467,5 pt); `cell.columnWidth` ghi được (CHƯA đo có làm bảng hẹp lại khi dàn trang — bước Tự kiểm tra 5/12 đo); `table.headerRowCount = 1` ghi `<w:tblHeader/>` ở hàng 1 (`= 2` → hai hàng), kiểu dáng giữ nguyên. Hàng tiêu đề (lead đo trong Word 5/12/2026): bảng mới `insertTable` ĐỌC ra `headerRowCount = 1`, `rows.getFirst().isHeader = true` dù OOXML không có `<w:tblHeader/>` — getter theo kiểu dáng `w:firstRow="1"`, không theo cờ "lặp lại ở đầu trang"; GHI `headerRowCount = 0` xóa `<w:tblHeader/>` VÀ đổi `w:firstRow` thành 0 (mất tô màu hàng tiêu đề) → không trả được trạng thái "kiểu dáng bật, lặp tắt" bằng API này; đang Theo dõi thay đổi thì các lệnh định dạng này sinh sửa đổi "Formatted". `inlinePicture.width` ghi được, giữ tỷ lệ khi `lockAspectRatio`; ảnh nổi không nằm trong `body.inlinePictures`. Đọc được `section.pageSetup` (pageWidth, leftMargin, rightMargin, điểm); đoạn: lineSpacing, spaceAfter, spaceBefore, firstLineIndent, alignment, styleBuiltIn, outlineLevel, tableNestingLevel, isListItem; phông: bold, italic, size, name, allCaps.
- Nạp lại một tập hợp (`ps.load(...)` lần nữa, kể cả trong hàm con như `readNd30`) THAY các phần tử cũ: thuộc tính đã nạp trước đó mất ("The property 'uniqueLocalId' is not available", lead gặp 5/12/2026 trong `word_check_page_format`). Dùng hết thuộc tính của lần nạp trước (dựng bảng tra định danh đoạn) rồi mới gọi hàm nạp lại, hoặc nạp đủ thuộc tính trong một lần.
- **Sửa theo Gemini rà độc lập nhóm 1 (5/12/2026)**:
  - NĐ30 tự chạy (`nd30Auto`) khi có Quốc hiệu VÀ dấu hiệu văn bản hành chính: tên loại NĐ30 in hoa (QUYẾT ĐỊNH, TỜ TRÌNH, BÁO CÁO, THÔNG BÁO, KẾ HOẠCH, BIÊN BẢN…), dòng "V/v", hoặc "Số: …/…-XX". Không tự chạy khi có tên HỢP ĐỒNG, THỎA THUẬN, PHỤ LỤC HỢP ĐỒNG, BIÊN BẢN THỎA THUẬN / BÀN GIAO / GHI NHỚ / THANH LÝ, GIẤY ỦY QUYỀN, CAM KẾT. `nd30=true` vẫn chạy mọi văn bản.
  - `outlineLevel` nhận cả số lẫn chuỗi "OutlineLevel1..9".
  - Địa danh, ngày tháng: dòng ≤ 80 ký tự, đúng mẫu "<địa danh>, ngày … tháng … năm …" (số hoặc để trống); địa danh có số được; bỏ "Hôm nay, …", "Tại …"; chỉ tìm trước phần nội dung.
  - Nơi nhận: nhãn `/^Nơi nhận(?:\s*:|\s*$)/`; danh sách tự động của Word (isList) không đòi gạch; một mục ngắt mềm vẫn là một mục.
  - Quốc hiệu ngắt bằng Shift+Enter được nhận ra; chữ thường chỉ báo một lần và không báo khi allCaps; tên loại gộp trích yếu bằng Shift+Enter chỉ xét in hoa dòng đầu.
  - Căn cứ chỉ là khối liền ngay trước "QUYẾT ĐỊNH:" / "Điều 1.".
  - Có phụ lục (dòng in hoa "PHỤ LỤC" sau Nơi nhận hoặc khối ký): khối ký, Nơi nhận tìm trước phụ lục; phụ lục không xét như nội dung.
  - Dấu cách không ngắt: "Chương I - Quy định chung" vẫn nối; chỉ chặn dải "Chương I - III", "điểm a - c". Biểu thức dựng sẵn khi nạp mô-đun: 200.000 ký tự dưới 500 ms (trước ~670 ms). Đầu vào phải là NFC (vị trí trả về theo chuỗi gốc); chữ tổ hợp thì bỏ sót, không sửa sai; phần đếm KHÔNG đổi NFC (khớp phần sửa) và kèm lời nhắc chạy `normalize` trước (Gemini vòng 2).
  - Ví dụ xem trước của `nonbreak` đánh dấu U+00A0 bằng "␣" (`mark`).
  - Kiểm thử `nonbreak.test.ts` chặn U+00A0 / U+202F / U+2007 thật trong mã nguồn; các tệp cũ có sẵn được miễn theo danh sách.
  - Bảng, ảnh:
    - bề rộng ô lọc số hữu hạn > 0;
    - bảng dài chỉ đo 50 hàng đầu (có ghi chú); chạm trần 60 bảng / 120 ảnh có ghi chú;
    - ảnh cùng dòng trừ thụt lề trái, phải và thụt dòng đầu dương của đoạn;
    - Hoàn tác từng đối tượng trong lượt riêng, nêu tên cái không trả được; đi lên bảng cấp 1 khi đoạn đầu nằm trong bảng lồng;
    - ảnh khóa tỷ lệ chỉ trả bề rộng;
    - bước chỉ thu bề rộng không đụng hàng tiêu đề.

- Đo 5/12/2026 (`kiem-thu/cdp-bai/tham-do-word-bang-anh-hoan-tac.js`, WordApi 1.9, WordApiDesktop 1.4): ghi `cell.columnWidth` thì `table.width`, `gridCol`, `tcW` theo luôn (thu 0,5 lần: 467,5 → 233,7 pt; `tblW` vẫn "auto") — không cần ghi `table.width`. Đoạn đầu của bảng có bảng lồng ở ô (0,0) nằm trong bảng lồng (`tableNestingLevel` 2); đi ngược `parentTableOrNullObject` lên được bảng cấp 1. Không có `getParagraphByUniqueLocalIdOrNullObject`; tìm đoạn đã xóa theo định danh ném `ItemNotFound` → Hoàn tác từng đối tượng trong `Word.run` riêng. `paragraph.outlineLevel` trả SỐ (tiêu đề 1 = 1, đoạn thường = 10), không phải chuỗi enum.

## Nhóm 2 kiểm định văn phòng và rà vòng 2 (5/12/2026, lõi `docstructure.ts`, `nd30check.ts`, `pageobjects.ts`, `vn/nonbreak.ts`)

- **Chỉ báo, không tự sửa, ưu tiên không báo nhầm**:
  - Tiêu đề nhảy cấp (Heading N → N+2) vào phép `numbering`.
  - Mục lục lệch tiêu đề (so CHỮ từng mục, bỏ số trang sau tab; không so số trang) vào phép `reference`, gợi ý "cập nhật mục lục (References → Update Table)".
    - Kiểm toán nhóm 2 (6/12/2026): chỉ lấy trường TOC TIÊU ĐỀ (bỏ `\c`, `\a`; bỏ `\f` không kèm `\o`). Mã có `\t` / `\f` thì không báo mục thừa; mã có `\b` hoặc mục lục > 400 dòng thì không báo tiêu đề thiếu. Số trang kèm số chương ("1-1", "II-3", "A-4") cũng bỏ. Tiêu đề thiếu ghép một-một theo thứ tự (hai tiêu đề trùng chữ cần hai mục).
  - Thiếu số trang (không có trường PAGE / NUMPAGES ở đầu, chân trang; nhiều trang theo số trang Word hoặc > 40 đoạn) vào cảnh báo của `word_check_page_format`.
    - "Số trang ở chân trang" (NĐ30) chỉ khi văn bản nhiều trang, chân trang có trường PAGE (NUMPAGES một mình không tính) và đầu trang không có hình / hộp chữ (có thì không kết luận).
  - Văn bản NĐ30 trích quy định Phụ lục I mục II.7 (toàn văn dòng 611, 795).
  - Không thêm loại enum mới cho công cụ; mô tả công cụ không đổi.
- **NĐ30**:
  - Ký hiệu hợp đồng, phụ lục, biên bản bàn giao / nghiệm thu / thanh lý, ủy quyền trong dòng Số không phải dấu hiệu tự chạy (HĐND, HĐQT, HĐTV vẫn là).
  - Tên hợp đồng, thỏa thuận chỉ xét trong vùng tên (trước Kính gửi / Căn cứ / Điều 1), kể cả đoạn allCaps.
  - Danh sách loại = Điều 7 (dòng 123, `ND30_DIEU7`); công văn, hợp đồng, bản ghi nhớ, bản thỏa thuận, giấy ủy quyền không là dấu hiệu tự chạy, có lý do trong `ND30_NOT_AUTO`.
  - Tên cơ quan chỉ lấy ở ô trái CÙNG HÀNG với ô Quốc hiệu (lớp Office đọc `rowIndex`, `cellIndex`); ngoài bảng, hộp chữ, không rõ ô thì bỏ phép kiểm này.
  - Cách đoạn so với đoạn có chữ kế tiếp; đoạn trống xen giữa, đoạn sau trong bảng, danh sách hay khối ký thì không xét. Thụt lề không đọc được thì bỏ, không coi là 0.
  - Quốc hiệu chung đoạn với thành phần khác: ghi chú "không kiểm được định dạng".
  - "Từ Sơn, ngày …" là địa danh.
- **Dấu cách không ngắt**:
  - Dải nhiều khoảng trắng giữa số – đơn vị, nhãn – số thay bằng MỘT U+00A0, đếm cùng cách.
  - "Điều 5a", "khoản 2a", "điểm 3b" được nối.
  - Thêm cm², mm², ml, °C, km/h. KHÔNG thêm "l" trơn.
- **fit_objects**:
  - Ảnh có chỗ < 72 pt (thụt lề bất thường) hoặc bề rộng không đọc được thì không thu, có ghi chú.
  - Bảng có ô không đọc được bề rộng là "không đo đủ": không kết luận vừa, không thu, có ghi chú.
  - Bảng dài nạp ô theo lô 600 hàng; hệ số thu tính lại theo mọi hàng (chỉ thu thêm).
  - Lượt ghi lỗi giữa chừng thì trả lại mọi đối tượng đã chụp, báo cái đã trả và cái không.
  - Bật lại Theo dõi thay đổi lỗi không che lỗi gốc, có báo.
  - Hàng tiêu đề lặp chỉ đếm các hàng liền nhau từ hàng 1.
  - Cảnh báo bảng dài là khuyến nghị.
  - `word_set_page_format`: thu bảng, ảnh lỗi sau khi đã đổi thể thức trang thì trả `ok: false, partial: true` kèm phần đã làm.
- **Hoàn tác có lời nhắn**:
  - `UndoEntry.undo` / `UndoStep` được trả chuỗi; khung hiện chuỗi đó cùng "Đã hoàn tác N thao tác".
  - fit_objects dùng chỗ này để nói "hàng tiêu đề lặp vẫn giữ vì Office.js không tắt riêng được".
  - Không có gì để trả thì không tạo bước Hoàn tác.
- **Mã phát hiện** (`findingcodes.ts`, `docs/quy-tac/ma-phat-hien.md`):
  - Soát nhất quán: WN01–WN13. Luật con `rule` (heading_jump, toc_orphan, toc_missing) có mã riêng.
  - Cảnh báo thể thức trang: WT01–WT26 (số trang, bảng / ảnh, từng thành phần NĐ30 theo `ND30_ELEMENTS`).
  - Mã không đổi, không dùng lại.
- **Chặn bằng máy**: `nonbreak.test.ts` trượt khi mã nguồn hay kiểm thử chứa ký tự điều khiển thật (lỗi lặp lại: "\b" trong chuỗi thành ký tự 0x08).
- Đo 5/12/2026 (`kiem-thu/cdp-bai/tham-do-word-muc-luc-so-trang.js`): trường ở đầu / chân trang đọc được qua `section.getHeader/getFooter(...).fields` — mã " PAGE  \* MERGEFORMAT " (`type` "Page"), " NUMPAGES … " ("NumPages"). Mục lục: mã " TOC \o "1-3" \h \z \u … ", các đoạn trong kết quả trường đọc được từng dòng dạng "chữ<tab>số trang" (dòng đầu kiểu rỗng, các dòng sau "TOC 2", "TOC 3"); `body.fields` liệt kê cả HYPERLINK / PAGEREF con. Số trang đọc được (WordApiDesktop): 1 trang → 4 trang sau khi thêm 80 đoạn.

