# Mở rộng soát nhất quán Word không dùng AI — kế hoạch (4/12/2026, đã phản biện; anh duyệt 4/12: B1 → B2 → A, hoãn C)

Nguồn ý tưởng: nghiên cứu một add-in thương mại đã cài trên máy (ghi chú chi tiết ngoài Git, `_luu-cuc-bo/`). Ở đây chỉ ghi cách làm của add-in mình, không chép mã hay tài sản của bên khác.

Phạm vi "Ưu tiên 1": (A) bỏ phiếu kiểu viết số chiếm đa số; (B) ngoặc / dấu nháy mở quên đóng, chữ viết tắt chưa giải nghĩa; (C) chống trượt vị trí khi sửa từng điểm; (D) kiểm chứng đọc số trường LISTNUM / AUTONUM bằng `getOoxml`.

## 0. Hiện trạng (đã đối chiếu mã)

| Việc đề xuất | Add-in đã có | Còn thiếu |
|---|---|---|
| Soát nhất quán | `consistency.ts` 7 loại; nút "Soát nhất quán" (trang Tiện ích); công cụ `word_check_consistency` | Kiểu viết số, ngoặc, viết tắt |
| Khoảng trắng, dấu câu, ngoặc kép thẳng → cong | `normalize` của `word_text_tools` | — (không làm lại) |
| Sửa hàng loạt không trượt | Mỗi lần sửa đọc văn bản MỘT lần rồi ghi trong cùng `Word.run`; mỗi đoạn một `planParagraphEdit` (nhiều chỗ một lần `sync`); định vị đoạn bằng chỉ số + `expect` | Sửa **từng điểm đã liệt kê** khi người dùng đã sửa tay xen vào; Hoàn tác **từng điểm** |
| Đọc số LISTNUM | Đợt 1A: `Range.listFormat` (WordApiDesktop 1.3, không có trên Word web) đọc được **một ca thử** ("1)"); `field.result` rỗng; AUTONUM không đường nào đọc được | Chưa nối vào mục lục điều khoản |

Trượt vị trí **chưa xảy ra** với cách sửa hiện nay (luôn tính lại trên bản vừa đọc); nó chỉ xuất hiện khi thêm nút "Sửa chỗ này" trên danh sách đã soát từ trước. Vì vậy C gắn với nút sửa của A, B.

## A. Kiểu viết số chiếm đa số (`src/core/numstyle.ts`, hàm thuần)

1. **Một trục phiếu**: kiểu Việt (chấm nghìn, phẩy thập phân) · kiểu Anh (phẩy nghìn, chấm thập phân) · khoảng trắng nghìn ("1 000 000"). Các trục phụ riêng: % liền hay cách, đơn vị tiền (đồng / VNĐ / VND / đ), ngày (dd/mm/yyyy, "ngày … tháng … năm …", có hay không số 0 đầu).
2. **Phiếu chỉ từ số không mơ hồ và không bị bảo vệ**:
   - ≥ 2 nhóm phân cách ("1.000.000", "1,000,000");
   - số thập phân chỉ khi **có đơn vị đi kèm** (%, m², ha, đồng, lần, tháng…): "12,75 %", "0,5 ha". "5.3" trần **không** là phiếu.
   - Mỗi bảng tối đa 3 phiếu (bảng 40 dòng không được áp đảo lời văn).
3. **Không bỏ phiếu, không báo** (mỗi ca thành ca kiểm): số đầu đoạn và số trùng khóa điều trong mục lục (`clauseKey`); số sau "Điều, khoản, điểm, mục, tiểu mục, phụ lục, bảng, hình, phiên bản, v"; số hiệu văn bản ("12/2024/QH15", "01/2026/HĐMB-ABC", "QCVN 01:2021/BXD"); số bắt đầu bằng 0 với nhóm đầu > 1 chữ số (điện thoại "0912.345.678", tài khoản "0011.000.123456"); số thửa, tờ bản đồ, số GCN, mã hồ sơ ("000.00.12.H29-260101-0001"); tọa độ VN-2000 ("X = 2345678.123"); ngày có chấm ("05.3.2026"); giờ; số nhà "12/3"; số thứ tự "1.1."; năm đứng riêng; URL, email; chữ trong trường (field).
4. **Theo ngôn ngữ đoạn**: đoạn/ô có tỉ lệ âm tiết tiếng Việt thấp (`isVietSyllable`) bỏ phiếu nhóm riêng. Hợp đồng song ngữ có hai nhóm đều đủ phiếu → mỗi nhóm so với đa số của nó; không báo chéo.
5. **Báo** khi nhóm có đa số ≥ 70% và ≥ 5 phiếu; gom thành **một điểm cho mỗi kiểu lệch** kèm số chỗ và danh sách đoạn ("Văn bản viết 1.000.000 ở 37 chỗ; 3 chỗ viết 1,000,000: ¶12, ¶40, ¶41").
6. **Số mơ hồ** một nhóm ba chữ số ("1,500"): chỉ báo khi đơn vị buộc số nguyên (đồng, VND, căn, người, lô, thửa) — "1,500 đồng" trong văn bản kiểu Việt là đáng ngờ; m², ha, m, % thì không báo (diện tích đo đạc có ba chữ số lẻ). Thống nhất cách đọc với `parseFigure` (hiện đọc "1,500" và "1.500" đều là 1500) để phép số – chữ và phép kiểu số không ra hai giá trị.
7. **"m2"**: kiểm `font.superscript` của chữ "2" (Word hay định dạng chỉ số trên) trước khi báo; không đọc được định dạng thì chỉ báo, không sửa.
8. **Sửa tự động** chỉ cho trường hợp không đổi giá trị: ≥ 2 nhóm phân cách theo kiểu đa số của nhóm ngôn ngữ, khoảng trắng trước %. Số mơ hồ chỉ báo. Luôn Track Changes.

## B. Hai phép soát mới

**B1. Ngoặc, dấu nháy** (`(` `)`, `[` `]`, `“` `”`, `"` lẻ)
- Ngăn xếp trên toàn văn bản, **không cắt theo điều khoản**: dấu mở được mang sang tới khi gặp dấu đóng (phụ lục sửa đổi trích nguyên nhiều điều: “1. … Điều 6. …”). Đoạn mở bằng “ khi dấu trước chưa đóng là kiểu trích nhiều đoạn hợp lệ. Chỉ báo dấu mở còn treo tới hết văn bản, hoặc dấu đóng không có dấu mở.
- Báo đúng tên lỗi: "thiếu ngoặc đóng", "ngoặc đóng thừa", "dấu nháy đóng ngược chiều" (“ABC“).
- Loại trừ (mỗi ca thành ca kiểm): ký hiệu liệt kê không có ngoặc mở "a)", "1)", "iv)", "đ)", "A)", "1.1)" ở đầu đoạn, sau `;` `:` `,`, sau "điểm", "tiết", "khoản", và kiểu "các điểm a, b và c)"; dấu ’ trong tên nước ngoài (O’Neill) và dấu lược tiếng Anh; ký hiệu độ – phút – giây 21°01'30", inch 55”; biểu tượng cảm xúc; ngoặc mở và đóng ở hai ô bảng kề nhau.

**B2. Chữ viết tắt** — viết **mẫu giải nghĩa mới** (không dùng nguyên `findDefinitions`: `DEF_PAREN` hiện bắt buộc có ngoặc kép)
- Nhận giải nghĩa: "Ủy ban nhân dân (UBND)" và "Value Added Tax (VAT)" (khớp chữ cái đầu sau khi bỏ dấu, bỏ "và", nhận "&"), "UBND (Ủy ban nhân dân)", "(sau đây gọi tắt là GCN)", "(viết tắt là GCN)", có hay không ngoặc kép, "(“Giấy Chứng Nhận” hoặc “GCN”)", dòng "GCN: …" / "GCN là …", bảng giải thích từ ngữ hai cột (chữ và nghĩa ở hai ô), giải nghĩa nằm ở phụ lục.
- Ứng viên: ≥ 2 chữ hoa, không phải âm tiết tiếng Việt, không phải số La Mã, không trong số hiệu văn bản; **bỏ** chữ đứng ngay sau "Công ty", "TNHH", "Cổ phần", "Tập đoàn", "Ngân hàng" (tên riêng); dòng giới thiệu bên ("BÊN A: …") vẫn soát để nhận giải nghĩa lần đầu.
- Danh sách miễn đặt ở tệp dữ liệu, đủ rộng: VND, VNĐ, USD, VAT, UBND, HĐND, CCCD, CMND, MST, TP, HCM, TNHH, CP, JSC, LLC, Ltd, PCCC, BQL, BQT, ISO, TCVN, QCVN, GCN, QSDĐ, GCNQSDĐ, BĐS, NĐ, QH, TT, BXD, BTC, VPĐKĐĐ, ĐKKD, GPXD, VN-2000, BLDS…; người dùng thêm qua chỉ dẫn riêng.
- Ưu tiên báo **dùng trước khi giải nghĩa** và **giải nghĩa hai lần khác nhau**; các chữ "chưa giải nghĩa" gom thành **một** điểm liệt kê.
- Chấp nhận (ghi rõ): âm tiết trùng chữ viết tắt ("VAT" → "vat") bị bỏ sót; chữ in hoa nhấn mạnh ("KHÔNG ĐƯỢC") không bị báo vì là âm tiết.

**Chung A, B**
- Ba phép mới (`style`, `bracket`, `abbr`) **không** vào mặc định của nút "Soát nhất quán" cũ và của lần AI gọi không ghi `checks` ở đợt này; chạy từ ô tích trên trang Tiện ích. Lý do: không đẩy điểm báo quan trọng xuống trang sau, không đổi mô tả công cụ (giữ bộ nhớ đệm). Mỗi phép có trần số điểm.
- Mô tả `checks` của công cụ: cân nhắc kiểu chuỗi có mô tả cố định để thêm phép sau này không đổi lời nhắc.

## C. Chống trượt vị trí khi sửa từng điểm

1. Mỗi điểm mang mốc: chỉ số đoạn, `expect` (đầu đoạn), chuỗi khớp, 30 ký tự trước / sau, vị trí cũ, và `uniqueLocalId` chỉ làm **gợi ý** (tài liệu Office: đổi giữa các phiên và người cùng soạn, cần thuê bao Microsoft 365). Danh sách điểm hết hiệu lực khi đóng / mở lại tài liệu.
2. `relocate()` (hàm thuần, `worddiff.ts`) chạy trên **bản hiện tại C** (không phải chuỗi đánh dấu M, vì M còn chữ đã xóa có theo dõi), rồi chuyển sang `planParagraphEdit(M, C, N)`. Trước khi chấm, áp các sửa của chính add-in vào ngữ cảnh đã lưu (sửa điểm 1 không làm hỏng ngữ cảnh điểm 2 nằm sát). Tìm đoạn: gợi ý `uniqueLocalId` → `locateParagraph` → ±3 đoạn. Chấm mọi lần xuất hiện theo ngữ cảnh trước, sau, khoảng cách; nhận khi đạt ngưỡng và hơn điểm nhì một khoảng. Chuỗi khớp đã không còn mà ngữ cảnh khớp → báo "đã được sửa", không phải "không tìm thấy".
3. Sửa nhiều điểm: định vị tất cả trên cùng một lần đọc, bỏ điểm chồng vùng (báo số điểm bỏ), gom theo đoạn.
4. Hoàn tác từng điểm bằng khóa sửa đổi (`changeKey`/`addedKeys`). Điểm nào `diffChanges` báo `merged`/`removed` ≠ 0 hoặc khóa trùng với điểm khác trong cùng đoạn (cùng chữ, cùng phút) → dùng lối "đưa chữ về như cũ" hoặc tắt nút "Hoàn tác chỗ này" và nói rõ. Đã chấp nhận sửa đổi thì không hoàn tác từng điểm được.
5. Trang Tiện ích: danh sách điểm có "Đến", "Sửa" (điểm sửa được), "Sửa mọi chỗ chắc chắn" (hỏi trước), "Hoàn tác chỗ này".

## D. LISTNUM / AUTONUM — thăm dò ngắn, làm cuối

Giá trị thấp (Đợt 1A: hiếm gặp) → chỉ một buổi thăm dò ~1 giờ; chỉ viết `fieldnum.ts` khi có văn bản thật của anh chứa AUTONUM/LISTNUM.

Câu hỏi đo trên Word thật (desktop ẩn, tệp `aidn-thu-listnum.docx` đã dựng: LISTNUM LegalDefault / NumberDefault, `\l`, `\s`, không tên danh sách, hai trường một đoạn, `fldSimple`, AUTONUM, AUTONUMLGL, AUTONUMOUT):
1. `getOoxml()` trả dạng gì (tài liệu chỉ ghi `string`; thường là Flat OPC `<pkg:package>` → khi đó **không cần jszip**; chưa xác nhận), có mã trường, có kết quả đã tính, có `numbering.xml`; thời gian. Chỉ gọi cho **đoạn có trường** (`paragraph.fields`), không gọi cả thân văn bản (ảnh quét phụ lục làm chuỗi hàng chục MB).
2. `listFormat` đọc đúng những ca LISTNUM nào; `field.type` / `field.result` (WordApi 1.4/1.5).
3. Word có ghi kết quả vào tệp khi lưu không.
4. Chuẩn so: PDF xuất ở chế độ **bản cuối** (không hiện sửa đổi).
5. Luật cần cho tự tính (nếu làm): LISTNUM `\s n` = đặt số bắt đầu tại trường đó là n; nhiều LISTNUM không `\l` trong một đoạn → mỗi trường sau xuống một cấp; LISTNUM không tên trong đoạn đã đánh số dùng danh sách của đoạn, không có thì NumberDefault; kiểu hiện của NumberDefault "1)" "a)" "i)", LegalDefault "1." "1.1.", OutlineDefault; danh sách tên riêng trong `numbering.xml`. AUTONUM/AUTONUMLGL/AUTONUMOUT: `\s` là **ký tự phân cách**, AUTONUMLGL có `\e`.

### Kết quả thăm dò D (4/12/2026, Word thật trên desktop ẩn, khung add-in 4.20.0; bằng chứng `bang-chung/listnum-*`)

| Câu hỏi | Kết quả |
|---|---|
| `body.getOoxml()` trả gì | Chuỗi **Flat OPC** (`<pkg:package>`), 59 KB, 97 ms; có mã trường (`instrText`, `fldSimple`), có `numbering.xml`, `styles.xml`; **không có kết quả đã tính** (0 `separate`). jszip không cần |
| Word có ghi số vào tệp khi lưu | **Không** (lưu bằng `document.save()` rồi mở tệp: 0 kết quả trường) |
| `field.result` | Rỗng với mọi LISTNUM / AUTONUM (như 1A) |
| `paragraph.fields` (WordApi 1.4) | Đọc **mã và loại trường của mọi đoạn trong một lần sync, 30 ms** → không cần `getOoxml` để biết đoạn nào có trường gì |
| `listFormat.listString` (WordApiDesktop 1.3) | Đúng 9/9 đoạn LISTNUM so bản in ("1.", "1.1.", "1.2.", "2.", "2.1.", "5)", "6)", "7)"); đoạn có **hai** LISTNUM chỉ trả số của trường đầu ("b)", thiếu "c)") |
| AUTONUM / AUTONUMLGL / AUTONUMOUT | Không API nào đọc được. Bản in: AUTONUM "1." "2." (đoạn thường xen giữa không đếm) "3."; AUTONUMLGL "1." / "1.1." theo cấp tiêu đề; AUTONUMOUT "1." |
| Bất ngờ | Bộ đếm LISTNUM **dùng chung giữa các tên danh sách**: LISTNUM NumberDefault cấp 2 ngay sau "2.1." (LegalDefault) hiện "b)" "c)", không phải "a)" "b)". Tự tính theo tên danh sách sẽ sai ca này |

**Kết luận D:** đọc được bằng cách khác, đơn giản hơn đề xuất gốc. LISTNUM: dùng `listFormat` (đã có sẵn đường đọc, chỉ cần nối vào mục lục điều khoản; Word web không có). AUTONUM: `paragraph.fields` biết đoạn nào có AUTONUM, tự đếm theo thứ tự đoạn (luật đơn giản, khớp bản in); AUTONUMLGL/OUT theo cấp tiêu đề. **Không dùng `getOoxml` + jszip.** Việc còn lại nhỏ (≈ nửa ngày) nhưng giá trị thấp → chỉ làm khi gặp văn bản thật có các trường này.

## Tiêu chí nghiệm thu

| Tiêu chí | Cách kiểm |
|---|---|
| Phép soát bắt được lỗi cài sẵn | Kiểm thử máy: mỗi phép có bộ lỗi cài sẵn, đo **độ sót** (cài N, bắt được bao nhiêu) |
| Phép kiểm có tác dụng (quy tắc ca cố ý sai) | Mỗi phép một ca: cố tình làm hỏng phép soát → kiểm thử phải đỏ |
| Ít báo nhầm | **Bộ văn bản khó cố định** (song ngữ, bảng tọa độ, phụ lục sửa đổi dài 8 đoạn, tên công ty viết hoa, "m2" chỉ số trên, số đề mục "5.3", điện thoại có chấm) + hợp đồng thử sạch + hợp đồng 50 trang: ≤ 2 điểm báo nhầm mỗi phép, liệt kê từng điểm. Nếu anh cho, thêm 1–2 hợp đồng thật đã ẩn danh (ngoài Git) |
| Sửa không đổi giá trị số | Kiểm thử máy |
| Sửa không đụng chỗ khác | Tự kiểm tra Word: sau "Sửa mọi chỗ chắc chắn", chữ ngoài điểm sửa không đổi, sửa đổi của đối tác còn nguyên |
| Sửa từng điểm sau khi người dùng sửa tay vẫn đúng chỗ hoặc từ chối | Kiểm thử máy cho `relocate()` (chèn chữ trước, tách / gộp đoạn, chuỗi lặp nhiều lần, hai điểm cách nhau 10 ký tự sửa lần lượt) |
| Hoàn tác từng điểm chỉ gỡ đúng điểm đó | Tự kiểm tra Word, có ca hai điểm liền nhau chỉ hoàn tác một |
| Nút trang Tiện ích không gọi mạng | Bấm nút thật trong Word ẩn: 0 yêu cầu mạng |
| Không vỡ cái cũ | `npm test`, `tsc`, lint 0 lỗi, `npm run build`; Tự kiểm tra Word, Excel, PowerPoint không giảm; golden không đổi (vì phép mới không vào mặc định) |

## Sửa theo phản biện ngoài (ChatGPT, Gemini, 4/12/2026)

Các điểm đã nhận (chi tiết, điểm không nhận và lý do: `_luu-cuc-bo/phan-bien/2026-12-04-kutools-doi-chung/XU-LY.md`, không đưa lên kho công khai). Các điểm này **đè lên** chỗ tương ứng ở A, B, C:

- **A**: nhóm phiếu theo cột bảng dùng ngưỡng ≥ 3 phiếu (lời văn giữ ≥ 70% và ≥ 5); ô chỉ có số lấy ngôn ngữ theo hàng hoặc cả tài liệu. Chặn số lẫn hai dấu phân cách; sửa hàng loạt phải đổi đồng bộ dấu nghìn và dấu thập phân. Ca sai cố ý bắt buộc từ chối: CCCD, số thửa, số tài khoản, MST, tỷ lệ bản đồ "1:500", địa chỉ nhiều gạch chéo. "m2": đọc chỉ số trên của riêng ký tự "2" ở tầng `office/`, truyền cờ vào hàm thuần.
- **B1**: ngăn xếp riêng cho từng loại ngoặc; nháy thẳng xét trong một đoạn; trích nhiều đoạn chỉ tính đoạn liền kề; mỗi ô bảng là một phạm vi riêng. Ca thêm: ngoặc mở ở ô này, đóng ở ô kia.
- **B2**: chữ hoa Unicode tiếng Việt; bỏ tiêu đề viết hoa toàn đoạn; trần độ dài viết tắt. Danh sách miễn chỉ dùng trong mã, không vào lời nhắc; giữ enum của `checks`.
- **Chung**: lọc mục lục theo kiểu TOC 1–9 trước, `paragraph.fields` làm dự phòng; đo thời gian trên hợp đồng 50 trang.
- **C**: hoàn tác từng điểm chỉ khi chữ hiện tại khớp đúng phần đã áp, không thì từ chối; báo "đã được sửa" chỉ khi giữa ngữ cảnh là chuỗi đề xuất. Không chép hằng số định vị lại của Kutools (cấp story) sang cấp đoạn mà tự hiệu chuẩn bằng kiểm thử máy.
- **Tiêu chí nghiệm thu**: bộ mẫu cố định; đếm đúng / báo nhầm / bỏ sót theo số điểm; bắt 100% lỗi cài sẵn xác định; có trần thời gian cho 50 trang; lời nhắc hệ thống không đổi (kiểm thử `dot0b`).

## Thứ tự làm

**Anh duyệt 4/12/2026**: làm B1 → B2 → A chỉ với "Đến" + "Sửa mọi chỗ chắc chắn" (đọc lại một lần) + Hoàn tác đang có; **hoãn C** tới khi dùng thật thấy cần sửa từng điểm sau khi đã sửa tay.

1. B1 ngoặc (nhỏ, giá trị rõ) → B2 viết tắt.
2. A kiểu viết số (lớn nhất).
3. Giao diện trang Tiện ích: ô tích ba phép mới, danh sách điểm có "Đến", "Sửa mọi chỗ chắc chắn" (hỏi trước). C (sửa / hoàn tác từng điểm): **hoãn**.
4. Phát hành gộp một lần (quyết định 26/11).

**Đã làm 4/12 (chỗ khác kế hoạch):**
- A: không có chỉ số cột trong dữ liệu đoạn (`ParaRow` chỉ có `inTable`), nên bảng không chia nhóm theo cột mà giữ trần **3 phiếu mỗi bảng** (A.2 gốc); ô chỉ có số lấy ngôn ngữ chính của văn bản. Trục đơn vị tiền, ngày, "m2" chỉ số trên (A.7): **chưa làm** (chỉ có trục dấu phân cách và dấu %). Tự sửa chỉ số có đơn vị tiền / đo lường đi kèm; giờ ("lúc 10.30") được bảo vệ. `parseFigure` giữ nguyên.
- B1: ngoặc tròn mang sang tối đa 12 đoạn liền kề, nháy cong tối đa 40 đoạn, đoạn rỗng không cắt chuỗi; nháy cong lồng được (ngăn xếp).
- B2: thêm dạng "tên đầy đủ (VIẾT TẮT)" khớp chữ cái đầu sau khi bỏ dấu; giải nghĩa ở bảng hoặc dòng "GCN: …" không tính "dùng trước khi giải nghĩa"; tên doanh nghiệp bỏ qua trong 6 từ sau "Công ty / Ngân hàng / Tập đoàn…".
- Mã: `src/core/numstyle.ts`, `brackets.ts`, `abbr.ts`; kiểm thử `test/unit/numstyle|brackets|abbr.test.ts`.

Đã thăm dò, chưa làm: D — nối `listFormat` + đếm AUTONUM chỉ khi có văn bản thật cần.

## Phản biện (tác tử khác, 25 điểm) — đã đưa vào kế hoạch

Cao: số đề mục "5.3" lật phiếu; hợp đồng song ngữ; "m2" chỉ số trên; "1,500 m²" không phải lỗi; thiếu nhiều ngữ cảnh bảo vệ; phụ lục sửa đổi trích nhiều đoạn; viết tắt ngập điểm báo; `findDefinitions` không nhận "Ủy ban nhân dân (UBND)"; `uniqueLocalId` đổi theo phiên; hoàn tác từng điểm vướng sửa đổi gộp và khóa trùng; `relocate` phải chạy trên bản hiện tại. Trung bình: hiểu sai `\s`; thiếu luật LISTNUM; PDF chuẩn phải ở bản cuối; `getOoxml` cả thân quá nặng; D giá trị thấp nên xuống cuối; nút cũ tự chạy phép mới; định nghĩa trục phiếu, trần phiếu mỗi bảng; thêm ca loại trừ ngoặc. Thấp: tách "bắt lỗi cài sẵn" khỏi "ca cố ý sai"; bộ văn bản khó thay tệp tự dựng; tiêu chí "không đụng chỗ khác"; lọc dòng viết hoa thô; đổi enum mất bộ nhớ đệm.
