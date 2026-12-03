# Kỹ năng Excel văn phòng: đối chiếu giáo trình với add-in (3/12/2026)

> **Anh chốt 3/12/2026 (sau báo cáo này):** add-in chỉ là phụ trợ: tìm lỗi sai và chuẩn hóa, không phải phần mềm nghiệp vụ. Không làm các quy trình nghiệp vụ Q1–Q6. Vấn đề nằm ở tư duy logic của model: làm **nguyên tắc** để với một mục tiêu cụ thể và dữ liệu có sẵn, model tìm ra cách áp dụng đơn giản nhất, gọn nhất, chính xác nhất, trình bày chuẩn nhất. Phần còn dùng được: mục 3 (thao tác thiếu) và mục 5 (bộ bài cố định).

Anh Dũng hỏi: Excel cần "kỹ năng Excel văn phòng"; mảng rộng nhưng đã có sẵn trong giáo trình — thử nghiên cứu. Mục đích: chọn việc nào làm thành **quy trình chạy máy** (AI chọn quy trình và điền tham số, mã làm các bước theo trình tự cố định rồi tự kiểm kết quả).

## Kết luận

1. Giáo trình và chuẩn (TT 03/2014 IU04 + IU08, MOS MO-210/211, ICDL) dạy **thao tác đơn lẻ** (hàm, định dạng, lọc, Pivot, in). Add-in đã có phần lớn các thao tác này (30 công cụ). Thiếu một số thao tác cụ thể (mục 3).
2. Cái model miễn phí hay hỏng là **việc trọn gói** nhiều bước (làm sạch danh sách → tổng → in). Giáo trình chỉ nêu tên các việc này (bảng lương, chấm công, kho, công nợ, danh sách hồ sơ…), **không có trình tự bước làm sẵn để chép**. Trình tự phải tự viết, nhưng khuôn việc thì giáo trình cho đủ.
3. Không có bộ "công thức việc Excel" mở để lấy về dùng ngay. Skill `xlsx` của Anthropic (Apache 2.0) chỉ có quy tắc chung (dùng công thức, không để lỗi, tính lại rồi kiểm) — add-in đã có tương tự trong `CORE_GUIDES.Excel`.
4. Đề xuất: làm 6 quy trình chạy máy theo việc anh hay gặp (mục 4), mỗi quy trình có phép kiểm kết quả độc lập, ca cố ý sai và bài thử cố định; bù 10 thao tác còn thiếu (mục 3). Đã qua phản biện 17 điểm.

## 1. Lõi chung của các chuẩn

Chi tiết từng mục và nguồn: phụ lục ở cuối. Tóm tắt các nhóm có trong hầu hết chuẩn:

| Nhóm | Add-in đã có | Thiếu |
|---|---|---|
| Sheet, dòng, cột | thêm/đổi tên/xóa sheet, chèn/xóa, nhóm, cố định | sao chép/di chuyển sheet, ẩn/hiện, chiều cao hàng |
| Định dạng | phông, số, viền, căn lề, Table, độ rộng | gộp ô, định dạng số tùy biến có kiểm |
| Làm sạch | tìm/thay, xóa trùng, chuẩn hóa chữ, TCVN3, chữ → số/ngày, tách/ghép họ tên | tách cột theo dấu phân cách (Text to Columns), dán giá trị / chuyển hàng↔cột |
| Định dạng có điều kiện | 6 kiểu | quy tắc theo công thức (tô thứ 7/CN, sắp hết hạn), xóa quy tắc |
| Kiểm soát nhập | danh sách, giới hạn số | giới hạn ngày, độ dài chữ |
| Công thức | AI tự viết qua `excel_write_range`; quét lỗi, lần ô, soát mô hình | không có hỗ trợ riêng cho tra cứu (XLOOKUP/VLOOKUP): khóa $, đếm dòng không khớp |
| Sắp xếp, lọc | một cột mỗi lần | nhiều cột, nhiều điều kiện |
| Tổng hợp | Pivot (tạo, sửa) | Subtotal / tổng theo nhóm, gộp nhiều sheet |
| Biểu đồ | tạo, sửa 7 loại | trục phụ, nhãn dữ liệu, sparkline |
| In ấn | vùng in, lặp tiêu đề, khổ, lề, vừa trang, đầu/chân trang, soát bản in (4.20.0) | ngắt trang |
| Bảo vệ | khóa ô công thức, không mật khẩu | (mật khẩu: cố ý không làm) |
| Tự động (macro) | không | không làm: Office.js không chạy VBA |

## 2. Việc văn phòng trọn gói (từ đề cương khóa học trong nước)

Tên việc lấy từ đề cương Gitiho, Học Excel Online, ĐH Sao Đỏ, Kế toán Lê Ánh, MISA AMIS; bước làm và lỗi hay gặp là suy luận nghiệp vụ.

| # | Việc | Bước làm | Lỗi hay gặp |
|---|---|---|---|
| 1 | Danh sách hồ sơ / danh sách hộ | chuẩn cột, làm sạch chữ, ngày, số, xóa trùng, STT, Table, cố định tiêu đề | ngày dạng chữ, mã trùng, dòng trống giữa bảng |
| 2 | Bảng chấm công | sinh cột ngày theo tháng, tô thứ 7/CN, đếm ký hiệu | tháng 28–31 ngày, nửa công |
| 3 | Bảng lương | tra hệ số, công × đơn giá, BHXH, thuế bậc, dòng tổng | tham chiếu không khóa $, IF bậc sai thứ tự, làm tròn lệch tổng |
| 4 | Phiếu cá nhân từ bảng | mẫu tra theo mã, in hàng loạt | tra sai dòng |
| 5 | Theo dõi thời hạn (hợp đồng, hồ sơ) | ngày còn lại, cảnh báo sắp hết hạn | ngày dạng chữ; TODAY đổi theo ngày mở |
| 6 | Nhập – xuất – tồn | danh mục + nhập + xuất + báo cáo SUMIFS | mã có khoảng trắng, vùng SUMIFS lệch |
| 7 | Công nợ, tuổi nợ | SUMIFS theo kỳ, nhóm quá hạn | mốc ngày cố định, thanh toán từng phần |
| 8 | Bảng tính tiền | thành tiền, chiết khấu, tổng, bằng chữ | IF lồng sai, làm tròn |
| 9 | Báo cáo tổng hợp theo nhóm | SUMIFS hoặc Pivot | Pivot không làm mới, nguồn thiếu dòng mới |
| 10 | Trích lọc chi tiết | lọc, SUBTOTAL vùng đang lọc | SUM cộng cả dòng ẩn |
| 11 | Báo cáo quản trị | Pivot, biểu đồ, kế hoạch – thực tế | trục, đơn vị gây hiểu sai |
| 12 | Tiến độ (Gantt) | tô theo khoảng ngày | ngày nghỉ |
| 13 | In báo cáo | vùng in, vừa trang, lặp tiêu đề | tràn trang, cắt cột |
| 14 | Làm sạch dữ liệu nhập từ phần mềm khác | TRIM, tách cột, chữ → số/ngày, xóa trùng | dd/mm bị đảo |
| 15 | Khóa tệp, gộp nhiều sheet | khóa công thức, mở vùng nhập; tham chiếu 3 chiều | khóa cả vùng nhập; tên sheet khác nhau |

## 3. Thao tác còn thiếu, nên bù (công cụ đơn lẻ)

Số hiệu ExcelApi dưới đây theo hiểu biết hiện có, **phải đối chiếu Microsoft Learn trước khi viết mã**.

| # | Thao tác | Cách làm trong Office.js | Ghi chú |
|---|---|---|---|
| 1 | Sắp xếp nhiều cột; lọc nhiều điều kiện | `sort.apply` nhận nhiều khóa (ExcelApi 1.2); AutoFilter nhiều cột | |
| 2 | Định dạng có điều kiện theo công thức; xóa quy tắc | `conditionalFormats.add(custom)`, `clearAll` (ExcelApi 1.6) | công thức viết theo cú pháp tiếng Anh, tham chiếu tương đối theo ô trên trái |
| 3 | Xóa dòng trống | tự làm bằng mã | câu hỏi nêu nội dung như xóa hàng (`lineSummary`) |
| 4 | Báo trùng (chỉ liệt kê, không xóa) | tự làm bằng mã | `excel_clean_data` hiện chỉ xóa |
| 5 | Tách cột theo dấu phân cách | không có API Text to Columns: đọc, tách, ghi bằng mã | giữ "@" cho chuỗi số có số 0 đầu |
| 6 | Tổng theo nhóm | không có API Subtotal: tự sinh công thức `SUBTOTAL(109, …)` | 109 mới bỏ dòng ẩn tay; 9 chỉ bỏ dòng bị lọc |
| 7 | Ẩn/hiện, gộp ô, chiều cao hàng | có sẵn | |
| 8 | Sao chép sheet | `worksheet.copy` (ExcelApi 1.7) | dùng làm đường lui khi quy trình vượt trần Hoàn tác 10.000 ô |
| 9 | Ngắt trang | `horizontalPageBreaks` (ExcelApi 1.9) | Excel web chưa đủ |
| 10 | Kiểm soát nhập kiểu ngày, độ dài chữ | data validation (ExcelApi 1.8) | |

## 4. Quy trình chạy máy đề xuất (theo việc anh hay gặp: pháp lý – bất động sản)

Nguyên tắc chung (sau phản biện):
- AI chỉ chọn quy trình và điền vài tham số; mã làm các bước, hỏi trước thao tác rủi ro (nêu nội dung), trả bảng "đã làm / cần anh xem".
- **Không tin tham số model khai**: mã tự quét mọi cột, báo cột trông như ngày/số mà chưa chuyển; ngày mà mọi giá trị đều ≤ 12 ở cả hai vế (không biết dd/mm hay mm/dd) thì hỏi.
- **Không sửa dữ liệu nguồn âm thầm**: chuẩn hóa khóa, tách cột ghi ra cột mới hoặc hỏi.
- **Phép kiểm độc lập với bước làm**: không dùng lại cùng vùng, cùng logic để kiểm chính nó.
- Quy trình lớn hơn trần Hoàn tác 10.000 ô: sao chép sheet trước, báo rõ.
- **Thay kỹ năng cũ, không làm hai đường**: Q1 thay phần thao tác của kỹ năng `chuan-hoa-bang-tinh` (kỹ năng còn lại chỉ gọi Q1); Q3 thay phần dựng bảng của `phan-tich-du-lieu`.

| # | Quy trình | Mã làm | Phép kiểm kết quả (độc lập) | Ca cố ý sai bắt buộc |
|---|---|---|---|---|
| Q1 | Làm sạch bảng danh sách | chuẩn hóa chữ + TCVN3, chữ → ngày/số, xóa dòng trống (hỏi), báo trùng, đánh lại STT, kiểu tiêu đề, Table, cố định tiêu đề | quét mọi cột: không còn ngày/số dạng chữ, không còn mã cũ; số dòng trước = sau + dòng đã xóa (liệt kê nội dung); tổng các cột số trước = sau trừ phần dòng đã xóa | một ngày dd/mm đảo; mã có số 0 đầu; dòng trống giữa bảng; một dòng trùng |
| Q2 | Tổng hợp theo nhóm (lô, tòa, loại, đơn vị) | bảng SUMIFS/COUNTIFS (hoặc Pivot) sang sheet mới, dòng tổng, bằng chữ | tổng các nhóm = tổng tính bằng mã trên **mọi dòng dữ liệu tới hết bảng**; báo khóa trống, khoảng trắng đuôi, ký tự `*` `?` trong khóa | vùng nguồn lệch một dòng; khóa có khoảng trắng đuôi; khóa có `*` |
| Q3 | Theo dõi thời hạn (hợp đồng, hồ sơ, thanh toán) | cột "Còn lại (ngày)" và "Tình trạng" bằng công thức, tô màu theo Tình trạng, sắp theo hạn | mọi ô hạn là ngày thật (ô chữ được báo); số dòng "quá hạn / sắp hạn" = COUNTIF cột Tình trạng = đếm bằng mã; ghi rõ kết quả đổi theo ngày mở tệp | ô hạn là chữ; hạn đúng hôm nay |
| Q4 | Ghép bảng bằng tra cứu | INDEX/MATCH mặc định (XLOOKUP chỉ khi thử ô nháp không ra #NAME?, vì Excel 2016/2019 không có); khóa chuẩn hóa trong công thức hoặc cột phụ; cột trạng thái "không khớp" riêng, không bọc IFERROR | số dòng không khớp báo rõ kèm danh sách; không có #N/A | khóa số và khóa chữ lệch kiểu; số 0 đầu; khoảng trắng |
| Q5 | Đối chiếu hai bảng (phụ lục hợp đồng ↔ sổ theo dõi, danh sách hai lần) | so theo cột khóa bằng mã, ghi bảng lệch sang sheet mới | mỗi dòng lệch có lý do (thiếu bên nào / khác cột nào); số dòng khớp + lệch = tổng | một dòng khác một chữ số; một dòng chỉ có ở một bên |
| Q6 | Lịch thanh toán / tiến độ góp vốn | sinh các đợt theo tỷ lệ hoặc số tiền, ngày, cộng dồn; làm tròn dồn vào đợt cuối | tổng các đợt = tổng giá trị (đúng tới đồng); tỷ lệ cộng = 100% | tỷ lệ cộng 99,9%; làm tròn lệch |

Bỏ khỏi đề xuất (phản biện): "Thêm dòng tổng và bằng chữ" (đã làm được bằng công cụ có sẵn), "Chuẩn bị in" (trùng `excel_page_setup` + soát bản in; chỉ bù ngắt trang; Office.js không đếm được số trang).

Bảng lương, chấm công, kho, công nợ: để sau, chỉ làm nếu anh có dùng; Q1–Q4 là các viên gạch dựng các việc này.

## 5. Bộ bài cố định (đi kèm, để đo thay vì sửa theo từng lần)

- Mỗi quy trình 2–3 bảng mẫu lộn xộn khác nhau, có đủ các ca cố ý sai ở bảng mục 4 (đặt ở `test/fixtures/` cho phần lõi, `kiem-thu/` cho Office).
- Kiểm thử máy cho phần lõi (tính bước, phép kiểm), mỗi phép kiểm có ca cố ý sai phải trượt.
- Chạy thật Miễn phí 3 lần mỗi bài, ghi tỷ lệ đạt; bản mới không được thấp hơn bản trước.

## Phản biện (tác tử khác, chỉ tìm chỗ sai, 17 điểm)

| Điểm | Xử lý |
|---|---|
| Thiếu xóa dòng trống, báo trùng chỉ liệt kê | Thêm vào mục 3 (3, 4) |
| Chồng với kỹ năng `chuan-hoa-bang-tinh`, `phan-tich-du-lieu` | Ghi rõ quy trình thay phần thao tác của kỹ năng |
| SUBTOTAL(9) vẫn cộng dòng ẩn tay | Sửa thành 109 |
| Không có API Text to Columns, Subtotal | Ghi tự làm bằng mã |
| Số hiệu ExcelApi chưa đối chiếu | Ghi "phải đối chiếu Learn trước khi viết mã" |
| XLOOKUP không có ở Excel 2016/2019 | Mặc định INDEX/MATCH |
| Office.js không đếm số trang | Bỏ phép kiểm đó; bỏ Q6 cũ |
| Q2 cũ (dòng tổng), Q6 cũ (in) giá trị thấp | Bỏ |
| Thiếu việc hợp pháp lý – BĐS | Thêm Q5 đối chiếu hai bảng, Q6 lịch thanh toán; Q2 nhóm theo lô/tòa/loại |
| Q5 cũ sửa khóa nguồn âm thầm, IFERROR che #N/A | Chuẩn hóa trong công thức / cột phụ; cột trạng thái riêng |
| Tham số model khai sai thì phép kiểm vẫn đạt; dd/mm đảo không bị bắt | Quét mọi cột; hỏi khi mơ hồ |
| Phép kiểm vòng tròn (Q2, Q3, Q4 cũ) | Kiểm tới hết bảng, dùng cột Tình trạng + COUNTIF |
| Chưa nêu ca cố ý sai | Thêm cột "Ca cố ý sai bắt buộc" |
| Hoàn tác vượt trần 10.000 ô | Sao chép sheet làm đường lui |

## Phụ lục: nguồn (truy cập 3/12/2026)

- TT 03/2014/TT-BTTTT, phụ lục IU04 (bảng tính cơ bản), IU08 (bảng tính nâng cao; IU09 là trình chiếu nâng cao): caselaw.vn; thân văn bản đối chiếu bản PDF naue.edu.vn. Phụ lục trên moj.gov.vn, thuvienphapluat: chưa truy cập được.
- MOS Excel Expert MO-211: PDF chính thức (arch-center.azureedge.net). MO-210: đề cương chính thức chưa truy cập được (liên kết trên learn.microsoft.com trỏ nhầm); dùng bản diễn giải của Seattle University.
- ICDL Spreadsheets v6.0 (bcs.org), ICDL Spreadsheets Advanced 3.1 (icdl.org).
- Đề cương khóa học: Gitiho (Tuyệt đỉnh Excel; Excel hành chính nhân sự), Học Excel Online (EX101, EX301, lương – nhân sự), ĐH Sao Đỏ TIN222, Kế toán Lê Ánh, MISA AMIS. Unica: chưa truy cập được.
- anthropics/skills `xlsx` (Apache 2.0); Copilot in Excel (support.microsoft.com). Thư viện mẫu Microsoft: chưa truy cập được (đòi đăng nhập).
