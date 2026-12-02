# Chạy thật: AI hoàn thiện Quyết định UBND tỉnh và bảng Excel lộn xộn, có dùng tiện ích (2/12/2026)

Anh Dũng giao: "Kiểm thử trên 1 Quyết định hành chính của UBND cấp tỉnh tiêu chuẩn bị sắp xếp lộn xộn sau đó sử dụng AI để hoàn thiện lại có sử dụng tiện ích. Làm tương tự với excel".

- Bản chạy: bản cục bộ nhánh `claude/tien-ich-khong-ai` (`npm run build` → `cdp.mjs serve`), Office trên desktop ẩn.
- Model: chế độ Miễn phí, OpenRouter "NVIDIA: Nemotron 3 Ultra (free)", Nghĩ kỹ, Hỏi trước. Bài thử tự bấm "Cho phép" và "Làm tiếp" (tối đa 4 lần).
- Lời giao việc viết như người dùng, không nêu tên công cụ: `kiem-thu/cdp-bai/tien-ich-qd-yeu-cau.js`, `tien-ich-ds-yeu-cau.js`.
- Dữ liệu giả định, tạo bằng `tien-ich-qd-dung.js` và `tien-ich-ds-dung.js`. Trạng thái trước/sau đọc bằng `tien-ich-qd-doc.js` và `tien-ich-ds-doc.js`.
- Bằng chứng ở `bang-chung/`: `qd-*`, `ds-*`, `tu-kiem-tra-excel-text-to-number.json`.

## Word — Quyết định UBND tỉnh

Văn bản thử có 24 đoạn, cố ý làm lộn xộn:
- Điều 2 gõ mã TCVN3 (.VnTime).
- Thứ tự sai: "Theo đề nghị" đặt sau "QUYẾT ĐỊNH:".
- Lỗi chính tả "sản suất", "xử dụng".
- Phông lẫn lộn, khổ Letter, lề 25,4 mm.
- Tên cơ quan viết tắt "UBND".

| Lần | Bản | Kết quả | Bằng chứng |
|---|---|---|---|
| 1 | Trước khi sửa | 16 lần gọi AI. AI dùng `convert_legacy` (xem trước rồi áp dụng), sau đó xóa hết và dựng lại bằng `word_create_admin_document`. Thể thức đẹp nhưng **mất nội dung**: số 1234, dòng "TM. ỦY BAN NHÂN DÂN", dòng thẩm quyền ban hành. Còn "sản suất". Báo nhầm phông ở đoạn đã xóa khiến AI sửa phông lòng vòng | `qd-hoi-thoai-free.json`, `qd-sau-free.pdf/-1.png` |
| 2 | Sau khi sửa (dưới) | 53 lần gọi AI, ~10 phút, 4 lần "Làm tiếp". AI sửa tại chỗ, có dùng `convert_legacy` và xem trước đọc số; **giữ được nội dung** (1234, TM.). Nhưng: đổi dấu ";" cuối các dòng "Căn cứ" thành "," (sai); phần đầu không thành bảng 2 cột; còn "xử dụng", "sản suất"; "Theo đề nghị" vẫn sau "QUYẾT ĐỊNH:"; dài 2 trang | `qd-hoi-thoai-free-2.json`, `qd-sau-free-2.pdf/-1.png/-2.png/.txt` |

Lỗi phía add-in tìm ra ở lần 1, đã sửa (kiểm thử máy `test/unit/tien-ich-qd.test.ts`, mỗi phép kiểm có ca cố ý sai đã trượt):
- Công cụ dựng văn bản hành chính:
  - Tự viết đủ "UBND" → "Ủy ban nhân dân".
  - Giữ dòng thẩm quyền ban hành; báo khi Quyết định thiếu dòng này.
  - Ký hai cấp "TM. … KT. CHỦ TỊCH" thành hai dòng; báo khi Ủy ban ký thiếu "TM.".
  - Hoa chữ đầu trích yếu.
  - Soát chính tả trong nội dung, chỉ sang `spell_fix`.
  - Nhãn ô số văn bản chỉ cách dựng lại khi văn bản đã có số.
- Kiểm thể thức trang không tính phông của đoạn đã xóa chờ duyệt.
- Luật Tổ chức chính quyền địa phương 2015 và luật số 65/2025/QH15 vào danh sách hết hiệu lực.
- `xuat-ban-in.ps1` báo lỗi khi Word thử mở nhiều tệp mà không nêu `-Ten`.

Nhận xét: kết quả model miễn phí khác nhau rất xa giữa hai lần chạy (dựng lại sạch nhưng mất chữ, hoặc giữ chữ nhưng trình bày chưa đạt). Muốn kết quả ổn định thì việc "trình bày lại văn bản hành chính đã có" phải do mã làm trọn trong một lệnh (đọc văn bản → dựng lại bằng `planAdminDocument` giữ nguyên chữ → chuẩn hóa, sửa chính tả), AI chỉ gọi lệnh đó. Chưa làm; đề xuất ở HANDOFF.

## Excel — Danh sách hộ được bồi thường

Bảng thử ở sheet DS_BT, cố ý làm lộn xộn:
- Họ tên hoa thường lẫn lộn, thừa dấu cách; 2 dòng gõ mã TCVN3.
- Ngày sinh và số tiền là chữ, nên dòng tổng = SUM ra 0.
- Một hộ nhập trùng; tiêu đề chữ thường.
- Bẫy: CCCD có số 0 đầu; diện tích dùng dấu phẩy thập phân ("75,25", "1.050").

| Lần | Bản add-in | Kết quả | Bằng chứng |
|---|---|---|---|
| 1 | Trước khi sửa | 38 lần gọi AI, ~5 phút. Đúng: chuyển mã, chuẩn hóa, viết hoa họ tên, chữ → ngày, số → chữ (đều bằng `excel_text_tools`), xóa trùng, SUM = 3.245.250.000, CCCD giữ số 0, A4. Sai: số tiền và diện tích **AI phải tự ghi lại từng ô** (chưa có tiện ích chữ số → số); định dạng `#,##0.0` làm **75,25 in ra 75,3**; tiêu đề thành "Hoa Mỗi Từ" thay vì IN HOA | `ds-truoc.json`, `ds-hoi-thoai-free.json`, `ds-sau.json` |
| 2 | + `text_to_number` | 26 lần gọi AI. AI dùng `text_to_number` cho cả hai cột; tiêu đề IN HOA. Vẫn sai: AI tự đặt lại `#,##0.0` → 75,3 | `ds-hoi-thoai-free-2.json`, `ds-sau-2.json` |
| 3 | + cảnh báo định dạng làm tròn | 27 lần gọi AI. Diện tích **75,25** đúng (`#,##0.00`). Sai mới: xóa dòng trùng để lại dòng trống giữa bảng và dòng tổng, STT nhảy 1-2-3-4-6; dòng tổng chưa có dấu chấm nghìn; AI tự viết hoa "Xóm …, Xã …" ở địa chỉ (không được giao) | `ds-hoi-thoai-free-3.json`, `ds-sau-3.json` |
| 4 | + báo dòng trống sau khi xóa trùng | 36 lần gọi AI, ~3 phút. AI làm theo câu báo mới (xóa dòng trống, STT 1–5, `=SUM(G4:G8)` = 3.245.250.000). Đúng: chuyển mã, họ tên, ngày, diện tích 75,25, số tiền, CCCD, A4. Sai do model: **quên in hoa tiêu đề** (báo cáo lại nói đã làm); ghi số bằng chữ vào cột kế bên → **đè cột Ghi chú** (add-in có hỏi trước, bài thử tự bấm Cho phép); hàng tiêu đề chữ trắng trên nền nhạt. Bản in: hai dòng chuyển mã ra Times New Roman, lẫn phông với cả bảng | `ds-hoi-thoai-free-4.json`, `ds-sau-4.json`, `ds-sau-4.pdf`, `ds-sau-4-1.png` |

Đã đủ 3 lần làm lại (quy tắc dự án) nên dừng Chạy thật. Hai lỗi lần 4 do add-in đã sửa và kiểm bằng Tự kiểm tra, **chưa Chạy thật lại**:
- `excel_text_tools` thêm tham số `output` (ô đầu của kết quả cho tách / ghép họ tên, đọc số) để ghi vào cột trống thay vì cột kế bên.
- Chuyển mã TCVN3/VNI trong Excel đặt phông Unicode nhiều nhất của vùng (hoặc phông kiểu Normal của sổ), không cứng Times New Roman.

Còn mở: Excel chưa cảnh báo màu chữ khó đọc trên nền (chữ trắng trên nền nhạt).

Sửa phía add-in sau bài Excel:
- `excel_text_tools` thêm `text_to_number` (cả nút "Chữ số → số" ở trang Tiện ích):
  - Đọc số kiểu Việt; `decimal: "dot"` thì đọc ngược lại.
  - Không đổi mã có số 0 đầu (CCCD) và số quá 15 chữ số.
  - Định dạng đủ số chữ số thập phân của cột.
  - Mô tả `case` nói rõ upper = IN HOA (tiêu đề), title = Hoa Mỗi Từ (họ tên).
- `excel_format_range`: định dạng ít chữ số thập phân hơn số thật thì kết quả báo "làm tròn khi hiện và in" kèm định dạng cần dùng (`roundingNote`, `src/core/exceldisplay.ts`).
- `excel_clean_data remove_duplicates`: báo địa chỉ các dòng trống Excel để lại ở cuối vùng, chỉ cách xóa hàng và đánh lại STT.
- Kiểm thử máy:
  - `tien-ich-qd.test.ts` (đọc số, ca CCCD).
  - `exceldisplay.test.ts` (làm tròn).
  - Ca cố ý sai: bỏ chặn số 0 đầu, và bỏ hết dấu chấm khi đọc định dạng. Cả hai đều trượt.
- Tự kiểm tra Excel 45/45 (`tu-kiem-tra-excel-text-to-number.json`) có các bước mới:
  - chữ số thành số;
  - định dạng làm tròn phải báo;
  - báo dòng trống sau khi xóa trùng;
  - đọc số vào ô `output`;
  - phông sau chuyển mã bằng phông của bảng.
- Ca cố ý sai đều trượt đúng bước (44/45): tắt câu báo dòng trống; ép Times New Roman.
- Kiểm thử máy 1.223 đạt, `tsc` sạch, lint 0 lỗi.

Phát hiện phụ khi rà bằng chứng trước commit:
- Hai tệp `bang-chung/*.pdf.log` đã lên kho từ commit trước, mang đường dẫn máy.
- Kiểm thử B20 không bắt được vì PowerShell ghi log UTF-16.
- Đã xử lý:
  - B20 đọc cả UTF-16; ca hai tệp này trượt đúng.
  - Gỡ các log khỏi kho.
  - `xuat-ban-in.ps1` ghi log vào thư mục tạm.
- Hai kiểm thử quét cả kho hai lần quá trần 2 giây khi Office thử đang mở: nâng trần riêng lên 20 giây.
