# So sánh model Miễn phí và Trả phí trên hai bài tiện ích (3/12/2026)

Anh Dũng hỏi: add-in đã xử lý tốt văn bản và Excel bằng model miễn phí chưa, so với trả phí thế nào. Anh dán key Anthropic mới (tín dụng tặng) rồi giao chạy.

- Bản chạy: bản phát hành v4.19.1, Office trên desktop ẩn, mỗi lần một tệp thử mới dựng lại từ đầu. Bài thử, lời giao việc, cách đọc kết quả giống `chay-that-qd-ds.md` (`tien-ich-*-dung.js`, `tien-ich-*-yeu-cau.js`, `tien-ich-giao-viec.js`, `tien-ich-*-doc.js`). Nghĩ kỹ, Hỏi trước; bài thử tự bấm "Cho phép" và "Làm tiếp".
- Trả phí: Anthropic · Claude Sonnet 5.5 (key tín dụng tặng). Miễn phí: OpenRouter · NVIDIA Nemotron 3 Ultra (free).
- Key Anthropic cũ trong add-in bị từ chối (invalid x-api-key) ở lần thử đầu; lượt đó dừng ở lần gọi đầu, không sửa tài liệu.
- Mỗi model chạy một lần mỗi bài, nên chưa đo được độ dao động giữa các lần. Lần chạy Word miễn phí ngày 2/12 (`trinh-bay-lai-chay-that.json`) không dùng để so: đầu vào khi đó đã sẵn A4 và đúng lề, và chạy bản 4.19.0. Đã chạy lại trên tài liệu gốc (phản biện điểm 1).

## Kết quả

| Tiêu chí | Miễn phí (Nemotron 3 Ultra free) | Trả phí (Claude Sonnet 5.5) | Bằng chứng |
|---|---|---|---|
| Word: số lần gọi AI, thời gian | 11 lần, 98 giây | 10 lần, 70 giây | `qd-hoi-thoai-free-3.json`; `qd-tra-phi-hoi-thoai.json` |
| Word: dùng công cụ trình bày lại bằng mã, công cụ đọc số | Có, có | Có, có | như trên |
| Word: bản in NĐ30 (khổ, lề, phông, phần đầu, thứ tự, TCVN3, chính tả, bằng chữ, phần ký, nơi nhận) | Đạt | Đạt | `qd-sau-free-3-1.png`; `qd-tra-phi-1.png` |
| Word: khác nhau trong bản in | Giữ "UỶ"; trích yếu "Phê duyệt…" (công cụ bỏ "V/v") | Đổi "UỶ" → "ỦY", "HOÀ" → "HÒA"; trích yếu đổi thành "Về việc phê duyệt…" (đổi lời văn, có thể bàn) | như trên |
| Word: việc thêm của model | Không | 2 nhận xét: căn cứ "Luật Đất đai", "Luật Tổ chức chính quyền địa phương" chưa ghi năm/số hiệu | `qd-tra-phi-hoi-thoai.json` |
| Excel: số lần gọi AI (lũy kế), thời gian | 26 lần, 145 giây, 2 lần "Làm tiếp" | 11 lần, 98 giây, không "Làm tiếp" | `ds-hoi-thoai-free-5.json`; `ds-tra-phi-hoi-thoai.json` |
| Excel: số liệu (ngày, số tiền, tổng 3.245.250.000, CCCD giữ số 0, xóa trùng, STT 1–5) | Đạt | Đạt | `ds-sau-5.json`; `ds-tra-phi-sau.json` |
| Excel: cột bằng chữ không đè Ghi chú | Đạt (thêm cột I sau Ghi chú; lần 4 hôm trước đè) | Đạt (chèn cột H, Ghi chú dời sang I) | như trên |
| Excel: tiêu đề in hoa | A1 in hoa nhưng còn hai dấu cách, và vùng in A3:I9 bỏ mất dòng tiêu đề | Đạt, đã bỏ dấu cách thừa | như trên, `ds-sau-5-1.png` |
| Excel: chuyển mã TCVN3, khoảng trắng | Chỉ cột họ tên. Địa chỉ dòng 3 vẫn là mã TCVN3 (bản in vẫn đọc được nhờ phông .VnTime nhưng lẫn phông); địa chỉ dòng 1 còn "Lụa ,  xã" | Họ tên, địa chỉ, ghi chú | như trên |
| Excel: bản in | Không đạt: mất dòng tiêu đề; cột STT giãn rất rộng; chữ tiêu đề cột trắng trên nền nhạt; diện tích 75,25 hiện 75,3 | Đạt (em kiểm bằng ảnh bản in; model nói rõ chưa xem bản in) | `ds-sau-5-1.png`; `ds-tra-phi-1.png` |
| Excel: việc thêm của model | Tạo Table | Đổi cột diện tích sang số (có báo); STT thành công thức; 2 ô kiểm tra ngoài vùng in (C11 số hộ, C12 CCCD trùng). Dòng tổng chưa có bằng chữ (có báo) | như trên |
| Excel: báo cáo cuối khớp thực tế | Không: báo "bảng sạch, sẵn sàng in ký" | Có | như trên |
| Token đầu vào (cả lượt) | Word 232.286; Excel 322.584 | Word 357.976; Excel 253.092 | dòng cuối mỗi đoạn |

## Nhận xét (một lần chạy mỗi bên)

- Word: với công cụ trình bày lại bằng mã, hai model cho bản in gần như nhau với số lần gọi AI ngang nhau. Model trả phí thêm được nhận xét pháp lý hữu ích (căn cứ thiếu năm), nhưng cũng tự đổi lời trích yếu.
- Excel: hai model đều làm đúng số liệu. Model miễn phí cần gấp đôi số lần gọi, phải "Làm tiếp" hai lần, bản in chưa dùng được và báo cáo nói quá. Model trả phí xong một lượt, bản in đạt.
- Đề xuất (chưa làm, chưa kiểm): các lỗi bản in Excel của model miễn phí có vẻ máy bắt được: vùng in bỏ dòng tiêu đề, tự giãn cột theo ô tiêu đề dài ở A1, chữ trắng trên nền nhạt, định dạng số làm mất chữ số thập phân đang có, còn chữ TCVN3 trong sheet sau khi chuyển mã một phần.

## Phản biện (tác tử khác, chỉ tìm chỗ sai)

| Điểm | Xử lý |
|---|---|
| Word miễn phí 2/12 khác đầu vào và phiên bản | Chạy lại trên tài liệu gốc, bản 4.19.1 |
| "UỶ → ỦY" không phải riêng bản trả phí | Đã kiểm lại: bản miễn phí mới giữ "UỶ" trong văn bản (`qd-sau-free-3.json`); ghi rõ cả "HOÀ → HÒA" |
| Tiêu đề in hoa "Đạt" quá tay | Sửa: A1 in hoa nhưng ngoài vùng in, còn dấu cách đôi |
| TCVN3 địa chỉ: bản in vẫn đọc được | Ghi rõ: dữ liệu còn mã cũ, bản in lẫn phông |
| Thiếu việc thêm của model trả phí trong Excel | Đã thêm dòng |
| Cỡ mẫu một lần; "máy bắt được" là suy đoán | Ghi rõ ở tiêu đề nhận xét; ghi là đề xuất |
