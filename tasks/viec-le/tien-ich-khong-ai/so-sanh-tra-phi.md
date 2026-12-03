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

## Làm tiếp 3/12/2026 (4.20.0): add-in đỡ model miễn phí trên Excel

Anh giao: làm phần add-in tự bắt lỗi bản in Excel; nới số bước cho chế độ Miễn phí (OpenRouter 1.000 lần/ngày), hết lượt thì chuyển nguồn, OpenRouter trước.

| Việc | Kết quả | Bằng chứng |
|---|---|---|
| Trần số bước Miễn phí: Word, Excel 40; PowerPoint 50 (Trả phí giữ 12/20); cùng lệnh ghi cùng tham số 3 bước liên tiếp thì dừng | Đạt: 3 lần Chạy thật Excel miễn phí 19–29 lần gọi AI, không lần nào phải bấm "Làm tiếp" (trước: 2 lần) | `test/unit/dot7.test.ts`; `ds-hoi-thoai-free-6/7/9.json` |
| Hết lượt / lỗi thì chuyển nguồn, OpenRouter trước | Đạt (đã có từ Đợt 9): lần 7 OpenRouter báo máy chủ lỗi, tự đổi sang Cohere. Thứ tự: nguồn đang chọn → OpenRouter → các nguồn còn lại | `ds-hoi-thoai-free-7.json` |
| Soát bản in trong `excel_page_setup` (mở vùng in lên tiêu đề, thu cột, chữ khó đọc, số làm tròn, báo mã cũ) | Đạt | `test/unit/soat-ban-in.test.ts`; Tự kiểm tra Excel bước "Soát bản in" |
| Tự giãn cột chỉ theo vùng được nêu (Office.js giãn theo cả cột) | Đạt | thăm dò 3/12: tự giãn A3:C5 → cột A 493pt; Tự kiểm tra |
| Chuyển mã: model nêu encoding cho cả vùng không làm hỏng chữ Unicode ("Ghi chú" → "Ghi chỳ", lần 7) | Đạt | `test/unit/chuyen-ma-nham.test.ts`; Tự kiểm tra Excel |
| Xóa hàng: câu hỏi và kết quả nêu nội dung hàng (lần 8 model xóa nhầm hàng hộ 2,5 tỷ thay hàng trùng) | Đạt | `soat-ban-in.test.ts`; Tự kiểm tra Excel bước "Xóa hàng" |
| Tự kiểm tra trên bản cục bộ v4.20 | Đạt: Excel 47/47, Word 45/45, PowerPoint 27/27 | `tu-kiem-tra-*-4-20.json` |
| Chạy thật Excel miễn phí trên bản cuối (lần 9) | Đạt: số liệu đúng, xóa đúng hàng trùng, tổng 3.245.250.000, tiêu đề in hoa, bản in A4 ngang 1 trang, 27 lần gọi AI, 144 giây | `ds-hoi-thoai-free-9.json`, `ds-sau-9.json`, `ds-sau-9-1.png` |

Các lần chạy giữa chừng (một lần mỗi bản, model miễn phí dao động giữa các lần):
- Lần 6 (bản có soát bản in): bản in đạt; model tự viết tiêu đề kiểu "Hoa Mỗi Từ" thay vì in hoa.
- Lần 7: OpenRouter lỗi → Cohere làm; lộ lỗi chuyển mã nhầm (đã sửa); Cohere in dọc 2 trang, không đổi diện tích sang số.
- Lần 8: model xóa nhầm hàng 9 (hộ 2,5 tỷ) thay hàng trùng 8, vẫn báo "đã xóa dòng trùng"; tổng ra 925.500.000. Bài thử tự bấm "Cho phép"; câu hỏi lúc đó không nêu nội dung hàng → đã sửa.

Phản biện mã (tác tử khác, 10 điểm): đã xử lý 1–9 (chỉ mở vùng in khi phía trên là dòng tiêu đề; không thu cột xuống dòng / cột trống quá nửa; ô công thức và số > 2 chữ số lẻ chỉ báo; ô trong bảng không tô trực tiếp không xét tương phản; Hoàn tác báo rõ không trả được màu chữ theo kiểu bảng; tính hết thao tác trước khi xếp lệnh; không có vùng in thì chỉ báo; tự giãn có dư 15% và bỏ qua khi trộn cỡ chữ hoặc đọc thiếu; chặn lặp cùng lệnh ghi). Điểm 10 là xác nhận, không phải lỗi.

Đã phát hành 3/12/2026 (`main@45caa5f` → `gh-pages@289722b`). Tự kiểm tra trên bản phát hành: Excel 47/47, Word 45/45, PowerPoint 27/27 (`tu-kiem-tra-*-phat-hanh-4-20.json`).
