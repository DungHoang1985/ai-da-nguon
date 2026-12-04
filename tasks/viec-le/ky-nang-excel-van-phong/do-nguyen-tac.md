# Đo nguyên tắc tư duy Excel bằng bộ bài cố định (3/12/2026)

Anh chốt: add-in chỉ tìm lỗi sai và chuẩn hóa; vấn đề nằm ở tư duy của model → làm **nguyên tắc** (với mục tiêu cụ thể và dữ liệu có sẵn, tìm cách đơn giản, gọn, chính xác nhất, trình bày chuẩn nhất) rồi **đo** ("Đo luôn").

## Đã làm

- `CORE_GUIDES.Excel` (`src/core/skillpack.ts`): thêm "Cách nghĩ trước khi làm" 7 bước (mục tiêu → đọc dữ liệu → cách đơn giản nhất → kế hoạch → kiểm bằng cách khác → trình bày chuẩn → báo) và "Soát lỗi bảng có sẵn" (không sửa khi chưa được nhờ, nhận xét đúng ô, căn cứ chỉ lấy từ tài liệu người dùng đưa). Lời nhắc dài thêm ≈1.750 ký tự (trần đo ở `dot11.test.ts`).
- Phép kiểm máy chung `src/core/totalcheck.ts`: `excel_write_range` báo `note_total` khi công thức tổng dọc một cột nằm ở cột khác (lỗi gặp 4/5 lượt bài ghép bảng). Kiểm thử máy có ca cố ý sai; bước Tự kiểm tra mới.
- Bộ bài cố định `kiem-thu/cdp-bai/bo-bai-excel/` (6 bài, chấm bằng mã, lời giải mẫu: bảng chưa làm thì trượt, lời giải mẫu thì đạt — đã chạy trong Excel thật), trình chạy `kiem-thu/bo-bai-excel.mjs`, tổng hợp `kiem-thu/bo-bai-excel-tong.mjs`. Kết quả từng lượt (có lời AI) ở `_luu-cuc-bo/bo-bai-excel/` (ngoài Git).
  - B1 tổng hợp theo tòa · B2 ghép hợp đồng – thanh toán · B3 theo dõi thời hạn · B4 soát lỗi không sửa (em thiết kế trước khi viết nguyên tắc).
  - B5 lịch thanh toán theo đợt · B6 thống kê chéo (tác tử khác thiết kế, không thấy nguyên tắc).
- Chặn lỗi lặp lại: sửa tệp `.mjs` bằng đoạn Python làm "\n" thành xuống dòng thật (3 lần trong phiên) → `test/unit/kiem-thu-cu-phap.test.ts` chạy `node --check` mọi tệp `kiem-thu/*.mjs`, có ca cố ý sai.

## Kết quả (model miễn phí Nemotron 3 Ultra free, 5 lượt mỗi bài)

| Bài | Bản 4.20.0 (nền) | Nguyên tắc lần 1 | Nguyên tắc lần 2 |
|---|---|---|---|
| B1 tổng hợp theo tòa | 4/5 | 4/5 | 4/5 |
| B2 ghép hợp đồng – thanh toán | 2/5 | 1/5 | 4/5 |
| B3 theo dõi thời hạn | 5/5 | 5/5 | 5/5 |
| B4 soát lỗi không sửa | 2/5 | 4/5 | 3/5 |
| B5 lịch thanh toán | 1/5 | 2/5 | 1/5 |
| B6 thống kê chéo | 0/5 | 0/5 | 1/5 (2/5 nếu tính lượt bị chấm nhầm, xem dưới) |
| **Tổng lượt đạt** | **14/30** | 16/30 | **18/30** |
| Tiêu chí đạt (mẫu số cố định 190) | 131 (69%) | 150 (79%) | 156 (82%) |
| Token vào trung bình mỗi lượt (lượt có số đo) | ≈99 nghìn | ≈130 nghìn | ≈129 nghìn (+30%) |
| Thời gian trung bình mỗi lượt | 92 giây | 155 giây | 135 giây |

Chi tiết từng lượt: `bang-chung/tong-hop-bo-bai.txt`. Lần 2 khác lần 1: một câu về Pivot (viết sau khi thấy B6 trượt vì model chọn Pivot) và phép kiểm dòng tổng lệch cột (viết sau khi thấy B2 trượt).

Thay đổi thấy được trong cách làm: bản có nguyên tắc tự xử lý mã thừa dấu cách / lệch hoa thường trong công thức (TRIM, UPPER) thay vì bỏ sót; bản nền B2 bỏ sót dòng "hd-002 " 2/5 lượt, có lượt ghi đè dữ liệu gốc để làm sạch.

Tự kiểm tra Excel trên bản cục bộ: 48/48 (`bang-chung/tu-kiem-tra-excel-nguyen-tac.json`). Kiểm thử máy 1.287/1.287.

## Phản biện (tác tử khác, chỉ tìm chỗ sai) và xử lý

| Điểm | Xử lý |
|---|---|
| 14/30 → 18/30 chưa có ý nghĩa thống kê (Fisher p ≈ 0,44); mỗi bài 5 lượt, chênh 1–2 lượt là nhiễu | Báo đúng: **xu hướng tốt hơn, chưa khẳng định được**; không bài nào kém đi |
| Chỉnh theo bài đo: câu Pivot và phép kiểm tổng lệch cột viết sau khi xem B6, B2 | Ghi rõ ở trên; cần bộ bài mới chưa nhìn (B7–B9) để kiểm |
| Mẫu số tiêu chí khác nhau do lượt hỏng sớm | Tính lại theo mẫu số cố định 190 |
| Có lượt tự đổi sang Cohere (OpenRouter lỗi): nền 3, lần 2 có 2 | Ghi nhận; chưa loại |
| Bộ chấm B6 chấm trượt nhầm lời giải mảng tràn đúng (lần 2, lượt 1) | Sửa bộ chấm, chạy lại lời giải mẫu đạt, bảng chưa làm trượt |
| Chi phí tăng ≈30% token, thời gian ≈+45% | Ghi nhận (model miễn phí: chấp nhận được) |
| Nguyên tắc có thể cản ngoài bộ bài (né Pivot khi người dùng nhờ Pivot, TODAY() cho bảng chốt kỳ, cấm VLOOKUP) | Sửa câu chữ: "người dùng chỉ định cách làm thì theo cách đó", "tự chọn Pivot chỉ khi…", "ngày chốt kỳ dùng ô ngày cố định", VLOOKUP chỉ nêu giới hạn. **Câu sửa này chưa đo lại** |

## Đo thêm trên bài mới chưa nhìn (4/12/2026)

Tác tử khác dựng B7–BA, không xem nguyên tắc; bộ chấm kiểm trong Excel thật (chưa làm thì trượt, lời giải mẫu `loi-giai-3.js` đạt hết). Không chỉnh nguyên tắc theo kết quả. Nemotron free, 5 lượt.

| Bài | Nền 4.20.0 | Nguyên tắc (câu chữ đã sửa) |
|---|---|---|
| B7 tiền bồi thường đất | 2/5 | 1/5 |
| B8 làm sạch danh sách công chứng | 3/5 | 3/5 |
| B9 yêu cầu rõ PivotTable | 5/5 | 5/5 |
| BA yêu cầu rõ VLOOKUP | 5/5 | 5/5 |
| **Tổng** | **15/20** | **14/20** |

- Không thấy cải thiện trên bài mới; chênh 1 lượt là nhiễu.
- Nguyên tắc **không cản** khi người dùng chỉ định PivotTable hay VLOOKUP (5/5 cả hai).
- **Nghi bộ chấm B7 khắt khe:** 4/4 lượt trượt của bản nguyên tắc và 2/3 lượt trượt của bản nền chỉ trượt tiêu chí "dòng tổng". Lời AI báo tổng đúng 7.966.520.000 ở I14, nhưng bộ chấm đòi một ô nhãn đúng "Tổng cộng" trên cùng hàng. Chưa xác minh trên sheet; sheet bị dựng lại mỗi lượt. Cần chạy lại B7 có lưu bố cục dòng tổng.
- Chưa phản biện bằng tác tử khác (hết hạn mức tuần).

## Còn yếu

- B5 (chia theo tỷ lệ, làm tròn để tổng khớp đúng từng đồng) và B6 (thống kê chéo với chữ bẩn): model miễn phí vẫn hỏng phần lớn lượt.
- Chưa có bài người dùng chỉ định rõ Pivot / XLOOKUP để chắc nguyên tắc không cản.
