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

Tiêu chí đạt: cả hai 125/135. Chi phí: đoạn nguyên tắc thêm ≈5–7% token **mỗi lần gọi** (đo sạch ở B9/BA); bài khó model gọi nhiều hơn nên trung bình +42% token vào (117k → 167k), +37% thời gian (83 → 114 giây), trung vị chênh ít (token 106k → 96k, thời gian 58 → 67 giây). ≈80% token vào đọc từ bộ nhớ đệm. Hai bản chạy hai khung giờ liền nhau (08:31–09:00, 09:01–09:40) nên chênh thời gian chưa tách được khỏi tải OpenRouter.

**Kết luận (đã phản biện, 4/12/2026):** trên 4 bài mới chưa nhìn, bản có nguyên tắc **không tốt hơn** bản đang chạy (14/20 so 15/20, tiêu chí bằng nhau). Đổi cách chấm (nới nhãn dòng tổng B7, bỏ qua lệch 1 đồng ở B8, tính lỗi sửa cột gốc) thì chênh dao động −1 đến +2 lượt, đều trong nhiễu; các cách nới chỉ ước theo lời AI tự báo vì runner không lưu sheet. Chỉ B7, B8 phân biệt được hai bản (5 so 4 lượt đạt trên 10): nguyên tắc giúp không sửa dữ liệu gốc (B7 sửa cột gốc: nền 1/5, nguyên tắc 0/5) nhưng có 2 lượt B8 lệch cả bảng (nền 1). PivotTable / VLOOKUP người dùng chỉ định: 5/5 cả hai, **không thấy cản trong 5 lượt mỗi bài**. Không gộp 10 bài thành một con số (hai bản câu chữ khác nhau, B2/B6 đã chỉnh theo, B1–B6 có lượt tự đổi sang Cohere).

**Đề nghị:** chưa phát hành phần nguyên tắc như hiện tại. Giữ `totalcheck.ts` vì rẻ, chạy bằng máy, có ca cố ý sai — nhưng **tác dụng chưa đo** (luôn đo chung với nguyên tắc) và nó không bắt các lỗi gặp ở B7/B8.

### Phản biện đợt này (tác tử khác, tự tính lại từ 40 tệp JSON)

| Điểm | Xử lý |
|---|---|
| "Chấm nới" chỉ nới B7 (có lợi cho nguyên tắc), giữ B8 khắt khe; nền B8 lượt 1 trượt chỉ vì lệch 1 đồng (4.483.588 so 4.483.587) | Bỏ con số chấm nới khỏi kết luận chính; cách chấm chính là bộ chấm đã chốt trước |
| Số chấm nới B7 suy từ lời AI báo; lời AI có chỗ sai (nguyen-tac-3-b8-4 báo bỏ "dòng 9" trong khi tiêu đề lặp ở hàng 10) | Ghi "ước, chưa kiểm"; lần đo sau runner phải lưu giá trị + công thức của sheet mỗi lượt |
| Bộ chấm B7 không kiểm cột E (mã loại đất), F (vị trí): nền lượt 1 ghi đè E4:E13 vẫn đạt; IFERROR(…,0) che lỗi tra cứu (nền lượt 5 có thửa = 0) | Ghi nhận; sửa bộ chấm trước lần đo sau |
| Đòi nhãn cùng hàng không hẳn chấm oan (SUM trơ trọi, nhãn nằm trên số trong cùng cột là bảng khó đọc). Biểu thức nhãn giòn: "Tổng cộng (10 thửa)" hay chữ dạng NFD bị coi là không có | Chốt trước: nhãn là ô chữ bắt đầu bằng "Tổng" (chuẩn hóa NFC) ở cùng hàng; áp cho cả hai bản |
| Bộ chấm B8 lỏng phần tổng (số đúng ở ô bất kỳ, kể cả hàng tiêu đề lặp); "đạt cả lượt" phạt lỗi 1 đồng ngang lỗi lệch cả bảng | B8 báo là nguyên tắc có nhiều lượt hỏng nặng hơn (2 so 1), không phải hòa |
| Con số +42% token do vài lượt B8 rất dài; nên báo trung vị và chi phí mỗi lần gọi | Đã báo như trên |
| "Không cản" nói quá chắc (0/5 hỏng thì cận trên tỷ lệ hỏng vẫn ≈45%) | Đổi thành "không thấy cản trong 5 lượt" |
| Đề nghị cho add-in báo "tổng thiếu nhãn" là chỉnh theo bài thi (chỉ gặp ở một bài, quy tắc đến từ bộ chấm) | Không làm lúc này. Ứng viên phép kiểm máy đáng làm hơn: lệch hàng quanh dòng tiêu đề lặp (3/10 lượt B8) và IFERROR trả 0 che lỗi tra cứu — phải đo trên bài chưa nhìn |

### Trước lần đo sau

1. Runner lưu ảnh chụp giá trị + công thức sheet sau mỗi lượt (chấm lại không cần gọi model).
2. Chốt trước bộ chấm B7 (nhãn tổng, cột E/F còn nguyên, IFERROR trả 0 là lỗi) và B8 (tổng phải ở dưới bảng, không nằm trong hàng tiêu đề lặp), kiểm trong Excel thật có ca cố ý sai.
3. Chạy xen kẽ hai bản (nền, nguyên tắc) để tách tải máy chủ.
4. Nếu rút gọn nguyên tắc còn 2–3 câu: chọn trước, đo trên bài mới, không chọn theo B7.

## Còn yếu

- B5 (chia theo tỷ lệ, làm tròn để tổng khớp đúng từng đồng) và B6 (thống kê chéo với chữ bẩn): model miễn phí vẫn hỏng phần lớn lượt.
- B8 (chữ số kiểu Việt Nam, dòng tiêu đề lặp giữa bảng): cả hai bản có lượt lệch cả bảng một hàng.
