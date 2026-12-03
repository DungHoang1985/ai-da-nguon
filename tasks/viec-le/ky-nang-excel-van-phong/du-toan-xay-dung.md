# Dự toán xây dựng theo định mức: add-in hỗ trợ được gì (3/12/2026)

> **Bản nháp, dừng theo lời anh 3/12/2026, chưa phản biện; các tỷ lệ chưa đối chiếu lại bản gốc.** Anh chốt: add-in không phải phần mềm dự toán; chỉ tìm lỗi sai và chuẩn hóa. Không làm D2–D4. Kiến thức trong tệp này chỉ dùng làm tư liệu nếu sau này cần bài thử soát lỗi.

Anh Dũng giao: nghiên cứu thêm định mức dự toán xây dựng (tiếp theo `nghien-cuu.md` về kỹ năng Excel văn phòng). Mục đích như trước: chọn phần nào làm thành **quy trình chạy máy** (AI chọn quy trình, điền tham số; mã làm các bước theo công thức của quy định rồi tự kiểm).

## Kết luận

1. **Bộ quy định đã thay hoàn toàn từ 01/7/2026**: Luật Xây dựng 135/2025/QH15, Nghị định 206/2026/NĐ-CP (thay NĐ 10/2021), Thông tư 36/2026 (phương pháp xác định chi phí, thay TT 11/2021), 37/2026 (giá vật liệu, nhân công, ca máy; thay TT 13/2021), 38/2026 (định mức; thay TT 12/2021, 09/2024). Thay đổi đáng kể nhất: nhân công tính **theo nhóm** thay theo cấp bậc thợ; tỷ lệ chi phí chung, thu nhập chịu thuế tính trước đổi; nhà tạm thành dòng riêng sau thuế GTGT (công thức đã có quyết định đính chính). Mẫu Excel theo TT 11/12/2021 nay cho số sai nếu dùng cho dự toán lập sau 01/7/2026.
2. Phần **tổng hợp và kiểm** là tất định (công thức, bảng tỷ lệ tra theo loại công trình và mốc giá trị) → làm được bằng mã, có phép kiểm chắc chắn.
3. Phần **chọn mã định mức cho công việc, áp hệ số, xếp loại công trình** cần người quyết → AI chỉ gợi ý, không tự chốt.
4. **Không có bộ định mức dạng bảng máy đọc chính thức** (chỉ PDF và tệp .rar trên trang Bộ Xây dựng). Định mức và công bố giá tỉnh là văn bản nhà nước, dùng lại được, nhưng số hóa cả bộ định mức là việc lớn, lại hay bị đính chính. Nên: add-in **nhúng bảng tỷ lệ** (ít, ổn định, có phiên bản), còn **định mức và giá do anh nạp** (tệp xuất từ phần mềm dự toán hoặc bảng anh có).
5. Đề xuất ưu tiên **soát dự toán có sẵn** (việc hợp vai trò chủ đầu tư / pháp lý dự án: nhận dự toán của tư vấn, nhà thầu rồi kiểm), sau đó mới tới lập bảng tổng hợp.

## 1. Căn cứ (tra 3/12/2026)

| Văn bản | Nội dung | Hiệu lực | Mức kiểm |
|---|---|---|---|
| Luật Xây dựng 135/2025/QH15 | thay Luật Xây dựng 2014 | 01/7/2026 (vài khoản 01/01/2026) | số hiệu thấy trong căn cứ TT 36; ngày hiệu lực theo nguồn thứ cấp |
| NĐ 206/2026/NĐ-CP (15/6/2026) | quản lý chi phí đầu tư xây dựng, thay NĐ 10/2021 | 01/7/2026 | **chưa đọc bản gốc**; chuyển tiếp (dự toán đã duyệt trước 01/7/2026) theo nguồn thứ cấp |
| TT 36/2026/TT-BXD (26/6/2026) | phương pháp xác định chi phí: dự toán (PL II), chi phí xây dựng (PL III), giá công tác (PL IV), mẫu thẩm tra (PL VIII) | 01/7/2026; bãi bỏ TT 11/2021, 14/2023, một phần TT 60/2025 | đã đọc bản chính thức |
| QĐ 1538/QĐ-BXD (28/8/2026), VBHN 89/2026 | đính chính TT 36 (công thức nhà tạm), hợp nhất | | đã đọc |
| TT 37/2026/TT-BXD | định mức, giá vật liệu, giá nhân công theo nhóm, giá ca máy, chỉ số giá | 01/7/2026; tỉnh công bố giá nhân công theo phương pháp mới từ 01/01/2027, trước đó dùng giá chuyển đổi | đã đọc |
| TT 38/2026/TT-BXD | ban hành định mức (8 phụ lục; PL II định mức dự toán) | 01/7/2026; thay TT 12/2021, 09/2024, 08/2025 | phần thông tư đã đọc; **phụ lục chưa mở** (.rar) |
| Công văn 9947/BXD-VPB (29/6/2026) | theo nguồn thứ cấp: thay một số phụ lục định mức | | **chưa kiểm được** |

## 2. Cấu trúc tính (TT 36, PL III – IV)

Bảng tổng hợp chi phí xây dựng (Bảng 3.8):

| Dòng | Công thức | Tra bảng |
|---|---|---|
| Chi phí trực tiếp T | VL + NC + M; NC = ΣQ×Dnc×Knc; M = ΣQ×Dm×Km, Km = 1 + g×(Knc − 1) | |
| Chi phí chung C | T × tỷ lệ | Bảng 3.3 theo loại công trình × mốc chi phí xây dựng (≤40 tỷ … >1.000 tỷ); ví dụ dân dụng 7,3 → 5,8%; vùng núi, biên giới, hải đảo × 1,1; Bảng 3.4 (trên nhân công) cho sửa chữa, lắp thiết bị |
| Công việc không xác định khối lượng | T × tỷ lệ | Bảng 3.5: dân dụng 2,5%; công nghiệp, giao thông, NN&MT, HTKT 2,0%; hầm 6,5% |
| Thu nhập chịu thuế tính trước TL | (T + GT) × tỷ lệ | Bảng 3.6: dân dụng, NN&MT, HTKT 5,5%; công nghiệp, giao thông, lắp thiết bị 6,0% |
| Trước thuế G | T + GT + TL | |
| Thuế GTGT | G × thuế suất | thuế suất theo luật thuế hiện hành (chưa kiểm mức) |
| Nhà tạm LT | G × tỷ lệ × (1 + thuế suất) | Bảng 3.7 (theo tuyến 2,2 → 1,7%; còn lại 1,1 → 0,85%); **công thức đã đính chính** (bản gốc ghi nhầm) |

Dự toán công trình = xây dựng + thiết bị + quản lý dự án + tư vấn + khác + dự phòng (GDP1 khối lượng phát sinh, tỷ lệ ≤ 5%; GDP2 trượt giá theo tiến độ, chỉ số giá).

Giá công tác (PL IV): VL = Σ(hao phí × giá) × (1 + Kvl); NC = Σ(ngày công theo nhóm × giá nhóm); MTC = Σ(ca × giá ca) × (1 + Kmtc). Giá vật liệu đến hiện trường = giá gốc + vận chuyển + bốc xếp + vận chuyển nội bộ + hao hụt (Bảng 4.1).

Nhân công theo nhóm (TT 37 Bảng 3.1): xây dựng nhóm 1–4 (đất, phá dỡ / cọc, bê tông, cốt thép, xây / hệ thống kỹ thuật, kết cấu thép, hoàn thiện / đường dây, thiết bị, thí nghiệm), nhóm vận hành máy, nhóm khác.

Chưa rõ: bộ định mức mới có giữ kiểu mã cũ (AB…, AF…) không — phải mở PL II TT 38.

## 3. Đề xuất quy trình chạy máy

Nguyên tắc (giữ từ `nghien-cuu.md`): AI chọn quy trình và điền tham số; mã làm và kiểm; không sửa số của người lập âm thầm (soát thì chỉ ghi kết quả ra sheet riêng); mỗi phép kiểm có ca cố ý sai; mỗi bảng tỷ lệ gắn **phiên bản quy định** (trước / sau 01/7/2026), không trộn.

| # | Quy trình | Đầu vào | Mã làm | Phép kiểm / ca cố ý sai |
|---|---|---|---|---|
| D1 | **Soát dự toán có sẵn** | tệp dự toán (bất kỳ mẫu phần mềm nào), loại công trình, mốc giá trị, ngày lập | nhận diện các bảng (tổng hợp, đơn giá, vật tư) — model chỉ chỉ vùng; tính lại từng dòng; đối chiếu tỷ lệ với bảng đúng phiên bản; tìm VAT tính hai lần, chênh lệch cộng hai lần, nhà tạm theo công thức cũ, dự phòng > 5%, số gõ cứng giữa công thức, công thức lệch hàng xóm (đã có `excel_audit_model`), đơn vị lệch giữa bảng | ra sheet "Soát dự toán": dòng · giá trị trong tệp · giá trị tính lại · chênh · căn cứ. Ca sai: tỷ lệ chi phí chung sai loại; LT công thức cũ; VAT trùng; một dòng SUM thiếu |
| D2 | Lập bảng tổng hợp chi phí xây dựng | VL, NC, M (hoặc trỏ tới bảng), loại công trình, mốc, vùng | sinh Bảng 3.8 bằng **công thức Excel thật**, tỷ lệ đặt ở sheet "Tham số" có ghi căn cứ và phiên bản | tính lại bằng mã khớp tới đồng; ca sai: mốc 40 tỷ biên, vùng núi × 1,1 |
| D3 | Phân tích đơn giá + tổng hợp vật tư | bảng khối lượng có mã; bảng định mức anh nạp; bảng giá | tra mã → hao phí; nhân giá; tổng hợp vật tư theo loại | báo mã không có, đơn vị lệch (m³ / 100 m³), giá thiếu hoặc khác kỳ; tổng vật tư × giá = tổng VL |
| D4 | Dự phòng | các khoản chi phí, kps, tiến độ, chỉ số giá | GDP1, GDP2 theo công thức | chặn kps > 5% |

Không làm: chọn mã định mức thay người lập (chỉ gợi ý kèm "cần anh chọn"); tự lấy giá trên mạng; số hóa cả bộ định mức.

## 4. Việc phải xong trước khi viết mã

- Đọc bản gốc NĐ 206/2026 (điều chuyển tiếp) và Công văn 9947/BXD-VPB.
- Mở PL II TT 38 (cấu trúc mã, cách tách theo độ cao).
- Chép **đủ** Bảng 3.3 – 3.7 từ VBHN 89/2026 vào dữ liệu có phiên bản; cho tác tử khác đối chiếu từng ô với bản PDF.
- Kiểm thuế suất GTGT hiện hành cho xây dựng.
- Anh gửi 1–2 tệp dự toán thật (bỏ thông tin riêng) làm bài thử cố định cho D1; cho biết phần mềm dự toán bên tư vấn hay dùng (để nhận diện mẫu).
- Quyết định đã có "không ghi số hiệu văn bản pháp luật" là cho kỹ năng chuyển thể từ bản chính thức; ở D1–D2, căn cứ cần ghi số hiệu để người thẩm tra đối chiếu — cần anh chốt.

## Nguồn (truy cập 3/12/2026)

Chính thức (đã đọc): datafiles.chinhphu.vn — TT 36/2026 và PL II, III, IV; quyết định đính chính TT 36; VBHN 89/2026; TT 37/2026 và PL III; TT 38/2026; TT 40/2026; moc.gov.vn — TT 60/2025; trang văn bản TT 38 (tệp .rar định mức không tải).
Thứ cấp: thuvienphapluat.vn (NĐ 206/2026 — trang chưa truy cập được, chỉ thấy trích đoạn; Luật Xây dựng 2025; đối tượng không bảo hộ quyền tác giả), thuviennhadat.vn (nội dung định mức từ 01/7/2026; Công văn 9947).
