# Trình bày lại văn bản hành chính có sẵn bằng mã (2/12/2026)

Lý do: ở lần Chạy thật trước (`chay-that-qd-ds.md`), model miễn phí cho kết quả rất khác nhau giữa hai lần chạy. Lần 1 dựng lại thì mất chữ; lần 2 giữ được chữ nhưng tốn 53 lần gọi AI. Vì vậy việc trình bày lại giao hẳn cho mã, gói trong một công cụ `word_reformat_admin_document`. Công cụ này dùng được cả qua nút "Trình bày lại văn bản hành chính (NĐ30)" trên trang Tiện ích lẫn qua AI.

## Cách làm

- Lõi `src/core/adminReformat.ts`:
  - Tách các dòng thành từng phần: cơ quan, số và ký hiệu, địa danh và ngày, tên loại, trích yếu, dòng thẩm quyền, căn cứ, Điều, Nơi nhận, phần ký.
  - Xếp lại thứ tự, chuẩn hóa chữ, sửa chính tả chắc chắn sai.
  - Dựng bằng `planAdminDocument`, cùng bản vẽ với `word_create_admin_document`.
- `lostWords` chặn ghi khi bản dựng thiếu bất kỳ từ nào của văn bản cũ.
- Lớp Word nằm trong `src/office/wordAdmin.ts` (`readForReformat`, `reformatDocument`):
  - Đọc đoạn, chuyển mã TCVN3.
  - Chặn các trường hợp chưa làm được: sửa đổi chờ duyệt, ảnh hoặc hình, ô điền mẫu, nhận xét, chú thích, bảng nội dung, Điều trùng số.
  - Ghi bản mới có theo dõi; phần cũ đánh dấu xóa có theo dõi.
  - Hoàn tác gom thành một bước.
- Quy tắc: `docs/quy-tac/word.md`, mục "Trình bày lại văn bản hành chính có sẵn".

## Phản biện (tác tử khác, mô hình Sonnet, chỉ tìm chỗ sai)

19 điểm, trong đó 13 điểm tác tử đã chạy thử để chứng minh. Cách xử lý:

| Điểm | Mức | Xử lý |
|---|---|---|
| 1. "Chấp nhận hết" rồi bấm Hoàn tác thì văn bản trống | Nghiêm trọng | Hoàn tác kiểm phần cũ còn đủ trước. Không đủ thì báo và **giữ nguyên bản mới**. Đã kiểm trong Word (dưới). |
| 2. Lỗi khi xóa phần cũ để lại văn bản chèn đôi | Nghiêm trọng | Bắt lỗi, gỡ bản mới và đoạn neo, rồi báo. |
| 3, 4, 5, 6, 7, 8, 10, 11, 14, 15, 18 | Vừa / nhỏ | Sửa. Mỗi mẫu thành một ca trong `test/unit/trinh-bay-lai.test.ts` (12 ca mới). |
| 9. Quyết định kèm quy chế, Điều đánh số lại | Vừa | Từ chối (`refuse`), không ghi gì. |
| 12. Hoàn tác nuốt lỗi | Vừa | Đếm đoạn không trả được và đoạn mới đã bị sửa; có thì báo rõ, không im lặng. |
| 13. Đoạn neo sót khi lỗi; chưa chặn nhận xét, chú thích | Vừa | Gỡ neo khi lỗi; chặn nhận xét, chú thích cuối trang, chú thích cuối văn bản. |
| 16. `lostWords` không phân biệt hoa thường | Nhỏ | Mọi lần đổi hoa thường đều ghi vào `fixes`. Chưa kiểm số đoạn. |
| 17. "Lưu: VT" thêm "…" | Nhỏ | Giữ nguyên; đã báo ở `blanks`. |
| 19. Dòng thân trùng tên loại | Nhỏ | Chưa sửa, chưa thấy hại thật. |

## Kiểm trong Office

Office chạy trên desktop ẩn, bản cục bộ `npm run build` qua `cdp.mjs serve`.

| Việc | Kết quả |
|---|---|
| Lần đầu bấm nút | **Lỗi thật**: phần thân và phần ký mới biến mất. Đoạn chèn "After" bảng đầu rơi sau đoạn neo, nên lệnh xóa "từ neo tới hết" xóa luôn phần mới. Đã sửa: xóa tính từ đoạn cũ đầu tiên theo định danh. |
| Hoàn tác lần đầu | Chữ về y cũ nhưng sót đoạn neo rỗng mang sửa đổi chờ duyệt. Đã sửa: neo nằm trong danh sách gỡ. |
| Bấm nút Xem trước → Áp dụng → Đồng ý | Đủ các phần, đúng thứ tự, Điều 1–2–3, đúng bảng đầu và phần ký. 0 yêu cầu mạng ra ngoài. Bằng chứng: `bang-chung/trinh-bay-lai-qd.pdf`, `-1.png`. |
| Hoàn tác | Chữ y như trước, 0 sửa đổi còn lại, số đoạn rỗng như cũ. |
| "Chấp nhận hết" rồi Hoàn tác | Báo "23/24 đoạn của văn bản cũ không còn … bản trình bày mới được GIỮ NGUYÊN"; văn bản giữ bản mới. |
| Tự kiểm tra Word (văn bản trống) | 45/45. Bước mới kiểm: xem trước không hỏi; ghi thì hỏi; có sửa đổi chờ duyệt hoặc nhận xét thì từ chối, không ghi gì. |
| Tự kiểm tra PowerPoint | 27/27. Phép kiểm phông bảng trước đây hỏng (`\b` thành ký tự backspace từ 22/11, nên luôn đạt); nay chạy thật và vẫn đạt. |

Chạy thật:
- Cấu hình: Miễn phí, OpenRouter Nemotron 3 Ultra free; cùng lời giao việc `tien-ich-qd-yeu-cau.js`.
- Kết quả: AI gọi `word_reformat_admin_document` **một lần**, sau đó chèn số tiền bằng chữ. Tổng 10 lần gọi AI, 133 giây; lần trước là 53 lần gọi và khoảng 10 phút.
- Bản in đúng thể thức: `bang-chung/trinh-bay-lai-qd-ai.pdf`, `-1.png`. Hội thoại: `bang-chung/trinh-bay-lai-chay-that.json`.
- Điểm chưa tối ưu: AI tự viết dòng bằng chữ thay vì gọi `word_text_tools`. Chữ đúng: "Một tỷ hai trăm năm mươi triệu năm trăm nghìn đồng".

## Giới hạn còn lại

- Chưa dựng lại được ảnh, hộp chữ, bảng nội dung, chú thích. Gặp những thứ này thì từ chối.
- Hợp đồng và biên bản hai bên ký: thường bị `lostWords` chặn, nên an toàn nhưng chưa dùng được.
- ~~Tự kiểm tra Word trên văn bản đang có bảng và sửa đổi chờ duyệt: 2 bước vùng cô lập trượt.~~ 5/12/2026 trên v4.21 không tái hiện được: Word ẩn, 46/46 ở cả 4 ca — bảng cuối văn bản + sửa đổi; bảng đầu + đoạn cũ xóa, đoạn mới chèn có theo dõi; đoạn cuối là đoạn chèn có theo dõi; và đúng ca gốc (`tien-ich-qd-dung.js` → `trinh-bay-lai.js` → Tự kiểm tra). Không biết bản nào đã hết lỗi; khả năng cao là đợt sửa "chèn sát bảng" (`6fa050a`). Đóng.
