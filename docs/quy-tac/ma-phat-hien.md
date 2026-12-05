# Sổ mã phát hiện

Sinh từ `src/core/findingcodes.ts` — sửa ở đó rồi chạy `GOLDEN_UPDATE=1 npm test`. Mã không đổi, không dùng lại. Không chấm điểm.

## PowerPoint — soát bài (ppt_check_deck)

| Mã | Loại | Tên | Mức | Cách sửa |
|---|---|---|---|---|
| PP01 | `missing_title` | Slide thiếu tiêu đề | cảnh báo | điền ô tiêu đề hoặc đổi bố cục có tiêu đề |
| PP02 | `font` | Phông lệch mẫu | cảnh báo | ppt_format_text đổi về phông của mẫu |
| PP03 | `small_text` | Chữ quá nhỏ | cảnh báo | tăng cỡ chữ hoặc tách nội dung sang slide khác |
| PP04 | `overflow` | Chữ tràn khung | lỗi | nới khung, giảm chữ hoặc tách slide |
| PP05 | `off_slide` | Hình nằm ngoài slide | lỗi | ppt_update_shape dời vào trong slide |
| PP06 | `overlap` | Chữ hai khung chồng nhau | lỗi | ppt_update_shape dời hoặc thu khung |
| PP07 | `placeholder_text` | Còn chữ mẫu | lỗi | thay chữ mẫu bằng nội dung thật hoặc xóa khung |
| PP08 | `color` | Màu chữ ngoài bảng màu chủ đề | gợi ý | dùng màu của chủ đề |
| PP09 | `contrast` | Tương phản chữ/nền thấp (WCAG) | lỗi | đổi màu chữ theo màu gợi ý |
| PP10 | `dense_text` | Slide quá nhiều chữ (> 200 âm tiết) | cảnh báo | tách slide hoặc rút gọn |
| PP11 | `dense_run` | Nhiều slide dày chữ liên tiếp | cảnh báo | xen slide hình, sơ đồ hoặc rút gọn |
| PP12 | `covered_text` | Chữ bị hình khác che | lỗi | dời hình che hoặc đưa khung chữ lên trên |

## Excel — soát bảng (excel_check_table)

| Mã | Loại | Tên | Mức | Cách sửa |
|---|---|---|---|---|
| XB01 | `number_as_text` | Số lưu dạng chữ | lỗi | excel_clean_data chuyển sang số |
| XB02 | `date_as_text` | Ngày lưu dạng chữ | lỗi | excel_clean_data chuyển sang ngày |
| XB03 | `text_in_numbers` | Chữ lẫn trong cột số | cảnh báo | sửa ô lẫn hoặc tách cột |
| XB04 | `lost_leading_zero` | Mất số 0 đầu (mã, điện thoại) | lỗi | định dạng cột dạng chữ rồi nhập lại |
| XB05 | `spaces` | Khoảng trắng thừa | gợi ý | excel_clean_data bỏ khoảng trắng |
| XB06 | `duplicate_row` | Dòng trùng | cảnh báo | xem lại, xóa dòng trùng nếu đúng là trùng |
| XB07 | `duplicate_key` | Trùng khóa (mã, số giấy tờ) | lỗi | đối chiếu nguồn, sửa mã trùng |
| XB08 | `stt` | Số thứ tự lệch | cảnh báo | đánh lại số thứ tự |
| XB09 | `number_format` | Định dạng số không đồng nhất | gợi ý | excel_format_range thống nhất định dạng |
| XB10 | `rounded_display` | Số hiển thị bị làm tròn | cảnh báo | tăng số chữ số thập phân |
| XB11 | `name_variant` | Tên viết nhiều kiểu | cảnh báo | thống nhất cách viết |
| XB12 | `merged_cells` | Ô trộn trong thân bảng | cảnh báo | bỏ trộn, điền lại giá trị từng dòng |
| XB13 | `merged_header` | Ô trộn ngang ở tiêu đề | gợi ý | excel_format_range center_across |
| XB14 | `not_frozen` | Bảng dài chưa cố định tiêu đề | gợi ý | cố định tới dòng tiêu đề |
| XB15 | `clipped_text` | Chữ bị cắt trong ô | cảnh báo | nới cột hoặc bật xuống dòng |

## Excel — soát mô hình (excel_audit_model)

| Mã | Loại | Tên | Mức | Cách sửa |
|---|---|---|---|---|
| XM01 | `hardcoded` | Số gõ cứng trong vùng công thức | cảnh báo | thay bằng công thức hoặc ô giả định |
| XM02 | `inconsistent` | Công thức lệch mẫu hàng/cột | lỗi | chép lại công thức theo mẫu |
| XM03 | `embedded_rate` | Tỷ lệ viết thẳng trong công thức | cảnh báo | đưa tỷ lệ ra ô giả định |
| XM04 | `external_link` | Liên kết tệp ngoài | cảnh báo | kiểm tệp nguồn hoặc chuyển thành giá trị |
| XM05 | `npv_year0` | NPV chiết khấu cả năm 0 | lỗi | đưa dòng tiền năm 0 ra ngoài NPV |
