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
| PP12 | `covered_text` | Chữ bị hình khác che | cảnh báo | dời hình che hoặc đưa khung chữ lên trên |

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

## Word — soát nhất quán (word_check_consistency)

| Mã | Loại | Tên | Mức | Cách sửa |
|---|---|---|---|---|
| WN01 | `numbering` | Đánh số điều, khoản, điểm lệch (nhảy, trùng, sai thứ tự) | lỗi | sửa số cho liền, đúng thứ tự |
| WN02 | `reference` | Dẫn chiếu tới điều, khoản không có | lỗi | sửa dẫn chiếu cho đúng điều khoản |
| WN03 | `term` | Thuật ngữ định nghĩa viết không thống nhất | cảnh báo | thống nhất theo định nghĩa |
| WN04 | `party` | Tên các bên gọi không thống nhất | cảnh báo | thống nhất cách gọi các bên |
| WN05 | `blank` | Chỗ trống chưa điền | cảnh báo | điền thông tin còn thiếu |
| WN06 | `amount` | Số và chữ không khớp | lỗi | sửa số hoặc phần bằng chữ |
| WN07 | `fact` | Sự kiện lệch (thứ – ngày, căn cứ, chính tả) | cảnh báo | đối chiếu và sửa |
| WN08 | `style` | Kiểu viết số không đồng nhất | gợi ý | thống nhất kiểu viết số |
| WN09 | `bracket` | Ngoặc, dấu nháy không cân | cảnh báo | thêm hoặc bỏ dấu cho cân |
| WN10 | `abbr` | Chữ viết tắt chưa giải thích | gợi ý | viết đầy đủ ở lần đầu kèm chữ viết tắt |
| WN11 | `heading_jump` | Tiêu đề nhảy cấp | cảnh báo | đổi kiểu tiêu đề cho đúng cấp |
| WN12 | `toc_orphan` | Mục lục có mục không khớp tiêu đề | cảnh báo | cập nhật mục lục (References → Update Table) |
| WN13 | `toc_missing` | Tiêu đề chưa có trong mục lục | cảnh báo | cập nhật mục lục (References → Update Table) |

## Word — thể thức trang, NĐ30, bảng / ảnh (word_check_page_format)

| Mã | Loại | Tên | Mức | Cách sửa |
|---|---|---|---|---|
| WT01 | `page_number_missing` | Văn bản nhiều trang chưa có số trang | cảnh báo | chèn số trang (Insert → Page Number) |
| WT02 | `page_number_footer` | Số trang ở chân trang (NĐ30: lề trên) | cảnh báo | chuyển số trang lên đầu trang, canh giữa |
| WT03 | `table_width` | Bảng rộng hơn vùng trình bày | lỗi | word_set_page_format fit_objects=true |
| WT04 | `picture_width` | Ảnh rộng hơn vùng trình bày | lỗi | word_set_page_format fit_objects=true |
| WT05 | `table_header` | Bảng dài chưa lặp hàng tiêu đề | gợi ý | word_set_page_format fit_objects=true (nếu hàng đầu là tiêu đề) |
| WT06 | `quoc_hieu` | NĐ30: Quốc hiệu sai thể thức | cảnh báo | sửa chữ, cỡ, đậm theo NĐ30 |
| WT07 | `tieu_ngu` | NĐ30: Tiêu ngữ sai thể thức | cảnh báo | sửa chữ, cỡ, đậm theo NĐ30 |
| WT08 | `co_quan_chu_quan` | NĐ30: Tên cơ quan chủ quản sai thể thức | cảnh báo | in hoa, cỡ 12–13, không đậm |
| WT09 | `co_quan_ban_hanh` | NĐ30: Tên cơ quan ban hành sai thể thức | cảnh báo | in hoa, cỡ 12–13, đậm |
| WT10 | `so_ky_hieu` | NĐ30: Số, ký hiệu sai thể thức | cảnh báo | “Số:” cỡ 13, số dưới 10 thêm 0 |
| WT11 | `dia_danh_ngay` | NĐ30: Địa danh, ngày tháng sai thể thức | cảnh báo | chữ nghiêng, ngày dưới 10 và tháng 1, 2 thêm 0 |
| WT12 | `ten_loai` | NĐ30: Tên loại văn bản sai thể thức | cảnh báo | in hoa, đậm, cỡ 13–14 |
| WT13 | `trich_yeu` | NĐ30: Trích yếu sai thể thức | cảnh báo | đậm, cỡ 13–14 |
| WT14 | `trich_yeu_cong_van` | NĐ30: Trích yếu công văn (V/v) sai thể thức | cảnh báo | chữ đứng, cỡ 12–13 |
| WT15 | `can_cu` | NĐ30: Căn cứ ban hành sai thể thức | cảnh báo | chữ nghiêng |
| WT16 | `noi_nhan` | NĐ30: Nơi nhận sai thể thức | cảnh báo | sửa theo mẫu Nơi nhận của NĐ30 |
| WT17 | `noi_nhan_nhan` | NĐ30: Nhãn “Nơi nhận:” sai thể thức | cảnh báo | nghiêng, đậm, cỡ 12 |
| WT18 | `noi_nhan_danh_sach` | NĐ30: Danh sách nơi nhận sai thể thức | cảnh báo | cỡ 11, chữ đứng, gạch đầu dòng |
| WT19 | `quyen_han_ky` | NĐ30: Quyền hạn ký sai thể thức | cảnh báo | in hoa, đậm |
| WT20 | `chuc_vu_ky` | NĐ30: Chức vụ người ký sai thể thức | cảnh báo | in hoa, đậm |
| WT21 | `ho_ten_ky` | NĐ30: Họ tên người ký sai thể thức | cảnh báo | đậm, không in hoa |
| WT22 | `noi_dung_canh_le` | NĐ30: Nội dung không canh đều | cảnh báo | canh đều hai lề |
| WT23 | `noi_dung_lui_dau_dong` | NĐ30: Lùi đầu dòng sai | cảnh báo | lùi 1 cm hoặc 1,27 cm |
| WT24 | `noi_dung_cach_doan` | NĐ30: Cách đoạn dưới 6 pt | cảnh báo | cách đoạn tối thiểu 6 pt |
| WT25 | `noi_dung_gian_dong` | NĐ30: Giãn dòng ngoài khoảng | cảnh báo | từ dòng đơn tới 1,5 dòng |
| WT26 | `tieu_de_hoa_moi_chu` | Tiêu đề viết hoa mọi chữ đầu | gợi ý | chỉ viết hoa chữ đầu và tên riêng |
