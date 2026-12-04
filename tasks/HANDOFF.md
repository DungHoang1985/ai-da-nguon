# Bàn giao — AI Đa Nguồn

Cập nhật 4/12/2026. Giữ tệp này **dưới 15 KB**: mỗi phiên sửa tại chỗ, gạch hoặc xóa mục đã xong. Chi tiết cũ vào `tasks/luu/`, chi tiết đợt vào tệp đợt, bài học vào `docs/bai-hoc.md`.

- Bản đầy đủ tới 24/11/2026 (mọi quyết định nguyên văn, diễn biến từng đợt): `tasks/luu/HANDOFF-den-2026-11-24.md`; trước đó `tasks/luu/HANDOFF-den-2026-11-17.md`.
- Bài học (Office.js, WebView2, bài thử, quy trình): `docs/bai-hoc.md`.

## 1. Trạng thái

- **Đang chạy: v4.20.0** (phát hành 3/12/2026, `main@45caa5f` → `gh-pages@289722b`; Tự kiểm tra trên bản phát hành: Excel 47/47, Word 45/45, PowerPoint 27/27; kiểm thử máy 1.269/1.269). Trước đó: **v4.19.1** (`main@cd336f5` → `gh-pages@dd759a0`).
- **4.20.0** — add-in đỡ model miễn phí trên Excel (`tien-ich-khong-ai/so-sanh-tra-phi.md` mục "Làm tiếp"): trần bước Miễn phí 40 (Word, Excel) / 50 (PowerPoint), chặn lặp cùng lệnh ghi; soát bản in trong `excel_page_setup`; tự giãn cột chỉ theo vùng nêu; chuyển mã không làm hỏng chữ Unicode; xóa hàng/cột nêu nội dung. Chạy thật Nemotron free lần 9: 27 lần gọi AI, không "Làm tiếp", số liệu và bản in đạt.
- **4.19.0** (2/12/2026): tiện ích chữ không AI, trình bày lại văn bản hành chính bằng mã — chi tiết cuối `tasks/luu/HANDOFF-den-2026-12-02.md`.
- Các bản 4.13.2 → 4.18.0: `tasks/luu/HANDOFF-den-2026-12-02.md`.

## 2. Phiên bản gần đây

| Bản | Ngày | Nội dung | Chi tiết |
|---|---|---|---|
| 4.20.0 | 3/12 | Miễn phí: trần 40/50 bước, chặn lặp lệnh ghi; Excel soát bản in, giãn cột theo vùng, chuyển mã giữ Unicode, xóa hàng nêu nội dung | `test/unit/soat-ban-in.test.ts`, `chuyen-ma-nham.test.ts` |

Bản 4.13.2 → 4.19.1: cuối `tasks/luu/HANDOFF-den-2026-12-02.md`. Các bản cũ hơn (đợt 0A → 12, bản 3.6 → 4.12.0): bảng "Đã xong" trong `tasks/luu/HANDOFF-den-2026-11-24.md`; mỗi đợt có thư mục `tasks/dot/dot-<N>/`.

## 3. Quyết định còn hiệu lực

Nguyên văn và lý do đầy đủ: mục "Quyết định và lý do" của bản lưu 24/11. Quy tắc kỹ thuật rút từ các quyết định này nằm ở `docs/quy-tac/`.

- 26/11: **làm liền nhiều bước rồi mới phát hành một lần** (mỗi bước vẫn kiểm đủ trên bản cục bộ và commit trên máy; hỏi anh một lần khi đẩy `main`). Nguồn AI chỉ OpenRouter + Anthropic (dự phòng Cerebras, Cohere).
- 25/11: lời nhắc dặn **đọc lại sau khi ghi** (một lần cho mọi chỗ, cuối việc) thay quy tắc cũ "KHÔNG ĐỌC LẠI" (anh quyết, chấp nhận thêm lần gọi model để báo đúng).
- AI sửa thẳng vào tài liệu + Hoàn tác; Word luôn ghi Track Changes (đã bỏ công tắc tắt); thao tác rủi ro luôn hỏi, "Cho phép hết lần này" không áp dụng cho thao tác rủi ro.
- Kỹ năng chính thức chuyển thể, không chép nguyên văn; không ghi số hiệu văn bản pháp luật. Tự chọn kỹ năng bằng từ khóa không dấu + danh mục để model tự gọi `use_skill`.
- Đăng nhập: OpenRouter một lần bấm + tín dụng API gói Max. **Không làm** gói Claude qua Agent SDK (vùng xám).
- Bố cục khung chat một dòng đầu, giống bản chính thức.
- Word: đọc số điều bằng `listItemOrNullObject` + mẫu số gõ tay; AI dùng chỉ số đoạn [¶n] + `expect`; Hoàn tác = từ chối đúng các sửa đổi mới xuất hiện (không dùng `Document.undo`); so sánh phiên bản tự so bằng mã theo điều khoản, redline chỉ mở ở cửa sổ mới.
- Khối suy nghĩ lưu trong `raw`, gửi lại nguyên văn; Suy nghĩ kỹ chỉ đổi tham số ngoài lời nhắc; soát lập luận trước khi ghi mặc định tắt.
- PDF quét qua OpenRouter chỉ dùng engine `native` (không OCR tính phí riêng).
- Miễn phí ở OpenRouter ưu tiên Nemotron 3 Ultra free; ERNIE 5.5 Flash free mang dấu ⚠.
- Excel: tô sáng ô và sheet "Nhật ký AI" mặc định tắt.
- Kiểm thử phải bật phần mềm thì chạy trên desktop ẩn.
- Nút Hoàn tác chỉ hiện số thao tác (không hiện lý do) — để nguyên.
- Không thêm Z.ai, DashScope quốc tế (máy chủ chặn gọi từ khung add-in).
- Định dạng kết quả đọc Word: **giữ JSON** (thử A/B 23/11 với dòng gọn: chất lượng ngang nhau, không đo được tiết kiệm token; báo cáo ở nhánh cục bộ `claude/ab-dinh-dang-gon`, không phát hành).
- Tên tài khoản Office của anh còn ở commit cũ `a42347a` của kho công khai: không viết lại lịch sử. Đã đóng.
- Gọi model Google qua Antigravity: **không làm** (điều khoản Google cấm phần mềm bên thứ ba; dùng nguồn Gemini bằng key AI Studio) — `tasks/viec-le/tham-do-antigravity/`.
- 24/11: kết quả so sánh lớn hoặc có lời AI (21–22/11) cất ở `_luu-cuc-bo/` trên máy, ngoài Git (`.gitignore`), không lên kho công khai.
- 24/11: CLAUDE.md chỉ bắt đọc tệp này; quy tắc theo phần ở `docs/quy-tac/`; `tasks/` gom theo `dot/`, `viec-le/`, `luu/`.

## 4. Vấn đề mở

### Nguồn AI (anh chốt 26/11/2026)

- Chỉ dùng OpenRouter (kèm kênh Claude qua OpenRouter) và Anthropic; giữ Cerebras, Cohere làm dự phòng Miễn phí. Đã xóa khỏi add-in key Gemini, Groq, DeepSeek, OpenAI (đều lỗi). "Kiểm tra từng nguồn" 26/11: 5/5 nguồn còn key đều đạt. Không ghi các nguồn đã xóa vào "chưa kiểm được" nữa.
- Còn để biết: OpenRouter — PDF qua kênh Claude cần số dư từ 0,50 USD, model trả tiền chưa thử; model Claude đời cũ dùng `budget_tokens`, ca soát lập luận trả "CHƯA ĐẠT" (Đợt 1B).

### Việc kỹ thuật chưa làm

- Hoàn tác sau Làm tiếp vẫn tính theo từng lượt, không gộp. Kết quả `word_find` đánh dấu chỗ khớp bằng «…», có lần AI tưởng là định dạng văn bản. Dòng "lịch sử đầy" chưa nhìn trong Office.
- Cảnh báo "nói đã sửa mà không ghi" ở lượt Làm tiếp chỉ đọc mới có Kiểm thử máy; hệ số ước token cho Gemini chưa đo riêng; `ppt_edit_table` thêm hàng chưa Chạy thật với model.
- Mục soát mã để lại: Đợt 4 còn 10 mục (`tasks/dot/dot-4/dot-4.md`); Đợt 3 phần A còn 1, phần B còn 6; Đợt 7 chủ yếu mục thấp (`tasks/dot/dot-7/dot-7.md`); mục thấp của soát mã 4.11.10–11 ở báo cáo vòng 3.
- Ghi chéo với hai tài liệu cùng ứng dụng chưa thử trong Office. Desktop ẩn chưa thăm dò ba ứng dụng cùng lúc.
- Bản quét: đọc hai lần độc lập rồi máy so số liệu; máy kiểm dãy Điều – khoản – điểm trên bản chép.
- Đổi Miễn phí → Trả phí giữa hội thoại khi lịch sử có `load_tools`: chưa đo.
- Đợt 6: SiliconFlow, Qwen, ModelScope, StepFun chưa thêm sẵn (dùng qua nguồn tự khai); Bedrock, Foundry, Vercel chưa làm.

- 4.13.1 để lại: thẻ bước bị cổng chặn hiện như lỗi (⚠️); cổng chỉ bảo đảm AI đã GỌI soát, không bảo đảm AI làm theo kết luận (model yếu vẫn ghi căn cứ chưa kiểm được). 4.13.0 phản biện để lại: người soát chỉ thấy kỹ năng tự chọn đầu lượt (kỹ năng gọi `use_skill` giữa lượt → "chưa nạp nguồn", an toàn nhưng thừa câu hỏi); căn cứ `user_instruction` chỉ đối chiếu chỉ dẫn riêng đã lưu, không thấy lời yêu cầu trong chat (cố ý: người soát không thấy hội thoại); sửa đổi chờ duyệt chưa gắn số đoạn; từ khóa "dieu khoan" làm nhóm `soat` (Miễn phí) bật thường xuyên; người soát dùng trần đầu ra như lượt chính.

### Giới hạn đã biết, chưa định sửa

- Word: số trường LISTNUM đọc được bằng `listFormat` (chưa nối vào mục lục; đoạn có hai LISTNUM chỉ ra số đầu), AUTONUM tự đếm được qua `paragraph.fields` (chưa làm) — thăm dò 4/12 ở `tasks/viec-le/soat-nhat-quan-mo-rong/`; điều cuối kéo tới hết văn bản; chưa bấm được theo "Điều 5.3"; so sánh phiên bản để lại tài liệu ẩn tới khi thoát Word; cửa sổ Word thu nhỏ thì không chèn được nhận xét.
- PowerPoint: lần chèn biểu đồ đầu trên bài mới để lại một bố cục thừa; không có API ghi chú diễn giả, số liệu biểu đồ.
- OpenRouter: không thu hồi được khóa, mỗi lần đăng nhập cấp thêm một khóa; sau Đăng xuất rồi đăng nhập lại, nguồn đang chọn không tự quay về OpenRouter.
- Nguồn có danh sách model cố định (MiniMax, Kimi…): key chỉ được kiểm ở lượt gọi đầu.

### Chờ anh quyết hoặc làm

- Nhánh cũ (soát 2/12): `claude/nhom-4-bao-mat` đã lấy phần mã vào 4.19.1; `claude/ab-dinh-dang-gon` cố ý không gộp (báo cáo A/B chỉ nằm ở nhánh này, đừng xóa); `claude/addin-template-research-f3c8df`, `claude/doc-project-changes-d63b0c` là bản sao `gh-pages`, không gộp, bỏ được.
- Tối ưu theo mã add-in chính thức (25/11, báo cáo mục 7): mức 1, 2, 3 xong (mức 3 ở 4.17.0). Bản trích gốc lời nhắc chỉ ở `_luu-cuc-bo/rea-claude-office-2026-11-25/` (ngoài Git, không đưa lên kho công khai).

- Rà soát kiến trúc 20/11, bảng "Phát hiện để lại" (`tasks/viec-le/ra-soat-kien-truc/ra-soat-kien-truc-2026-11-20.md`): nhóm 1 (B1, B2, B3, B4, B6, B23) xong ở 4.11.13. Nhóm 2 xong ở 4.15.0 (B8 không làm). Nhóm 3 xong (B10 phần 2 ở 4.18.0); nhóm 4 bảo mật nhỏ (B11, B12, B17, B19, B20, B21, B22; B5 xong ở 4.15.0). B14 giữ nguyên.
- Hai thư mục mồ côi `dot-0a-office-addon-compare-47836b`, `dot-4-a4b5e7` trong `.claude\worktrees\`: đưa vào Thùng rác.
- Xóa các khóa "AI Da Nguon (Office)" thừa ở `openrouter.ai/settings/keys`.

## 5. Bước tiếp theo

0. Mức 3 xong (4.17.0). Để lại: chưa Chạy thật xem AI có ghi key_message và sửa theo style_warnings không; bỏ `sort` của biểu đồ. Bước tiếp theo cũ (rà soát kiến trúc, 4.13.x): `tasks/luu/HANDOFF-den-2026-12-02.md`. Từ 27/11 anh giao tự triển khai và tự quyết phát hành; chỉ hỏi khi đổi kiến trúc, đụng tiền, mật khẩu, lộ thông tin.
1. Rà soát kiến trúc 20/11 đã xong hết (B8 không làm, B14 giữ nguyên). Để lại từ 4.18.0: `gateCut` tính trong hàm cập nhật trạng thái React (an toàn).
2. **Tiện ích chữ không AI**: đã phát hành trong 4.19.0 (anh chốt gộp và phát hành 2/12/2026).
   - Trình bày lại văn bản có sẵn: đã làm (`trinh-bay-lai.md`). Còn: Tự kiểm tra Word trượt 2 bước vùng cô lập khi văn bản đang có bảng và sửa đổi chờ duyệt (văn bản trống thì đạt), chưa tìm nguyên nhân; AI tự viết dòng bằng chữ thay vì gọi `word_text_tools`.
   - So sánh Miễn phí / Trả phí 3/12 (`tien-ich-khong-ai/so-sanh-tra-phi.md`, một lần mỗi bên): Word ngang nhau (10–11 lần gọi AI, bản in đạt). Excel: Sonnet 5.5 11 lần, bản in đạt; Nemotron free 26 lần, số liệu đúng nhưng bản in không đạt.
   - Đã làm ở 4.20.0: add-in Excel bắt các lỗi bản in đó; Nemotron free lần 9 đạt. Còn (model tự chọn, chưa chặn): đổi hoa thường địa chỉ "Xóm/Xã", thêm đầu trang thừa; Word miễn phí giữ "UỶ". Mỗi bản mới chạy một lần, chưa đo dao động. Để sau: tiện ích chữ cho PowerPoint.
2b. **Tư duy Excel cho model** (3–4/12, `tasks/viec-le/ky-nang-excel-van-phong/do-nguyen-tac.md`): trên 4 bài chưa nhìn nguyên tắc **không hơn** nền (14/20 so 15/20), token +5–7%; đề nghị không phát hành nguyên tắc như hiện tại. Ở nhánh cục bộ `claude/tien-ich-khong-ai` + `claude/do-nguyen-tac-phan-bien`, chưa lên main.
2c. **Soát nhất quán mở rộng, không AI** (4/12, `tasks/viec-le/soat-nhat-quan-mo-rong/ke-hoach.md`; anh duyệt B1 → B2 → A, hoãn C): đã làm phép `style`, `bracket`, `abbr` (ngoài mặc định, enum không đổi), nút "Sửa kiểu số chắc chắn", ô tích + nút "Đến" ở trang Tiện ích, bước Tự kiểm tra Word. Word thật (desktop ẩn): đạt cả bài nút (`kiem-thu/cdp-bai/soat-them-tien-ich.js`). Tự kiểm tra Word cả bộ: bước "Hợp đồng · chèn sát bảng" trượt (lỗi cũ) rồi Word ẩn treo.
2d. **Soát bảng Excel, chỉ đọc** (4/12, học từ Kutools): `excel_check_table` (lõi `src/core/tablecheck.ts`, `src/office/excelCheck.ts`; nhóm Miễn phí `lam_sach_khoa`; nút "Soát lỗi nhập liệu của bảng"): số/ngày dạng chữ, chữ lẫn cột số, mã mất số 0 (CCCD, ĐT), khoảng trắng/ký tự ẩn, dòng trùng, mã trùng, STT, định dạng số lệch, số hiện bị làm tròn, tên viết khác (chỉ báo). Trần Trả phí Excel 31.450. Tác tử soát mã tìm 14 điểm (báo nhầm, chậm 60.000 ô): đã sửa hết, 12 ca mới trượt trên mã cũ (chi tiết: commit `a2ad571`). Excel thật (desktop ẩn): bài nút `soat-bang-tien-ich.js` 7/7, sổ tính không đổi; Tự kiểm tra Excel đạt (`tu-kiem-tra-chay.js`).
2e. **Đối chiếu hai bảng, chỉ đọc** (4/12, Kutools #1): `excel_compare_ranges` (lõi `src/core/rangecompare.ts`; nút "Đối chiếu với vùng đang chọn"): mã viết khác làm tra cứu trượt (dấu cách, ký tự ẩn, số/chữ, mất số 0, Unicode; hoa thường không báo), mã chỉ một bên, mã nhiều dòng, dòng thiếu mã, ô lệch, số/ngày dạng chữ; khóa ghép tờ + thửa hoặc `"A+B"`. Phản biện mã 15 điểm: sửa hết (commit `900be27`), mỗi ca trượt khi làm hỏng chỗ sửa. Excel thật: Tự kiểm tra 50/50, bài nút `doi-chieu-tien-ich.js` 7/7 (sheet "TT2024", sổ tính không đổi).

Cả 2c–2e ở nhánh `claude/do-nguyen-tac-phan-bien`, chưa lên main, chưa phát hành. Đối chứng Kutools: `_luu-cuc-bo/` (ngoài Git).
3. **Buổi kiểm bù** khi anh đã nạp tiền hoặc có key: chạy hết nhóm "chưa kiểm được" ở mục 4.
4. Việc tùy chọn (mục D của `tasks/dot/dot-5/dot-5.md`), anh chọn: tải bản ghi hội thoại, gợi ý gạch chân bấm để chấp nhận trong Word, connectors (MCP), công cụ chạy mã Office.js do AI viết, phím tắt mở khung, đọc một trang web cụ thể, Outlook, Sign in with Poe, hàm `=AI(…)` trong ô Excel. Đã làm: điền mẫu (Đợt 8), bộ nhớ dài hạn (Đợt 12 E).

Câu mở đầu phiên sau: `Đọc tasks/HANDOFF.md mục Bước tiếp theo rồi làm tiếp.`

## 6. Bài học mới của phiên

- (24/11/2026) Một nhánh sửa lỗi thật (rà soát kiến trúc 20/11, 8 chỗ sửa + 125 dòng kiểm thử) nằm quên 4 ngày ở worktree vì HANDOFF ghi "chưa gộp" lẫn trong đoạn dài. Cuối mỗi phiên: `git branch --no-merged main` và liệt kê mọi nhánh chưa gộp ở mục "Chờ anh quyết".
