# Bàn giao — AI Đa Nguồn

Cập nhật 6/12/2026. Giữ tệp này **dưới 15 KB**: mỗi phiên sửa tại chỗ, gạch hoặc xóa mục đã xong. Chi tiết cũ vào `tasks/luu/`, chi tiết đợt vào tệp đợt, bài học vào `docs/bai-hoc.md`.

- Bản tới 5/12/2026 (chi tiết 4.19–4.22, mục 2–2f cũ): `tasks/luu/HANDOFF-den-2026-12-05.md`. Bản đầy đủ tới 24/11/2026 (mọi quyết định nguyên văn, diễn biến từng đợt): `tasks/luu/HANDOFF-den-2026-11-24.md`; trước đó `tasks/luu/HANDOFF-den-2026-11-17.md`.
- Bài học (Office.js, WebView2, bài thử, quy trình): `docs/bai-hoc.md`.

## 1. Trạng thái

- **v4.23.1** (6/12/2026, `main@7a370c8` → `gh-pages@186e36d`, CI xanh; Tự kiểm tra Word trên bản đã phát hành 48/48): `word_check_consistency` kèm điều kiện cho gợi ý sửa dấu cách không ngắt và chuẩn hóa (trường `only_if`, câu trong brief): chỉ sửa khi người dùng muốn chỉnh trình bày. Rút ra từ so sánh bài khó, bài W9: model miễn phí tự tạo khoảng 40 sửa đổi vô hình. Kiểm thử máy 1.709; Tự kiểm tra Word bản cục bộ 48/48; phản biện của tác tử độc lập: "phát hành được", điểm nên sửa (ca chữ tổ hợp) đã sửa. `kiem-thu/mo-office.ps1` tự trả lời No cho hộp thoại safe mode trên desktop ẩn.
- **v4.23.0** (6/12/2026, `main@1137012` → `gh-pages@a5625d5`, CI xanh): 12 phép kiểm tài liệu văn phòng (nhóm 1 + nhóm 2) và sửa theo kiểm toán nhóm 2 (Gemini + ChatGPT web) — `tasks/viec-le/kiem-dinh-van-phong/kiem-dinh-van-phong.md`. Kiểm thử máy 1.709; Tự kiểm tra bản cục bộ Word 48/48, Excel 53/53, PowerPoint 30/30; Chạy thật soát chỉ báo ở cả ba ứng dụng (model trả đúng mã, không sửa tài liệu). Phản biện phát hành: Gemini "phát hành được"; ChatGPT chặn 2 điểm Nặng, đã sửa và kiểm bù. Tự kiểm tra trên bản đã phát hành: Word 48/48, Excel 53/53, PowerPoint 30/30.
- Các bản trước: `tasks/luu/HANDOFF-den-2026-12-05.md`, `tasks/luu/HANDOFF-den-2026-12-02.md`.

## 2. Phiên bản gần đây

| Bản | Ngày | Nội dung | Chi tiết |
|---|---|---|---|
| 4.23.1 | 6/12 | Gợi ý sửa dấu cách không ngắt và chuẩn hóa kèm điều kiện (chỉ khi người dùng muốn chỉnh trình bày) | `_luu-cuc-bo/so-sanh-bai-kho-06-12/BAO-CAO.md` |
| 4.23.0 | 6/12 | Kiểm định văn phòng nhóm 1 + 2 (Word NĐ30, mục lục, số trang, dấu cách không ngắt; Excel cố định tiêu đề, chữ bị cắt, cột tràn trang in, NPV năm 0, ô trộn; PowerPoint tương phản, chữ dày, chữ bị che); sổ mã phát hiện dùng chung | `tasks/viec-le/kiem-dinh-van-phong/` |
| 4.22.0 | 5/12 | Tiện ích chữ PowerPoint không AI; thẻ key Gemini hiện sẵn | bản lưu 5/12, mục 2f |
| 4.21.0 | 5/12 | Word soát nhất quán mở rộng; Excel soát bảng, đối chiếu hai bảng | bản lưu 5/12, mục 2c–2e |

Bản 4.20.0 trở về trước: bản lưu 5/12 và `tasks/luu/HANDOFF-den-2026-12-02.md`.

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

- Dùng OpenRouter (kèm kênh Claude) và Anthropic; Cerebras, Cohere dự phòng Miễn phí. 5/12 anh mở lại Gemini (mã chưa từng gỡ, chỉ xóa key; từ 4.22 thẻ Google Gemini luôn hiện sẵn ở Cài đặt, cả Trả phí): anh tự dán key, rồi chạy "Kiểm tra từng nguồn". Groq, DeepSeek, OpenAI vẫn bỏ (key đã xóa 26/11), không ghi vào "chưa kiểm được".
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

0. **4.23.0 đã phát hành** (6/12/2026) theo lời anh ("kiểm toán AI antigravity và GPT rồi chọn phương án tốt nhất không cần hỏi lại tôi"): Gemini "phát hành được"; ChatGPT vòng 1 chặn 2 điểm Nặng, kiểm bù xong thì vòng 2 "phát hành được". Còn để lại của đợt: nhóm mã XP cho phép soát bản in Excel; ô giữ chỗ chứa ảnh / bảng che chữ; Chạy thật luồng sửa (mới đo luồng soát chỉ báo, một model).
0a. **So sánh bài khó Miễn phí và Trả phí (6/12/2026, xong):**
    - Đã so 11 bài Word và Excel. Nemotron 3 Ultra free chạy 3 lượt/bài, Opus 5.5 chạy 3 lượt/bài, Sonnet 5.5 chạy 1 lượt/bài.
    - Kết luận: bản miễn phí "dùng được cho việc khó nhưng phải soát lại" ở cả Word (93,5 so với 97,5, sát ngưỡng) lẫn Excel (91,0 so với 97,9). Yếu nhất ở X10, W11, X6.
    - Báo cáo `BAO-CAO.md` và bằng chứng nằm ở `_luu-cuc-bo/so-sanh-bai-kho-06-12/` của worktree `confident-bell-56dd6f`. Thư mục này nằm ngoài git: chuyển ra chỗ bền trước khi dọn worktree.
    - Ba việc add-in rút ra:
      - Word thử treo sau "Dựng văn bản hành chính" ở 4 lượt W8. Chưa tách được nguyên nhân là add-in hay bộ chạy thử.
      - "Soát nhất quán" gợi ý sửa hàng loạt dấu cách không ngắt, nên bản miễn phí sinh khoảng 40 sửa đổi vô hình.
      - Chế độ Miễn phí tự đổi nguồn giữa lượt.
    - Câu hỏi còn chờ anh: có làm bản thử chế độ CLI/MCP không (ghi ở `phoi-hop/cli/XU-LY.md` cùng thư mục).
1. Từ 27/11 anh giao tự triển khai và tự quyết phát hành; chỉ hỏi khi đổi kiến trúc, đụng tiền, mật khẩu, lộ thông tin.
2. Việc cũ còn mở (chi tiết ở bản lưu 5/12, mục 5): AI tự viết dòng bằng chữ thay vì gọi `word_text_tools`; model miễn phí tự đổi hoa thường "Xóm/Xã", thêm đầu trang thừa; nguyên tắc Excel cho model không hơn nền (nhánh cục bộ `claude/tien-ich-khong-ai`, `claude/do-nguyen-tac-phan-bien`, không phát hành).
3. **Buổi kiểm bù** khi anh đã nạp tiền hoặc có key: chạy hết nhóm "chưa kiểm được" ở mục 4.
4. Việc tùy chọn (mục D của `tasks/dot/dot-5/dot-5.md`), anh chọn: tải bản ghi hội thoại, gợi ý gạch chân bấm để chấp nhận trong Word, connectors (MCP), công cụ chạy mã Office.js do AI viết, phím tắt mở khung, đọc một trang web cụ thể, Outlook, Sign in with Poe, hàm `=AI(…)` trong ô Excel. Đã làm: điền mẫu (Đợt 8), bộ nhớ dài hạn (Đợt 12 E).

Câu mở đầu phiên sau: `Đọc tasks/HANDOFF.md mục Bước tiếp theo rồi làm tiếp.`

## 6. Bài học mới của phiên

- (24/11/2026) Một nhánh sửa lỗi thật (rà soát kiến trúc 20/11, 8 chỗ sửa + 125 dòng kiểm thử) nằm quên 4 ngày ở worktree vì HANDOFF ghi "chưa gộp" lẫn trong đoạn dài. Cuối mỗi phiên: `git branch --no-merged main` và liệt kê mọi nhánh chưa gộp ở mục "Chờ anh quyết".
