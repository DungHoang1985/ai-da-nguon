/**
 * Sổ mã phát hiện dùng chung (quyết định Q10 C, đợt kiểm định văn phòng 5/12/2026): mỗi loại phát hiện của các phép kiểm
 * có MỘT mã ổn định, tên tiếng Việt, mức và cách sửa. Không chấm điểm. Mã gắn vào từng phát hiện (`code`) để người dùng và
 * AI gọi đúng tên ("lỗi PP09"), tài liệu `docs/quy-tac/ma-phat-hien.md` sinh từ bảng này (kiểm thử chặn lệch).
 *
 * Thêm loại phát hiện mới: TypeScript bắt buộc thêm mục ở đây (Record theo kiểu loại); mã KHÔNG đổi, KHÔNG dùng lại mã đã bỏ.
 */
import type { DeckIssueKind } from "./deckcheck";
import type { TableIssueKind } from "./tablecheck";
import type { AuditKind } from "./modelaudit";
import type { IssueKind, IssueRule } from "./consistency";
import type { Nd30Kind } from "./nd30check";
import type { ObjWarning } from "./pageobjects";
import type { PageNumberKind } from "./docstructure";

export type FindingLevel = "lỗi" | "cảnh báo" | "gợi ý";

export interface FindingCode {
  code: string;
  name: string;
  level: FindingLevel;
  /** Cách sửa ngắn (công cụ hoặc thao tác tay) */
  fix: string;
}

export const DECK_CODES: Record<DeckIssueKind, FindingCode> = {
  missing_title: { code: "PP01", name: "Slide thiếu tiêu đề", level: "cảnh báo", fix: "điền ô tiêu đề hoặc đổi bố cục có tiêu đề" },
  font: { code: "PP02", name: "Phông lệch mẫu", level: "cảnh báo", fix: "ppt_format_text đổi về phông của mẫu" },
  small_text: { code: "PP03", name: "Chữ quá nhỏ", level: "cảnh báo", fix: "tăng cỡ chữ hoặc tách nội dung sang slide khác" },
  overflow: { code: "PP04", name: "Chữ tràn khung", level: "lỗi", fix: "nới khung, giảm chữ hoặc tách slide" },
  off_slide: { code: "PP05", name: "Hình nằm ngoài slide", level: "lỗi", fix: "ppt_update_shape dời vào trong slide" },
  overlap: { code: "PP06", name: "Chữ hai khung chồng nhau", level: "lỗi", fix: "ppt_update_shape dời hoặc thu khung" },
  placeholder_text: { code: "PP07", name: "Còn chữ mẫu", level: "lỗi", fix: "thay chữ mẫu bằng nội dung thật hoặc xóa khung" },
  color: { code: "PP08", name: "Màu chữ ngoài bảng màu chủ đề", level: "gợi ý", fix: "dùng màu của chủ đề" },
  contrast: { code: "PP09", name: "Tương phản chữ/nền thấp (WCAG)", level: "lỗi", fix: "đổi màu chữ theo màu gợi ý" },
  dense_text: { code: "PP10", name: "Slide quá nhiều chữ (> 200 âm tiết)", level: "cảnh báo", fix: "tách slide hoặc rút gọn" },
  dense_run: { code: "PP11", name: "Nhiều slide dày chữ liên tiếp", level: "cảnh báo", fix: "xen slide hình, sơ đồ hoặc rút gọn" },
  covered_text: { code: "PP12", name: "Chữ bị hình khác che", level: "cảnh báo", fix: "dời hình che hoặc đưa khung chữ lên trên" },
};

export const TABLE_CODES: Record<TableIssueKind, FindingCode> = {
  number_as_text: { code: "XB01", name: "Số lưu dạng chữ", level: "lỗi", fix: "excel_clean_data chuyển sang số" },
  date_as_text: { code: "XB02", name: "Ngày lưu dạng chữ", level: "lỗi", fix: "excel_clean_data chuyển sang ngày" },
  text_in_numbers: { code: "XB03", name: "Chữ lẫn trong cột số", level: "cảnh báo", fix: "sửa ô lẫn hoặc tách cột" },
  lost_leading_zero: { code: "XB04", name: "Mất số 0 đầu (mã, điện thoại)", level: "lỗi", fix: "định dạng cột dạng chữ rồi nhập lại" },
  spaces: { code: "XB05", name: "Khoảng trắng thừa", level: "gợi ý", fix: "excel_clean_data bỏ khoảng trắng" },
  duplicate_row: { code: "XB06", name: "Dòng trùng", level: "cảnh báo", fix: "xem lại, xóa dòng trùng nếu đúng là trùng" },
  duplicate_key: { code: "XB07", name: "Trùng khóa (mã, số giấy tờ)", level: "lỗi", fix: "đối chiếu nguồn, sửa mã trùng" },
  stt: { code: "XB08", name: "Số thứ tự lệch", level: "cảnh báo", fix: "đánh lại số thứ tự" },
  number_format: { code: "XB09", name: "Định dạng số không đồng nhất", level: "gợi ý", fix: "excel_format_range thống nhất định dạng" },
  rounded_display: { code: "XB10", name: "Số hiển thị bị làm tròn", level: "cảnh báo", fix: "tăng số chữ số thập phân" },
  name_variant: { code: "XB11", name: "Tên viết nhiều kiểu", level: "cảnh báo", fix: "thống nhất cách viết" },
  merged_cells: { code: "XB12", name: "Ô trộn trong thân bảng", level: "cảnh báo", fix: "bỏ trộn, điền lại giá trị từng dòng" },
  merged_header: { code: "XB13", name: "Ô trộn ngang ở tiêu đề", level: "gợi ý", fix: "excel_format_range center_across" },
  not_frozen: { code: "XB14", name: "Bảng dài chưa cố định tiêu đề", level: "gợi ý", fix: "cố định tới dòng tiêu đề" },
  clipped_text: { code: "XB15", name: "Chữ bị cắt trong ô", level: "cảnh báo", fix: "nới cột hoặc bật xuống dòng" },
};

export const MODEL_CODES: Record<AuditKind, FindingCode> = {
  hardcoded: { code: "XM01", name: "Số gõ cứng trong vùng công thức", level: "cảnh báo", fix: "thay bằng công thức hoặc ô giả định" },
  inconsistent: { code: "XM02", name: "Công thức lệch mẫu hàng/cột", level: "lỗi", fix: "chép lại công thức theo mẫu" },
  embedded_rate: { code: "XM03", name: "Tỷ lệ viết thẳng trong công thức", level: "cảnh báo", fix: "đưa tỷ lệ ra ô giả định" },
  external_link: { code: "XM04", name: "Liên kết tệp ngoài", level: "cảnh báo", fix: "kiểm tệp nguồn hoặc chuyển thành giá trị" },
  npv_year0: { code: "XM05", name: "NPV chiết khấu cả năm 0", level: "lỗi", fix: "đưa dòng tiền năm 0 ra ngoài NPV" },
};

/** Word — soát nhất quán: theo loại soát, riêng tiêu đề nhảy cấp và mục lục lệch tiêu đề có mã của luật con (`rule`) */
export const WORD_CONSISTENCY_CODES: Record<IssueKind | IssueRule, FindingCode> = {
  numbering: { code: "WN01", name: "Đánh số điều, khoản, điểm lệch (nhảy, trùng, sai thứ tự)", level: "lỗi", fix: "sửa số cho liền, đúng thứ tự" },
  reference: { code: "WN02", name: "Dẫn chiếu tới điều, khoản không có", level: "lỗi", fix: "sửa dẫn chiếu cho đúng điều khoản" },
  term: { code: "WN03", name: "Thuật ngữ định nghĩa viết không thống nhất", level: "cảnh báo", fix: "thống nhất theo định nghĩa" },
  party: { code: "WN04", name: "Tên các bên gọi không thống nhất", level: "cảnh báo", fix: "thống nhất cách gọi các bên" },
  blank: { code: "WN05", name: "Chỗ trống chưa điền", level: "cảnh báo", fix: "điền thông tin còn thiếu" },
  amount: { code: "WN06", name: "Số và chữ không khớp", level: "lỗi", fix: "sửa số hoặc phần bằng chữ" },
  fact: { code: "WN07", name: "Sự kiện lệch (thứ – ngày, căn cứ, chính tả)", level: "cảnh báo", fix: "đối chiếu và sửa" },
  style: { code: "WN08", name: "Kiểu viết số không đồng nhất", level: "gợi ý", fix: "thống nhất kiểu viết số" },
  bracket: { code: "WN09", name: "Ngoặc, dấu nháy không cân", level: "cảnh báo", fix: "thêm hoặc bỏ dấu cho cân" },
  abbr: { code: "WN10", name: "Chữ viết tắt chưa giải thích", level: "gợi ý", fix: "viết đầy đủ ở lần đầu kèm chữ viết tắt" },
  heading_jump: { code: "WN11", name: "Tiêu đề nhảy cấp", level: "cảnh báo", fix: "đổi kiểu tiêu đề cho đúng cấp" },
  toc_orphan: { code: "WN12", name: "Mục lục có mục không khớp tiêu đề", level: "cảnh báo", fix: "cập nhật mục lục (References → Update Table)" },
  toc_missing: { code: "WN13", name: "Tiêu đề chưa có trong mục lục", level: "cảnh báo", fix: "cập nhật mục lục (References → Update Table)" },
};

/** Word — cảnh báo thể thức trang (word_check_page_format): số trang, bảng / ảnh tràn lề, bảng dài, thành phần thể thức NĐ30 */
export const WORD_PAGE_CODES: Record<PageNumberKind | ObjWarning["what"] | Nd30Kind, FindingCode> = {
  page_number_missing: { code: "WT01", name: "Văn bản nhiều trang chưa có số trang", level: "cảnh báo", fix: "chèn số trang (Insert → Page Number)" },
  page_number_footer: { code: "WT02", name: "Số trang ở chân trang (NĐ30: lề trên)", level: "cảnh báo", fix: "chuyển số trang lên đầu trang, canh giữa" },
  table_width: { code: "WT03", name: "Bảng rộng hơn vùng trình bày", level: "lỗi", fix: "word_set_page_format fit_objects=true" },
  picture_width: { code: "WT04", name: "Ảnh rộng hơn vùng trình bày", level: "lỗi", fix: "word_set_page_format fit_objects=true" },
  table_header: { code: "WT05", name: "Bảng dài chưa lặp hàng tiêu đề", level: "gợi ý", fix: "word_set_page_format fit_objects=true (nếu hàng đầu là tiêu đề)" },
  quoc_hieu: { code: "WT06", name: "NĐ30: Quốc hiệu sai thể thức", level: "cảnh báo", fix: "sửa chữ, cỡ, đậm theo NĐ30" },
  tieu_ngu: { code: "WT07", name: "NĐ30: Tiêu ngữ sai thể thức", level: "cảnh báo", fix: "sửa chữ, cỡ, đậm theo NĐ30" },
  co_quan_chu_quan: { code: "WT08", name: "NĐ30: Tên cơ quan chủ quản sai thể thức", level: "cảnh báo", fix: "in hoa, cỡ 12–13, không đậm" },
  co_quan_ban_hanh: { code: "WT09", name: "NĐ30: Tên cơ quan ban hành sai thể thức", level: "cảnh báo", fix: "in hoa, cỡ 12–13, đậm" },
  so_ky_hieu: { code: "WT10", name: "NĐ30: Số, ký hiệu sai thể thức", level: "cảnh báo", fix: "“Số:” cỡ 13, số dưới 10 thêm 0" },
  dia_danh_ngay: { code: "WT11", name: "NĐ30: Địa danh, ngày tháng sai thể thức", level: "cảnh báo", fix: "chữ nghiêng, ngày dưới 10 và tháng 1, 2 thêm 0" },
  ten_loai: { code: "WT12", name: "NĐ30: Tên loại văn bản sai thể thức", level: "cảnh báo", fix: "in hoa, đậm, cỡ 13–14" },
  trich_yeu: { code: "WT13", name: "NĐ30: Trích yếu sai thể thức", level: "cảnh báo", fix: "đậm, cỡ 13–14" },
  trich_yeu_cong_van: { code: "WT14", name: "NĐ30: Trích yếu công văn (V/v) sai thể thức", level: "cảnh báo", fix: "chữ đứng, cỡ 12–13" },
  can_cu: { code: "WT15", name: "NĐ30: Căn cứ ban hành sai thể thức", level: "cảnh báo", fix: "chữ nghiêng" },
  noi_nhan: { code: "WT16", name: "NĐ30: Nơi nhận sai thể thức", level: "cảnh báo", fix: "sửa theo mẫu Nơi nhận của NĐ30" },
  noi_nhan_nhan: { code: "WT17", name: "NĐ30: Nhãn “Nơi nhận:” sai thể thức", level: "cảnh báo", fix: "nghiêng, đậm, cỡ 12" },
  noi_nhan_danh_sach: { code: "WT18", name: "NĐ30: Danh sách nơi nhận sai thể thức", level: "cảnh báo", fix: "cỡ 11, chữ đứng, gạch đầu dòng" },
  quyen_han_ky: { code: "WT19", name: "NĐ30: Quyền hạn ký sai thể thức", level: "cảnh báo", fix: "in hoa, đậm" },
  chuc_vu_ky: { code: "WT20", name: "NĐ30: Chức vụ người ký sai thể thức", level: "cảnh báo", fix: "in hoa, đậm" },
  ho_ten_ky: { code: "WT21", name: "NĐ30: Họ tên người ký sai thể thức", level: "cảnh báo", fix: "đậm, không in hoa" },
  noi_dung_canh_le: { code: "WT22", name: "NĐ30: Nội dung không canh đều", level: "cảnh báo", fix: "canh đều hai lề" },
  noi_dung_lui_dau_dong: { code: "WT23", name: "NĐ30: Lùi đầu dòng sai", level: "cảnh báo", fix: "lùi 1 cm hoặc 1,27 cm" },
  noi_dung_cach_doan: { code: "WT24", name: "NĐ30: Cách đoạn dưới 6 pt", level: "cảnh báo", fix: "cách đoạn tối thiểu 6 pt" },
  noi_dung_gian_dong: { code: "WT25", name: "NĐ30: Giãn dòng ngoài khoảng", level: "cảnh báo", fix: "từ dòng đơn tới 1,5 dòng" },
  tieu_de_hoa_moi_chu: { code: "WT26", name: "Tiêu đề viết hoa mọi chữ đầu", level: "gợi ý", fix: "chỉ viết hoa chữ đầu và tên riêng" },
};

/** Mã của một phát hiện soát nhất quán: luật con trước, không có thì theo loại */
export const consistencyCode = (x: { kind: IssueKind; rule?: IssueRule }): string => WORD_CONSISTENCY_CODES[x.rule ?? x.kind]?.code ?? "";

const GROUPS: { title: string; table: Record<string, FindingCode> }[] = [
  { title: "PowerPoint — soát bài (ppt_check_deck)", table: DECK_CODES },
  { title: "Excel — soát bảng (excel_check_table)", table: TABLE_CODES },
  { title: "Excel — soát mô hình (excel_audit_model)", table: MODEL_CODES },
  { title: "Word — soát nhất quán (word_check_consistency)", table: WORD_CONSISTENCY_CODES },
  { title: "Word — thể thức trang, NĐ30, bảng / ảnh (word_check_page_format)", table: WORD_PAGE_CODES },
];

/** Mã trùng giữa các bảng (phải rỗng) */
export function duplicateCodes(groups: { table: Record<string, FindingCode> }[] = GROUPS): string[] {
  const seen = new Set<string>();
  const dup: string[] = [];
  for (const g of groups) for (const e of Object.values(g.table)) (seen.has(e.code) ? dup.push(e.code) : seen.add(e.code));
  return dup;
}

/** Gắn mã vào danh sách phát hiện (giữ nguyên các trường khác) */
export function withCodes<K extends string, T extends { kind: K }>(items: T[], table: Record<K, FindingCode>): (T & { code: string })[] {
  return items.map((x) => ({ ...x, code: table[x.kind]?.code ?? "" }));
}

/** Nội dung tài liệu `docs/quy-tac/ma-phat-hien.md` (kiểm thử so khớp) */
export function codeBookMarkdown(): string {
  const out = [
    "# Sổ mã phát hiện",
    "",
    "Sinh từ `src/core/findingcodes.ts` — sửa ở đó rồi chạy `GOLDEN_UPDATE=1 npm test`. Mã không đổi, không dùng lại. Không chấm điểm.",
    "",
  ];
  for (const g of GROUPS) {
    out.push(`## ${g.title}`, "", "| Mã | Loại | Tên | Mức | Cách sửa |", "|---|---|---|---|---|");
    for (const [kind, e] of Object.entries(g.table)) out.push(`| ${e.code} | \`${kind}\` | ${e.name} | ${e.level} | ${e.fix} |`);
    out.push("");
  }
  return out.join("\n");
}
