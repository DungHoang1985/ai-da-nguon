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
  covered_text: { code: "PP12", name: "Chữ bị hình khác che", level: "lỗi", fix: "dời hình che hoặc đưa khung chữ lên trên" },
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

const GROUPS: { title: string; table: Record<string, FindingCode> }[] = [
  { title: "PowerPoint — soát bài (ppt_check_deck)", table: DECK_CODES },
  { title: "Excel — soát bảng (excel_check_table)", table: TABLE_CODES },
  { title: "Excel — soát mô hình (excel_audit_model)", table: MODEL_CODES },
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
