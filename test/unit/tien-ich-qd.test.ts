/** Chạy thật 2/12/2026: AI dựng lại Quyết định UBND tỉnh trình bày lộn xộn — các chỗ công cụ dựng văn bản phải tự bắt hoặc tự sửa */
import * as assert from "assert";
import { ParaBlock, TableBlock, expandOrgAbbr, normalizeSigner, planAdminDocument } from "../../src/core/adminDoc";
import { expiredLaws } from "../../src/core/textcheck";

const tables = (p: ReturnType<typeof planAdminDocument>) => p.blocks.filter((b) => b.kind === "table") as TableBlock[];
const paras = (p: ReturnType<typeof planAdminDocument>) => p.blocks.filter((b) => b.kind === "para") as ParaBlock[];
const cells = (t: TableBlock) => t.rows.flatMap((r) => [...r[0], ...r[1]]);
const checks = (p: ReturnType<typeof planAdminDocument>) => (p.checks || []).join("\n");

const QD = {
  doc_type: "quyet_dinh",
  org: "UBND tỉnh Phú Thọ",
  number: "1234",
  symbol: "QĐ-UBND",
  place: "Phú Thọ",
  date: "02/12/2026",
  subject: "phê duyệt phương án bồi thường, hỗ trợ khi Nhà nước thu hồi đất",
  body: "# ỦY BAN NHÂN DÂN TỈNH PHÚ THỌ\n_Căn cứ Luật Đất đai;_\n# QUYẾT ĐỊNH:\n## Điều 1. Phê duyệt phương án.\n## Điều 2. Quyết định này có hiệu lực kể từ ngày ký.",
  signer_authority: "TM. ỦY BAN NHÂN DÂN KT. CHỦ TỊCH",
  signer_title: "PHÓ CHỦ TỊCH",
  signer_name: "Nguyễn Văn Minh",
  recipients: ["Như Điều 2", "Lưu: VT, KTN"],
};

describe("Tiện ích · dựng lại Quyết định UBND tỉnh (Chạy thật 2/12/2026)", () => {
  it("Tên cơ quan ban hành viết đủ: “UBND tỉnh …” → “ỦY BAN NHÂN DÂN TỈNH …”; chỉ đổi khi đứng đầu", () => {
    assert.strictEqual(expandOrgAbbr("UBND tỉnh Phú Thọ"), "Ủy ban nhân dân tỉnh Phú Thọ");
    assert.strictEqual(expandOrgAbbr("HĐND xã Tân Lập"), "Hội đồng nhân dân xã Tân Lập");
    assert.strictEqual(expandOrgAbbr("Văn phòng UBND tỉnh"), "Văn phòng UBND tỉnh");
    const p = planAdminDocument(QD);
    assert.ok(cells(tables(p)[0]).some((c) => c.text === "ỦY BAN NHÂN DÂN TỈNH PHÚ THỌ" && c.bold));
    assert.ok(p.notes.some((n) => n.includes("viết đủ")));
  });

  it("Trích yếu quyết định viết hoa chữ đầu; công văn sau “V/v” giữ chữ thường", () => {
    assert.ok(paras(planAdminDocument(QD)).some((x) => x.text.startsWith("Phê duyệt phương án")));
    const cv = planAdminDocument({ ...QD, doc_type: "cong_van", to: ["Sở Tài chính"] });
    assert.ok(cells(tables(cv)[0]).some((c) => c.text.startsWith("V/v phê duyệt")));
  });

  it("Ký hai cấp “TM. ỦY BAN NHÂN DÂN KT. CHỦ TỊCH” → hai dòng trên “PHÓ CHỦ TỊCH”, không báo thiếu TM.", () => {
    const s = normalizeSigner("TM. Ủy ban nhân dân, KT. Chủ tịch", "Phó Chủ tịch");
    assert.deepStrictEqual([s.authority, s.title], ["TM. ỦY BAN NHÂN DÂN\nKT. CHỦ TỊCH", "PHÓ CHỦ TỊCH"]);
    assert.strictEqual(normalizeSigner("THAY MẶT ỦY BAN NHÂN DÂN KÝ THAY CHỦ TỊCH", "").authority, "TM. ỦY BAN NHÂN DÂN\nKT. CHỦ TỊCH");
    const p = planAdminDocument(QD);
    const right = tables(p)[1].rows[0][1].map((c) => c.text).filter(Boolean);
    assert.deepStrictEqual(right, ["TM. ỦY BAN NHÂN DÂN", "KT. CHỦ TỊCH", "PHÓ CHỦ TỊCH", "Nguyễn Văn Minh"]);
    assert.ok(!/chế độ tập thể/.test(checks(p)), checks(p));
  });

  it("Ủy ban nhân dân ký “KT. CHỦ TỊCH” thiếu dòng TM. → báo kèm cách sửa; văn bản của Chủ tịch thì không báo", () => {
    const p = planAdminDocument({ ...QD, signer_authority: "KT. CHỦ TỊCH" });
    assert.ok(checks(p).includes("signer_authority “TM. ỦY BAN NHÂN DÂN KT. CHỦ TỊCH”"), checks(p));
    const ct = planAdminDocument({ ...QD, signer_authority: "KT. CHỦ TỊCH", body: QD.body.replace("# ỦY BAN NHÂN DÂN TỈNH PHÚ THỌ", "# CHỦ TỊCH ỦY BAN NHÂN DÂN TỈNH PHÚ THỌ") });
    assert.ok(!/chế độ tập thể/.test(checks(ct)), checks(ct));
    const cty = planAdminDocument({ ...QD, org: "Công ty cổ phần ABC", signer_authority: "KT. TỔNG GIÁM ĐỐC" });
    assert.ok(!/chế độ tập thể/.test(checks(cty)), checks(cty));
  });

  it("Quyết định thiếu dòng thẩm quyền ban hành (body bắt đầu bằng “Căn cứ”) → báo", () => {
    const p = planAdminDocument({ ...QD, body: QD.body.replace("# ỦY BAN NHÂN DÂN TỈNH PHÚ THỌ\n", "") });
    assert.ok(checks(p).includes("thiếu dòng thẩm quyền ban hành"), checks(p));
    assert.ok(!checks(planAdminDocument(QD)).includes("thẩm quyền ban hành"));
  });

  it("Lỗi chính tả hay gặp trong nội dung → báo kèm gợi ý và tiện ích sửa", () => {
    const p = planAdminDocument({ ...QD, body: QD.body.replace("Phê duyệt phương án.", "Phê duyệt kinh phí hỗ trợ ổn định đời sống và sản suất.") });
    assert.ok(checks(p).includes("“sản suất” → “sản xuất”") && checks(p).includes("word_text_tools"), checks(p));
    assert.ok(!checks(planAdminDocument(QD)).includes("Chính tả"));
  });

  it("Luật Tổ chức chính quyền địa phương 2015, số 65/2025/QH15 đã hết hiệu lực → báo; năm 2025 thì không", () => {
    assert.strictEqual(expiredLaws(["Căn cứ Luật Tổ chức chính quyền địa phương năm 2015;"]).length, 1);
    assert.strictEqual(expiredLaws(["Căn cứ Luật Tổ chức chính quyền địa phương số 65/2025/QH15;"]).length, 1);
    assert.strictEqual(expiredLaws(["Căn cứ Luật Tổ chức chính quyền địa phương năm 2025;"]).length, 0);
    const p = planAdminDocument({ ...QD, body: QD.body.replace("Căn cứ Luật Đất đai;", "Căn cứ Luật Tổ chức chính quyền địa phương năm 2015;") });
    assert.ok(checks(p).includes("Luật Tổ chức chính quyền địa phương 2015"), checks(p));
  });
});
