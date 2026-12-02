/** Trình bày lại văn bản hành chính đã có bằng mã (src/core/adminReformat.ts, 2/12/2026). Mẫu: đúng Quyết định UBND tỉnh lộn xộn
 *  của bài Chạy thật (kiem-thu/cdp-bai/tien-ich-qd-dung.js), Điều 2 đã chuyển mã TCVN3 như lớp Word làm. */
import * as assert from "assert";
import { SrcLine, lostWords, planText, reformatAdminDocument } from "../../src/core/adminReformat";
import { planAdminDocument } from "../../src/core/adminDoc";

const QD_LON_XON: string[] = [
  "uỷ ban nhân dân  tỉnh phú thọ",
  "Số:1234/QĐ-UBND",
  "CỘNG HOÀ XÃ HỘI CHỦ NGHĨA VIỆT NAM",
  "Độc lập - Tự do - Hạnh phúc",
  "Phú thọ, 2/12/2026",
  "quyết định",
  'V/v phê duyệt phương án bồi thường , hỗ trợ khi Nhà nước thu hồi đất thực hiện dự án "Đường giao thông liên xã Tân Lập - Thượng Cửu"',
  "UỶ BAN NHÂN DÂN TỈNH PHÚ THỌ",
  "Căn cứ Luật Tổ chức chính quyền địa phương ;",
  "Căn cứ Luật Đất đai;",
  "QUYẾT ĐỊNH :",
  "Theo đề nghị của Giám đốc Sở Nông nghiệp và Môi trường tại Tờ trình số 456/TTr-SNNMT ngày 20/11/2026.",
  'Điều 1. Phê duyệt phương án bồi thường,  hỗ trợ khi Nhà nước thu hồi đất thực hiện dự án "Đường giao thông liên xã Tân Lập - Thượng Cửu" với tổng kinh phí 1.250.500.000 đồng , trong đó bồi thường về đất 980.000.000 đồng; hỗ trợ ổn định đời sống và sản suất 270.500.000 đồng.',
  "Điều 3. Quyết định này có hiệu lực kể từ ngày ký. Chánh Văn phòng UBND tỉnh, Giám đốc các Sở: Tài chính, Nông nghiệp và Môi trường; Chủ tịch UBND xã Tân Lập, Chủ tịch UBND xã Thượng Cửu và các tổ chức, cá nhân có liên quan chịu trách nhiệm thi hành Quyết định này./.",
  "Nơi nhận:",
  "- Như Điều 3;",
  "Điều 2. Giao Sở Nông nghiệp và Môi trường chủ trì, phối hợp với chính quyền địa phương tổ chức chi trả tiền bồi thường, hỗ trợ cho các hộ gia đình, cá nhân theo đúng quy định; xử dụng kinh phí đúng mục đích.",
  "- Chủ tịch, các PCT UBND tỉnh;",
  "- Lưu: VT, KTN.",
  "TM. UỶ BAN NHÂN DÂN",
  "KT. CHỦ TỊCH",
  "PHÓ CHỦ TỊCH",
  "Nguyễn Văn Minh",
];
const src = (a: string[]): SrcLine[] => a.map((text) => ({ text }));

describe("Trình bày lại văn bản hành chính đã có — Quyết định UBND tỉnh lộn xộn (Chạy thật 2/12/2026)", () => {
  const r = reformatAdminDocument(src(QD_LON_XON), { year: 2026 });
  const body = String(r.input.body).split("\n");
  it("nhận đủ các phần: loại, cơ quan, số, ký hiệu, địa danh, ngày, trích yếu", () => {
    assert.strictEqual(r.type, "quyet_dinh");
    assert.match(String(r.input.org), /^UỶ BAN NHÂN DÂN TỈNH PHÚ THỌ$|^ỦY BAN NHÂN DÂN TỈNH PHÚ THỌ$/);
    assert.strictEqual(r.input.number, "1234");
    assert.strictEqual(r.input.symbol, "QĐ-UBND");
    assert.strictEqual(r.input.place, "Phú Thọ");
    assert.strictEqual(r.input.date, "ngày 02 tháng 12 năm 2026");
    assert.match(String(r.input.subject), /^phê duyệt phương án bồi thường, hỗ trợ/);
  });
  it("nội dung đúng thứ tự: thẩm quyền → căn cứ → theo đề nghị → QUYẾT ĐỊNH: → Điều 1, 2, 3 (Điều 2 lạc trong Nơi nhận được kéo về)", () => {
    const idx = (re: RegExp) => body.findIndex((l) => re.test(l));
    const order = [/^# UỶ BAN NHÂN DÂN TỈNH PHÚ THỌ$/, /^_Căn cứ Luật Tổ chức/, /^_Căn cứ Luật Đất đai;_$/, /^_Theo đề nghị .*20\/11\/2026\._$/, /^# QUYẾT ĐỊNH:$/, /^## Điều 1\./, /^## Điều 2\./, /^## Điều 3\./].map(idx);
    assert.ok(order.every((v) => v >= 0), JSON.stringify(order) + "\n" + body.join("\n"));
    assert.deepStrictEqual(order, order.slice().sort((a, b) => a - b), body.join("\n"));
    assert.strictEqual(body.find((l) => /Luật Tổ chức/.test(l)), "_Căn cứ Luật Tổ chức chính quyền địa phương;_");
  });
  it("Nơi nhận, ký hai cấp TM./KT., chức vụ, họ tên", () => {
    assert.deepStrictEqual(r.input.recipients, ["Như Điều 3", "Chủ tịch, các PCT UBND tỉnh", "Lưu: VT, KTN"]);
    assert.strictEqual(r.input.signer_authority, "TM. UỶ BAN NHÂN DÂN KT. CHỦ TỊCH");
    assert.strictEqual(r.input.signer_title, "PHÓ CHỦ TỊCH");
    assert.strictEqual(r.input.signer_name, "Nguyễn Văn Minh");
  });
  it("sửa chính tả chắc chắn sai, khoảng trắng, ngoặc kép; báo từng chỗ", () => {
    const all = planText(r.plan).join("\n");
    assert.ok(!/sản suất|xử dụng/.test(all), "còn lỗi chính tả");
    assert.ok(/sản xuất/.test(all) && /sử dụng kinh phí/.test(all));
    assert.ok(!/ ,| {2}/.test(body.join("\n")), "còn khoảng trắng thừa");
    assert.ok(r.fixes.some((f) => /sản suất/.test(f)) && r.fixes.some((f) => /xử dụng/.test(f)), r.fixes.join("\n"));
    for (const re of [/xếp lại các Điều/, /lên trước “QUYẾT ĐỊNH:”/, /chuẩn hóa khoảng trắng/, /dòng ngày tháng/]) assert.ok(r.fixes.some((f) => re.test(f)), `${re}: ${r.fixes.join("\n")}`);
  });
  it("không mất chữ: mọi từ của văn bản cũ còn trong bản dựng lại; số 1234, TM. vẫn có", () => {
    assert.deepStrictEqual(r.missing, []);
    assert.deepStrictEqual(r.unplaced, []);
    const all = planText(r.plan).join("\n");
    assert.match(all, /1234\/QĐ-UBND/);
    assert.match(all, /TM\. (ỦY|UỶ) BAN NHÂN DÂN/);
    assert.match(all, /KT\. CHỦ TỊCH/);
  });
  it("lostWords bắt bản dựng lại thiếu chữ (ca cố ý sai: bỏ Điều 2)", () => {
    const thieu = planAdminDocument({ ...r.input, body: String(r.input.body).split("\n").filter((l) => !/Điều 2\./.test(l)).join("\n") });
    const lost = lostWords(QD_LON_XON.filter((l) => /Điều 2\./.test(l)), thieu);
    assert.ok(lost.length > 0 && lost.some((w) => /chu tri/.test(w) || w === "tri"), lost.join(", "));
  });
});

describe("Trình bày lại văn bản hành chính đã có — công văn, dòng lạ, bảng nội dung", () => {
  it("công văn: V/v, Kính gửi, nội dung giữ thứ tự, ký thủ trưởng không TM.", () => {
    const r = reformatAdminDocument(
      src([
        "CÔNG TY CỔ PHẦN ĐẦU TƯ ANH QUÂN",
        "Số: 15/CV-AQ",
        "Hà Nội, ngày 5 tháng 1 năm 2026",
        "V/v đề nghị cung cấp hồ sơ dự án",
        "Kính gửi: Sở Xây dựng thành phố Hà Nội.",
        "Công ty đề nghị Quý Sở cung cấp hồ sơ dự án.",
        "Trân trọng./.",
        "Nơi nhận:",
        "- Như trên;",
        "- Lưu: VT.",
        "GIÁM ĐỐC",
        "Trần Văn Bình",
      ]),
      { year: 2026 }
    );
    assert.strictEqual(r.type, "cong_van");
    assert.strictEqual(r.input.date, "ngày 05 tháng 01 năm 2026");
    assert.deepStrictEqual(r.input.to, ["Sở Xây dựng thành phố Hà Nội"]);
    assert.strictEqual(r.input.body, "Công ty đề nghị Quý Sở cung cấp hồ sơ dự án.\nTrân trọng./.");
    assert.strictEqual(r.input.signer_title, "GIÁM ĐỐC");
    assert.strictEqual(r.input.signer_name, "Trần Văn Bình");
    assert.deepStrictEqual(r.missing, []);
  });
  it("Quyết định có dòng không nhận ra trước Điều 1: giữ trong nội dung và báo unplaced", () => {
    const lines = QD_LON_XON.slice();
    lines.splice(12, 0, "Một dòng lạ không thuộc phần nào.");
    const r = reformatAdminDocument(src(lines), { year: 2026 });
    assert.deepStrictEqual(r.unplaced, ["Một dòng lạ không thuộc phần nào."]);
    assert.ok(String(r.input.body).includes("Một dòng lạ không thuộc phần nào."));
    assert.deepStrictEqual(r.missing, []);
  });
  it("Quyết định kèm quy chế (Điều đánh số lại từ 1): từ chối, không trộn các phần", () => {
    const r = reformatAdminDocument(src(["ỦY BAN NHÂN DÂN TỈNH A", "Số: 5/QĐ-UBND", "QUYẾT ĐỊNH", "Ban hành Quy chế làm việc", "Căn cứ Luật X;", "QUYẾT ĐỊNH:", "Điều 1. Ban hành Quy chế kèm theo.", "Điều 2. Hiệu lực từ ngày ký./.", "QUY CHẾ", "Điều 1. Phạm vi điều chỉnh.", "Điều 2. Đối tượng áp dụng."]), { year: 2026 });
    assert.ok(r.refuse.length === 1 && /Điều 1, 2/.test(r.refuse[0]), r.refuse.join("\n"));
  });
  it("dòng nội dung nằm trong bảng (bảng số liệu) được báo ở tableBody", () => {
    const s = src(QD_LON_XON);
    s.splice(13, 0, { text: "Hộ ông A: 120 m2", table: 3 });
    const r = reformatAdminDocument(s, { year: 2026 });
    assert.deepStrictEqual(r.tableBody, ["Hộ ông A: 120 m2"]);
  });
});

/** Các mẫu tác tử phản biện dựng 2/12/2026: trước khi sửa, mỗi mẫu bị đặt nhầm phần mà lostWords không bắt (chữ vẫn đủ) */
describe("Trình bày lại — các mẫu đặt nhầm phần (phản biện 2/12/2026)", () => {
  const qd = (extra: string[], tail: string[] = ["TM. ỦY BAN NHÂN DÂN", "CHỦ TỊCH", "Lê Văn An"]) =>
    reformatAdminDocument(src(["ỦY BAN NHÂN DÂN TỈNH A", "Số: 7/QĐ-UBND", "A, ngày 1 tháng 3 năm 2026", "QUYẾT ĐỊNH", ...extra, ...tail]), { year: 2026 });
  it("Kính gửi ngay sau tên loại không thành trích yếu (mẫu A)", () => {
    const r = reformatAdminDocument(src(["CÔNG TY B", "Số: 3/TB-B", "THÔNG BÁO", "Kính gửi: Các phòng ban", "Công ty nghỉ Tết từ ngày 10/02.", "GIÁM ĐỐC", "Trần Văn Bình"]), { year: 2026 });
    assert.strictEqual(r.input.subject, undefined);
    assert.deepStrictEqual(r.input.to, ["Các phòng ban"]);
  });
  it("đoạn văn đầu (kết bằng dấu chấm) hay “Theo đề nghị” sau tên loại không thành trích yếu (mẫu B, R)", () => {
    const b = reformatAdminDocument(src(["CÔNG TY B", "THÔNG BÁO", "Công ty nghỉ Tết từ ngày 10/02.", "GIÁM ĐỐC", "Trần Văn Bình"]), { year: 2026 });
    assert.strictEqual(b.input.subject, undefined);
    assert.match(String(b.input.body), /^Công ty nghỉ Tết/);
    const r = qd(["Theo đề nghị của Sở Y.", "Điều 1. Giao Sở Y thực hiện./."]);
    assert.strictEqual(r.input.subject, undefined);
    assert.match(String(r.input.body), /_Theo đề nghị của Sở Y\._/);
  });
  it("“Về việc …” trong một Điều vẫn ở Điều đó (mẫu AA)", () => {
    const r = qd(["Căn cứ Luật X;", "QUYẾT ĐỊNH:", "Điều 1. Thu hồi đất của hộ ông C.", "Về việc thu hồi đất, Sở B chịu trách nhiệm.", "Điều 2. Hiệu lực từ ngày ký./."]);
    assert.strictEqual(r.input.subject, undefined);
    assert.match(String(r.input.body), /## Điều 1\. Thu hồi đất của hộ ông C\.\nVề việc thu hồi đất, Sở B chịu trách nhiệm\./);
  });
  it("dòng “Q. 1 …” trong thân không thành dòng ký (mẫu AC)", () => {
    const r = qd(["Căn cứ Luật X;", "QUYẾT ĐỊNH:", "Điều 1. Địa điểm tại quận 1.", "Q. 1 là quận trung tâm.", "Điều 2. Hiệu lực từ ngày ký./."]);
    assert.strictEqual(r.input.signer_authority, "TM. ỦY BAN NHÂN DÂN");
    assert.match(String(r.input.body), /Q\. 1 là quận trung tâm\./);
  });
  it("“Căn cứ …” nằm trong một Điều giữ nguyên chỗ (mẫu D)", () => {
    const r = qd(["Căn cứ Luật X;", "QUYẾT ĐỊNH:", "Điều 1. Phê duyệt kinh phí.", "Căn cứ kết quả thẩm định, Sở Tài chính chi trả trong 30 ngày.", "Điều 2. Hiệu lực từ ngày ký./."]);
    assert.match(String(r.input.body), /## Điều 1\. Phê duyệt kinh phí\.\nCăn cứ kết quả thẩm định, Sở Tài chính chi trả trong 30 ngày\./);
    assert.deepStrictEqual(r.unplaced, []);
  });
  it("dòng thẩm quyền trùng tên cơ quan không thành cơ quan cấp trên (mẫu Q)", () => {
    const r = reformatAdminDocument(src(["ỦY BAN NHÂN DÂN TỈNH A", "Số: 7/QĐ-UBND", "ỦY BAN NHÂN DÂN TỈNH A", "Căn cứ Luật X;", "QUYẾT ĐỊNH", "Điều 1. Giao Sở Y./.", "TM. ỦY BAN NHÂN DÂN", "CHỦ TỊCH", "Lê Văn An"]), { year: 2026 });
    assert.strictEqual(r.input.parent_org, undefined);
    assert.strictEqual(r.input.org, "ỦY BAN NHÂN DÂN TỈNH A");
    assert.match(String(r.input.body), /^# ỦY BAN NHÂN DÂN TỈNH A/);
  });
  it("phần ký: chức vụ viết thường sau KT., tên viết HOA, dòng (Ký tên) (mẫu I, J, K)", () => {
    const k = qd(["Điều 1. Giao Sở Y./."], ["KT. GIÁM ĐỐC", "Phó Giám đốc", "(Đã ký)", "NGUYỄN VĂN HẢI"]);
    assert.deepStrictEqual([k.input.signer_authority, k.input.signer_title, k.input.signer_name], ["KT. GIÁM ĐỐC", "PHÓ GIÁM ĐỐC", "NGUYỄN VĂN HẢI"]);
    assert.ok(!/Đã ký/.test(String(k.input.body)) && k.fixes.some((f) => /Đã ký/.test(f)));
    const j = reformatAdminDocument(src(["CÔNG TY B", "Số: 3/CV-B", "V/v nghỉ Tết", "Công ty thông báo lịch nghỉ.", "GIÁM ĐỐC", "(Ký tên)", "TRẦN VĂN BÌNH"]), { year: 2026 });
    assert.deepStrictEqual([j.input.signer_title, j.input.signer_name, j.input.body], ["GIÁM ĐỐC", "TRẦN VĂN BÌNH", "Công ty thông báo lịch nghỉ."]);
  });
  it("dòng cuối dạng tên mà không có chức vụ ngay trên thì không đoán là người ký (mẫu L)", () => {
    const r = reformatAdminDocument(src(["CÔNG TY B", "V/v gửi hồ sơ", "Công ty gửi kèm các giấy tờ sau.", "Hồ Sơ Kèm Theo"]), { year: 2026 });
    assert.strictEqual(r.input.signer_name, undefined);
    assert.match(String(r.input.body), /Hồ Sơ Kèm Theo/);
  });
  it("ngắt dòng mềm (Shift+Enter) ở phần ký và Nơi nhận tách thành từng dòng (mẫu \v)", () => {
    const r = qd(["Điều 1. Giao Sở Y./.", "Nơi nhận:\v- Như Điều 1;\v- Lưu: VT."], ["KT. GIÁM ĐỐC\vPHÓ GIÁM ĐỐC\vTrần Văn Bình"]);
    assert.deepStrictEqual([r.input.signer_authority, r.input.signer_title, r.input.signer_name], ["KT. GIÁM ĐỐC", "PHÓ GIÁM ĐỐC", "Trần Văn Bình"]);
    assert.deepStrictEqual(r.input.recipients, ["Như Điều 1", "Lưu: VT"]);
  });
  it("Nơi nhận không gạch đầu dòng (mẫu V); “Số: 12” không ký hiệu", () => {
    const r = reformatAdminDocument(src(["CÔNG TY ABC", "Số: 12", "V/v nghỉ Tết", "Công ty thông báo lịch nghỉ.", "Nơi nhận:", "Như trên;", "Lưu: VT.", "GIÁM ĐỐC", "Trần Văn Bình"]), { year: 2026 });
    assert.deepStrictEqual(r.input.recipients, ["Như trên", "Lưu: VT"]);
    assert.strictEqual(r.input.number, "12");
    assert.strictEqual(r.input.org, "CÔNG TY ABC");
    assert.strictEqual(r.input.parent_org, undefined);
  });
  it("địa danh viết tắt giữ nguyên; ngày không có thật không được nhận (mẫu W2, W3)", () => {
    const w2 = reformatAdminDocument(src(["CÔNG TY B", "TP. Hồ Chí Minh, ngày 5 tháng 1 năm 2026", "V/v nghỉ Tết", "Nội dung."]), { year: 2026 });
    assert.strictEqual(w2.input.place, "TP. Hồ Chí Minh");
    const w3 = reformatAdminDocument(src(["CÔNG TY B", "Hà Nội, ngày 31 tháng 2 năm 2026", "V/v nghỉ Tết", "Nội dung."]), { year: 2026 });
    assert.strictEqual(w3.input.date, undefined);
    assert.ok(w3.fixes.some((f) => /không có thật/.test(f)), w3.fixes.join("\n"));
  });
});
