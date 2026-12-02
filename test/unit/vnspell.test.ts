/** Soát chính tả tiếng Việt theo luật âm tiết (src/core/vn/vnspell.ts) */
import * as assert from "assert";
import * as fs from "fs";
import * as path from "path";
import { COMMON_ERRORS, checkSyllable, spellCheck } from "../../src/core/vn/vnspell";

/** Âm tiết đúng phổ biến (tự soạn): văn bản pháp lý, hành chính, đời thường; có cả kiểu bỏ dấu cũ / mới và i / y */
const VALID = `
cộng hòa hoà xã hội chủ nghĩa việt nam độc lập tự do hạnh phúc hợp đồng thuê văn phòng số ngày tháng năm tại trụ sở
bên cho các gồm công ty cổ phần bất động sản tư vấn thiết kế sau đây gọi là hai thống nhất ký với điều khoản định nghĩa
tòa toà nhà diện tích tầng của do làm sở hữu giá tiền đặt cọc thanh toán chuyển khoản trong vòng kể từ nhận được hóa hoá đơn
quyền nghĩa vụ trách nhiệm bồi thường thiệt hại vi phạm chấm dứt đơn phương tranh chấp giải quyết tòa án trọng tài thương mại
luật bộ dân sự nghị quyết thông tư quy qui chế phụ lục điểm mục chương phần khoản điều kiện hiệu lực bản chính sao y chứng thực
giấy phép xây dựng đất đai quyền sử dụng tài sản gắn liền thửa tờ bản đồ địa chính huyện tỉnh thành phố phường quận thị trấn
ủy uỷ ban nhân dân sở tài nguyên môi trường kế hoạch đầu tư dự án chủ quyết định phê duyệt chấp thuận chủ trương giao cho
kỹ kĩ thuật lý lí do quý quí khách hàng thúy thuý hoàng huỳnh khuya khuỷu quyển quyết quyền nguyễn trần lê phạm vũ võ đặng bùi đỗ
hồ ngô dương lý đinh trịnh mai lan anh tuấn dũng hùng cường thắng thảo hương ngọc yến uyên oanh khoa toàn thuận
người ngoài ngoại nghiêng nghiệp ngành nghề nghe nghĩ nghỉ ghi ghế ghé ghét gì gìn giữ giá giữa giường giếng giấy giao gió
kia kìa kiếm kiểm kê kẻ kém kênh kịp kỷ kỳ cá cà cũng của cuộc cuối cửa quả quá qua quê quen quét quốc quạt quây quầy
uy yêu yên yếm yết ý ỉa oai oán ước ươn uống ông ổn ở ơn ăn ắt ấy ân em êm ích in inh ốc ủ ư ưa ừ
tiếng tiền tiếp tiêu tiện biết biển việc viết miền điện điểm điều chiều nhiều kiến hiến hiểu liệu liên thiếu triển
thuyền chuyện chuyển truyền xuyên khuyến luyện tuyển tuyệt huyết quyết duyệt nguyện nguyên huyện
đường trường thường lương mương phương hướng nước được người mười tươi cười bưởi lưỡi rượu hươu bướu
muốn luôn cuốn buồn chuông muộn thuộc cuộc buộc nuôi xuôi suối đuối
hoa hoà hòa hoả hỏa hoạ họa khoẻ khỏe thoả thỏa xoá xóa toả tỏa loè lòe hoè hòe tuỳ tùy thuỷ thủy luỹ lũy huỷ hủy
xoay ngoáy loay hoay khoanh hoạch khoảng hoàng ngoằn ngoèo hoắc oăm thoăn loằng khoét toét hoen
huân khuân tuần xuân luật thuật khuây quây huệ thuế thuê khuếch huênh thuở huơ quơ quỳnh huých xuýt huýt khuỷu
ách ạch ếch ích ịch ắc ặc ấc ậc ọc ộc ục ực úc ức ước ượt ướp ướt ít ịt áp ạp ắp ặp ấp ập ép ẹp ếp ệp íp ịp óp ọp ốp ộp ớp ợp úp ụp
sách lạch bệnh mệnh lệnh khách thích lịch xích kịch tịch trách mạch hạch chênh kênh thênh
tháng năng lăng trắng sân tầng bằng ngẫu hẳn thẳng chẳng ngắn lắm mắt bắt cắt đắt ắt
xe xem xét xin xong xung xứ xử xuất xăng xà xả xấu xây xa xem
dữ dạ dài dân dần dẫn dễ dịch dịp dụng dừng dưới dựa
rằng rất rộng rõ rồi ra rủi ro rời rút rừng
sơ sở sẽ sớm sửa sinh sống suất sắp sẵn sàng
phải phát phạt phí phiếu phòng phố phụ phù phủ phương phép
trả trên trình trong trước trừ trực trúng trung trưởng tranh trao trẻ trị
khi không khác khó khu khối khai khẩu khắc khoán khởi khiếu kháng
nhất nhận nhà nhân như nhưng nhỏ nhằm nhóm nhập nhiệm nhanh nhẹ nhớ
gửi gặp gồm gói gần gốc gỡ gạch gương ga gà gù
ngân ngắn ngay ngày ngoại ngừng ngục ngưỡng ngôn ngữ ngọn ngủ
bảo bản bàn bán bắt bao bên bị biên bổ bộ buổi bước
mua mất mẫu mỗi mọi mới mức một muộn mà mặt
lại lãi lần lập lấy lên lời lúc lưu lực lượng lường
tham thẩm thuộc thẻ thế thể thì thời thông thu thủ thực thương
hạn hàng hành hạng hồ hỗ học hiện hoạt hội hợp hưởng
`;

/** Âm tiết sai tự soạn: mỗi dòng một kiểu lỗi */
const INVALID = `
gha ghà ghành ghô ghu ghư gho ghơ ghá ghắt
ko kò kông kuốc kả kà kư kơ kâm kọ
ce cé cèm cê cí cinh cỳ
ngiệp ngè ngê ngí nghành nghô nghu nghả nghy ngỳ
gế gẽ gè gy
qa qốc quu quư quọ qe quóc
tìc mảt bàc hỏp lẽt sồc chìch tảp ngãt hồt
luơng nguơi ngưòi tuơi muơn uơ
bă tâ mêo lơu têi hôu thưo hoă cuôa
iêu iên iếng tyên lyết myêu
coa cuy cuê coe
`;

const words = (s: string) => s.split(/\s+/).filter(Boolean);

/** Các âm tiết không qua checkSyllable */
const failing = (list: string[]) => list.filter((w) => !checkSyllable(w).ok);

/** Mọi chuỗi trong tệp JSON (đệ quy) */
function jsonStrings(v: unknown, out: string[] = []): string[] {
  if (typeof v === "string") out.push(v);
  else if (Array.isArray(v)) v.forEach((x) => jsonStrings(x, out));
  else if (v && typeof v === "object") Object.values(v).forEach((x) => jsonStrings(x, out));
  return out;
}
function fixtureFiles(dir: string): string[] {
  const out: string[] = [];
  for (const f of fs.readdirSync(dir)) {
    const p = path.join(dir, f);
    if (fs.statSync(p).isDirectory()) out.push(...fixtureFiles(p));
    else out.push(p);
  }
  return out;
}
/** Toàn bộ chữ trong test/fixtures: .json (mọi chuỗi), .txt / .md (nguyên văn) */
function fixtureTexts(): string[] {
  const texts: string[] = [];
  for (const p of fixtureFiles(path.join(__dirname, "..", "fixtures"))) {
    if (/\.json$/i.test(p)) jsonStrings(JSON.parse(fs.readFileSync(p, "utf8")), texts);
    else if (/\.(txt|md)$/i.test(p)) texts.push(fs.readFileSync(p, "utf8"));
  }
  return texts;
}

describe("vnspell · luật âm tiết", () => {
  it("(a) ≥ 300 âm tiết đúng tự soạn đều qua (cả hoà/hòa, thuý/thúy, quí/quý, kĩ/kỹ, viết hoa)", () => {
    const list = [...new Set(words(VALID))];
    assert.ok(list.length >= 300, `chỉ có ${list.length} âm tiết`);
    assert.deepStrictEqual(failing(list).map((w) => `${w}: ${checkSyllable(w).reason}`), []);
    // Viết hoa, viết hoa toàn bộ, dạng tách dấu (NFD) đều được
    assert.deepStrictEqual(failing(["Nguyễn", "NGHIÊNG", "Hòa", "QUỐC", "Giếng", "ĐƯỜNG", "nghiêng".normalize("NFD"), "Thuý".normalize("NFD")]), []);
  });

  it("(a) ≥ 300 âm tiết có dấu lấy từ hợp đồng mẫu test/fixtures/dot1b-doan.json đều qua", () => {
    const texts = jsonStrings(JSON.parse(fs.readFileSync(path.join(__dirname, "..", "fixtures", "dot1b-doan.json"), "utf8")));
    const set = new Set<string>();
    for (const t of texts) for (const w of t.normalize("NFC").match(/[\p{L}\p{M}]+/gu) || []) {
        // Chỉ lấy từ có dấu tiếng Việt; bỏ viết tắt không có nguyên âm (HĐT)
        if (/[^\x00-\x7f]/.test(w) && !/[fjwz]/i.test(w) && /[aeiouy]/i.test(w.normalize("NFD"))) set.add(w.toLowerCase());
      }
    const list = [...set];
    assert.ok(list.length >= 300, `chỉ có ${list.length} âm tiết có dấu`);
    assert.deepStrictEqual(failing(list).map((w) => `${w}: ${checkSyllable(w).reason}`), []);
  });

  it("(c) ≥ 60 âm tiết sai tự soạn bị bắt ≥ 95% (checkSyllable)", () => {
    const list = words(INVALID);
    assert.ok(list.length >= 60, `chỉ có ${list.length} ca`);
    const missed = list.filter((w) => checkSyllable(w).ok);
    const rate = (list.length - missed.length) / list.length;
    assert.ok(rate >= 0.95, `tỷ lệ bắt ${(rate * 100).toFixed(1)}%, lọt: ${missed.join(", ")}`);
    assert.deepStrictEqual(missed, []); // hiện bắt đủ 100%
  });

  it("Lý do ngắn bằng tiếng Việt theo đúng luật", () => {
    const reason = (w: string) => checkSyllable(w).reason || "";
    assert.match(reason("ghành"), /gh chỉ đứng trước i, e, ê/);
    assert.match(reason("kà"), /k chỉ đứng trước i, e, ê, y/);
    assert.match(reason("cé"), /c không đứng trước i, e, ê, y/);
    assert.match(reason("ngiệp"), /ng không đứng trước i, e, ê/);
    assert.match(reason("nghành"), /ngh chỉ đứng trước i, e, ê/);
    assert.match(reason("qa"), /q luôn đi với u/);
    assert.match(reason("tìt"), /chỉ mang dấu sắc hoặc nặng/);
    assert.match(reason("tìc"), /Vần "ic" không có/);
    assert.match(reason("iêu"), /viết yê/);
    assert.match(reason("tyên"), /viết iê/);
    assert.match(reason("fa"), /f, j, w, z/);
    assert.match(reason("á̀"), /hơn một dấu thanh/);
    assert.strictEqual(checkSyllable("").ok, false);
  });
});

describe("vnspell · soát đoạn văn", () => {
  it("(b) Mọi chữ trong test/fixtures: 0 từ 'invalid'", function () {
    // Đọc hết test/fixtures: máy bận (Office thử đang mở) thì quá trần 2 giây mặc định (2/12/2026, hai lần) — trần riêng 20 giây
    this.timeout(20000);
    const texts = fixtureTexts();
    assert.ok(texts.length > 1000, `chỉ đọc được ${texts.length} chuỗi`);
    const invalid: string[] = [];
    const kinds: Record<string, number> = {};
    for (const t of texts)
      for (const i of spellCheck(t)) {
        kinds[i.kind] = (kinds[i.kind] || 0) + 1;
        if (i.kind === "invalid") invalid.push(`${i.word} (${i.reason}) …${t.slice(Math.max(0, i.index - 20), i.index + 20)}…`);
      }
    assert.deepStrictEqual(invalid, []);
    assert.strictEqual(kinds.common || 0, 0, "không có cụm lỗi hay gặp trong mẫu");
  });

  it("Báo đúng vị trí, gợi ý chỉ khi chắc (nghành→ngành, ngiệp→nghiệp, kà→cà; ghành không gợi ý)", () => {
    const text = "Theo nghành nghề, kinh doanh ngiệp vụ, mua kà phê, ghành đá.";
    const r = spellCheck(text);
    assert.deepStrictEqual(
      r.map((i) => [i.word, i.kind, i.suggest]),
      [
        ["nghành", "invalid", "ngành"],
        ["ngiệp", "invalid", "nghiệp"],
        ["kà", "invalid", "cà"],
        ["ghành", "invalid", undefined],
      ]
    );
    for (const i of r) assert.strictEqual(text.slice(i.index, i.index + i.length), i.word);
    // Giữ chữ hoa đầu từ và dấu thanh
    // 2/12/2026: chữ hoa đầu câu vẫn báo nhưng không gợi ý (không phân biệt được với tên riêng như "Kon Tum")
    assert.deepStrictEqual(spellCheck("Nghành nghề.").map((i) => [i.word, i.suggest]), [["Nghành", undefined]]);
    assert.strictEqual(spellCheck("Kế hoạch kỳ này, cèm theo")[0].suggest, "kèm");
    assert.strictEqual(spellCheck("tyến")[0].suggest, "tiến");
    assert.strictEqual(spellCheck("iêu cầu")[0].suggest, "yêu");
    // Vị trí đúng cả khi chuỗi gốc ở dạng tách dấu (NFD)
    const nfd = "Bên ngiệp vụ".normalize("NFD");
    const [x] = spellCheck(nfd);
    assert.strictEqual(nfd.slice(x.index, x.index + x.length), x.word);
    assert.strictEqual(x.suggest, "nghiệp");
  });

  it("Bỏ qua: chữ số, viết tắt VIẾT HOA, địa chỉ web / email, tên riêng nước ngoài viết hoa, từ tiếng Anh không dấu, một chữ cái", () => {
    const text =
      "Theo điểm đ khoản 2, mã HĐT-VP, CMND số 012345, tầng B2, xem https://vbpl.vn/tw/Pages/ngiepvu.aspx hoặc www.kanguru.com, " +
      "gửi tới ghanh.nguyen@congty.com.vn; ông Kevin Smith tại Kon Tum, Đắk Lắk, Krông Pắc dùng iPhone, eKYC, online, chat, and, tool, gen di truyền, đc, tp, km.";
    assert.deepStrictEqual(
      spellCheck(text).filter((i) => i.kind !== "foreign"),
      []
    );
  });

  it("Từ có f, j, w, z: 'foreign' khi viết thường, bỏ qua khi viết hoa", () => {
    const r = spellCheck("Gửi file qua Zalo, Facebook và website, định dạng json.");
    assert.deepStrictEqual(
      r.map((i) => [i.word, i.kind]),
      [
        ["file", "foreign"],
        ["website", "foreign"],
        ["json", "foreign"],
      ]
    );
  });

  it("Từ viết hoa có dấu tiếng Việt mà sai luật vẫn báo (đầu câu); viết hoa không dấu thì bỏ qua", () => {
    assert.deepStrictEqual(spellCheck("Ngưòi đại diện.").map((i) => i.word), ["Ngưòi"]);
    assert.deepStrictEqual(spellCheck("Ka ra"), []);
  });

  it("(d) Mỗi cặp COMMON_ERRORS: vế đúng qua checkSyllable từng âm tiết; vế sai bị bắt kèm gợi ý; vế đúng không bị báo", () => {
    assert.ok(COMMON_ERRORS.length >= 40 && COMMON_ERRORS.length <= 80, `có ${COMMON_ERRORS.length} cặp`);
    const seen = new Set<string>();
    for (const e of COMMON_ERRORS) {
      assert.notStrictEqual(e.wrong, e.right);
      assert.ok(!seen.has(e.wrong), `trùng ${e.wrong}`);
      seen.add(e.wrong);
      assert.deepStrictEqual(failing(words(e.right)), [], `vế đúng "${e.right}"`);
      const r = spellCheck(`Theo đó ${e.wrong} của bên.`);
      assert.deepStrictEqual(
        r.map((i) => [i.kind, i.word, i.suggest]),
        [["common", e.wrong, e.right]],
        e.wrong
      );
      assert.deepStrictEqual(spellCheck(`Theo đó ${e.right} của bên.`), [], e.right);
    }
    // Viết hoa đầu câu: gợi ý cũng viết hoa; kiểu bỏ dấu cũ/mới khớp như nhau
    assert.deepStrictEqual(spellCheck("Chuẩn đoán sai.").map((i) => i.suggest), ["Chẩn đoán"]);
    assert.deepStrictEqual(spellCheck("sản suất").map((i) => i.suggest), ["sản xuất"]);
    // 2/12/2026 (đo trên từ điển Vietnam.txt): "cổ suý" / "cổ xuý" đều có trong từ điển → không coi là lỗi chắc chắn
    assert.deepStrictEqual(spellCheck("Họ cổ suý việc này."), []);
  });

  it("Tên riêng viết hoa trái luật phụ âm đầu không bị báo, không có gợi ý (Sửa mọi chỗ có gợi ý không được đổi tên tỉnh)", () => {
    assert.deepStrictEqual(spellCheck("Trụ sở tại tỉnh Bắc Kạn, chi nhánh Kon Tum và Kỳ Sơn."), []);
    // Cùng âm tiết viết thường vẫn bị bắt kèm gợi ý
    assert.deepStrictEqual(spellCheck("nước kạn").map((i) => [i.word, i.suggest]), [["kạn", "cạn"]]);
    // Từ phiên âm nối gạch: không báo, không gợi ý (đo trên Vietnam.txt: "cen-ti-mét" → "ken", "káp-pa" → "cáp" là sửa sai)
    assert.deepStrictEqual(spellCheck("dài 5 cen-ti-mét, chữ káp-pa, chất a-đrê-na-lin."), []);
  });

  it("Cụm lỗi không báo khi ghép với từ bên cạnh thành cụm đúng, hoặc cách nhau bởi dấu câu", () => {
    assert.deepStrictEqual(spellCheck("Cơ quan giám sát nhập khẩu, kiểm soát nhập cảnh."), []);
    assert.deepStrictEqual(spellCheck("Khả năng xuất khẩu; hồ sơ xuất trình; lịch sử lý luận; thuế suất khẩu trang."), []);
    assert.deepStrictEqual(spellCheck("Phân bổ xung quanh."), []);
    assert.deepStrictEqual(spellCheck("Khám, chuẩn. Đoán"), []);
  });

  it("Ca cố ý sai phải trượt: danh sách 'đúng' có lẫn âm tiết sai, danh sách 'sai' có lẫn âm tiết đúng", () => {
    // Nếu phép kiểm (a) hỏng (luôn coi là đúng) thì ca này không bị bắt
    assert.deepStrictEqual(failing(["nhà", "ghành", "đất"]), ["ghành"]);
    assert.throws(() => assert.deepStrictEqual(failing([...words(VALID).slice(0, 5), "kà"]), []));
    // Nếu phép kiểm (c) hỏng thì tỷ lệ bắt tụt
    const mixed = [...words(INVALID).slice(0, 10), "nhà", "ngành", "nghiệp"];
    assert.strictEqual(mixed.filter((w) => checkSyllable(w).ok).length, 3);
  });
});
