/** Dấu cách không ngắt giữa số – đơn vị, nhãn – số (src/core/vn/nonbreak.ts, đợt kiểm định văn phòng 5/12/2026).
 *  Mỗi luật có ca PHẢI bắt và ca giống mà KHÔNG được bắt. U+00A0 viết bằng String.fromCharCode, không viết ký tự thật. */
import * as assert from "assert";
import * as fs from "fs";
import * as path from "path";
import { NBSP, NBSP_MARK, applyNonBreak, countMissingNonBreak, markNonBreak, missingNonBreak, nonBreakReport, nonBreakSpots } from "../../src/core/vn/nonbreak";
import { normalizeText } from "../../src/core/vn/vntext";

const N = NBSP;
const pairs = (s: string) => missingNonBreak(s).map((x) => x.pair);

describe("Dấu cách không ngắt (nonbreak.ts)", () => {
  it("U+00A0 đúng mã 160 (không phải ký tự lạ)", () => {
    assert.strictEqual(N.charCodeAt(0), 160);
  });

  it("số – đơn vị: chỉ nối số với tiếng đơn vị đầu tiên", () => {
    assert.strictEqual(applyNonBreak("Giá 100 tỷ đồng."), `Giá 100${N}tỷ đồng.`);
    assert.strictEqual(applyNonBreak("thanh toán 1.500.000 đồng"), `thanh toán 1.500.000${N}đồng`);
    assert.strictEqual(applyNonBreak("diện tích 1,5 ha và 500 m² sàn, 20 m2 sân"), `diện tích 1,5${N}ha và 500${N}m² sàn, 20${N}m2 sân`);
    assert.strictEqual(applyNonBreak("công suất 50 MW, 3 kWh"), `công suất 50${N}MW, 3${N}kWh`);
    assert.strictEqual(applyNonBreak("khoảng 2 triệu USD"), `khoảng 2${N}triệu USD`);
    assert.strictEqual(applyNonBreak("(250 tấn)"), `(250${N}tấn)`);
  });

  it("nhãn – số: nối từng cặp ngày, tháng, năm; Điều, khoản, điểm; Chương, Phụ lục số La Mã; Lô, Thửa, Tờ", () => {
    assert.strictEqual(applyNonBreak("Hà Nội, ngày 05 tháng 12 năm 2026"), `Hà Nội, ngày${N}05 tháng${N}12 năm${N}2026`);
    assert.strictEqual(applyNonBreak("theo điểm a khoản 2 Điều 5"), `theo điểm${N}a khoản${N}2 Điều${N}5`);
    assert.strictEqual(applyNonBreak("Chương II và Phụ lục I"), `Chương${N}II và Phụ lục${N}I`);
    assert.strictEqual(applyNonBreak("Lô 12, Thửa 345, Tờ 7"), `Lô${N}12, Thửa${N}345, Tờ${N}7`);
    assert.strictEqual(applyNonBreak("ĐIỀU 3 và NĂM 2026"), `ĐIỀU${N}3 và NĂM${N}2026`);
  });

  it("ngoại lệ — không được bắt: dải số, số hiệu văn bản, ngày viết số, giờ, dãy số dài, nhóm số cách", () => {
    for (const s of [
      "giai đoạn 2024-2030 tỷ đồng",
      "năm 2024-2030",
      "từ 5 - 10 tỷ đồng",
      "- 5 tỷ đồng cho hạng mục",
      "Nghị định số 15/2023/NĐ-CP",
      "ngày 05/12/2026",
      "tháng 12/2026",
      "lúc 10:30 ngày",
      "điện thoại 0912 345 678",
      "số tài khoản 0123456789 đồng",
      "mã số thuế 0312345678",
      "CCCD 001085012345",
      "100 000 000 đồng",
      "xem https://vd.vn/?gia=100 tỷ",
      "điểm này",
      "Phần lớn",
      "Lô A5",
      "Mục tiêu 2 năm",
      "tăng 25 %",
      "tăng 25%",
    ]) {
      assert.deepStrictEqual(pairs(s), [], `không được bắt: “${s}” → ${JSON.stringify(pairs(s))}`);
    }
  });

  it("số đứng giữa vẫn nối được khi chỉ một bên là ngoại lệ: “ngày 05 tháng 12/2026” chỉ nối ngày–05", () => {
    assert.deepStrictEqual(pairs("ngày 05 tháng 12/2026"), ["ngày 05"]);
  });

  it("đã là U+00A0 thì không báo; chạy lại không đổi gì (idempotent)", () => {
    const once = applyNonBreak("ngày 05 tháng 12 năm 2026, 100 tỷ đồng");
    assert.strictEqual(applyNonBreak(once), once);
    assert.deepStrictEqual(missingNonBreak(once), []);
    assert.ok(nonBreakSpots(once).every((x) => x.ok));
    assert.strictEqual(nonBreakSpots(once).length, 4);
  });

  it("đếm cho báo cáo soát nhất quán: tổng, số đoạn, tối đa 3 ví dụ", () => {
    const r = countMissingNonBreak([
      { i: 1, text: "ngày 05 tháng 12 năm 2026" },
      { i: 2, text: "Điều 5. Giá 100 tỷ đồng" },
      { i: 3, text: "không có gì" },
    ]);
    assert.strictEqual(r.missing, 5);
    assert.strictEqual(r.paragraphs, 2);
    assert.deepStrictEqual(r.examples, [
      { i: 1, pair: "ngày 05" },
      { i: 1, pair: "tháng 12" },
      { i: 1, pair: "năm 2026" },
    ]);
  });

  it("chuẩn hóa GIỮ U+00A0 đúng chỗ, đổi U+00A0 lạc chỗ thành dấu cách; vẫn idempotent", () => {
    assert.strictEqual(normalizeText(`ngày${N}05 tháng${N}12`), `ngày${N}05 tháng${N}12`);
    assert.strictEqual(normalizeText(`100${N}tỷ${N}đồng`), `100${N}tỷ đồng`);
    assert.strictEqual(normalizeText(`số${N}100`), "số 100");
    // Khoảng trắng hẹp U+202F đúng chỗ → U+00A0; lạc chỗ → dấu cách
    const narrow = String.fromCharCode(0x202f);
    assert.strictEqual(normalizeText(`Điều${narrow}5 và a${narrow}b`), `Điều${N}5 và a b`);
    for (const s of [`( 100${N}tỷ ,`, `x,Điều${N}5 ."a"`, `100${N} tỷ`, `"ngày${N}05"`]) {
      const a = normalizeText(s);
      assert.strictEqual(normalizeText(a), a, `không idempotent: ${JSON.stringify(s)}`);
    }
  });

  // Gemini rà độc lập 5/12/2026 (V1): số La Mã / chữ cái rồi gạch nối và TÊN vẫn nối; chỉ chặn khi sau gạch là số La Mã / chữ cái khác
  it("V1: “Chương I - Quy định chung” vẫn nối; dải “Chương I - III”, “điểm a - c” thì không", () => {
    assert.deepStrictEqual(pairs("Chương I - Quy định chung"), ["Chương I"]);
    assert.deepStrictEqual(pairs("Phần I – Mở đầu"), ["Phần I"]);
    assert.deepStrictEqual(pairs("Phụ lục I - Danh mục hồ sơ"), ["Phụ lục I"]);
    assert.deepStrictEqual(pairs("Chương II - Lời nói đầu"), ["Chương II"]);
    assert.deepStrictEqual(pairs("điểm a - khoản 2"), ["điểm a", "khoản 2"]);
    for (const s of ["Chương I - III", "Chương II-IV", "Phần I – II", "điểm a - c", "điểm a-đ"]) assert.deepStrictEqual(pairs(s), [], `không được bắt: “${s}”`);
  });

  // V2: biểu thức dựng sẵn khi nạp mô-đun; bản cũ dò từng ký tự mất ~670 ms cho 200.000 ký tự
  it("V2: ~200.000 ký tự dưới 500 ms (báo, sửa, chuẩn hóa)", () => {
    const unit = "Theo điểm a khoản 2 Điều 5 Chương II, giá 100 tỷ đồng, ngày 05 tháng 12 năm 2026, diện tích 500 m² tại Lô 12 Thửa 345. ";
    const s = unit.repeat(Math.ceil(200000 / unit.length));
    let t = Date.now();
    const miss = missingNonBreak(s);
    const tFind = Date.now() - t;
    assert.strictEqual(miss.length, 11 * Math.ceil(200000 / unit.length));
    t = Date.now();
    applyNonBreak(s);
    const tApply = Date.now() - t;
    t = Date.now();
    normalizeText(s);
    const tNorm = Date.now() - t;
    assert.ok(tFind < 500 && tApply < 500 && tNorm < 500, `báo ${tFind} ms, sửa ${tApply} ms, chuẩn hóa ${tNorm} ms`);
  });

  it("V2: chữ tổ hợp (NFD) — đếm tự đổi NFC nên vẫn thấy; báo / sửa trên chính chuỗi thì bỏ sót, không sửa sai", () => {
    const nfd = "theo Điều 5".normalize("NFD");
    assert.strictEqual(countMissingNonBreak([{ i: 0, text: nfd }]).missing, 1);
    assert.strictEqual(applyNonBreak(nfd), nfd);
  });

  // Lỗi lặp lại (5/12/2026, lần 2): công cụ sửa tệp đổi chuỗi thoát U+00A0 thành ký tự thật → chặn bằng máy. Tệp đã có từ trước
  // (có thể cố ý) được miễn theo danh sách; tệp mới hoặc tệp đang sạch mà có ký tự thật thì trượt.
  it("mã nguồn không chứa U+00A0 / U+202F / U+2007 thật (trừ tệp cũ đã có)", () => {
    const OLD = new Set(["core/abbr.ts", "core/brackets.ts", "core/compare.ts", "core/consistency.ts", "core/errors.ts", "core/formfill.ts", "core/outline.ts", "core/vn/vnname.ts", "core/vn/vnnumber.ts", "core/vn/vnspell.ts", "core/worddiff.ts", "office/excelText.ts", "office/util.ts", "taskpane/components/Chat.tsx"]);
    const bad = new RegExp(`[${String.fromCharCode(0xa0, 0x202f, 0x2007)}]`);
    const root = path.join(__dirname, "../../src");
    const hits: string[] = [];
    const walk = (d: string) =>
      fs.readdirSync(d, { withFileTypes: true }).forEach((e) => {
        const f = path.join(d, e.name);
        if (e.isDirectory()) walk(f);
        else if (/\.tsx?$/.test(e.name)) {
          const rel = path.relative(root, f).split(path.sep).join("/");
          if (!OLD.has(rel) && bad.test(fs.readFileSync(f, "utf8"))) hits.push(rel);
        }
      });
    walk(root);
    assert.deepStrictEqual(hits, [], "dùng String.fromCharCode(160) hoặc hằng NBSP, không viết ký tự thật");
  });

  it("V8: soát nhất quán — brief và trường nonbreak cùng điều kiện; xem trước đánh dấu U+00A0 bằng ␣", () => {
    const rows = [{ i: 0, text: "giá 100 tỷ đồng ngày 05" }];
    const all = nonBreakReport(rows, false);
    assert.ok(all.suffix.includes("2 chỗ") && all.field?.missing === 2);
    // nêu checks: không brief, không trường (trước đây trường vẫn có khi brief không có)
    assert.deepStrictEqual(nonBreakReport(rows, true), { suffix: "" });
    assert.deepStrictEqual(nonBreakReport([{ i: 0, text: "không có gì" }], false), { suffix: "" });
    assert.strictEqual(markNonBreak(applyNonBreak("giá 100 tỷ đồng")), `giá 100${NBSP_MARK}tỷ đồng`);
    assert.strictEqual(markNonBreak(`a${String.fromCharCode(0x202f)}b${String.fromCharCode(0x2007)}c`), `a${NBSP_MARK}b${NBSP_MARK}c`);
  });
});
