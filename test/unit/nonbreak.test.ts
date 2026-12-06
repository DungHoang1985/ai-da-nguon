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

  it("V2 + Gemini vòng 2: chữ tổ hợp (NFD) — đếm KHỚP đúng những chỗ action=nonbreak sửa (cả hai bỏ sót), kèm lời nhắc chuẩn hóa", () => {
    const nfd = "theo Điều 5".normalize("NFD");
    assert.strictEqual(applyNonBreak(nfd), nfd, "sửa trên chính chuỗi: bỏ sót, không sửa sai");
    // trước đây đếm tự đổi NFC → báo 1 chỗ mà action=nonbreak không sửa được chỗ nào
    assert.strictEqual(countMissingNonBreak([{ i: 0, text: nfd }]).missing, 0);
    const rep = nonBreakReport([{ i: 0, text: nfd }], false);
    assert.match(rep.suffix, /Unicode tổ hợp.*normalize/);
    assert.match(String(rep.field?.note), /normalize/);
    assert.strictEqual(rep.field?.missing, 0);
    // 4.23.1 (phản biện): ca chỉ có chữ tổ hợp, gợi ý chuẩn hóa cũng phải kèm điều kiện
    assert.match(String(rep.field?.only_if), /only if the user asked/i);
    assert.match(rep.suffix, /nếu người dùng muốn chỉnh trình bày/);
    // đối chứng: chữ dựng sẵn (NFC) thì đếm 1, sửa 1, không nhắc chuẩn hóa
    const nfc = "theo Điều 5";
    assert.strictEqual(countMissingNonBreak([{ i: 0, text: nfc }]).missing, 1);
    assert.notStrictEqual(applyNonBreak(nfc), nfc);
    assert.strictEqual(nonBreakReport([{ i: 0, text: nfc }], false).field?.note, undefined);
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

  // ChatGPT rà nonbreak.ts (5/12/2026) — mỗi mục có ca cố ý sai phải trượt
  it("C1: nhiều dấu cách liền nhau giữa số – đơn vị, nhãn – số: thay CẢ dải bằng một U+00A0; báo đếm cùng cách", () => {
    assert.strictEqual(applyNonBreak("giá 100  tỷ đồng"), `giá 100${N}tỷ đồng`);
    assert.strictEqual(applyNonBreak("theo Điều   5 Luật"), `theo Điều${N}5 Luật`);
    assert.strictEqual(applyNonBreak(`giá 100${N} tỷ`), `giá 100${N}tỷ`, "dải có lẫn U+00A0 cũng gộp");
    assert.deepStrictEqual(pairs("giá 100  tỷ, Điều  5"), ["100 tỷ", "Điều 5"]);
    assert.strictEqual(countMissingNonBreak([{ i: 0, text: "giá 100  tỷ, Điều  5" }]).missing, 2);
    // đã đúng (một U+00A0) thì không báo; hai U+00A0 liền nhau là chưa đúng
    assert.deepStrictEqual(missingNonBreak(`100${N}tỷ`), []);
    assert.strictEqual(missingNonBreak(`100${N}${N}tỷ`).length, 1);
    // chạy lại không đổi gì
    const once = applyNonBreak("100   tỷ và Điều  7");
    assert.strictEqual(applyNonBreak(once), once);
    // dãy số nhóm bằng dấu cách vẫn không đụng
    assert.deepStrictEqual(pairs("gọi 0912 345  678 ngay"), []);
  });

  it("C2: nhãn với số có hậu tố một chữ thường — “Điều 5a”, “khoản 2a”, “điểm 3b”; số hiệu, mã vẫn không bắt", () => {
    assert.strictEqual(applyNonBreak("theo Điều 5a và khoản 2a, điểm 3b"), `theo Điều${N}5a và khoản${N}2a, điểm${N}3b`);
    assert.deepStrictEqual(pairs("Điều 5a."), ["Điều 5a"]);
    for (const s of ["Điều 15/2023/NĐ-CP", "khoản 2ab", "Điều 5a/2024", "Điều 5A1"]) assert.deepStrictEqual(pairs(s), [], s);
  });

  it("C3: đơn vị cm², mm², m³, ml, °C, km/h; KHÔNG có “l” trơn", () => {
    for (const [s, p] of [
      ["rộng 20 cm² mặt", "20 cm²"],
      ["tiết diện 2,5 mm² dây", "2,5 mm²"],
      ["bể 30 m³ nước", "30 m³"],
      ["lọ 500 ml thuốc", "500 ml"],
      ["nhiệt độ 25 °C trong phòng", "25 °C"],
      ["tốc độ 60 km/h trên đường", "60 km/h"],
    ]) assert.deepStrictEqual(pairs(s), [p], s);
    assert.deepStrictEqual(pairs("có 5 l nước"), []);
    assert.deepStrictEqual(pairs("5 mlem"), []);
  });

  // Lỗi lặp lại (5/12/2026, lần 3): công cụ sửa tệp đổi "\b" trong chuỗi Python thành ký tự xóa lùi (0x08) thật trong biểu thức
  // chính quy → chặn bằng máy: mã nguồn và kiểm thử không được chứa ký tự điều khiển (trừ tab, xuống dòng).
  it("mã nguồn và kiểm thử không chứa ký tự điều khiển thật (0x00–0x1F trừ tab, CR, LF; 0x7F)", () => {
    const bad = new RegExp(`[${String.fromCharCode(0)}-${String.fromCharCode(8)}${String.fromCharCode(11)}${String.fromCharCode(12)}${String.fromCharCode(14)}-${String.fromCharCode(31)}${String.fromCharCode(127)}]`);
    const hits: string[] = [];
    for (const dir of ["../../src", "."]) {
      const root = path.join(__dirname, dir);
      const walk = (d: string) =>
        fs.readdirSync(d, { withFileTypes: true }).forEach((e) => {
          const f = path.join(d, e.name);
          if (e.isDirectory()) walk(f);
          else if (/\.(tsx?|js|mjs)$/.test(e.name)) {
            const lines = fs.readFileSync(f, "utf8").split(String.fromCharCode(10));
            lines.forEach((l, n) => bad.test(l) && hits.push(`${path.relative(path.join(__dirname, "../.."), f).split(path.sep).join("/")}:${n + 1}`));
          }
        });
      walk(root);
    }
    assert.deepStrictEqual(hits, [], "viết mã thoát (\\b, \\x0B, String.fromCharCode) thay cho ký tự điều khiển thật");
  });

  it("V8: soát nhất quán — brief và trường nonbreak cùng điều kiện; xem trước đánh dấu U+00A0 bằng ␣", () => {
    const rows = [{ i: 0, text: "giá 100 tỷ đồng ngày 05" }];
    const all = nonBreakReport(rows, false);
    assert.ok(all.suffix.includes("2 chỗ") && all.field?.missing === 2);
    // So sánh bài khó 6/12/2026 (W9): gợi ý sửa phải kèm điều kiện, không thì model tự sửa hết dù việc giao là sửa nội dung
    assert.match(all.suffix, /chỉ sửa khi người dùng muốn chỉnh trình bày/);
    assert.match(String(all.field?.only_if), /only if the user asked/i);
    assert.match(String(all.field?.only_if), /tracked change/);
    // nêu checks: không brief, không trường (trước đây trường vẫn có khi brief không có)
    assert.deepStrictEqual(nonBreakReport(rows, true), { suffix: "" });
    assert.deepStrictEqual(nonBreakReport([{ i: 0, text: "không có gì" }], false), { suffix: "" });
    assert.strictEqual(markNonBreak(applyNonBreak("giá 100 tỷ đồng")), `giá 100${NBSP_MARK}tỷ đồng`);
    assert.strictEqual(markNonBreak(`a${String.fromCharCode(0x202f)}b${String.fromCharCode(0x2007)}c`), `a${NBSP_MARK}b${NBSP_MARK}c`);
  });
});

describe("Dấu cách không ngắt — kiểm toán nhóm 2 (6/12/2026, Gemini/ChatGPT)", () => {
  it("8a. hậu tố chữ IN HOA sau số của nhãn: “Điều 5A”, “Phụ lục 1A”; số hiệu, mã vẫn không bắt", () => {
    assert.strictEqual(applyNonBreak("theo Điều 5A và Phụ lục 1A"), `theo Điều${N}5A và Phụ lục${N}1A`);
    assert.deepStrictEqual(pairs("Điều 5A."), ["Điều 5A"]);
    assert.deepStrictEqual(pairs("khoản 2Đ;"), ["khoản 2Đ"]);
    // CA ĐỐI CHỨNG: mã văn bản, hậu tố hai chữ, hậu tố dính số / gạch chéo
    for (const s of ["Điều 15/2023/NĐ-CP", "Điều 5AB", "Điều 5A1", "Điều 5A/2024", "Điều 5Ă"]) assert.deepStrictEqual(pairs(s), [], s);
    assert.deepStrictEqual(pairs("theo Nghị định 15/2023/NĐ-CP"), []);
  });

  it("8b. chỉ có chữ tổ hợp (không thiếu chỗ nào): fix là chuẩn hóa; có chỗ thiếu thì vẫn là nonbreak", () => {
    const nfd = "theo Điều 5".normalize("NFD");
    assert.strictEqual(nonBreakReport([{ i: 0, text: nfd }], false).field?.fix, "word_text_tools action=normalize (preview=true first)");
    // CA ĐỐI CHỨNG: có chỗ thiếu (dù có chữ tổ hợp) → nonbreak
    assert.strictEqual(nonBreakReport([{ i: 0, text: nfd }, { i: 1, text: "giá 100 tỷ đồng" }], false).field?.fix, "word_text_tools action=nonbreak (preview=true first)");
    assert.strictEqual(nonBreakReport([{ i: 1, text: "giá 100 tỷ đồng" }], false).field?.fix, "word_text_tools action=nonbreak (preview=true first)");
  });
});
