/** Đọc số thành chữ tiếng Việt (src/core/vn/vnnumber.ts) — kiểm vòng số → chữ → số bằng bộ đọc parseVnNumber của consistency.ts */
import * as assert from "assert";
import { numberToWords, parseAmountString } from "../../src/core/vn/vnnumber";
import { parseVnNumber } from "../../src/core/consistency";

/** Sinh số giả ngẫu nhiên có hạt giống cố định (mulberry32) để kết quả lặp lại được */
function rng(seed: number): () => number {
  let a = seed >>> 0;
  return () => {
    a = (a + 0x6d2b79f5) >>> 0;
    let t = a;
    t = Math.imul(t ^ (t >>> 15), t | 1);
    t ^= t + Math.imul(t ^ (t >>> 7), t | 61);
    return ((t ^ (t >>> 14)) >>> 0) / 4294967296;
  };
}

/** Kiểm vòng: đọc số thành chữ rồi đọc ngược bằng parseVnNumber; trả danh sách số trượt */
function roundTripFailures(nums: number[], toWords: (n: number) => string): string[] {
  const bad: string[] = [];
  for (const n of nums) {
    const words = toWords(n).split(" ");
    const back = parseVnNumber(words);
    if (!back || back.value !== n || back.used !== words.length) bad.push(`${n} → "${toWords(n)}" → ${back ? back.value : "null"}`);
  }
  return bad;
}

/** 2.000 số ngẫu nhiên tới 999.999.999.999, độ dài chữ số rải đều 1–12 để có cả số nhỏ lẫn số lớn */
function randomNumbers(count: number, seed: number): number[] {
  const r = rng(seed);
  const out: number[] = [];
  for (let i = 0; i < count; i++) {
    const len = 1 + Math.floor(r() * 12);
    let s = String(1 + Math.floor(r() * 9));
    for (let k = 1; k < len; k++) {
      // Thêm nhiều số 0 để gặp nhóm giữa bằng 0 (1.000.005, 2.000.300.000…)
      s += r() < 0.35 ? "0" : String(Math.floor(r() * 10));
    }
    out.push(Number(s));
  }
  return out;
}

describe("vnnumber · đọc số thành chữ", () => {
  it("Quy tắc đọc: linh, mười / mươi, mốt, lăm, bốn", () => {
    const cases: [number, string][] = [
      [0, "Không"],
      [1, "Một"],
      [4, "Bốn"],
      [5, "Năm"],
      [10, "Mười"],
      [11, "Mười một"],
      [14, "Mười bốn"],
      [15, "Mười lăm"],
      [20, "Hai mươi"],
      [21, "Hai mươi mốt"],
      [24, "Hai mươi bốn"],
      [25, "Hai mươi lăm"],
      [31, "Ba mươi mốt"],
      [55, "Năm mươi lăm"],
      [100, "Một trăm"],
      [101, "Một trăm linh một"],
      [104, "Một trăm linh bốn"],
      [105, "Một trăm linh năm"],
      [110, "Một trăm mười"],
      [111, "Một trăm mười một"],
      [115, "Một trăm mười lăm"],
      [121, "Một trăm hai mươi mốt"],
      [999, "Chín trăm chín mươi chín"],
    ];
    for (const [n, w] of cases) assert.strictEqual(numberToWords(n), w, String(n));
  });

  it("Nhóm nghìn / triệu / tỷ; nhóm giữa bằng 0 đọc 'không trăm' khi cần", () => {
    const cases: [number | string, string][] = [
      [1000, "Một nghìn"],
      [1001, "Một nghìn không trăm linh một"],
      [1010, "Một nghìn không trăm mười"],
      [1015, "Một nghìn không trăm mười lăm"],
      [1100, "Một nghìn một trăm"],
      [10000, "Mười nghìn"],
      [21000, "Hai mươi mốt nghìn"],
      [105000, "Một trăm linh năm nghìn"],
      [1000000, "Một triệu"],
      [1005000, "Một triệu không trăm linh năm nghìn"],
      [1000005, "Một triệu không trăm linh năm"],
      [1250000, "Một triệu hai trăm năm mươi nghìn"],
      [1500000000, "Một tỷ năm trăm triệu"],
      [1000000000, "Một tỷ"],
      [1000000005, "Một tỷ không trăm linh năm"],
      [2003000000, "Hai tỷ không trăm linh ba triệu"],
      [2000300000, "Hai tỷ ba trăm nghìn"],
      [999999999999, "Chín trăm chín mươi chín tỷ chín trăm chín mươi chín triệu chín trăm chín mươi chín nghìn chín trăm chín mươi chín"],
    ];
    for (const [n, w] of cases) assert.strictEqual(numberToWords(n), w, String(n));
  });

  it("Nghìn tỷ, triệu tỷ, tỷ tỷ bằng chuỗi chữ số, không mất chính xác quá 2^53", () => {
    assert.strictEqual(numberToWords("1000000000000"), "Một nghìn tỷ");
    assert.strictEqual(numberToWords("1.500.000.000.000"), "Một nghìn năm trăm tỷ");
    assert.strictEqual(numberToWords("1000000000000000"), "Một triệu tỷ");
    assert.strictEqual(numberToWords("1.000.005.000.000.000"), "Một triệu không trăm linh năm tỷ");
    assert.strictEqual(numberToWords("1.005.000.000.000.000"), "Một triệu không trăm linh năm nghìn tỷ");
    assert.strictEqual(numberToWords("1000000000000000000"), "Một tỷ tỷ");
    assert.strictEqual(numberToWords("1000000000000005"), "Một triệu tỷ không trăm linh năm");
    // 2^53 + 1 = 9.007.199.254.740.993: Number làm tròn thành ...992, chuỗi giữ đúng chữ số cuối
    assert.ok(numberToWords("9007199254740993").endsWith("bảy trăm bốn mươi nghìn chín trăm chín mươi ba"), numberToWords("9007199254740993"));
    assert.strictEqual(
      numberToWords("9.007.199.254.740.993"),
      "Chín triệu không trăm linh bảy nghìn một trăm chín mươi chín tỷ hai trăm năm mươi bốn triệu bảy trăm bốn mươi nghìn chín trăm chín mươi ba"
    );
    // Số JS dạng mũ (1e21) cũng đọc được
    assert.strictEqual(numberToWords(1e21), "Một nghìn tỷ tỷ");
  });

  it("Chuỗi kiểu Việt, thập phân 'phẩy', số âm, đơn vị, chữ hoa đầu", () => {
    assert.strictEqual(numberToWords("1.250.000"), "Một triệu hai trăm năm mươi nghìn");
    assert.strictEqual(numberToWords("1.250.000", { unit: "đồng" }), "Một triệu hai trăm năm mươi nghìn đồng");
    assert.strictEqual(numberToWords("1.250.000,5"), "Một triệu hai trăm năm mươi nghìn phẩy năm");
    assert.strictEqual(numberToWords("3,05"), "Ba phẩy không năm");
    assert.strictEqual(numberToWords("3,50"), "Ba phẩy năm"); // bỏ số 0 cuối
    assert.strictEqual(numberToWords("3,25"), "Ba phẩy hai mươi lăm");
    assert.strictEqual(numberToWords("0,5"), "Không phẩy năm");
    assert.strictEqual(numberToWords("7,000"), "Bảy nghìn"); // một dấu trước đúng 3 chữ số = dấu nghìn
    assert.strictEqual(numberToWords(2.5), "Hai phẩy năm");
    assert.strictEqual(numberToWords("-3"), "Âm ba");
    assert.strictEqual(numberToWords(-1500), "Âm một nghìn năm trăm");
    assert.strictEqual(numberToWords("-3", { capitalize: false }), "âm ba");
    assert.strictEqual(numberToWords(21, { capitalize: false, unit: "ngày" }), "hai mươi mốt ngày");
    assert.strictEqual(numberToWords("1250000"), "Một triệu hai trăm năm mươi nghìn");
    assert.strictEqual(numberToWords(" 1 250 000 "), "Một triệu hai trăm năm mươi nghìn");
    assert.strictEqual(numberToWords("0"), "Không");
    assert.strictEqual(numberToWords("-0"), "Không");
    assert.throws(() => numberToWords("abc"), /Không đọc được số/);
    assert.throws(() => numberToWords(NaN));
  });

  it("parseAmountString: chuẩn hóa kiểu Việt / Mỹ về chữ số thuần", () => {
    const cases: [string, string | null][] = [
      ["1.250.000", "1250000"],
      ["1.250.000,5", "1250000.5"],
      ["1,250,000.5", "1250000.5"],
      ["1250000", "1250000"],
      ["-3", "-3"],
      ["−3", "-3"],
      ["+12", "12"],
      ["1,5", "1.5"],
      ["1.5", "1.5"],
      ["1.250", "1250"],
      ["450,000", "450000"],
      ["0.250", "0.25"],
      ["3,050", "3050"],
      ["3,05", "3.05"],
      ["1 250 000", "1250000"],
      ["1 250 000,75", "1250000.75"],
      ["007", "7"],
      ["1.000,00", "1000"],
      ["-0", "0"],
      ["", null],
      ["abc", null],
      ["1.2.3", null],
      ["1,25,000", null],
      ["1.250,000.5", null],
      ["12.34.567", null],
      [",5", null],
      ["1.", null],
      ["--3", null],
    ];
    for (const [s, want] of cases) assert.strictEqual(parseAmountString(s), want, JSON.stringify(s));
  });

  it("Kiểm vòng số → chữ → số (parseVnNumber của consistency.ts): 0…10.000 đủ cả", () => {
    const nums = Array.from({ length: 10001 }, (_, i) => i);
    const bad = roundTripFailures(nums, (n) => numberToWords(n));
    assert.deepStrictEqual(bad.slice(0, 10), [], `${bad.length} số trượt`);
  });

  it("Kiểm vòng số → chữ → số: 2.000 số ngẫu nhiên (hạt giống 20261202) tới 999.999.999.999", () => {
    const nums = randomNumbers(2000, 20261202);
    assert.strictEqual(nums.length, 2000);
    assert.ok(nums.some((n) => n >= 1e11), "phải có số 12 chữ số");
    assert.ok(nums.every((n) => n <= 999999999999));
    const bad = roundTripFailures(nums, (n) => numberToWords(n));
    assert.deepStrictEqual(bad.slice(0, 10), [], `${bad.length} số trượt`);
  });

  it("Ca cố ý sai phải trượt: bộ đọc lỗi (bỏ chữ 'nghìn') bị kiểm vòng bắt; kỳ vọng sai bị assert bắt", () => {
    const broken = (n: number) => numberToWords(n).replace(" nghìn", "");
    const bad = roundTripFailures([1000, 21000, 1005000, 7], broken);
    assert.deepStrictEqual(bad.length, 3, bad.join("; ")); // 7 không có "nghìn" nên vẫn đúng
    // Kỳ vọng sai ("lẻ" thay "linh", "tư" thay "bốn") phải trượt
    assert.throws(() => assert.strictEqual(numberToWords(105), "Một trăm lẻ năm"));
    assert.throws(() => assert.strictEqual(numberToWords(24), "Hai mươi tư"));
  });
});
