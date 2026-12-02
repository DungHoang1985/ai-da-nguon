/** Tiện ích không AI (02/12/2026): đổi bảng mã cũ TCVN3 / VNI sang Unicode (src/core/vn/vnlegacy.ts).
 *  Dữ liệu kiểm viết tay bằng ký tự (không dựng từ bảng của mã nguồn, vốn ghi theo số byte):
 *  - 67 chữ thường có dấu theo thứ tự a ă â e ê i o ô ơ u ư y (huyền, hỏi, ngã, sắc, nặng) + đ, và 67 chữ hoa tương ứng;
 *  - câu mẫu gõ tay cho từng bảng mã, so với kết quả mong đợi gõ tay. */
import * as assert from "assert";
import {
  guessLegacy,
  isUpperVariantFont,
  legacyFontEncoding,
  legacyToUnicode,
  tcvn3ToUnicode,
  vniToUnicode,
} from "../../src/core/vn/vnlegacy";

// 67 chữ thường theo nhóm (cách nhau một dấu cách)
const LOWER =
  "à ả ã á ạ ă ằ ẳ ẵ ắ ặ â ầ ẩ ẫ ấ ậ è ẻ ẽ é ẹ ê ề ể ễ ế ệ ì ỉ ĩ í ị ò ỏ õ ó ọ ô ồ ổ ỗ ố ộ ơ ờ ở ỡ ớ ợ ù ủ ũ ú ụ ư ừ ử ữ ứ ự ỳ ỷ ỹ ý ỵ đ";
const UPPER =
  "À Ả Ã Á Ạ Ă Ằ Ẳ Ẵ Ắ Ặ Â Ầ Ẩ Ẫ Ấ Ậ È Ẻ Ẽ É Ẹ Ê Ề Ể Ễ Ế Ệ Ì Ỉ Ĩ Í Ị Ò Ỏ Õ Ó Ọ Ô Ồ Ổ Ỗ Ố Ộ Ơ Ờ Ở Ỡ Ớ Ợ Ù Ủ Ũ Ú Ụ Ư Ừ Ử Ữ Ứ Ự Ỳ Ỷ Ỹ Ý Ỵ Đ";

// TCVN3 (VN3) gõ tay từ bảng VSCII: cùng thứ tự với LOWER. ư là gạch mềm U+00AD (ghi ­ cho dễ thấy).
const T3_LOWER =
  "µ ¶ · ¸ ¹ ¨ » ¼ ½ ¾ Æ © Ç È É Ê Ë Ì Î Ï Ð Ñ ª Ò Ó Ô Õ Ö × Ø Ü Ý Þ ß á â ã ä « å æ ç è é ¬ ê ë ì í î ï ñ ò ó ô ­ õ ö ÷ ø ù ú û ü ý þ ®";

// VNI Windows gõ tay từ bảng vietunicode: cùng thứ tự với LOWER / UPPER
const VNI_LOWER =
  "aø aû aõ aù aï aê aè aú aü aé aë aâ aà aå aã aá aä eø eû eõ eù eï eâ eà eå eã eá eä ì æ ó í ò oø oû oõ où oï oâ oà oå oã oá oä ô ôø ôû ôõ ôù ôï uø uû uõ uù uï ö öø öû öõ öù öï yø yû yõ yù î ñ";
const VNI_UPPER =
  "AØ AÛ AÕ AÙ AÏ AÊ AÈ AÚ AÜ AÉ AË AÂ AÀ AÅ AÃ AÁ AÄ EØ EÛ EÕ EÙ EÏ EÂ EÀ EÅ EÃ EÁ EÄ Ì Æ Ó Í Ò OØ OÛ OÕ OÙ OÏ OÂ OÀ OÅ OÃ OÁ OÄ Ô ÔØ ÔÛ ÔÕ ÔÙ ÔÏ UØ UÛ UÕ UÙ UÏ Ö ÖØ ÖÛ ÖÕ ÖÙ ÖÏ YØ YÛ YÕ YÙ Î Ñ";

describe("vnlegacy — bảng đủ 134 chữ có dấu", () => {
  it("danh sách mẫu đúng 67 chữ thường, 67 chữ hoa, không trùng, chữ hoa khớp chữ thường", () => {
    const lo = LOWER.split(" ");
    const hi = UPPER.split(" ");
    assert.strictEqual(lo.length, 67);
    assert.strictEqual(hi.length, 67);
    assert.strictEqual(new Set(lo).size, 67);
    assert.deepStrictEqual(lo.map((c) => c.toLocaleUpperCase("vi")), hi);
    assert.strictEqual(T3_LOWER.split(" ").length, 67);
    assert.strictEqual(VNI_LOWER.split(" ").length, 67);
    assert.strictEqual(VNI_UPPER.split(" ").length, 67);
  });

  it("TCVN3: 67 chữ thường; 67 chữ hoa qua phông H (mã chữ thường hiện chữ HOA)", () => {
    assert.strictEqual(tcvn3ToUnicode(T3_LOWER), LOWER);
    assert.strictEqual(tcvn3ToUnicode(T3_LOWER, true), UPPER);
    assert.strictEqual(legacyToUnicode(T3_LOWER, "tcvn3", true), UPPER);
  });

  it("TCVN3 phông thường: 7 chữ hoa có mã Ă Â Ê Ô Ơ Ư Đ; chữ hoa có dấu thanh không có mã nên ô lạ giữ nguyên", () => {
    assert.strictEqual(tcvn3ToUnicode("¡ ¢ £ ¤ ¥ ¦ §"), "Ă Â Ê Ô Ơ Ư Đ");
    // 0xC0 (À) không thuộc VN3: giữ nguyên
    assert.strictEqual(tcvn3ToUnicode("À"), "À");
  });

  it("VNI: 67 chữ thường và 67 chữ hoa", () => {
    assert.strictEqual(vniToUnicode(VNI_LOWER), LOWER);
    assert.strictEqual(vniToUnicode(VNI_UPPER), UPPER);
  });

  it("chuyển vòng Unicode → bảng mã cũ (bộ mã hóa riêng của tệp kiểm) → Unicode", () => {
    const lo = LOWER.split(" ");
    const hi = UPPER.split(" ");
    const toT3: { [c: string]: string } = {};
    const toVni: { [c: string]: string } = {};
    T3_LOWER.split(" ").forEach((c, i) => (toT3[lo[i]] = c));
    VNI_LOWER.split(" ").forEach((c, i) => (toVni[lo[i]] = c));
    VNI_UPPER.split(" ").forEach((c, i) => (toVni[hi[i]] = c));
    const enc = (s: string, m: { [c: string]: string }) => Array.from(s).map((c) => m[c] ?? c).join("");
    const text = "Thủ tướng Chính phủ ban hành nghị định về quyền sử dụng đất ở đô thị; ỦY BAN NHÂN DÂN TỈNH ĐỒNG NAI";
    assert.strictEqual(vniToUnicode(enc(text, toVni)), text);
    const lower = text.toLocaleLowerCase("vi");
    assert.strictEqual(tcvn3ToUnicode(enc(lower, toT3)), lower);
    for (const c of lo) assert.strictEqual(tcvn3ToUnicode(toT3[c]), c, c);
    for (const c of [...lo, ...hi]) assert.strictEqual(vniToUnicode(toVni[c]), c, c);
  });
});

describe("vnlegacy — câu mẫu gõ tay", () => {
  it("TCVN3", () => {
    const cases: [string, string][] = [
      ["ViÖt Nam", "Việt Nam"],
      ["Céng hßa x· héi chñ nghÜa ViÖt Nam", "Cộng hòa xã hội chủ nghĩa Việt Nam"],
      ["§éc lËp - Tù do - H¹nh phóc", "Độc lập - Tự do - Hạnh phúc"],
      ["Hîp ®ång chuyÓn nh­îng quyÒn sö dông ®Êt", "Hợp đồng chuyển nhượng quyền sử dụng đất"],
      ["Tr­êng §¹i häc", "Trường Đại học"],
      ["ñy ban nh©n d©n tØnh", "ủy ban nhân dân tỉnh"],
    ];
    for (const [a, b] of cases) assert.strictEqual(tcvn3ToUnicode(a), b, a);
  });

  it("TCVN3 phông H: viết hoa cả chuỗi, kể cả chữ ASCII", () => {
    assert.strictEqual(tcvn3ToUnicode("céng hßa x· héi chñ nghÜa viÖt nam", true), "CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM");
  });

  it("Ký hiệu phông Symbol / Wingdings (U+F0xx: ✓ U+F0FC, ô vuông U+F06F) giữ nguyên, không thành chữ (soát mã 2/12/2026)", () => {
    assert.strictEqual(tcvn3ToUnicode("\uF0FC Cã  \uF06F Kh«ng"), "\uF0FC Có  \uF06F Không");
    assert.strictEqual(vniToUnicode("\uF0FC \uF06F"), "\uF0FC \uF06F");
  });

  it("Chữ đã là Unicode tiếng Việt: legacyToUnicode trả nguyên dù nêu rõ bảng mã (soát mã 2/12/2026: 'Cộng hòa' thành 'Cộng hũa')", () => {
    for (const enc of ["tcvn3", "vni"] as const) {
      for (const s of ["Cộng hòa xã hội chủ nghĩa Việt Nam", "Điều 5. Phạt vi phạm", "giá ưu đãi"]) assert.strictEqual(legacyToUnicode(s, enc), s, `${enc}: ${s}`);
    }
    // Chữ bảng mã cũ thật vẫn đổi
    assert.strictEqual(legacyToUnicode("céng hßa", "tcvn3"), "cộng hòa");
  });

  it("VNI", () => {
    const cases: [string, string][] = [
      ["Vieät Nam", "Việt Nam"],
      ["Coäng hoøa xaõ hoäi chuû nghóa Vieät Nam", "Cộng hòa xã hội chủ nghĩa Việt Nam"],
      ["Ñoäc laäp - Töï do - Haïnh phuùc", "Độc lập - Tự do - Hạnh phúc"],
      ["Hôïp ñoàng chuyeån nhöôïng quyeàn söû duïng ñaát", "Hợp đồng chuyển nhượng quyền sử dụng đất"],
      ["Tröôøng Ñaïi hoïc", "Trường Đại học"],
      ["ñ", "đ"],
      ["Ñ", "Đ"],
      ["VIEÄT NAM", "VIỆT NAM"],
      ["THAØNH PHOÁ HOÀ CHÍ MINH", "THÀNH PHỐ HỒ CHÍ MINH"],
      ["Ñaø Naüng, ngaøy 2 thaùng 12 naêm 2026", "Đà Nẵng, ngày 2 tháng 12 năm 2026"],
      ["Mî Tho; tænh; kyø; tyû; Lyù; Tî", "Mỵ Tho; tỉnh; kỳ; tỷ; Lý; Tỵ"],
    ];
    for (const [a, b] of cases) assert.strictEqual(vniToUnicode(a), b, a);
    assert.strictEqual(legacyToUnicode("Vieät Nam", "vni"), "Việt Nam");
  });

  it("VNI: byte dấu đứng lẻ hoặc sau phụ âm thì giữ nguyên", () => {
    assert.strictEqual(vniToUnicode("ù x"), "ù x");
    assert.strictEqual(vniToUnicode("bâ"), "bâ");
  });
});

describe("vnlegacy — nhận phông", () => {
  it("TCVN3, VNI, còn lại null", () => {
    for (const f of [".VnTime", ".VnTimeH", ".VnArial", ".VnArialH", ".VnCentury Schoolbook", " .VnBlack "]) assert.strictEqual(legacyFontEncoding(f), "tcvn3", f);
    for (const f of ["VNI-Times", "VNI-Helve", "VNI-Univer", "VNI Times"]) assert.strictEqual(legacyFontEncoding(f), "vni", f);
    for (const f of ["Times New Roman", "Arial", "Calibri", "", "VnTime", "Vnimes"]) assert.strictEqual(legacyFontEncoding(f), null, f);
  });

  it("phông TCVN3 chữ hoa: tên kết thúc H", () => {
    assert.ok(isUpperVariantFont(".VnTimeH"));
    assert.ok(isUpperVariantFont(".VnArialH"));
    assert.ok(!isUpperVariantFont(".VnTime"));
    assert.ok(!isUpperVariantFont(".VnSouth"));
    assert.ok(!isUpperVariantFont("VNI-TimesH"));
  });
});

describe("vnlegacy — đoán bảng mã, không báo nhầm", () => {
  it("nhận đúng TCVN3 và VNI", () => {
    for (const s of ["ViÖt Nam", "Céng hßa x· héi chñ nghÜa ViÖt Nam", "§éc lËp - Tù do - H¹nh phóc", "Tr­êng §¹i häc"])
      assert.strictEqual(guessLegacy(s), "tcvn3", s);
    for (const s of ["Vieät Nam", "Coäng hoøa xaõ hoäi chuû nghóa Vieät Nam", "Tröôøng Ñaïi hoïc", "VIEÄT NAM", "Ñaø Naüng"])
      assert.strictEqual(guessLegacy(s), "vni", s);
  });

  it("chữ tiếng Việt Unicode → null (kể cả câu chỉ có ký tự Latin-1 và dấu kiểu cũ hoà, hoá)", () => {
    for (const s of [
      "Cộng hòa xã hội chủ nghĩa Việt Nam",
      "Độc lập - Tự do - Hạnh phúc",
      "Tôi yêu em",
      "Hoà bình, toà án, quân, hoãn",
      "CÔNG TY TÒA ÁN",
      "CÔNG TY CỔ PHẦN",
      "Bàn ghế",
    ])
      assert.strictEqual(guessLegacy(s), null, s);
  });

  it("tiếng Anh, Pháp, Đức, Tây Ban Nha, Catalan → null", () => {
    for (const s of [
      "The quick brown fox jumps over the lazy dog.",
      "Microsoft Word® © 2024 — résumé, naïve café, ½ price",
      "Où est le théâtre? Noël à Paris, août, goût, aérien, créé",
      "Schöne Grüße aus Köln, Straße, Mädchen",
      "El niño come piña en España, año",
      "La col·lecció del museu",
      "« Bonjour » dit-il",
      "",
    ])
      assert.strictEqual(guessLegacy(s), null, s);
  });
});

describe("vnlegacy — ca cố ý sai (phải trượt)", () => {
  it("TCVN3 '·' là ã chứ không phải à: so với kết quả sai thì phải khác", () => {
    // Ca cố ý sai lúc viết kiểm thử: mong "xà" — đã chạy và trượt (ra "xã"), nay giữ lại dạng khẳng định ngược
    assert.notStrictEqual(tcvn3ToUnicode("x·"), "xà");
    assert.strictEqual(tcvn3ToUnicode("x·"), "xã");
  });
});
