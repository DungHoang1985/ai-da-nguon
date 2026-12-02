/** Tiện ích không AI (02/12/2026): chuẩn hóa chữ tiếng Việt, đổi hoa thường, đặt dấu thanh (src/core/vn/vntext.ts). */
import * as assert from "assert";
import { changeCase, normalizeText, retone, toNFC } from "../../src/core/vn/vntext";

describe("vntext — toNFC", () => {
  it("tổ hợp → dựng sẵn", () => {
    const nfd = "Vie\u0323\u0302t Nam"; // ệ viết tổ hợp
    assert.strictEqual(toNFC(nfd), "Việt Nam");
    assert.strictEqual(toNFC("a\u0301"), "á");
    assert.strictEqual(toNFC("Việt Nam"), "Việt Nam");
  });
});

describe("vntext — normalizeText: ca phải sửa", () => {
  const cases: [string, string][] = [
    ["Hà  Nội   là thủ đô", "Hà Nội là thủ đô"],
    ["Xin chào , bạn .", "Xin chào, bạn."],
    ["Thật sao ?Không !", "Thật sao? Không!"],
    ["( xem Điều 5 )", "(xem Điều 5)"],
    ["[ a ] { b }", "[a] {b}"],
    ["một,hai;ba", "một, hai; ba"],
    ["Hết câu.Câu sau", "Hết câu. Câu sau"],
    ["gồm:Điều 1", "gồm: Điều 1"],
    ["xong!Tiếp", "xong! Tiếp"],
    ["Ghi chú : xem dưới", "Ghi chú: xem dưới"],
    ["đoạn có dấu cách cuối   ", "đoạn có dấu cách cuối"],
    ["a\u200bb\ufeffc", "abc"],
    ["số\u00a0100", "số 100"],
    ['Ông nói "đồng ý" rồi đi', "Ông nói “đồng ý” rồi đi"],
    ['"Trích dẫn"', "“Trích dẫn”"],
    ['("trong ngoặc")', "(“trong ngoặc”)"],
    ['Tên "A", tên "B".', "Tên “A”, tên “B”."],
    ["Vie\u0323\u0302t Nam", "Việt Nam"],
    ["Điều 3,khoản 2", "Điều 3, khoản 2"],
  ];
  for (const [a, b] of cases) {
    it(JSON.stringify(a), () => assert.strictEqual(normalizeText(a), b));
  }

  it("ellipsis chỉ khi bật; bỏ dấu cách trước …", () => {
    assert.strictEqual(normalizeText("chờ ... rồi"), "chờ... rồi");
    assert.strictEqual(normalizeText("chờ ... rồi", { ellipsis: true }), "chờ… rồi");
    assert.strictEqual(normalizeText("chờ.... rồi", { ellipsis: true }), "chờ.... rồi");
  });

  it("tắt từng nhóm luật", () => {
    assert.strictEqual(normalizeText('a ,b "c"', { quotes: false }), 'a, b "c"');
    assert.strictEqual(normalizeText('a ,b "c"', { spacing: false }), "a ,b “c”");
  });
});

describe("vntext — normalizeText: ca KHÔNG được đụng", () => {
  const keep = [
    "Giá 1.000.000 đồng, lãi 3,5%/năm",
    "Trụ sở tại TP.HCM và Tp.HCM",
    "Các loại cây, hoa v.v. đều được",
    "Xem https://thuvienphapluat.vn/van-ban/Dat-dai/Luat-Dat-dai-2024.aspx?tab=1,2 ngay",
    "Gửi tới nguyen.van.a@congty.com.vn hoặc admin@Example.Org",
    "Họp lúc 10:30 sáng",
    "Tệp D:\\Ho so\\Hop dong.docx và src/core/vn/vntext.ts",
    "    Dấu cách đầu đoạn để căn",
    "\tTab đầu\tvà tab giữa",
    "Dòng một\vDòng hai",
    "Chữ trong “Ngoặc Kép, có HOA lẫn thường” giữ nguyên chữ",
    "www.Example.com/A.Path",
    "",
  ];
  for (const s of keep) {
    it(JSON.stringify(s), () => assert.strictEqual(normalizeText(s), s));
  }

  it("dấu cách đầu dòng sau \\v giữ; dấu cách cuối dòng trước \\v bỏ", () => {
    assert.strictEqual(normalizeText("  Dòng một  \v    dòng hai  "), "  Dòng một\v    dòng hai");
  });

  it("URL trong ngoặc kép: dấu ngoặc vẫn đổi, địa chỉ giữ", () => {
    assert.strictEqual(normalizeText('Xem "https://a.vn/x,y" nhé'), "Xem “https://a.vn/x,y” nhé");
  });

  it("chữ trong ngoặc kép không bị đổi (chỉ đổi dấu ngoặc)", () => {
    const inner = "Bên A  ,cam kết";
    const out = normalizeText(`"${inner}"`, { spacing: false });
    assert.strictEqual(out, `“${inner}”`);
  });
});

describe("vntext — normalizeText idempotent", () => {
  const samples = [
    "Hà  Nội , ngày 2 tháng 12 năm 2026.Hôm nay trời đẹp !",
    '  Ông nói "đồng ý"  , rồi ( im lặng ) ...Xong',
    '"" và " a " và "b"c"',
    "Xem https://a.vn/x. Rồi gửi a@b.vn , nhé",
    "\t\"Trích\"\v  dòng mềm  ",
    "a\u00a0\u00a0b\u200b , c;d:E",
    "Tp.HCM,Hà Nội;v.v.Rồi",
    "chờ ... rồi .... nữa",
  ];
  for (const s of samples) {
    it(JSON.stringify(s), () => {
      for (const o of [{}, { ellipsis: true }, { quotes: false }, { spacing: false }]) {
        const once = normalizeText(s, o);
        assert.strictEqual(normalizeText(once, o), once);
      }
    });
  }
});

describe("vntext — changeCase", () => {
  const s = "cộng hòa XÃ HỘI chủ nghĩa việt nam. độc lập! tự do? hạnh phúc";
  it("upper / lower đúng tiếng Việt", () => {
    assert.strictEqual(changeCase(s, "upper"), "CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM. ĐỘC LẬP! TỰ DO? HẠNH PHÚC");
    assert.strictEqual(changeCase("ĐƯỜNG ỨNG XỬ", "lower"), "đường ứng xử");
  });
  it("sentence: đầu chuỗi và sau . ! ? + khoảng trắng", () => {
    assert.strictEqual(changeCase(s, "sentence"), "Cộng hòa xã hội chủ nghĩa việt nam. Độc lập! Tự do? Hạnh phúc");
    assert.strictEqual(changeCase("  “ĐIỀU 1.” ỦY BAN", "sentence"), "  “Điều 1.” Ủy ban");
    assert.strictEqual(changeCase("giá 1.500 đồng", "sentence"), "Giá 1.500 đồng");
  });
  it("title: hoa chữ đầu mỗi từ", () => {
    assert.strictEqual(changeCase("ủy BAN nhân dân tỉnh đồng nai", "title"), "Ủy Ban Nhân Dân Tỉnh Đồng Nai");
    assert.strictEqual(changeCase("(hợp đồng) mua-bán", "title"), "(Hợp Đồng) Mua-Bán");
  });
  it("độ dài chuỗi không đổi với chữ tiếng Việt dựng sẵn (mọi chế độ, đủ 134 chữ có dấu)", () => {
    const all =
      "àảãáạăằẳẵắặâầẩẫấậèẻẽéẹêềểễếệìỉĩíịòỏõóọôồổỗốộơờởỡớợùủũúụưừửữứựỳỷỹýỵđ ÀẢÃÁẠĂẰẲẴẮẶÂẦẨẪẤẬÈẺẼÉẸÊỀỂỄẾỆÌỈĨÍỊÒỎÕÓỌÔỒỔỖỐỘƠỜỞỠỚỢÙỦŨÚỤƯỪỬỮỨỰỲỶỸÝỴĐ. " +
      s;
    for (const m of ["upper", "lower", "sentence", "title"] as const) {
      const r = changeCase(all, m);
      assert.strictEqual(r.length, all.length, m);
    }
    assert.strictEqual(changeCase(all, "upper").slice(0, 67), all.slice(68, 135));
  });
});

describe("vntext — retone", () => {
  it("kiểu mới: hoà → hòa, khoẻ → khỏe, thuỷ → thủy, uỷ → ủy", () => {
    assert.strictEqual(retone("hoà bình, sức khoẻ, thuỷ lợi, uỷ ban, hoá đơn, loà xoà", "new"), "hòa bình, sức khỏe, thủy lợi, ủy ban, hóa đơn, lòa xòa");
  });
  it("kiểu cũ: hòa → hoà, khỏe → khoẻ, thúy → thuý", () => {
    assert.strictEqual(retone("hòa bình, sức khỏe, Thúy, ủy ban, tòa án", "old"), "hoà bình, sức khoẻ, Thuý, uỷ ban, toà án");
  });
  it("giữ nguyên: quý, quà, vần có âm cuối, vần ba nguyên âm, không dấu", () => {
    const keep = "quý, quà, hoàn thành, khoét, huýt sáo, ngoài, khuya, xoáy, huỳnh, hoa, tuyết, chuyển";
    assert.strictEqual(retone(keep, "old"), keep);
    assert.strictEqual(retone(keep, "new"), keep);
  });
  it("giữ chữ hoa / thường", () => {
    assert.strictEqual(retone("HOÀ BÌNH, Khoẻ, THUỶ", "new"), "HÒA BÌNH, Khỏe, THỦY");
    assert.strictEqual(retone("HÒA, KHỎE, THỦY", "old"), "HOÀ, KHOẺ, THUỶ");
  });
  it("hai chiều trả về như cũ; đã đúng kiểu thì không đổi", () => {
    const s = "Hoà Khánh, thuỷ sản, khoẻ mạnh";
    assert.strictEqual(retone(retone(s, "new"), "old"), s);
    assert.strictEqual(retone(s, "old"), s);
  });
});
