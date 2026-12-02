// Dựng một Quyết định của UBND tỉnh (nội dung giả định) trình bày LỘN XỘN để thử AI hoàn thiện lại bằng tiện ích chữ (2/12/2026).
// Lỗi cài sẵn: thứ tự đảo (Theo đề nghị sau "QUYẾT ĐỊNH:", Điều 3 trước Điều 2, Điều 2 lẫn vào Nơi nhận), một đoạn gõ mã TCVN3
// (.VnTime), chính tả ("xử dụng" trong đoạn TCVN3, "sản suất"), khoảng trắng / dấu câu thừa, ngoặc thẳng, chữ hoa thường sai,
// dòng ngày tháng sai mẫu, phông Calibri/Arial lẫn, khổ Letter lề 25,4 mm, phần đầu không có bảng hai cột.
// Chạy trên tài liệu thử (aidn-thu-*.docx): XÓA HẾT nội dung văn bản đang mở, tắt Track Changes khi dựng.
// Chạy: node kiem-thu/cdp.mjs eval 9229 kiem-thu/cdp-lib.js kiem-thu/cdp-bai/tien-ich-qd-dung.js
const DIEU2_TCVN3 =
  "§iÒu 2. Giao Së N«ng nghiÖp vµ M«i tr­êng chñ tr×, phèi hîp víi chÝnh quyÒn ®Þa ph­¬ng tæ chøc chi tr¶ tiÒn båi th­êng, hç trî cho c¸c hé gia ®×nh, c¸ nh©n theo ®óng quy ®Þnh; xö dông kinh phÝ ®óng môc ®Ých.";
const DOAN = [
  ["uỷ ban nhân dân  tỉnh phú thọ", { font: "Calibri", size: 11 }],
  ["Số:1234/QĐ-UBND", { font: "Calibri", size: 11 }],
  ["CỘNG HOÀ XÃ HỘI CHỦ NGHĨA VIỆT NAM", { font: "Arial", size: 12, bold: true }],
  ["Độc lập - Tự do - Hạnh phúc", { font: "Arial", size: 12 }],
  ["Phú thọ, 2/12/2026", { font: "Calibri", size: 11 }],
  ["quyết định", { font: "Calibri", size: 14, bold: true }],
  ['V/v phê duyệt phương án bồi thường , hỗ trợ khi Nhà nước thu hồi đất thực hiện dự án "Đường giao thông liên xã Tân Lập - Thượng Cửu"', { font: "Calibri", size: 11 }],
  ["UỶ BAN NHÂN DÂN TỈNH PHÚ THỌ", { font: "Calibri", size: 11 }],
  ["Căn cứ Luật Tổ chức chính quyền địa phương ;", { font: "Calibri", size: 11 }],
  ["Căn cứ Luật Đất đai;", { font: "Arial", size: 10 }],
  ["QUYẾT ĐỊNH :", { font: "Calibri", size: 11, bold: true }],
  ["Theo đề nghị của Giám đốc Sở Nông nghiệp và Môi trường tại Tờ trình số 456/TTr-SNNMT ngày 20/11/2026.", { font: "Calibri", size: 11 }],
  [
    'Điều 1. Phê duyệt phương án bồi thường,  hỗ trợ khi Nhà nước thu hồi đất thực hiện dự án "Đường giao thông liên xã Tân Lập - Thượng Cửu" với tổng kinh phí 1.250.500.000 đồng , trong đó bồi thường về đất 980.000.000 đồng; hỗ trợ ổn định đời sống và sản suất 270.500.000 đồng.',
    { font: "Times New Roman", size: 14 },
  ],
  [
    "Điều 3. Quyết định này có hiệu lực kể từ ngày ký. Chánh Văn phòng UBND tỉnh, Giám đốc các Sở: Tài chính, Nông nghiệp và Môi trường; Chủ tịch UBND xã Tân Lập, Chủ tịch UBND xã Thượng Cửu và các tổ chức, cá nhân có liên quan chịu trách nhiệm thi hành Quyết định này./.",
    { font: "Calibri", size: 11 },
  ],
  ["Nơi nhận:", { font: "Calibri", size: 11 }],
  ["- Như Điều 3;", { font: "Calibri", size: 11 }],
  [DIEU2_TCVN3, { font: ".VnTime", size: 13 }],
  ["- Chủ tịch, các PCT UBND tỉnh;", { font: "Calibri", size: 11 }],
  ["- Lưu: VT, KTN.", { font: "Calibri", size: 11 }],
  ["TM. UỶ BAN NHÂN DÂN", { font: "Calibri", size: 11, bold: true }],
  ["KT. CHỦ TỊCH", { font: "Calibri", size: 11 }],
  ["PHÓ CHỦ TỊCH", { font: "Calibri", size: 11 }],
  ["Nguyễn Văn Minh", { font: "Calibri", size: 11 }],
];
await toChat();
return await Word.run(async (ctx) => {
  const doc = ctx.document;
  doc.load("changeTrackingMode");
  await ctx.sync();
  doc.changeTrackingMode = "Off";
  const tc = doc.body.getTrackedChanges();
  tc.acceptAll();
  doc.body.clear();
  await ctx.sync();
  let last = null;
  for (const [text, f] of DOAN) {
    const p = last ? last.insertParagraph(text, "After") : doc.body.paragraphs.getFirst().insertParagraph(text, "Before");
    p.font.name = f.font;
    p.font.size = f.size;
    p.font.bold = !!f.bold;
    p.font.italic = false;
    p.alignment = "Left";
    p.firstLineIndent = 0;
    last = p;
  }
  await ctx.sync();
  doc.body.paragraphs.getLast().delete(); // đoạn rỗng còn lại của tài liệu mẫu
  await ctx.sync();
  const ps = doc.body.paragraphs;
  ps.load("items/text");
  await ctx.sync();
  return { doan: ps.items.length, dau: ps.items[0].text, cuoi: ps.items[ps.items.length - 1].text };
});
