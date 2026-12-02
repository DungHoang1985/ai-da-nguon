// Đọc trạng thái Quyết định thử (bản hiện tại, không lẫn chữ đã xóa): chữ, phông, cỡ, căn lề từng đoạn; khổ giấy, lề; số bảng;
// số sửa đổi chờ duyệt; dấu hiệu lỗi còn sót. Dùng trước và sau khi giao AI (tien-ich-qd-dung.js).
// Chạy: node kiem-thu/cdp.mjs eval 9229 kiem-thu/cdp-lib.js kiem-thu/cdp-bai/tien-ich-qd-doc.js
return await Word.run(async (ctx) => {
  const body = ctx.document.body;
  const ps = body.paragraphs;
  ps.load("items/alignment,items/tableNestingLevel,items/style");
  const tc = body.getTrackedChanges();
  tc.load("items");
  const tables = body.tables;
  tables.load("items");
  const sec = ctx.document.sections.getFirst();
  sec.load("pageSetup/paperSize,pageSetup/pageWidth,pageSetup/pageHeight,pageSetup/topMargin,pageSetup/bottomMargin,pageSetup/leftMargin,pageSetup/rightMargin");
  await ctx.sync();
  const txt = ps.items.map((p) => p.getText());
  ps.items.forEach((p) => p.font.load("name,size,bold"));
  await ctx.sync();
  const mm = (pt) => Math.round((pt / 72) * 25.4 * 10) / 10;
  const doan = ps.items.map((p, i) => {
    const t = String(txt[i].value || "").replace(/[\r\u0007]+$/, "");
    return `${p.tableNestingLevel ? "[bảng] " : ""}${t.slice(0, 90)} ‹${p.font.name || "lẫn"} ${p.font.size || "lẫn"}${p.font.bold ? " đậm" : ""} ${p.alignment}›`;
  });
  const all = txt.map((x) => x.value).join("\n");
  const pg = sec.pageSetup;
  return {
    trang: { kho: `${mm(pg.pageWidth)}×${mm(pg.pageHeight)} mm`, le: `trên ${mm(pg.topMargin)} dưới ${mm(pg.bottomMargin)} trái ${mm(pg.leftMargin)} phải ${mm(pg.rightMargin)}` },
    bang: tables.items.length,
    suaDoiChoDuyet: tc.items.length,
    phong: [...new Set(ps.items.map((p) => p.font.name || "lẫn"))],
    conSot: {
      tcvn3: /§iÒu|N«ng|xö dông|tr­êng/.test(all),
      haiDauCach: /\S {2,}\S/.test(all),
      cachTruocDauCau: / [,;:.](\s|$)/.test(all),
      ngoacThang: /"/.test(all),
      xuDung: /xử dụng/.test(all),
      sanSuat: /sản suất/.test(all),
      bangChu: /bằng chữ/i.test(all),
      thuTuDieu: (all.match(/Điều \d\./g) || []).join(" "),
      theoDeNghiTruocQD: all.indexOf("Theo đề nghị") >= 0 && all.indexOf("Theo đề nghị") < all.search(/QUYẾT ĐỊNH\s*:/),
    },
    doan,
  };
});
