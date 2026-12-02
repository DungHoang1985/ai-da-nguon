// Đọc trạng thái bảng thử DS_BT (tien-ich-ds-dung.js): giá trị, chữ hiển thị, công thức, kiểu ô, phông cột họ tên; trang in;
// các dấu hiệu lỗi còn sót. Dùng trước và sau khi giao AI.
// Chạy: node kiem-thu/cdp.mjs eval 9229 kiem-thu/cdp-lib.js kiem-thu/cdp-bai/tien-ich-ds-doc.js
return await Excel.run(async (ctx) => {
  const ws = ctx.workbook.worksheets.getItem("DS_BT");
  const used = ws.getUsedRange();
  used.load("address,values,text,formulas,valueTypes,numberFormat,rowCount,columnCount");
  let pl = null;
  try {
    ws.pageLayout.load("paperSize,orientation");
    pl = ws.pageLayout;
  } catch {}
  await ctx.sync();
  const fonts = [];
  for (let r = 0; r < used.rowCount; r++) {
    const c = used.getCell(r, 1).format.font;
    c.load("name");
    fonts.push(c);
  }
  await ctx.sync();
  const rows = used.text.map((row, r) => row.map((t, c) => (used.formulas[r][c] && String(used.formulas[r][c]).startsWith("=") ? `${t} {${used.formulas[r][c]}}` : t)).join(" | ") + ` ‹${fonts[r].name} · ${used.valueTypes[r].join(",")}›`);
  const all = used.text.flat().join("\n");
  const names = used.values.map((r) => String(r[1] ?? "")).filter((s) => s && !/Họ và tên|Tổng cộng|danh sách/i.test(s));
  const sumCell = used.formulas.flat().find((f) => /^=SUM\(/i.test(String(f)));
  return {
    vung: used.address,
    trangIn: pl ? { kho: pl.paperSize, huong: pl.orientation } : "không đọc được",
    conSot: {
      tcvn3: /Lª|V¨n|§|x· |T©n/.test(all),
      haiDauCach: / {2,}/.test(names.join("|")),
      tenKhongHoaDau: names.filter((n) => n.split(/\s+/).some((w) => w && w[0] !== w[0].toLocaleUpperCase("vi-VN") || w.slice(1) !== w.slice(1).toLocaleLowerCase("vi-VN"))),
      soDongTranBinh: names.filter((n) => /trần thị bình/i.test(n)).length,
      cccdMatSo0: used.text.flat().filter((t) => /^\d{11}$/.test(String(t))).length,
      congThucTong: sumCell || "MẤT",
    },
    rows,
  };
});
