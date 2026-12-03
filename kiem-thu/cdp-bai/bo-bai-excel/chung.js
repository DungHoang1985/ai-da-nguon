// Bộ bài Excel cố định (3/12/2026): đo tư duy của model trên 4 việc khác nhau, mỗi bài chạy nhiều lần, chấm bằng mã.
// Ghép sau cdp-lib.js và trước tệp dung/cham của từng bài. Hàm chung: ngày hôm nay, đọc sheet, so số, tạo tiêu chí.
const HOM_NAY = (() => {
  const d = new Date();
  return new Date(d.getFullYear(), d.getMonth(), d.getDate());
})();
/** Số ngày kiểu Excel (1900) của một Date ở 0 giờ địa phương */
const serial = (d) => Math.round((Date.UTC(d.getFullYear(), d.getMonth(), d.getDate()) - Date.UTC(1899, 11, 30)) / 86400000);
const ddmmyyyy = (d) => `${String(d.getDate()).padStart(2, "0")}/${String(d.getMonth() + 1).padStart(2, "0")}/${d.getFullYear()}`;
const congNgay = (d, n) => new Date(d.getFullYear(), d.getMonth(), d.getDate() + n);
const gan = (a, b, tol = 0.5) => typeof a === "number" && Math.abs(a - b) <= tol;
const tieuChi = (ten, dat, chiTiet = "") => ({ ten, dat: !!dat, chiTiet: String(chiTiet).slice(0, 300) });
/** Đọc toàn bộ vùng đã dùng của sheet (không có thì null) */
async function docSheet(ctx, ten) {
  const ws = ctx.workbook.worksheets.getItemOrNullObject(ten);
  await ctx.sync();
  if (ws.isNullObject) return null;
  const u = ws.getUsedRangeOrNullObject();
  u.load("address,values,formulas,text,valueTypes,rowIndex,columnIndex,rowCount,columnCount");
  await ctx.sync();
  if (u.isNullObject) return { ws, values: [], formulas: [], text: [], row0: 0, col0: 0 };
  return { ws, values: u.values, formulas: u.formulas, text: u.text, valueTypes: u.valueTypes, row0: u.rowIndex, col0: u.columnIndex, address: u.address };
}
/** Tìm sheet theo tên khớp biểu thức (không phân biệt hoa thường, bỏ dấu cách) */
async function timSheet(ctx, re) {
  const ws = ctx.workbook.worksheets;
  ws.load("items/name");
  await ctx.sync();
  return ws.items.map((w) => w.name).find((n) => re.test(n.replace(/\s+/g, "")));
}
const coLoi = (values) => values.flat().some((v) => typeof v === "string" && /^#(N\/A|VALUE!|REF!|DIV\/0!|NAME\?|NUM!|NULL!|SPILL!|CALC!)/.test(v));
const laCongThuc = (f) => typeof f === "string" && f.startsWith("=");
/** Số lần gọi AI, token, model của lượt vừa chạy (đọc từ khung chat) */
function soLieuLuot() {
  const t = document.body.innerText;
  const m = [...t.matchAll(/(\d+) lần gọi AI · Token: vào ([\d.]+)/g)].pop();
  const mod = [...t.matchAll(/(🆓|💳)[^\n]*/g)].pop();
  return { lanGoi: m ? +m[1] : null, tokenVao: m ? +m[2].replace(/\./g, "") : null, model: mod ? mod[0] : "" };
}
