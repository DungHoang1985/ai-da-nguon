/** Dòng tổng đặt lệch cột (Chạy thật bộ bài Excel 3/12/2026, bài ghép bảng: 4/5 lượt model ghi dòng tổng ["TỔNG", "=SUM(E2:E7)",
 *  "=SUM(F2:F7)"] bắt đầu ở cột E → tổng cột E nằm ở cột F, dưới tiêu đề khác). Phép kiểm chung: công thức cộng dọc MỘT cột nằm
 *  ngay dưới cột khác thì báo để model sửa. Không phụ thuộc bài nào. */

const colNum = (s: string) => s.toUpperCase().split("").reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0);
const colName = (n: number) => {
  let s = "";
  for (; n > 0; n = Math.floor((n - 1) / 26)) s = String.fromCharCode(65 + ((n - 1) % 26)) + s;
  return s;
};
// =SUM(E2:E7), =SUBTOTAL(109,E2:E7), =AVERAGE(...), =COUNT(...), =MAX/MIN(...)
const AGG_RE = /^=\s*(?:SUM|AVERAGE|COUNT|COUNTA|MAX|MIN|SUBTOTAL\s*\(\s*\d+\s*,)\s*\(?\s*\$?([A-Z]{1,3})\$?(\d+)\s*:\s*\$?([A-Z]{1,3})\$?(\d+)\s*\)\s*$/i;

/** cells: công thức/giá trị vừa ghi; row0, col0: chỉ số (0) của ô trên trái. Trả các câu báo cho ô lệch cột. */
export function misalignedTotals(cells: unknown[][], row0: number, col0: number): string[] {
  const out: string[] = [];
  cells.forEach((row, i) =>
    row.forEach((v, j) => {
      if (typeof v !== "string") return;
      const m = v.match(AGG_RE);
      if (!m) return;
      const c1 = colNum(m[1]);
      const c2 = colNum(m[3]);
      const r2 = +m[4];
      if (c1 !== c2) return; // vùng nhiều cột: không phải tổng dọc một cột
      const here = col0 + j + 1;
      const hereRow = row0 + i + 1;
      // Tổng dọc: vùng kết thúc ngay phía trên (cách tối đa 2 hàng) nhưng ở cột khác
      if (c1 !== here && r2 < hereRow && hereRow - r2 <= 3) out.push(`${colName(here)}${hereRow} ${v} cộng cột ${m[1].toUpperCase()} nhưng nằm ở cột ${colName(here)}`);
    })
  );
  return out;
}
