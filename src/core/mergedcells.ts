/** Ô trộn (merge) của Excel — phần thuần, không phụ thuộc Office (5/12/2026, kiểm định văn phòng Q5).
 *  Đo trong Excel thật 5/12/2026: `getMergedAreasOrNullObject()` trả đúng số vùng trộn (`areaCount`) nhưng `areas.items[i].address`
 *  chỉ ra ô trên-trái ("'Sheet'!A1" cho vùng A1:D1). Vì vậy độ rộng mỗi vùng lấy theo thứ tự: địa chỉ của chính vùng (nếu là vùng) →
 *  `rowCount` / `columnCount` của vùng → phần tương ứng trong địa chỉ của cả RangeAreas → dò từng ô quanh ô trên-trái (`extentFrom`).
 *  Hàm ở đây gom các nguồn đó và phân loại vùng trộn cho phép soát bảng và lệnh bỏ trộn. */

/** Một vùng trộn: hàng, cột trên-trái (0-based, tuyệt đối trên sheet), số hàng, số cột */
export interface MergeArea {
  row: number;
  col: number;
  rows: number;
  cols: number;
}

const colNum = (letters: string): number => {
  let n = 0;
  for (const ch of letters.toUpperCase()) n = n * 26 + (ch.charCodeAt(0) - 64);
  return n - 1;
};

const colName = (c: number): string => {
  let s = "";
  let n = c + 1;
  while (n > 0) {
    const m = (n - 1) % 26;
    s = String.fromCharCode(65 + m) + s;
    n = Math.floor((n - 1) / 26);
  }
  return s;
};

/** "'Sheet 1'!$A$1:$D$3", "A1", "Sheet!B2:C2" → vùng; không đọc được thì null (cả cột "A:A", cả hàng "1:2" cũng null) */
export function parseArea(address: string): MergeArea | null {
  const s = String(address ?? "").replace(/^.*!/, "").replace(/\$/g, "").trim();
  const m = /^([A-Za-z]{1,3})(\d+)(?::([A-Za-z]{1,3})(\d+))?$/.exec(s);
  if (!m) return null;
  const c1 = colNum(m[1]);
  const r1 = Number(m[2]) - 1;
  const c2 = m[3] ? colNum(m[3]) : c1;
  const r2 = m[4] ? Number(m[4]) - 1 : r1;
  return { row: Math.min(r1, r2), col: Math.min(c1, c2), rows: Math.abs(r2 - r1) + 1, cols: Math.abs(c2 - c1) + 1 };
}

/** Địa chỉ A1 của vùng (không kèm sheet): "A1:D1" */
export function areaAddress(a: MergeArea): string {
  const tl = `${colName(a.col)}${a.row + 1}`;
  return a.rows * a.cols === 1 ? tl : `${tl}:${colName(a.col + a.cols - 1)}${a.row + a.rows}`;
}

export interface MergeItem {
  address?: string;
  rowCount?: number;
  columnCount?: number;
}

/** Gom độ rộng các vùng trộn từ những gì Office.js trả. `whole` = địa chỉ của cả RangeAreas ("A1:D1,A3:A5"), nếu đọc được.
 *  Vùng nào mọi nguồn đều chỉ ra 1 ô (vùng trộn thật luôn ≥ 2 ô) thì vào `unsure` để dò thêm bằng `extentFrom`. */
export function mergeAreasFrom(items: MergeItem[], whole?: string): { areas: MergeArea[]; unsure: MergeArea[] } {
  const parts = String(whole ?? "")
    .split(",")
    .map((p) => parseArea(p))
    .filter((p): p is MergeArea => !!p);
  const areas: MergeArea[] = [];
  const unsure: MergeArea[] = [];
  for (const it of items || []) {
    const a = parseArea(String(it?.address ?? ""));
    if (!a) continue;
    let best: MergeArea = a;
    if (best.rows * best.cols < 2 && Number(it.rowCount) >= 1 && Number(it.columnCount) >= 1 && Number(it.rowCount) * Number(it.columnCount) >= 2)
      best = { row: a.row, col: a.col, rows: Number(it.rowCount), cols: Number(it.columnCount) };
    if (best.rows * best.cols < 2) {
      const p = parts.find((x) => x.row === a.row && x.col === a.col && x.rows * x.cols >= 2);
      if (p) best = p;
    }
    if (best.rows * best.cols < 2) unsure.push(best);
    else areas.push(best);
  }
  return { areas, unsure };
}

/** Dò độ rộng một vùng trộn: `right[k]` / `down[k]` = ô trên-trái của vùng trộn chứa ô cách ô gốc k ô về bên phải / xuống dưới
 *  (k = 0 là chính ô gốc; null = ô không thuộc vùng trộn nào). Đếm các ô liền nhau cùng ô trên-trái `key`. */
export function extentFrom(key: { row: number; col: number }, right: (MergeArea | null)[], down: (MergeArea | null)[]): MergeArea {
  const same = (x: MergeArea | null) => !!x && x.row === key.row && x.col === key.col;
  let cols = 0;
  while (cols < right.length && same(right[cols])) cols++;
  let rows = 0;
  while (rows < down.length && same(down[rows])) rows++;
  return { row: key.row, col: key.col, rows: Math.max(1, rows), cols: Math.max(1, cols) };
}

/** excel_format_range: lệnh có định dạng nào khác ngoài center_across không (address, sheet, more không tính).
 *  Chỉ bỏ trộn thì Hoàn tác chụp riêng từng vùng trộn; kèm định dạng khác thì chụp cả vùng (vùng > 10.000 ô phải hỏi). */
export function formatsBesides(a: any): boolean {
  return Object.keys(a || {}).some((k) => !["address", "sheet", "center_across", "more"].includes(k) && a[k] !== undefined && a[k] !== null);
}

/** Vùng trộn ngang gọn trong MỘT hàng (≥ 2 cột) */
export const isOneRowMerge = (a: MergeArea) => a.rows === 1 && a.cols >= 2;

/** Kế hoạch bỏ trộn + "Căn giữa qua vùng chọn" trong vùng `bounds`: chỉ vùng trộn ngang một hàng nằm trọn trong vùng;
 *  vùng trộn dọc / khối (≥ 2 hàng) thì TỪ CHỐI (bỏ trộn rồi chép giá trị xuống làm SUM cộng trùng); vùng trộn vượt ra ngoài thì bỏ qua. */
export function planCenterAcross(areas: MergeArea[], bounds: MergeArea): { fix: MergeArea[]; vertical: MergeArea[]; outside: MergeArea[] } {
  const inside = (a: MergeArea) => a.row >= bounds.row && a.col >= bounds.col && a.row + a.rows <= bounds.row + bounds.rows && a.col + a.cols <= bounds.col + bounds.cols;
  const fix: MergeArea[] = [];
  const vertical: MergeArea[] = [];
  const outside: MergeArea[] = [];
  for (const a of areas) {
    if (a.rows >= 2) vertical.push(a);
    else if (!isOneRowMerge(a)) continue;
    else if (!inside(a)) outside.push(a);
    else fix.push(a);
  }
  return { fix, vertical, outside };
}
