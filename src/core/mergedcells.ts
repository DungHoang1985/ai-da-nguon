/** Ô trộn (merge) của Excel — phần thuần, không phụ thuộc Office (5/12/2026, kiểm định văn phòng Q5).
 *  Đo trong Excel thật 5/12/2026 (tham-do-o-tron-excel.js): `getMergedAreasOrNullObject().areas.items[i]` trả ĐÚNG `rowIndex`,
 *  `columnIndex`, `rowCount`, `columnCount`, `cellCount` của từng vùng trộn (cả vùng 50 cột); chỉ `address` là ra ô trên-trái.
 *  Dò từng ô không dùng được: ô bên trong vùng trộn (không phải ô đầu) trả null. Độ rộng vì vậy lấy thẳng từ chỉ số của từng vùng
 *  (`mergeAreasFromItems`); vùng đọc không ra số (≥ 2 ô) thì chỉ nêu, không tự bỏ trộn. */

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
  rowIndex?: number;
  columnIndex?: number;
  rowCount?: number;
  columnCount?: number;
  /** Chỉ để nêu vùng không đọc được (Office.js trả ô trên-trái) */
  address?: string;
}

/** Vùng trộn từ chỉ số của từng vùng (`areas.items`). Vùng thiếu số hoặc ra dưới 2 ô (vùng trộn thật luôn ≥ 2 ô) → `unknown`
 *  (nêu trong ghi chú, không tự bỏ trộn — phản biện Gemini N9). */
export function mergeAreasFromItems(items: MergeItem[]): { areas: MergeArea[]; unknown: string[] } {
  const areas: MergeArea[] = [];
  const unknown: string[] = [];
  const ok = (n: any, min: number) => typeof n === "number" && Number.isInteger(n) && n >= min;
  for (const it of items || []) {
    if (ok(it?.rowIndex, 0) && ok(it?.columnIndex, 0) && ok(it?.rowCount, 1) && ok(it?.columnCount, 1) && it.rowCount! * it.columnCount! >= 2)
      areas.push({ row: it.rowIndex!, col: it.columnIndex!, rows: it.rowCount!, cols: it.columnCount! });
    else unknown.push(String(it?.address ?? "?").replace(/^.*!/, "").replace(/\$/g, "") || "?");
  }
  return { areas, unknown };
}

/** Sau khi bỏ trộn (phản biện Gemini V6): chỉ vùng vốn căn giữa ("Merge & Center" đặt Center) mới đặt "Căn giữa qua vùng chọn" —
 *  hình thức như cũ. Căn trái / phải / General / khác thì chỉ bỏ trộn, giữ căn lề. General KHÔNG tính là căn giữa: chữ General
 *  căn trái cả trong ô trộn lẫn ô thường, đặt Căn giữa qua vùng chọn sẽ làm đổi hình thức. */
export function alignAfterUnmerge(align: any): "CenterAcrossSelection" | null {
  return align === "Center" ? "CenterAcrossSelection" : null;
}

/** Số ô phải chụp để Hoàn tác bỏ trộn vượt ngưỡng (`max` = MAX_UNDO_CELLS) */
export function centerAcrossTooBig(fix: MergeArea[], max: number): boolean {
  return fix.reduce((n, m) => n + m.rows * m.cols, 0) > max;
}

/** Câu kết quả bỏ trộn: nói đúng vùng nào giữ được hình thức, vùng nào chỉ bỏ trộn */
export function centerAcrossMessage(done: { area: MergeArea; align: any; center: boolean }[]): string {
  const list = (xs: { area: MergeArea }[]) => xs.slice(0, 5).map((x) => areaAddress(x.area)).join(", ") + (xs.length > 5 ? ", …" : "");
  const c = done.filter((x) => x.center);
  const k = done.filter((x) => !x.center);
  const parts: string[] = [];
  if (c.length) parts.push(`${c.length} vùng căn giữa → Căn giữa qua vùng chọn (${list(c)}), hình thức như cũ`);
  if (k.length) {
    const right = k.some((x) => x.align === "Right");
    parts.push(`${k.length} vùng căn ${right ? "trái / phải" : "trái"} chỉ bỏ trộn, giữ căn lề (${list(k)})${right ? " — chữ căn phải dời về mép ô đầu" : ""}`);
  }
  return `bỏ trộn ${done.length} vùng: ${parts.join("; ")}`;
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
