/* global Excel, Office */
/** Đọc vùng trộn (merge) của một vùng Excel (5/12/2026, kiểm định văn phòng Q5). Lõi thuần: src/core/mergedcells.ts.
 *  Đo trong Excel thật 5/12/2026 (kiem-thu/cdp-bai/tham-do-o-tron-excel.js): `getMergedAreasOrNullObject()` (ExcelApi 1.13) — từng
 *  vùng trong `areas.items` có `rowIndex`, `columnIndex`, `rowCount`, `columnCount` đúng (cả vùng 50 cột); `address` chỉ ra ô đầu;
 *  dò từng ô bên trong vùng trộn trả null nên không dò. */
import { MergeArea, mergeAreasFromItems } from "../core/mergedcells";

/** Excel trả lỗi khi vùng có trên 512 vùng trộn */
const MAX_AREAS = 512;

/** areas = vùng trộn đọc được độ rộng; vùng không đọc được chỉ nêu trong note (không tự bỏ trộn — phản biện N9) */
export async function readMergedAreas(ctx: Excel.RequestContext, range: Excel.Range): Promise<{ areas: MergeArea[]; note?: string }> {
  if (!Office.context.requirements.isSetSupported("ExcelApi", "1.13")) return { areas: [], note: "Excel này chưa đọc được ô trộn (cần ExcelApi 1.13)." };
  const m = range.getMergedAreasOrNullObject();
  m.load("areaCount");
  await ctx.sync();
  if (m.isNullObject) return { areas: [] };
  if (m.areaCount > MAX_AREAS) return { areas: [], note: `Có trên ${MAX_AREAS} vùng trộn, Excel không trả danh sách: soát vùng nhỏ hơn.` };
  m.areas.load("items/address,items/rowIndex,items/columnIndex,items/rowCount,items/columnCount");
  await ctx.sync();
  const got = mergeAreasFromItems(m.areas.items.map((r) => ({ address: r.address, rowIndex: r.rowIndex, columnIndex: r.columnIndex, rowCount: r.rowCount, columnCount: r.columnCount })));
  if (!got.unknown.length) return { areas: got.areas };
  const at = got.unknown.slice(0, 5).join(", ") + (got.unknown.length > 5 ? `, và ${got.unknown.length - 5} vùng khác` : "");
  return { areas: got.areas, note: `Không xác định được độ rộng ${got.unknown.length} vùng trộn (ô đầu ${at}): không tự bỏ trộn các vùng này, xem tay.` };
}
