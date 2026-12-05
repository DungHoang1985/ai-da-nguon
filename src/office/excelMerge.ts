/* global Excel, Office */
/** Đọc vùng trộn (merge) của một vùng Excel (5/12/2026, kiểm định văn phòng Q5). Lõi thuần: src/core/mergedcells.ts.
 *  Đo trong Excel thật 5/12/2026: `getMergedAreasOrNullObject()` (ExcelApi 1.13) đếm đúng số vùng trộn nhưng địa chỉ từng vùng chỉ ra
 *  ô trên-trái. Độ rộng lấy theo thứ tự (CHƯA đo trong Office, tổ trưởng kiểm sau): `rowCount` / `columnCount` của từng vùng →
 *  địa chỉ cả RangeAreas → dò từng ô bên phải / phía dưới ô trên-trái bằng `getMergedAreasOrNullObject()` của từng ô. */
import { extentFrom, MergeArea, mergeAreasFrom, parseArea } from "../core/mergedcells";

/** Excel trả lỗi khi vùng có trên 512 vùng trộn */
const MAX_AREAS = 512;
/** Dò tối đa bấy nhiêu vùng, mỗi vùng tối đa bấy nhiêu ô mỗi chiều */
const PROBE_AREAS = 60;
const PROBE_SPAN = 40;

export async function readMergedAreas(ctx: Excel.RequestContext, range: Excel.Range): Promise<{ areas: MergeArea[]; note?: string }> {
  if (!Office.context.requirements.isSetSupported("ExcelApi", "1.13")) return { areas: [], note: "Excel này chưa đọc được ô trộn (cần ExcelApi 1.13)." };
  const m = range.getMergedAreasOrNullObject();
  m.load("address,areaCount");
  await ctx.sync();
  if (m.isNullObject) return { areas: [] };
  if (m.areaCount > MAX_AREAS) return { areas: [], note: `Có trên ${MAX_AREAS} vùng trộn, Excel không trả danh sách: soát vùng nhỏ hơn.` };
  m.areas.load("items/address,items/rowCount,items/columnCount");
  await ctx.sync();
  const got = mergeAreasFrom(
    m.areas.items.map((r) => ({ address: r.address, rowCount: r.rowCount, columnCount: r.columnCount })),
    m.address
  );
  if (!got.unsure.length) return { areas: got.areas };
  // Dò: ô cách ô trên-trái k ô (phải / xuống) thuộc vùng trộn nào — Office.js trả ô trên-trái của vùng đó
  const ws = range.worksheet;
  const probe = got.unsure.slice(0, PROBE_AREAS).map((a) => {
    const right = Array.from({ length: Math.min(PROBE_SPAN, 16384 - a.col) }, (_, k) => ws.getRangeByIndexes(a.row, a.col + k, 1, 1).getMergedAreasOrNullObject());
    const down = Array.from({ length: Math.min(PROBE_SPAN, 1048576 - a.row) }, (_, k) => ws.getRangeByIndexes(a.row + k, a.col, 1, 1).getMergedAreasOrNullObject());
    [...right, ...down].forEach((x) => x.load("address"));
    return { a, right, down };
  });
  await ctx.sync();
  const owner = (x: Excel.RangeAreas) => (x.isNullObject ? null : parseArea(String(x.address).split(",")[0]));
  const areas = [...got.areas];
  for (const p of probe) {
    const e = extentFrom(p.a, p.right.map(owner), p.down.map(owner));
    if (e.rows * e.cols >= 2) areas.push(e);
  }
  const left = got.unsure.length - PROBE_AREAS;
  return { areas, ...(left > 0 ? { note: `Còn ${left} vùng trộn chưa đọc được độ rộng.` } : {}) };
}
