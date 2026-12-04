/* global Excel */
/** Soát bảng dữ liệu Excel bằng mã, chỉ đọc (4/12/2026): số / ngày dạng chữ, chữ lẫn cột số, mã mất số 0, khoảng trắng và ký tự ẩn,
 *  dòng trùng, mã trùng, STT lệch, định dạng số lệch, số hiện bị làm tròn, tên viết khác nhau. Lõi thuần: src/core/tablecheck.ts.
 *  Dùng cho cả trang Tiện ích lẫn AI (Miễn phí: nhóm lam_sach_khoa). Không ghi gì vào sổ tính. */
import { ToolSpec } from "../core/agent/types";
import { checkTable, tableBrief } from "../core/tablecheck";
import { getRange } from "./excelCore";
import { lettersToCol, topLeft } from "./util";

export const EXCEL_CHECK_TOOL = "excel_check_table";
/** Ngưỡng ô một lần soát (cùng mức kiểm toán mô hình) */
const MAX_CHECK_CELLS = 60000;

export const EXCEL_CHECK_SPECS: ToolSpec[] = [
  {
    name: EXCEL_CHECK_TOOL,
    description:
      "Read-only data-entry check of a table: numbers/dates as text, text in number columns, IDs lost leading 0, stray spaces, duplicates, STT gaps, mixed formats, name variants.",
    parameters: {
      type: "object",
      properties: {
        address: { type: "string", description: "Default: used range." },
        sheet: { type: "string" },
        key_columns: { type: "array", items: { type: "string" }, description: "Unique-key column letters; default: by header (CCCD, MST, mã)." },
        has_headers: { type: "boolean" },
      },
    },
  },
];

const sheetRef = (name: string) => (/[^\p{L}\p{N}_]/u.test(name) ? `'${name.replace(/'/g, "''")}'` : name);

export async function executeExcelCheck(a: any): Promise<any> {
  return Excel.run(async (ctx) => {
    let ws: Excel.Worksheet;
    let range: Excel.Range;
    let note = "";
    if (a.address) {
      const g = getRange(ctx, String(a.address), a.sheet);
      ws = g.ws;
      range = g.range;
      range.load("rowCount,columnCount");
      await ctx.sync();
      if (range.rowCount * range.columnCount === 1) range = ws.getUsedRange(true);
    } else {
      ws = a.sheet ? ctx.workbook.worksheets.getItem(String(a.sheet)) : ctx.workbook.worksheets.getActiveWorksheet();
      const u = ws.getUsedRangeOrNullObject(true);
      u.load("address");
      await ctx.sync();
      if (u.isNullObject) return { ok: true, findings: [], brief: "Sheet trống", message: "Sheet trống, không có gì để soát." };
      range = u;
    }
    ws.load("name");
    range.load("address,rowCount,columnCount");
    await ctx.sync();
    if (range.rowCount * range.columnCount > MAX_CHECK_CELLS) {
      const cols = Math.min(range.columnCount, 200);
      const rows = Math.max(2, Math.floor(MAX_CHECK_CELLS / cols));
      range = range.getCell(0, 0).getResizedRange(Math.min(range.rowCount, rows) - 1, cols - 1);
      note = "Vùng rất lớn: chỉ soát phần đầu. Gọi lại với address cụ thể cho phần còn lại.";
    }
    range.load("address,values,formulas,numberFormat");
    await ctx.sync();
    const origin = topLeft(range.address);
    const keyCols = Array.isArray(a.key_columns)
      ? a.key_columns.map((x: any) => lettersToCol(String(x).replace(/[^A-Za-z]/g, "")) - origin.col).filter((c: number) => c >= 0)
      : undefined;
    const res = checkTable({
      values: range.values,
      formulas: range.formulas,
      formats: range.numberFormat,
      origin,
      hasHeaders: typeof a.has_headers === "boolean" ? a.has_headers : undefined,
      keyColumns: keyCols && keyCols.length ? keyCols : undefined,
    });
    const pref = (c: string) => `${sheetRef(ws.name)}!${c}`;
    const findings = res.issues.map((i) => ({ kind: i.kind, cell: pref(i.cell), count: i.count, ...(i.count > 1 ? { cells: i.cells.map(pref) } : {}), message: i.message }));
    const brief = tableBrief(res.counts);
    return {
      ok: true,
      address: range.address,
      header_row: res.headerRow >= 0 ? origin.row + res.headerRow + 1 : null,
      rows: res.rows,
      counts: res.counts,
      findings,
      brief,
      message: `Soát ${res.rows} dòng dữ liệu ở ${range.address}: ${brief}.`,
      ...(note ? { note } : {}),
      how_to_read: "Chỉ là điểm cần xem, sổ tính chưa đổi gì. Nêu cho người dùng theo từng loại; chỉ sửa khi được nhờ (công cụ sửa ghi trong từng điểm). Tên viết khác nhau: không tự gộp.",
    };
  });
}
