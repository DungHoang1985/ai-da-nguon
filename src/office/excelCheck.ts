/* global Excel */
/** Soát bảng dữ liệu Excel bằng mã, chỉ đọc (4/12/2026): số / ngày dạng chữ, chữ lẫn cột số, mã mất số 0, khoảng trắng và ký tự ẩn,
 *  dòng trùng, mã trùng, STT lệch, định dạng số lệch, số hiện bị làm tròn, tên viết khác nhau. Lõi thuần: src/core/tablecheck.ts.
 *  Dùng cho cả trang Tiện ích lẫn AI (Miễn phí: nhóm lam_sach_khoa). Không ghi gì vào sổ tính. */
import { ToolSpec } from "../core/agent/types";
import { DisplayCell, checkTable, frozenRowsOf, tableBrief, tableFindingsOut } from "../core/tablecheck";
import { compareBrief, compareRanges } from "../core/rangecompare";
import { getRange } from "./excelCore";
import { readMergedAreas } from "./excelMerge";
import { MergeArea } from "../core/mergedcells";
import { colToLetters, lettersToCol, splitAddress, topLeft } from "./util";

export const EXCEL_CHECK_TOOL = "excel_check_table";
export const EXCEL_COMPARE_TOOL = "excel_compare_ranges";
export const EXCEL_CHECK_NAMES = new Set([EXCEL_CHECK_TOOL, EXCEL_COMPARE_TOOL]);
/** Ngưỡng ô một lần soát (cùng mức kiểm toán mô hình) */
const MAX_CHECK_CELLS = 60000;
/** Ngưỡng ô đọc thêm chữ hiển thị và định dạng để tìm chữ bị cắt (getCellProperties nặng) */
const MAX_DISPLAY_CELLS = 20000;

export const EXCEL_CHECK_SPECS: ToolSpec[] = [
  {
    name: EXCEL_CHECK_TOOL,
    description:
      "Read-only data-entry check of a table: numbers/dates as text, text in number columns, IDs lost leading 0, stray spaces, duplicates, STT gaps, mixed formats, name variants, merged cells.",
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
  {
    name: EXCEL_COMPARE_TOOL,
    description:
      "Read-only reconcile of two tables by key: missing/repeated/blank keys, keys differing by space/type/leading 0 (lookups fail), cell diffs.",
    parameters: {
      type: "object",
      properties: {
        address: { type: "string", description: "Range or sheet name." },
        address_b: { type: "string" },
        key_column: { type: "string", description: "Letter or A+B; default by header." },
        key_column_b: { type: "string" },
        has_headers: { type: "boolean" },
      },
      required: ["address", "address_b"],
    },
  },
];

/** Tên sheet cần nháy đơn: có ký tự lạ, bắt đầu bằng chữ số ("2024") hoặc trông như địa chỉ ô ("AB12") — phản biện #14 */
const sheetRef = (name: string) => (/[^\p{L}\p{N}_]/u.test(name) || /^\d/.test(name) || /^[A-Za-z]{1,3}\d+$/.test(name) || /^[RrCc]\d*$/.test(name) ? `'${name.replace(/'/g, "''")}'` : name);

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
      if (range.rowCount * range.columnCount === 1) {
        const u = ws.getUsedRangeOrNullObject(true);
        u.load("address");
        await ctx.sync();
        if (u.isNullObject) return { ok: true, findings: [], brief: "Sheet trống", message: "Sheet trống, không có gì để soát." };
        range = u;
      }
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
      note = `Vùng rất lớn: chỉ soát ${Math.min(range.rowCount, rows)} hàng đầu${range.columnCount > cols ? `, ${cols} cột đầu` : ""}. Gọi lại với address cụ thể cho phần còn lại.`;
    }
    range.load("address,values,formulas,numberFormat");
    await ctx.sync();
    const origin = topLeft(range.address);
    // Cột so trùng: chỉ nhận chữ cái cột ("C", "AB"); sai hoặc nằm ngoài vùng thì báo, không im lặng bỏ (phản biện #14)
    const width = (range.values[0] || []).length;
    const badKeys: string[] = [];
    const keyCols = Array.isArray(a.key_columns)
      ? a.key_columns
          .map((x: any) => {
            const t = String(x).trim();
            const c = /^[A-Za-z]{1,3}$/.test(t) ? lettersToCol(t) - origin.col : -1;
            if (c < 0 || c >= width) badKeys.push(t);
            return c;
          })
          .filter((c: number) => c >= 0 && c < width)
      : undefined;
    if (badKeys.length) note = `${note ? note + " " : ""}Bỏ qua key_columns không hợp lệ hoặc ngoài vùng: ${badKeys.join(", ")} (ghi chữ cái cột, ví dụ "C").`;
    // Ô trộn (5/12/2026): lỗi đọc không làm hỏng phần soát còn lại
    let merges: MergeArea[] = [];
    try {
      const mg = await readMergedAreas(ctx, range);
      merges = mg.areas;
      if (mg.note) note = `${note ? note + " " : ""}${mg.note}`;
    } catch {
      note = `${note ? note + " " : ""}Không đọc được ô trộn của vùng này.`;
    }
    // Cố định dòng tiêu đề và chữ bị cắt (5/12/2026, nhóm 2 — chỉ báo); lỗi đọc không làm hỏng phần soát còn lại
    let frozenRows: number | undefined;
    try {
      const loc = ws.freezePanes.getLocationOrNullObject();
      loc.load("address");
      await ctx.sync();
      frozenRows = frozenRowsOf(loc.isNullObject ? null : loc.address);
    } catch {
      frozenRows = undefined;
    }
    let display: { text: string[][]; widths: number[]; cells: DisplayCell[][] } | undefined;
    const nCells = range.values.length * width;
    if (nCells <= MAX_DISPLAY_CELLS) {
      try {
        range.load("text");
        // textOrientation: CellPropertiesFormat, ExcelApi 1.9 (cùng mức getCellProperties); -90..90, 180 = chữ dọc
        const props = range.getCellProperties({ format: { wrapText: true, shrinkToFit: true, horizontalAlignment: true, textOrientation: true, font: { size: true } } });
        // Kiểm toán nhóm 2, 6/12/2026: độ rộng cột nạp cùng lượt đồng bộ (bản cũ chờ columnIndex rồi mới nạp, tốn thêm một lượt)
        const cols = Array.from({ length: width }, (_, j) => {
          const c = range.getColumn(j).getEntireColumn();
          c.load("format/columnWidth");
          return c;
        });
        await ctx.sync();
        display = {
          text: range.text,
          widths: cols.map((c) => c.format.columnWidth),
          cells: props.value.map((row) =>
            row.map((p) => {
              const f: any = p.format || {};
              return { wrap: !!f.wrapText, shrink: !!f.shrinkToFit, size: f.font?.size, align: f.horizontalAlignment, ...(typeof f.textOrientation === "number" ? { orientation: f.textOrientation } : {}) };
            })
          ),
        };
      } catch {
        note = `${note ? note + " " : ""}Không đọc được định dạng hiển thị: bỏ qua phép tìm chữ bị cắt.`;
      }
    } else note = `${note ? note + " " : ""}Vùng hơn ${MAX_DISPLAY_CELLS} ô: bỏ qua phép tìm chữ bị cắt.`;
    const res = checkTable({
      values: range.values,
      formulas: range.formulas,
      formats: range.numberFormat,
      origin,
      hasHeaders: typeof a.has_headers === "boolean" ? a.has_headers : undefined,
      keyColumns: keyCols && keyCols.length ? keyCols : undefined,
      merges,
      frozenRows,
      display,
    });
    const pref = (c: string) => `${sheetRef(ws.name)}!${c}`;
    // Kiểm toán nhóm 2, 6/12/2026: ánh xạ qua hàm thuần để giữ mã XB (bản cũ tự ánh xạ ở đây, bỏ mất code)
    const findings = tableFindingsOut(res.issues, pref);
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
      how_to_read: "Chỉ là điểm cần xem, sổ tính chưa đổi gì. Nêu cho người dùng theo từng loại; chỉ sửa khi được nhờ (công cụ sửa ghi trong từng điểm). Tên viết khác nhau: không tự gộp. Ô trộn trong thân bảng: chỉ báo; merged_header sửa bằng excel_format_range center_across khi được nhờ. clipped_text, not_frozen: ước lượng, chỉ báo.",
    };
  });
}

/** Ngưỡng ô mỗi bảng khi đối chiếu (đọc cả giá trị lẫn chữ hiển thị) */
const MAX_COMPARE_CELLS = 100000;

/** Vùng của một bảng để đối chiếu: "HD!A1:C20", "A1:C20" (sheet `sheet` hoặc sheet đang mở), tên sheet ("ThanhToan", cả "TT2024"
 *  dù trông như địa chỉ ô — phản biện #15) hay một ô = vùng đã dùng của sheet. Vùng nêu rõ được cắt theo vùng đã dùng (A:Z, A1:Z99999). */
async function tableRange(ctx: Excel.RequestContext, address: string, sheet?: string): Promise<{ ws: Excel.Worksheet; range: Excel.Range | null }> {
  const raw = String(address).trim();
  const sheets = ctx.workbook.worksheets;
  let ws: Excel.Worksheet;
  let addr = "";
  if (raw.includes("!")) {
    const a = splitAddress(raw);
    ws = sheets.getItem(a.sheet!);
    addr = a.address;
  } else {
    const named = sheets.getItemOrNullObject(raw.replace(/^'(.*)'$/, "$1").replace(/''/g, "'"));
    await ctx.sync();
    if (!named.isNullObject) ws = named;
    else if (/^[A-Za-z]{1,3}\d+(:[A-Za-z]{1,3}\d+)?$|^[A-Za-z]{1,3}:[A-Za-z]{1,3}$|^\d+:\d+$/.test(raw.replace(/\$/g, ""))) {
      ws = sheet ? sheets.getItem(sheet) : sheets.getActiveWorksheet();
      addr = raw.replace(/\$/g, "");
    } else throw new Error(`Không thấy sheet hay vùng "${address}": ghi dạng Sheet!A1:D20 hoặc đúng tên sheet.`);
  }
  const used = ws.getUsedRangeOrNullObject(true);
  used.load("address");
  const pick = addr ? ws.getRange(addr) : null;
  pick?.load("rowCount,columnCount");
  await ctx.sync();
  if (used.isNullObject) return { ws, range: null };
  if (!pick || pick.rowCount * pick.columnCount === 1) return { ws, range: used }; // một ô = cả bảng của sheet
  const x = pick.getIntersectionOrNullObject(used);
  x.load("address");
  await ctx.sync();
  return { ws, range: x.isNullObject ? null : x };
}

/** "A", "a+b", "A, B" → cột 0-based trong vùng; sai thì ghi chú và bỏ */
function keyCols(x: any, o: { col: number }, width: number, label: string, notes: string[]): number[] | undefined {
  if (x === undefined || x === null || String(x).trim() === "") return undefined;
  const parts = String(x).split(/[+,;&]/).map((t) => t.trim()).filter(Boolean);
  const out = parts.map((t) => (/^[A-Za-z]{1,3}$/.test(t) ? lettersToCol(t) - o.col : -1));
  if (!out.length || out.some((c) => c < 0 || c >= width)) {
    notes.push(`Bỏ qua ${label} "${String(x).trim()}" (ghi chữ cái cột nằm trong vùng, ví dụ "B" hoặc khóa ghép "A+B").`);
    return undefined;
  }
  return out;
}

export async function executeExcelCompare(a: any): Promise<any> {
  if (!a.address || !a.address_b) throw new Error("Cần address (bảng thứ nhất) và address_b (bảng thứ hai).");
  return Excel.run(async (ctx) => {
    const A = await tableRange(ctx, String(a.address), a.sheet);
    A.ws.load("name");
    await ctx.sync();
    // address_b không ghi sheet thì hiểu là cùng sheet với bảng thứ nhất
    const B = await tableRange(ctx, String(a.address_b), a.sheet || A.ws.name);
    if (!A.range || !B.range) return { ok: false, message: `${!A.range ? a.address : a.address_b} trống, không có gì để đối chiếu.` };
    B.ws.load("name");
    A.range.load("address,rowCount,columnCount");
    B.range.load("address,rowCount,columnCount");
    await ctx.sync();
    for (const [r, n] of [
      [A.range, a.address],
      [B.range, a.address_b],
    ] as const)
      if (r.rowCount * r.columnCount > MAX_COMPARE_CELLS) return { ok: false, message: `${n} quá lớn (${r.rowCount * r.columnCount} ô, tối đa ${MAX_COMPARE_CELLS}): nêu vùng hẹp hơn, chỉ gồm các cột cần so.` };
    A.range.load("values,text");
    B.range.load("values,text");
    await ctx.sync();
    const oA = topLeft(A.range.address);
    const oB = topLeft(B.range.address);
    const notes: string[] = [];
    const res = compareRanges({
      a: { values: A.range.values, text: A.range.text, origin: oA, name: `${sheetRef(A.ws.name)}!${A.range.address.split("!").pop()}` },
      b: { values: B.range.values, text: B.range.text, origin: oB, name: `${sheetRef(B.ws.name)}!${B.range.address.split("!").pop()}` },
      keyA: keyCols(a.key_column, oA, A.range.columnCount, "key_column", notes),
      keyB: keyCols(a.key_column_b, oB, B.range.columnCount, "key_column_b", notes),
      hasHeaders: typeof a.has_headers === "boolean" ? a.has_headers : undefined,
    });
    const pa = (c?: string) => (c ? `${sheetRef(A.ws.name)}!${c}` : undefined);
    const pb = (c?: string) => (c ? `${sheetRef(B.ws.name)}!${c}` : undefined);
    const findings = res.issues.map((i) => ({ kind: i.kind, cell: pa(i.cellA) || pb(i.cellB), ...(i.cellA && i.cellB ? { cell_b: pb(i.cellB) } : {}), ...(i.count ? { count: i.count } : {}), message: i.message }));
    const brief = compareBrief(res);
    const keyAt = (o: { col: number }, k: number[]) => k.map((c) => colToLetters(o.col + c)).join("+");
    const total = res.issues.length + res.hidden;
    return {
      ok: true,
      key: `${sheetRef(A.ws.name)} cột ${keyAt(oA, res.keyA)} ↔ ${sheetRef(B.ws.name)} cột ${keyAt(oB, res.keyB)}`,
      compared_columns: res.pairs.map((p) => p.name).join(", "),
      rows: { a: res.rowsA, b: res.rowsB, matched_keys: res.matched },
      counts: res.counts,
      findings,
      ...(res.hidden ? { shown: `${res.issues.length}/${total} điểm (mỗi loại tối đa 15)` } : {}),
      brief,
      message: `Đối chiếu ${res.rowsA} dòng với ${res.rowsB} dòng (khóa ${keyAt(oA, res.keyA)} ↔ ${keyAt(oB, res.keyB)}, ${res.matched} mã có ở cả hai): ${brief}.`,
      ...(res.warnings.length ? { warnings: res.warnings } : {}),
      ...(notes.length ? { note: notes.join(" ") } : {}),
      how_to_read: "Chỉ là điểm cần xem, sổ tính chưa đổi gì. Có warnings thì nêu trước. Khóa ghép sai thì gọi lại với key_column / key_column_b (khóa ghép \"A+B\"). Mã viết khác: công thức tra cứu sẽ bỏ sót — báo người dùng trước khi viết SUMIFS/XLOOKUP.",
    };
  });
}
