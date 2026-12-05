/* global Excel */
/** Soát bản in sau `excel_page_setup` (3/12/2026): đọc vùng in, chạy `checkPrint` (lõi `src/core/printcheck.ts`), tự sửa chỗ an toàn
 *  trong cùng một lệnh và trả câu báo kèm hàm Hoàn tác các chỗ đã sửa. Vùng in nhiều mảnh hoặc quá 5.000 ô thì không soát. */
import { PageInfo, PrintCell, PrintInput, PrintTable, a1, checkPrint, printCheckNote } from "../core/printcheck";
import { splitAddress } from "./util";

export const PRINT_CHECK_MAX_CELLS = 5000;

export interface PrintCheckResult {
  note: string;
  /** Vùng in sau khi soát (đã mở lên dòng tiêu đề nếu có) */
  printArea?: string;
  undo?: (ctx: Excel.RequestContext) => void;
}

/** printArea null (sheet chưa có vùng in, lệnh không đặt vùng in): soát cả vùng có dữ liệu nhưng CHỈ BÁO, không tự sửa
 *  (phản biện 3/12/2026: lệnh chỉ đổi hướng giấy không được đổi độ rộng, màu, định dạng số khắp sheet). */
export async function runPrintCheck(ctx: Excel.RequestContext, ws: Excel.Worksheet, printArea: string | null): Promise<PrintCheckResult> {
  let area: Excel.Range;
  const canFix = !!printArea;
  if (printArea) {
    if (printArea.includes(",")) return { note: "Soát bản in: vùng in nhiều mảnh, add-in không soát." };
    area = ws.getRange(splitAddress(printArea).address);
  } else {
    const u = ws.getUsedRangeOrNullObject(true);
    u.load("address");
    await ctx.sync();
    if (u.isNullObject) return { note: "" };
    area = u;
  }
  area.load("rowIndex,columnIndex,rowCount,columnCount");
  await ctx.sync();
  if (area.rowCount * area.columnCount > PRINT_CHECK_MAX_CELLS) return { note: `Soát bản in: vùng in hơn ${PRINT_CHECK_MAX_CELLS} ô, add-in không soát.` };
  const row0 = area.rowIndex;
  const col0 = area.columnIndex;
  const cols = area.columnCount;
  area.load("text,values,numberFormat,formulas");
  const props = area.getCellProperties({ format: { font: { name: true, color: true, size: true, bold: true }, fill: { color: true }, wrapText: true } });
  const colRanges = Array.from({ length: cols }, (_, j) => {
    const c = ws.getRangeByIndexes(row0, col0 + j, 1, 1).getEntireColumn();
    c.load("format/columnWidth");
    return c;
  });
  const nAbove = Math.min(5, row0);
  const above = nAbove ? ws.getRangeByIndexes(row0 - nAbove, col0, nAbove, cols) : null;
  above?.load("text");
  const tables = ws.tables;
  tables.load("items/name,items/style,items/showHeaders");
  // Khổ giấy, hướng, lề (pt), tỷ lệ: xét cột tràn sang trang in thứ hai (5/12/2026, chỉ báo)
  const pl = ws.pageLayout;
  pl.load("paperSize,orientation,leftMargin,rightMargin,zoom");
  await ctx.sync();
  const heads = tables.items.map((t) => {
    const h = t.getRange();
    h.load("rowIndex,columnIndex,columnCount,rowCount");
    return { t, h };
  });
  await ctx.sync();
  const tabs: PrintTable[] = heads.map(({ t, h }) => ({
    style: t.style,
    headerRow: t.showHeaders ? h.rowIndex : -1,
    row0: h.rowIndex,
    rows: h.rowCount,
    col0: h.columnIndex,
    cols: h.columnCount,
  }));
  const cells: PrintCell[][] = area.text.map((r, i) =>
    r.map((t, j) => {
      const f: any = props.value[i][j].format || {};
      return {
        text: String(t ?? ""),
        value: area.values[i][j],
        format: String(area.numberFormat[i][j] ?? ""),
        font: { name: f.font?.name || "", color: f.font?.color || "#000000", size: f.font?.size || 11, bold: !!f.font?.bold },
        fill: f.fill?.color || "",
        wrap: !!f.wrapText,
        formula: typeof area.formulas[i][j] === "string" && String(area.formulas[i][j]).startsWith("="),
      };
    })
  );
  const num = (x: any) => (typeof x === "number" && isFinite(x) ? x : null);
  const page: PageInfo = {
    paper: pl.paperSize ? String(pl.paperSize) : null,
    orientation: pl.orientation ? String(pl.orientation) : null,
    left: num(pl.leftMargin),
    right: num(pl.rightMargin),
    scale: num(pl.zoom?.scale),
    fitWide: num(pl.zoom?.horizontalFitToPages),
    fitTall: num(pl.zoom?.verticalFitToPages),
  };
  const input: PrintInput = { row0, col0, cells, widths: colRanges.map((c) => c.format.columnWidth), above: above ? above.text : [], tables: tabs, page };
  const res = checkPrint(input);
  if (!res.fixes.length) return { note: printCheckNote(res) };
  if (!canFix) {
    // Chỉ báo: đổi câu "đã …" thành việc nên làm
    const warnOnly = { fixes: [], warnings: [...res.fixes.map((f) => f.note.replace(/: đã /, ": nên ")), ...res.warnings] };
    return { note: printCheckNote(warnOnly) + " (Sheet chưa có vùng in nên add-in chỉ báo, không tự sửa.)" };
  }

  // Tính hết các thao tác (kể cả giá trị cũ để Hoàn tác) TRƯỚC khi xếp lệnh nào vào hàng đợi: lỗi giữa chừng không để lại
  // nửa số thay đổi chưa có Hoàn tác (phản biện 3/12/2026)
  const undoOps: ((c: Excel.RequestContext) => void)[] = [];
  const doOps: (() => void)[] = [];
  const name = (ws as any).name as string;
  let newArea: string | undefined;
  let tableFont = false;
  for (const f of res.fixes) {
    if (f.kind === "print_area") {
      const target = `${a1(f.row0, col0)}:${a1(row0 + area.rowCount - 1, col0 + cols - 1)}`;
      newArea = target;
      doOps.push(() => ws.pageLayout.setPrintArea(target));
    } else if (f.kind === "col_width") {
      const old = colRanges[f.col - col0].format.columnWidth;
      doOps.push(() => {
        ws.getRangeByIndexes(0, f.col, 1, 1).getEntireColumn().format.columnWidth = f.width;
      });
      undoOps.push((c) => {
        c.workbook.worksheets.getItem(name).getRangeByIndexes(0, f.col, 1, 1).getEntireColumn().format.columnWidth = old;
      });
    } else if (f.kind === "font_color") {
      for (const [r, cc] of f.cells) {
        const old = cells[r - row0][cc - col0].font.color;
        // Chữ do kiểu Table tô (đọc ra #000000) không trả lại được bằng Hoàn tác: Office.js không đặt lại màu "theo kiểu"
        if (tabs.some((t) => r >= t.row0 && r < t.row0 + t.rows && cc >= t.col0 && cc < t.col0 + t.cols)) tableFont = true;
        doOps.push(() => {
          ws.getRangeByIndexes(r, cc, 1, 1).format.font.color = f.color;
        });
        undoOps.push((c) => {
          c.workbook.worksheets.getItem(name).getRangeByIndexes(r, cc, 1, 1).format.font.color = old;
        });
      }
    } else if (f.kind === "number_format") {
      for (const [r, cc] of f.cells) {
        const old = cells[r - row0][cc - col0].format;
        doOps.push(() => {
          ws.getRangeByIndexes(r, cc, 1, 1).numberFormat = [[f.format]];
        });
        undoOps.push((c) => {
          c.workbook.worksheets.getItem(name).getRangeByIndexes(r, cc, 1, 1).numberFormat = [[old]];
        });
      }
    }
  }
  doOps.forEach((op) => op());
  await ctx.sync();
  return {
    note: printCheckNote(res) + (tableFont ? " (Hoàn tác giữ chữ đen ở ô trong bảng: không trả lại được màu chữ theo kiểu bảng.)" : ""),
    printArea: newArea,
    undo: (c) => undoOps.forEach((op) => op(c)),
  };
}
