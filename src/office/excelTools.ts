/* global Excel */
/** Công cụ để AI thao tác trực tiếp trên sổ tính Excel. Mỗi thao tác ghi đều lưu ảnh chụp để Hoàn tác. */
import { convertDateTexts, dateTextToSerial, isDateNumberFormat } from "../core/datetext";
import { checkDisplay, narrowNote, roundingNote } from "../core/exceldisplay";
import { neededWidth, shrinkTo } from "../core/printcheck";
import { misalignedTotals } from "../core/totalcheck";
import { HostToolSet, ToolSpec, UndoEntry } from "../core/agent/types";
import { cellAddress, lettersToCol, MAX_UNDO_CELLS, noUndoSuffix, normalize2D, sanitizeSheetName, splitAddress, splitAreas, topLeft, truncate } from "./util";
import { bulkTrail, getRange, restoreFrom, restoreThenMerge, snapshot, snapshotMany } from "./excelCore";
import { EXCEL_ADV_SPECS, excelRisk, executeExcelAdvanced } from "./excelAdvanced";
import { EXCEL_TEXT_SPECS, EXCEL_TEXT_TOOL, excelTextRisk, executeExcelText } from "./excelText";
import { EXCEL_MODEL_SPECS, excelModelRisk, executeExcelModel } from "./excelModel";
import { EXCEL_CHECK_SPECS, EXCEL_CHECK_TOOL, EXCEL_COMPARE_TOOL, executeExcelCheck, executeExcelCompare } from "./excelCheck";
import { EXCEL_SPECIAL_LINE } from "../core/toolgroups";
import { alignAfterUnmerge, areaAddress, centerAcrossMessage, centerAcrossTooBig, formatsBesides, MergeArea, planCenterAcross } from "../core/mergedcells";
import { readMergedAreas } from "./excelMerge";

export { getRange, restoreFrom, settableProps, snapshot } from "./excelCore";
export type { Snapshot } from "./excelCore";

const MAX_READ_CELLS = 2500;

/** Đợt 11: viết gọn mô tả tham số dùng chung (lặp ở hầu hết công cụ Excel) */
const addressProp = { type: "string", description: "e.g. 'Sheet1!A1:D20' or 'B2'." };
const sheetProp = { type: "string", description: "Default: active sheet." };

export const EXCEL_SPECS: ToolSpec[] = [
  {
    name: "excel_get_overview",
    description:
      "Workbook overview: sheets, used ranges, active sheet, selection, first rows of each sheet.",
    parameters: { type: "object", properties: {} },
  },
  {
    name: "excel_read_range",
    description:
      "Read values and formulas of a range (large ranges truncated).",
    parameters: {
      type: "object",
      properties: {
        address: addressProp,
        sheet: sheetProp,
        include_formulas: { type: "boolean", description: "Default true." },
      },
      required: ["address"],
    },
  },
  {
    name: "excel_write_range",
    description:
      "Write a 2D block from a top-left cell; whole tables in one call. '=' starts a formula (English names, commas: '=SUM(B2:B10)'); numbers as plain digits; leading apostrophe forces text (\"'0912\").",
    parameters: {
      type: "object",
      properties: {
        address: { type: "string", description: "Top-left cell, e.g. 'Sheet1!B2'." },
        sheet: sheetProp,
        values: {
          type: "array",
          description: "Rows, e.g. [[\"Month\",\"Revenue\"],[\"1\",\"100\"]].",
          items: { type: "array", items: { type: "string" } },
        },
      },
      required: ["address", "values"],
    },
    write: true,
  },
  {
    name: "excel_format_range",
    description:
      "Format a range (or several: 'C2:D13,F2:F13'): font, fill, number format, alignment, wrap, borders, column width/autofit. `more`: other ranges with own formats, same call.",
    parameters: {
      type: "object",
      properties: {
        address: addressProp,
        sheet: sheetProp,
        bold: { type: "boolean" },
        italic: { type: "boolean" },
        underline: { type: "boolean" },
        font_color: { type: "string", description: "#RRGGBB" },
        font_size: { type: "number" },
        font_name: { type: "string" },
        fill_color: { type: "string", description: "#RRGGBB or 'none'." },
        number_format: { type: "string", description: "e.g. '#,##0', '0.0%', 'dd/mm/yyyy'." },
        horizontal_alignment: { type: "string", enum: ["Left", "Center", "Right"] },
        wrap_text: { type: "boolean" },
        borders: { type: "string", enum: ["all", "outside", "none"] },
        autofit_columns: { type: "boolean" },
        column_width: { type: "number", description: "Points." },
        center_across: { type: "boolean", description: "Unmerge one-row merges, keep look (Center Across Selection)." },
        more: {
          type: "array",
          items: {
            type: "object",
            properties: {
              address: { type: "string" },
              bold: { type: "boolean" },
              fill_color: { type: "string" },
              font_color: { type: "string" },
              number_format: { type: "string" },
              horizontal_alignment: { type: "string" },
              borders: { type: "string" },
            },
            required: ["address"],
          },
        },
      },
      required: ["address"],
    },
    write: true,
  },
  {
    name: "excel_add_sheet",
    description: "Add a worksheet.",
    parameters: {
      type: "object",
      properties: { name: { type: "string" }, activate: { type: "boolean", description: "Default true." } },
      required: ["name"],
    },
    write: true,
  },
  {
    name: "excel_create_table",
    description: "Turn a range into a formatted Excel table.",
    parameters: {
      type: "object",
      properties: {
        address: addressProp,
        sheet: sheetProp,
        has_headers: { type: "boolean", description: "Default true." },
        name: { type: "string", description: "No spaces." },
        style: { type: "string", description: "e.g. TableStyleMedium2." },
      },
      required: ["address"],
    },
    write: true,
  },
  {
    name: "excel_create_chart",
    description:
      "Create a chart from a data range (first row/column = labels), placed right of the data. Labels not adjacent to the numbers: 'A1:A13,C1:D13'.",
    parameters: {
      type: "object",
      properties: {
        source_address: addressProp,
        sheet: sheetProp,
        chart_type: { type: "string", enum: ["column", "bar", "line", "pie", "area", "scatter", "doughnut"] },
        title: { type: "string" },
        series_by: { type: "string", enum: ["auto", "rows", "columns"] },
      },
      required: ["source_address", "chart_type"],
    },
    write: true,
  },
  {
    name: "excel_sort_range",
    description: "Sort rows of a range by one column.",
    parameters: {
      type: "object",
      properties: {
        address: addressProp,
        sheet: sheetProp,
        column: { type: "string", description: "Letter, e.g. 'C'." },
        ascending: { type: "boolean", description: "Default true." },
        has_headers: { type: "boolean", description: "Default true." },
      },
      required: ["address", "column"],
    },
    write: true,
  },
  {
    name: "excel_clear_range",
    description: "Clear contents and/or formats. Only when the user asked.",
    parameters: {
      type: "object",
      properties: {
        address: addressProp,
        sheet: sheetProp,
        what: { type: "string", enum: ["contents", "formats", "all"], description: "Default contents." },
      },
      required: ["address"],
    },
    write: true,
  },
  {
    name: "excel_select_range",
    description: "Select a range so the user sees it.",
    parameters: { type: "object", properties: { address: addressProp, sheet: sheetProp }, required: ["address"] },
  },
];

function isDateFormat(nf: any): boolean {
  const s = String(nf || "");
  if (!s || s === "General") return false;
  return /[dmyhs]/i.test(s.replace(/\[[^\]]*\]|"[^"]*"/g, ""));
}

const ERROR_RE = /^#(NAME\?|VALUE!|REF!|DIV\/0!|N\/A|NUM!|NULL!|SPILL!|CALC!|FIELD!|BUSY!)/;

async function overview() {
  return Excel.run(async (ctx) => {
    const wb = ctx.workbook;
    const sheets = wb.worksheets;
    sheets.load("items/name");
    const active = sheets.getActiveWorksheet();
    active.load("name");
    await ctx.sync();
    let selection: string | null = null;
    try {
      const sel = wb.getSelectedRange();
      sel.load("address");
      await ctx.sync();
      selection = sel.address;
    } catch {
      selection = null;
    }
    const list = sheets.items.slice(0, 30);
    const used = list.map((ws) => {
      const u = ws.getUsedRangeOrNullObject(true);
      u.load("address,rowCount,columnCount");
      return u;
    });
    await ctx.sync();
    const previews = used.map((u) => {
      if (u.isNullObject) return null;
      const r = u.getCell(0, 0).getResizedRange(Math.min(u.rowCount, 4) - 1, Math.min(u.columnCount, 12) - 1);
      r.load("values");
      return r;
    });
    await ctx.sync();
    return {
      activeSheet: active.name,
      selection,
      sheets: list.map((ws, i) => ({
        name: ws.name,
        usedRange: used[i].isNullObject ? null : used[i].address,
        rows: used[i].isNullObject ? 0 : used[i].rowCount,
        columns: used[i].isNullObject ? 0 : used[i].columnCount,
        firstRows: previews[i] ? previews[i]!.values.map((row) => row.map((v) => truncate(v, 40))) : [],
      })),
      moreSheets: sheets.items.length > list.length ? sheets.items.length - list.length : 0,
    };
  });
}

async function execute(name: string, a: any, { log }: { log: UndoEntry[] }): Promise<any> {
  switch (name) {
    case "excel_get_overview":
      return overview();

    case "excel_read_range":
      return Excel.run(async (ctx) => {
        const { range } = getRange(ctx, a.address, a.sheet);
        range.load("address,rowCount,columnCount");
        await ctx.sync();
        const cols = Math.min(range.columnCount, 60);
        const maxRows = Math.max(1, Math.floor(MAX_READ_CELLS / cols));
        let r = range;
        let truncated = false;
        if (range.rowCount > maxRows || range.columnCount > cols) {
          r = range.getCell(0, 0).getResizedRange(Math.min(range.rowCount, maxRows) - 1, cols - 1);
          truncated = true;
        }
        r.load("address,values,formulas,text,numberFormat");
        await ctx.sync();
        const tl = topLeft(r.address);
        const values = r.values.map((row, i) =>
          row.map((v, j) =>
            typeof v === "number" && isDateFormat(r.numberFormat[i][j]) ? r.text[i][j] : typeof v === "string" ? truncate(v, 300) : v
          )
        );
        const formulas: Record<string, string> = {};
        if (a.include_formulas !== false) {
          r.formulas.forEach((row, i) =>
            row.forEach((f, j) => {
              if (typeof f === "string" && f.startsWith("=")) formulas[cellAddress(tl.col + j, tl.row + i)] = f;
            })
          );
        }
        return {
          ok: true,
          address: r.address,
          values,
          ...(Object.keys(formulas).length ? { formulas } : {}),
          ...(truncated
            ? { note: `Vùng ${range.address} có ${range.rowCount}×${range.columnCount} ô; chỉ trả về ${r.address}. Đọc tiếp phần còn lại nếu cần.` }
            : {}),
        };
      });

    case "excel_write_range":
      return Excel.run(async (ctx) => {
        const vals = normalize2D(a.values);
        if (!vals.length || !vals[0].length) throw new Error("values rỗng.");
        const { range } = getRange(ctx, a.address, a.sheet);
        const target = range.getCell(0, 0).getResizedRange(vals.length - 1, vals[0].length - 1);
        const snap = await snapshot(ctx, target);
        const cellsIn = vals.map((row) => row.map((v) => (typeof v === "number" || typeof v === "boolean" ? v : String(v))));
        // Đợt 12 (bài X3): công thức ghi vào ô định dạng chữ "@" bị Excel giữ nguyên thành chữ → đổi riêng ô đó về General trước khi ghi
        target.load("numberFormat");
        await ctx.sync();
        let unText = 0;
        // Đợt 12 (bài X3, Chạy thật 22/11/2026): Office.js đọc chữ "05/03/2026" ghi vào ô thường theo kiểu Mỹ (tháng/ngày) → 3 tháng 5.
        // Chữ dạng ngày ghi vào ô KHÔNG phải ô chữ thì add-in tự đổi thành ngày thật theo ngày/tháng/năm; ô General thì đặt dd/mm/yyyy.
        let dates = 0;
        const nf = target.numberFormat.map((row, i) =>
          row.map((f, j) => {
            const v = cellsIn[i]?.[j];
            if (f === "@" && typeof v === "string" && v.startsWith("=")) {
              unText++;
              return "General";
            }
            if (f !== "@" && typeof v === "string" && !v.startsWith("=")) {
              const serial = dateTextToSerial(v);
              if (serial !== null) {
                dates++;
                cellsIn[i][j] = serial;
                return isDateNumberFormat(f) ? f : "dd/mm/yyyy;@";
              }
            }
            return f;
          }),
        );
        if (unText || dates) target.numberFormat = nf;
        target.formulas = cellsIn;
        target.load("address,values,rowIndex,columnIndex,rowCount,columnCount");
        await ctx.sync();
        // Đợt 12 (bài X3): ghi bảng đã làm sạch (ít hàng hơn) đè lên bảng cũ mà quên xóa phần thừa bên dưới, rồi báo "còn 9 dòng".
        // Nhắc lại nếu ngay dưới vùng vừa ghi (cùng các cột) còn dữ liệu cũ.
        let below = "";
        // Soát mã 22/11: chỉ nhắc khi đây là ghi đè cả một bảng từ đầu bảng (≥ 2 hàng, vùng cũ kín dữ liệu, hàng ngay trên trống),
        // không nhắc khi sửa vài ô giữa bảng
        const blank = (v: any) => v === "" || v === null || v === undefined;
        const oldFull = !!snap && snap.formulas.length >= 2 && snap.formulas.every((row) => row.some((v) => !blank(v)));
        try {
          const ws = target.worksheet;
          const used = ws.getUsedRangeOrNullObject(true);
          used.load("rowIndex,rowCount");
          await ctx.sync();
          const last = used.isNullObject ? -1 : used.rowIndex + used.rowCount - 1;
          const first = target.rowIndex + target.rowCount;
          let topOfBlock = target.rowIndex === 0;
          if (!topOfBlock && oldFull) {
            const above = ws.getRangeByIndexes(target.rowIndex - 1, target.columnIndex, 1, target.columnCount);
            above.load("values");
            await ctx.sync();
            topOfBlock = above.values[0].every(blank);
          }
          if (oldFull && topOfBlock && target.rowCount >= 2 && last >= first) {
            const n = Math.min(last - first + 1, 500);
            const rest = ws.getRangeByIndexes(first, target.columnIndex, n, target.columnCount);
            rest.load("values,address");
            await ctx.sync();
            let k = 0;
            while (k < rest.values.length && rest.values[k].some((v) => v !== "" && v !== null)) k++;
            if (k > 0) {
              const r = ws.getRangeByIndexes(first, target.columnIndex, k, target.columnCount);
              r.load("address");
              await ctx.sync();
              below = r.address;
            }
          }
        } catch {
          /* không đọc được vùng đang dùng: bỏ qua lời nhắc */
        }
        const undo = restoreFrom(snap, `Ghi ${target.address}`);
        if (undo) log.push(undo);
        const tl = topLeft(target.address);
        const where = splitAddress(target.address);
        const errors: string[] = [];
        const lech = misalignedTotals(vals, target.rowIndex, target.columnIndex);
        target.values.forEach((row, i) =>
          row.forEach((v, j) => {
            if (typeof v === "string" && ERROR_RE.test(v)) errors.push(`${cellAddress(tl.col + j, tl.row + i)}: ${v}`);
          })
        );
        return {
          ok: true,
          message: `Đã ghi ${vals.length * vals[0].length} ô vào ${target.address}${noUndoSuffix(!!snap)}${unText ? ` (${unText} ô công thức đang ở định dạng chữ "@" đã đổi về General để công thức chạy)` : ""}${dates ? ` (${dates} ô chữ dạng ngày ghi thành ngày thật, đọc theo ngày/tháng/năm)` : ""}`,
          address: target.address,
          result_preview: target.values.slice(0, 12).map((row) => row.slice(0, 10)),
          ...(errors.length ? { formula_errors: errors.slice(0, 20) } : {}),
          ...(lech.length ? { note_total: `Dòng tổng có thể lệch cột: ${lech.slice(0, 6).join("; ")}. Kiểm lại vị trí nhãn và công thức tổng (mỗi tổng nằm đúng dưới cột nó cộng).` } : {}),
          ...(below ? { note_below: `Ngay dưới bảng vừa ghi vẫn còn dữ liệu cũ liền mạch ở ${below}. Nếu bảng mới thay cho cả bảng cũ thì đó là phần thừa của bảng cũ; nếu không thì bỏ qua lời nhắc này.` } : {}),
          ...(snap ? {} : { note: "Vùng lớn nên không lưu được bản để Hoàn tác." }),
          // Cho lớp dấu vết soát lại (excelTrail): nội dung trước và sau; bị gỡ khỏi kết quả trước khi trả cho model
          __trail: { sheet: where.sheet || "", address: where.address, before: snap ? snap.formulas : null, after: vals, undoable: !!snap },
        };
      });

    case "excel_format_range": {
      const DISPLAY_SCAN_CELLS = 5000;
      // Đợt 12 (bài X6): `more` = các vùng khác với định dạng khác, làm trong CÙNG một lệnh (model miễn phí gọi một công cụ mỗi bước,
      // mỗi bước ~75 giây khi Nghĩ kỹ: 7 lệnh định dạng rời làm chạm trần 12 bước). Mỗi mục chạy như một lệnh riêng, có Hoàn tác riêng.
      if (Array.isArray(a.more) && a.more.length) {
        if (a.more.length > 20) throw new Error(`more tối đa 20 mục (nhận ${a.more.length}). Chia thành nhiều lệnh.`);
        const { more, ...first } = a;
        const msgs: string[] = [];
        for (const it of [first, ...more]) {
          if (!it || !it.address) throw new Error("Mỗi mục của more cần address.");
          const r = await execute("excel_format_range", { ...it, sheet: it.sheet ?? a.sheet }, { log });
          msgs.push(String(r.message).replace(/^Đã định dạng /, ""));
        }
        return { ok: true, message: `Đã định dạng ${msgs.join(" · ")}` };
      }
      // Nhiều vùng rời ("C2:D13,F2:F13"): định dạng lần lượt từng vùng trong cùng một lệnh
      const parts = splitAreas(a.address);
      if (parts.length > 20) throw new Error(`Tối đa 20 vùng trong một lệnh (nhận ${parts.length}). Chia thành nhiều lệnh.`);
      if (parts.length > 1) {
        let sheet = a.sheet;
        const done: string[] = [];
        for (const p of parts.slice(0, 20)) {
          const sp = splitAddress(p, sheet);
          sheet = sp.sheet || sheet;
          const r = await execute("excel_format_range", { ...a, address: sp.address, sheet }, { log });
          done.push(String(r.message).replace(/^Đã định dạng /, ""));
        }
        return { ok: true, message: `Đã định dạng ${done.join(", ")}` };
      }
      return Excel.run(async (ctx) => {
        const { range } = getRange(ctx, a.address, a.sheet);
        range.load("address,rowCount,columnCount,rowIndex,columnIndex");
        await ctx.sync();
        // 5/12/2026 (Q5): center_across = bỏ trộn ô trộn ngang MỘT hàng rồi "Căn giữa qua vùng chọn" (đo trong Excel: giá trị ở lại ô đầu,
        // hình thức như cũ). Vùng trộn dọc / khối thì từ chối (bỏ trộn rồi chép xuống làm SUM cộng trùng); vùng trộn vượt ra ngoài thì bỏ qua.
        let fixMerges: MergeArea[] = [];
        let mergeNote = "";
        let onlyMerge = false;
        if (a.center_across) {
          const mg = await readMergedAreas(ctx, range);
          const plan = planCenterAcross(mg.areas, { row: range.rowIndex, col: range.columnIndex, rows: range.rowCount, cols: range.columnCount });
          fixMerges = plan.fix;
          const list = (ms: MergeArea[]) => ms.slice(0, 5).map(areaAddress).join(", ") + (ms.length > 5 ? ", …" : "");
          if (plan.vertical.length) mergeNote += `; KHÔNG bỏ trộn ${plan.vertical.length} vùng trộn dọc / khối (${list(plan.vertical)}): bỏ trộn rồi chép giá trị xuống sẽ làm SUM cộng trùng — chỉ người dùng tự quyết`;
          if (plan.outside.length) mergeNote += `; bỏ qua ${plan.outside.length} vùng trộn vượt ra ngoài ${range.address} (${list(plan.outside)}): nêu vùng bao trọn vùng trộn`;
          if (mg.note) mergeNote += `; ${mg.note}`;
          onlyMerge = !formatsBesides(a);
          if (!fixMerges.length && onlyMerge) return { ok: false, message: `Không có ô trộn ngang một hàng nào trong ${range.address} để bỏ trộn${mergeNote}.` };
          // Phản biện Gemini V6: chỉ bỏ trộn mà tổng ô cần chụp quá ngưỡng Hoàn tác thì từ chối (kèm định dạng khác: excelRisk đã hỏi)
          if (onlyMerge && centerAcrossTooBig(fixMerges, MAX_UNDO_CELLS))
            return { ok: false, message: `Các vùng trộn cần bỏ trộn trong ${range.address} vượt ${MAX_UNDO_CELLS} ô nên không Hoàn tác được: nêu vùng nhỏ hơn.` };
        }
        // Chụp các vùng trộn trong MỘT lần đồng bộ (cách căn cũ quyết định có đặt Căn giữa qua vùng chọn không; chỉ bỏ trộn thì đây cũng là
        // bản Hoàn tác — không ghi lại cả vùng vì vùng có thể còn ô trộn dọc không đụng tới)
        const mergeSnaps = fixMerges.length && !centerAcrossTooBig(fixMerges, MAX_UNDO_CELLS) ? await snapshotMany(ctx, range.worksheet, fixMerges) : [];
        const snap = onlyMerge ? null : await snapshot(ctx, range, !!(a.autofit_columns || a.column_width));
        const hasUndo = onlyMerge ? mergeSnaps.length === fixMerges.length : !!snap;
        const f = range.format;
        if (a.bold !== undefined) f.font.bold = !!a.bold;
        if (a.italic !== undefined) f.font.italic = !!a.italic;
        if (a.underline !== undefined) f.font.underline = a.underline ? "Single" : "None";
        if (a.font_color) f.font.color = a.font_color;
        if (a.font_size) f.font.size = Number(a.font_size);
        if (a.font_name) f.font.name = a.font_name;
        if (a.fill_color) {
          if (/^none$/i.test(a.fill_color)) f.fill.clear();
          else f.fill.color = a.fill_color;
        }
        let dateNote = "";
        if (a.number_format) {
          if (range.rowCount * range.columnCount > 200000) throw new Error("Vùng quá lớn để đặt định dạng số.");
          range.numberFormat = Array.from({ length: range.rowCount }, () => Array(range.columnCount).fill(a.number_format));
          // Đợt 12 (bài X3): đặt định dạng ngày cho ô đang là CHỮ dạng ngày thì Excel không đổi gì → đổi chữ thành ngày thật
          // (đọc ngày/tháng/năm). Bản chụp ở trên đã gồm công thức và định dạng số nên Hoàn tác trả lại chữ cũ.
          if (isDateNumberFormat(a.number_format) && range.rowCount * range.columnCount <= 20000) {
            range.load("formulas,numberFormat");
            await ctx.sync();
            // Đã thăm dò 22/11/2026: "dd/mm/yyyy" trùng kiểu ngày ngắn của Windows thì Excel lưu thành định dạng dựng sẵn (Office.js đọc ra
            // "m/d/yyyy") — mở ở máy vùng Mỹ sẽ hiện 3/5/2026. Thêm ";@" thì Excel giữ đúng cách viết đã chọn trên mọi máy.
            const want = String(a.number_format);
            const got = String(range.numberFormat?.[0]?.[0] ?? "");
            if (got !== want && /^m\/d\/yyyy$/i.test(got) && !/^m\/d\/yyyy$/i.test(want) && !want.includes(";")) {
              range.numberFormat = Array.from({ length: range.rowCount }, () => Array(range.columnCount).fill(want + ";@"));
              dateNote += `; Excel đổi "${want}" thành kiểu ngày ngắn của máy nên đã đặt "${want};@" để mọi máy đều hiện đúng ${want}`;
            }
            const fix = convertDateTexts(range.formulas);
            // Soát mã 22/11: chỉ ghi các ô đã đổi (ghi cả ma trận có thể đụng ô tràn của mảng động, mảng CSE)
            if (fix.converted)
              fix.formulas.forEach((row, i) => row.forEach((v, j) => {
                if (v !== range.formulas[i][j]) range.getCell(i, j).values = [[v]];
              }));
            const tl = topLeft(range.address);
            const left = fix.leftText.slice(0, 5).map(([i, j]) => cellAddress(tl.col + j, tl.row + i));
            if (fix.converted) dateNote += `; đổi ${fix.converted} ô chữ dạng ngày thành ngày thật (đọc theo ngày/tháng/năm)`;
            if (fix.leftText.length) dateNote += `; ${fix.leftText.length} ô vẫn là chữ, không đọc được thành ngày (${left.join(", ")}${fix.leftText.length > 5 ? ", …" : ""}) — định dạng ngày không áp được cho các ô này`;
          }
        }
        // Mục trong `more` không có enum (giữ lược đồ gọn): nhận cả "center", "giữa"
        let userAlign: string | null = null;
        if (a.horizontal_alignment) {
          const h = String(a.horizontal_alignment).toLowerCase();
          userAlign = /^(left|trái|trai)$/.test(h) ? "Left" : /^(center|centre|giữa|giua)$/.test(h) ? "Center" : /^(right|phải|phai)$/.test(h) ? "Right" : null;
          if (userAlign) f.horizontalAlignment = userAlign as any;
        }
        if (a.wrap_text !== undefined) f.wrapText = !!a.wrap_text;
        if (a.borders) {
          const edges: string[] = ["EdgeTop", "EdgeBottom", "EdgeLeft", "EdgeRight"];
          const inside: string[] = [];
          if (range.columnCount > 1) inside.push("InsideVertical");
          if (range.rowCount > 1) inside.push("InsideHorizontal");
          if (a.borders === "none") {
            [...edges, ...inside].forEach((e) => (f.borders.getItem(e as any).style = "None"));
          } else {
            const use = a.borders === "all" ? [...edges, ...inside] : edges;
            use.forEach((e) => {
              const b = f.borders.getItem(e as any);
              b.style = "Continuous";
              b.color = "#8EA9C1";
            });
          }
        }
        if (a.column_width) f.columnWidth = Number(a.column_width);
        if (fixMerges.length) {
          const ws = range.worksheet;
          // Vùng quá lớn (không chụp được) thì không biết cách căn cũ: chỉ bỏ trộn, giữ căn lề
          // Lệnh có kèm horizontal_alignment thì cách căn người dùng chọn thắng (phản biện Gemini vòng 2)
          const done = fixMerges.map((m, i) => {
            const align = mergeSnaps[i]?.props?.[0]?.[0]?.format?.horizontalAlignment;
            return { area: m, align, center: !userAlign && alignAfterUnmerge(align) !== null, value: mergeSnaps[i]?.values?.[0]?.[0] };
          });
          for (const d of done) {
            const r = ws.getRangeByIndexes(d.area.row, d.area.col, 1, d.area.cols);
            r.unmerge();
            const to = alignAfterUnmerge(d.align, userAlign);
            if (to) r.format.horizontalAlignment = to as any;
          }
          mergeNote = `; ${centerAcrossMessage(done, userAlign)}${mergeNote}`;
        }
        if (a.autofit_columns) f.autofitColumns();
        await ctx.sync();
        // Office.js tự giãn theo CẢ cột (đo 3/12/2026: tự giãn A3:C5 mà tiêu đề dài ở A1 kéo cột A lên 493pt): thu cột về vừa chữ
        // trong vùng được nêu. Lỗi đọc không làm hỏng lệnh đã ghi.
        let fitNote = "";
        if (a.autofit_columns && !a.column_width) {
          try {
            const cols = Math.min(range.columnCount, 30);
            const rows = Math.max(1, Math.min(range.rowCount, Math.floor(DISPLAY_SCAN_CELLS / cols)));
            const scan = range.getCell(0, 0).getResizedRange(rows - 1, cols - 1);
            scan.load("text");
            scan.format.font.load("size,bold");
            const cf = Array.from({ length: cols }, (_, j) => {
              const c = scan.getColumn(j);
              c.format.load("columnWidth,wrapText");
              return c;
            });
            await ctx.sync();
            const size = typeof scan.format.font.size === "number" ? scan.format.font.size : null;
            const shrunk: string[] = [];
            // Không thu khi chỉ đọc được một phần vùng hoặc vùng trộn nhiều cỡ chữ (ước sai độ rộng; phản biện 3/12/2026)
            if (size !== null && rows === range.rowCount && cols === range.columnCount) cf.forEach((c, j) => {
              if (c.format.wrapText !== false) return;
              const to = shrinkTo(c.format.columnWidth, neededWidth(scan.text.map((r) => r[j]), size, scan.format.font.bold === true));
              if (to === null) return;
              c.format.columnWidth = to;
              shrunk.push(cellAddress(topLeft(range.address).col + j, 1).replace(/\d+$/, ""));
            });
            if (shrunk.length) {
              await ctx.sync();
              fitNote = `; cột ${shrunk.join(", ")} bị Excel giãn theo chữ dài ở ngoài vùng (ví dụ tiêu đề), đã thu về vừa chữ trong vùng`;
            }
          } catch {
            /* không đọc được: giữ kết quả tự giãn của Excel */
          }
        }
        const label = `Định dạng ${range.address}`;
        // Hoàn tác bỏ trộn: trả nội dung, định dạng từng ô rồi trộn lại đúng các vùng cũ — tất cả trong MỘT Excel.run
        const undo: UndoEntry | null = !hasUndo ? null : fixMerges.length ? restoreThenMerge(onlyMerge ? mergeSnaps : [snap!], fixMerges, label) : restoreFrom(snap, label);
        if (undo) log.push(undo);
        // Mức 2 việc 5 (26/11/2026): định dạng làm đổi cách hiện thì trả chữ người dùng thấy + ô số có thể hiện "####" (ước, vì Office.js
        // không trả "####") — coi như đã đọc lại.
        // Vùng lớn chỉ xét phần đầu (DISPLAY_SCAN_CELLS ô); lỗi đọc không làm hỏng lệnh đã ghi xong.
        let shown: { display_preview?: string[][] } = {};
        let wide = "";
        if (a.number_format || a.column_width || a.autofit_columns || a.font_size) {
          try {
            const cols = Math.min(range.columnCount, 30);
            const rows = Math.max(1, Math.min(range.rowCount, Math.floor(DISPLAY_SCAN_CELLS / cols)));
            const scan = range.getCell(0, 0).getResizedRange(rows - 1, cols - 1);
            scan.load("text,values");
            scan.format.font.load("size");
            const colFmt = Array.from({ length: cols }, (_, j) => {
              const cf = scan.getColumn(j).format;
              cf.load("columnWidth");
              return cf;
            });
            await ctx.sync();
            const tl = topLeft(range.address);
            const d = checkDisplay(
              scan.text,
              scan.values,
              (i, j) => cellAddress(tl.col + j, tl.row + i),
              colFmt.map((cf) => (typeof cf.columnWidth === "number" ? cf.columnWidth : null)),
              typeof scan.format.font.size === "number" ? scan.format.font.size : null
            );
            shown = { display_preview: d.preview };
            wide = narrowNote(d) + (a.number_format ? roundingNote(String(a.number_format), scan.text, scan.values, (i, j) => cellAddress(tl.col + j, tl.row + i)) : "");
          } catch {
            /* không đọc được chữ hiển thị: bỏ phần xem trước */
          }
        }
        return { ok: true, message: `Đã định dạng ${range.address}${mergeNote}${dateNote}${fitNote}${wide}${fixMerges.length ? noUndoSuffix(hasUndo) : ""}`, ...shown };
      });
    }

    case "excel_add_sheet":
      return Excel.run(async (ctx) => {
        const nm = sanitizeSheetName(a.name);
        const exists = ctx.workbook.worksheets.getItemOrNullObject(nm);
        await ctx.sync();
        if (!exists.isNullObject) throw new Error(`Sheet "${nm}" đã có. Chọn tên khác hoặc ghi vào sheet đó.`);
        const ws = ctx.workbook.worksheets.add(nm);
        if (a.activate !== false) ws.activate();
        await ctx.sync();
        log.push({
          label: `Tạo sheet ${nm}`,
          undo: () =>
            Excel.run(async (c) => {
              c.workbook.worksheets.getItem(nm).delete();
              await c.sync();
            }),
        });
        return { ok: true, message: `Đã tạo sheet "${nm}"`, sheet: nm };
      });

    case "excel_create_table":
      return Excel.run(async (ctx) => {
        const { ws, range } = getRange(ctx, a.address, a.sheet);
        const snap = await snapshot(ctx, range);
        const t = ws.tables.add(range, a.has_headers !== false);
        if (a.name) t.name = String(a.name).replace(/[^\p{L}\p{N}_]/gu, "_").replace(/^([^\p{L}_])/u, "_$1");
        t.style = a.style || "TableStyleMedium2";
        t.load("name");
        await ctx.sync();
        const tname = t.name;
        log.push({
          label: `Tạo bảng ${tname}`,
          undo: async () => {
            await Excel.run(async (c) => {
              c.workbook.tables.getItem(tname).convertToRange();
              await c.sync();
            });
            const r = restoreFrom(snap, "");
            if (r) await r.undo();
          },
        });
        return { ok: true, message: `Đã tạo bảng ${tname} tại ${range.address}`, table: tname };
      });

    case "excel_create_chart":
      return Excel.run(async (ctx) => {
        const types: Record<string, string> = {
          column: "ColumnClustered",
          bar: "BarClustered",
          line: "Line",
          pie: "Pie",
          area: "Area",
          scatter: "XYScatter",
          doughnut: "Doughnut",
        };
        const by: Record<string, string> = { auto: "Auto", rows: "Rows", columns: "Columns" };
        // Nguồn gồm cột nhãn + khối số nằm rời nhau ("A1:A13,C1:D13"): vẽ từ khối số, lấy nhãn trục từ cột nhãn
        const srcParts = splitAreas(a.source_address);
        if (srcParts.length > 2) throw new Error("Nguồn biểu đồ chỉ nhận một vùng liền, hoặc hai vùng: cột nhãn rồi khối số (ví dụ 'A1:A13,C1:D13').");
        const first = splitAddress(srcParts[0], a.sheet);
        const dataPart = srcParts.length === 2 ? splitAddress(srcParts[1], first.sheet) : first;
        const { ws, range } = getRange(ctx, dataPart.address, dataPart.sheet || first.sheet);
        range.load("address,rowIndex,columnIndex,columnCount,rowCount");
        ws.load("name");
        let labels: Excel.Range | null = null;
        if (srcParts.length === 2) {
          labels = ws.getRange(first.address);
          labels.load("rowCount,columnCount,rowIndex");
        }
        await ctx.sync();
        const chart = ws.charts.add(
          (types[a.chart_type] || "ColumnClustered") as any,
          range,
          (labels ? "Columns" : by[a.series_by] || "Auto") as any
        );
        if (labels) {
          if (labels.columnCount !== 1) throw new Error("Vùng nhãn (vùng thứ nhất) phải là MỘT cột.");
          // Bỏ ô tiêu đề của cột nhãn khi nó thẳng hàng với dòng tiêu đề của khối số
          const skip = labels.rowIndex === range.rowIndex && labels.rowCount === range.rowCount ? 1 : 0;
          const cats = skip ? labels.getCell(1, 0).getResizedRange(labels.rowCount - 2, 0) : labels;
          chart.series.load("items");
          await ctx.sync();
          for (const s of chart.series.items) s.setXAxisValues(cats);
        }
        if (a.title) chart.title.text = a.title;
        chart.setPosition(ws.getCell(range.rowIndex, range.columnIndex + range.columnCount + 1));
        chart.load("name");
        await ctx.sync();
        const sheetName = ws.name;
        const chartName = chart.name;
        log.push({
          label: `Biểu đồ ${chartName}`,
          undo: () =>
            Excel.run(async (c) => {
              c.workbook.worksheets.getItem(sheetName).charts.getItem(chartName).delete();
              await c.sync();
            }),
        });
        return { ok: true, message: `Đã vẽ biểu đồ ${a.chart_type} từ ${labels ? a.source_address : range.address}`, chart: chartName };
      });

    case "excel_sort_range":
      return Excel.run(async (ctx) => {
        const { range } = getRange(ctx, a.address, a.sheet);
        range.load("address,columnIndex,columnCount");
        await ctx.sync();
        const col = String(a.column ?? "").trim();
        const key = /^[A-Za-z]{1,3}$/.test(col) ? lettersToCol(col) - range.columnIndex : Number(col);
        if (!Number.isFinite(key) || key < 0 || key >= range.columnCount) {
          throw new Error(`Cột "${col}" không nằm trong vùng ${range.address}.`);
        }
        const snap = await snapshot(ctx, range);
        range.sort.apply([{ key, ascending: a.ascending !== false }], false, a.has_headers !== false);
        await ctx.sync();
        const undo = restoreFrom(snap, `Sắp xếp ${range.address}`);
        if (undo) log.push(undo);
        return { ok: true, message: `Đã sắp xếp ${range.address} theo cột ${col}${noUndoSuffix(!!snap)}` };
      });

    case "excel_clear_range":
      return Excel.run(async (ctx) => {
        const { range } = getRange(ctx, a.address, a.sheet);
        const snap = await snapshot(ctx, range);
        const what = a.what === "formats" ? "Formats" : a.what === "all" ? "All" : "Contents";
        range.clear(what as any);
        await ctx.sync();
        const undo = restoreFrom(snap, `Xóa ${range.address}`);
        if (undo) log.push(undo);
        // Xóa định dạng không đổi nội dung ô: không cần dòng chi tiết từng ô
        const tr = what === "Formats" ? undefined : await bulkTrail(ctx, range, snap);
        return { ok: true, ...(tr ? { __trail: tr } : {}), message: `Đã xóa (${a.what || "contents"}) ${range.address}${noUndoSuffix(!!snap)}` };
      });

    case "excel_select_range":
      return Excel.run(async (ctx) => {
        const { ws, range } = getRange(ctx, a.address, a.sheet);
        ws.activate();
        range.select();
        range.load("address");
        await ctx.sync();
        return { ok: true, message: `Đã chọn ${range.address}` };
      });
  }
  throw new Error(`Không có công cụ ${name}`);
}

// excel_format_range: chỉ hỏi khi center_across trên vùng quá 10.000 ô (không Hoàn tác được); định dạng thường không hỏi
const RISKY_NAMES = new Set(["excel_write_range", "excel_clear_range", "excel_sort_range", "excel_insert_delete", "excel_sheet", "excel_format_range"]);
const MODEL_RISKY = new Set(["excel_edit_chart", "excel_named_range", "excel_clean_data", "excel_protect"]);
const MODEL_NAMES = new Set(EXCEL_MODEL_SPECS.map((sp) => sp.name));

/** Lời nhắc riêng của Excel. Đợt 11: viết gọn — các dòng kể từng công cụ nâng cao gộp thành EXCEL_SPECIAL_LINE (chế độ Miễn phí
 *  thay bằng dòng theo tên nhóm); dòng trùng chuẩn làm việc Excel (ưu tiên công thức, không ghi đè) và trùng mô tả công cụ
 *  (nhiều vùng rời, biểu đồ cột nhãn rời) bỏ. */
export const EXCEL_SYSTEM_PROMPT = [
  "Bạn là trợ lý AI tích hợp trong Microsoft Excel, thao tác trực tiếp trên sổ tính đang mở bằng các công cụ (excel_*).",
  "Nguyên tắc:",
  "- Người dùng muốn tạo, sửa, tính toán, định dạng, vẽ biểu đồ… thì GỌI CÔNG CỤ làm thật trên sổ tính, không chỉ hướng dẫn cách làm.",
  "- Chưa rõ dữ liệu thì đọc trước (excel_read_range) rồi mới sửa. Ghi cả khối bằng một lần excel_write_range (có formula_errors thì sửa); định dạng cả bảng trong MỘT lệnh excel_format_range (vùng khác kiểu đưa vào more).",
  EXCEL_SPECIAL_LINE,
  "- Sheet “Nhật ký AI” (nếu có) do add-in tự ghi: không đọc để làm việc, không sửa.",
  "- Nhắc tới ô, vùng hay số liệu thì ghi dạng Sheet!A1 hoặc Sheet!A1:B5 để người dùng bấm vào xem.",
  "- Xong việc: trả lời ngắn gọn bằng tiếng Việt: đã làm gì, ở sheet/ô nào. Chỉ gọi excel_select_range khi kết quả nằm ở chỗ người dùng không đang xem, cùng lượt với lệnh ghi cuối.",
].join("\n");

/** Ảnh chụp nội dung để ứng dụng khác (Word, PowerPoint) đọc chéo. */
async function shareSnapshot() {
  const ov = await overview();
  const data = await Excel.run(async (ctx) => {
    const ws = ctx.workbook.worksheets.getActiveWorksheet();
    const u = ws.getUsedRangeOrNullObject(true);
    u.load("address,rowCount,columnCount");
    await ctx.sync();
    if (u.isNullObject) return null;
    const r = u.getCell(0, 0).getResizedRange(Math.min(u.rowCount, 200) - 1, Math.min(u.columnCount, 30) - 1);
    r.load("address,values");
    await ctx.sync();
    return { address: r.address, values: r.values.map((row) => row.map((v) => truncate(v, 80))) };
  });
  return { title: "Sổ tính Excel đang mở", data: { overview: ov, activeSheetData: data } };
}

export const excelTools: HostToolSet = {
  host: "Excel",
  // 2/12/2026: excel_text_tools (excelText.ts) — tiện ích chữ tiếng Việt chạy bằng mã; 4/12/2026: excel_check_table (excelCheck.ts) — soát bảng, chỉ đọc
  specs: [...EXCEL_SPECS, ...EXCEL_ADV_SPECS, ...EXCEL_MODEL_SPECS, ...EXCEL_TEXT_SPECS, ...EXCEL_CHECK_SPECS].map((sp) =>
    RISKY_NAMES.has(sp.name)
      ? { ...sp, risky: (args: any) => excelRisk(sp.name, args) }
      : MODEL_RISKY.has(sp.name)
        ? { ...sp, risky: (args: any) => excelModelRisk(sp.name, args) }
        : sp.name === EXCEL_TEXT_TOOL
          ? { ...sp, risky: (args: any) => excelTextRisk(args) }
          : sp
  ),
  execute: async (name, a, ctx) => {
    if (name === EXCEL_TEXT_TOOL) return executeExcelText(a || {}, ctx.log);
    if (name === EXCEL_CHECK_TOOL) return executeExcelCheck(a || {});
    if (name === EXCEL_COMPARE_TOOL) return executeExcelCompare(a || {});
    if (MODEL_NAMES.has(name)) return executeExcelModel(name, a || {}, ctx.log);
    const adv = EXCEL_ADV_SPECS.some((sp) => sp.name === name);
    return adv ? executeExcelAdvanced(name, a || {}, ctx.log) : execute(name, a || {}, ctx);
  },
  snapshot: shareSnapshot,
  overview,
  systemPrompt: () => EXCEL_SYSTEM_PROMPT,
  stateText: (ov) => `Trạng thái hiện tại của sổ tính (JSON):\n${JSON.stringify(ov).slice(0, 6000)}`,
};
