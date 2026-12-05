/* global Excel */
/** Công cụ Excel nâng cao: tìm kiếm, quét lỗi, lần công thức, lọc, PivotTable, định dạng có điều kiện, danh sách chọn, nhận xét ô, chèn/xóa hàng cột, thao tác sheet. */
import { ToolSpec, UndoEntry } from "../core/agent/types";
import { getRange, restoreFrom, snapshot } from "./excelCore";
import { cellAddress, lettersToCol, MAX_UNDO_CELLS, normalize2D, noUndoSuffix, OVERWRITE_UNCHECKED, sanitizeSheetName, sheetPrefixed, splitAddress, splitAreas, topLeft, truncate, undoNote } from "./util";
import { formulaRiskMessage } from "../core/formularisk";
import { centerAcrossRiskItems } from "../core/mergedcells";

const addressProp = { type: "string", description: "e.g. 'Sheet1!A1:D20'." };
const sheetProp = { type: "string", description: "Default: active sheet." };

export const EXCEL_ADV_SPECS: ToolSpec[] = [
  {
    name: "excel_find",
    description: "Find cells containing a text or number in the workbook (or one sheet).",
    parameters: {
      type: "object",
      properties: {
        text: { type: "string" },
        sheet: sheetProp,
        match_case: { type: "boolean" },
        whole_cell: { type: "boolean" },
      },
      required: ["text"],
    },
  },
  {
    name: "excel_find_errors",
    description: "Scan sheets for formulas returning errors (#REF!, #DIV/0!, #N/A…).",
    parameters: { type: "object", properties: { sheet: sheetProp } },
  },
  {
    name: "excel_trace",
    description:
      "Trace precedents (how a cell is calculated) or dependents, several levels, with formulas and values: explain a number, find an error's root.",
    parameters: {
      type: "object",
      properties: {
        cell: { type: "string", description: "e.g. 'Sheet1!C42'." },
        direction: { type: "string", enum: ["precedents", "dependents"] },
        depth: { type: "number", description: "Default 3, max 6." },
      },
      required: ["cell"],
    },
  },
  {
    name: "excel_filter",
    description:
      "AutoFilter a range by one column (values to show, a condition, or top N), or clear filters.",
    parameters: {
      type: "object",
      properties: {
        address: addressProp,
        sheet: sheetProp,
        column: { type: "string", description: "Letter, e.g. 'C'." },
        values: { type: "array", items: { type: "string" } },
        condition: { type: "string", description: "e.g. '>100', '<>0', '*Cần Thơ*' (contains)." },
        top: { type: "number" },
        clear: { type: "boolean", description: "Remove all filters on the sheet." },
      },
    },
    write: true,
  },
  {
    name: "excel_create_pivot",
    description:
      "Create a PivotTable from a range with headers; field names = header texts exactly.",
    parameters: {
      type: "object",
      properties: {
        source_address: addressProp,
        sheet: sheetProp,
        rows: { type: "array", items: { type: "string" } },
        columns: { type: "array", items: { type: "string" } },
        values: {
          type: "array",
          items: {
            type: "object",
            properties: {
              field: { type: "string" },
              summarize: { type: "string", enum: ["sum", "count", "average", "max", "min"] },
            },
            required: ["field"],
          },
        },
        filters: { type: "array", items: { type: "string" } },
        destination: { type: "string", description: "'new_sheet' (default) or a cell like 'Sheet2!H2'." },
        name: { type: "string" },
      },
      required: ["source_address", "rows", "values"],
    },
    write: true,
  },
  {
    name: "excel_conditional_format",
    description:
      "Add conditional formatting: color_scale, data_bar, cell_value (value1/value2), text_contains, top_bottom (N), duplicates.",
    parameters: {
      type: "object",
      properties: {
        address: addressProp,
        sheet: sheetProp,
        type: { type: "string", enum: ["color_scale", "data_bar", "cell_value", "text_contains", "top_bottom", "duplicates"] },
        operator: {
          type: "string",
          enum: ["GreaterThan", "LessThan", "Between", "EqualTo", "NotEqualTo", "GreaterThanOrEqual", "LessThanOrEqual"],
        },
        value1: { type: "string" },
        value2: { type: "string" },
        text: { type: "string" },
        rank: { type: "number", description: "Default 10." },
        bottom: { type: "boolean" },
        fill_color: { type: "string", description: "e.g. #FFC7CE" },
        font_color: { type: "string", description: "e.g. #9C0006" },
      },
      required: ["address", "type"],
    },
    write: true,
  },
  {
    name: "excel_data_validation",
    description: "Add a dropdown list or number limits to cells, or clear.",
    parameters: {
      type: "object",
      properties: {
        address: addressProp,
        sheet: sheetProp,
        list: { type: "array", items: { type: "string" } },
        source_range: { type: "string", description: "Items from a range, e.g. 'Lists!A2:A10'." },
        min: { type: "number" },
        max: { type: "number" },
        whole_number: { type: "boolean" },
        error_message: { type: "string" },
        clear: { type: "boolean" },
      },
      required: ["address"],
    },
    write: true,
  },
  {
    name: "excel_add_comment",
    description: "Add a comment (note) to a cell: source, assumption, review remark.",
    parameters: {
      type: "object",
      properties: { cell: { type: "string" }, text: { type: "string" } },
      required: ["cell", "text"],
    },
    write: true,
  },
  {
    name: "excel_insert_delete",
    description: "Insert/delete whole rows or columns, or group/ungroup them.",
    parameters: {
      type: "object",
      properties: {
        action: { type: "string", enum: ["insert_rows", "delete_rows", "insert_columns", "delete_columns", "group_rows", "ungroup_rows", "group_columns", "ungroup_columns"] },
        sheet: sheetProp,
        at: { type: "string", description: "Row number ('5') or column letter ('C')." },
        count: { type: "number", description: "Default 1." },
      },
      required: ["action", "at"],
    },
    write: true,
  },
  {
    name: "excel_sheet",
    description: "Rename, freeze rows/columns, unfreeze, activate or delete a sheet.",
    parameters: {
      type: "object",
      properties: {
        action: { type: "string", enum: ["rename", "freeze_rows", "freeze_columns", "unfreeze", "activate", "delete"] },
        sheet: sheetProp,
        new_name: { type: "string" },
        count: { type: "number", description: "Default 1." },
      },
      required: ["action"],
    },
    write: true,
  },
];

function sheetOf(ctx: Excel.RequestContext, sheet?: string) {
  return sheet ? ctx.workbook.worksheets.getItem(sheet) : ctx.workbook.worksheets.getActiveWorksheet();
}

/** Tóm tắt nội dung các hàng / cột sắp xóa (Chạy thật 3/12/2026: model miễn phí xóa nhầm hàng 9 — hộ 2,5 tỷ — thay cho hàng trùng
 *  ở hàng 8; câu hỏi chỉ nói "Xóa 1 hàng từ 9" nên người dùng không thấy). values: mỗi phần tử là một hàng (hoặc một cột) của phần
 *  có dữ liệu; labels: tên hàng / cột tương ứng. Tối đa 3 dòng, mỗi dòng 6 ô có chữ đầu tiên, mỗi ô 30 ký tự. */
export function lineSummary(values: any[][], labels: string[]): string {
  const parts: string[] = [];
  values.slice(0, 3).forEach((line, k) => {
    const cells = line.map((v) => String(v ?? "").trim()).filter(Boolean);
    const shown = cells.slice(0, 6).map((v) => (v.length > 30 ? v.slice(0, 30) + "…" : v));
    parts.push(`${labels[k]}: ${shown.length ? shown.join(" | ") + (cells.length > 6 ? " | …" : "") : "(trống)"}`);
  });
  return parts.join("; ");
}

/** Đọc nội dung các hàng / cột sắp xóa trong phần có dữ liệu của sheet; không đọc được → "" */
async function readLines(a: any): Promise<string> {
  try {
    return await Excel.run(async (ctx) => {
      const ws = sheetOf(ctx, a.sheet);
      const at = parseAt(a.at);
      const n = Math.max(1, Number(a.count) || 1);
      const used = ws.getUsedRangeOrNullObject(true);
      used.load("rowIndex,columnIndex,rowCount,columnCount");
      await ctx.sync();
      if (used.isNullObject) return "";
      if (at.kind === "row") {
        const width = Math.min(used.columnIndex + used.columnCount, 40);
        const r = ws.getRangeByIndexes(at.n - 1, 0, Math.min(n, 3), width);
        r.load("text");
        await ctx.sync();
        return lineSummary(r.text, r.text.map((_, k) => `hàng ${at.n + k}`)) + (n > 3 ? `; … và ${n - 3} hàng nữa` : "");
      }
      const c0 = lettersToCol(at.letters);
      const height = Math.min(used.rowIndex + used.rowCount, 40);
      const r = ws.getRangeByIndexes(0, c0, height, Math.min(n, 3));
      r.load("text");
      await ctx.sync();
      const cols = r.text[0].map((_, j) => r.text.map((row) => row[j]));
      return lineSummary(cols, cols.map((_, j) => `cột ${colPlus(at.letters, j)}`)) + (n > 3 ? `; … và ${n - 3} cột nữa` : "");
    });
  } catch {
    return "";
  }
}

function parseAt(at: string): { kind: "row"; n: number } | { kind: "col"; letters: string } {
  const s = String(at || "").trim();
  if (/^\d+$/.test(s)) return { kind: "row", n: Number(s) };
  if (/^[A-Za-z]{1,3}$/.test(s)) return { kind: "col", letters: s.toUpperCase() };
  throw new Error(`"at" phải là số hàng (vd 5) hoặc chữ cột (vd C), nhận "${at}".`);
}

function colPlus(letters: string, n: number): string {
  let c = lettersToCol(letters) + n;
  let out = "";
  c += 1;
  while (c > 0) {
    const r = (c - 1) % 26;
    out = String.fromCharCode(65 + r) + out;
    c = Math.floor((c - 1) / 26);
  }
  return out;
}

/** Số ô của vùng a.address (null = không đọc được). Dùng cho câu hỏi Hoàn tác (B1). */
async function rangeCells(a: any): Promise<number | null> {
  return Excel.run(async (ctx) => {
    const { range } = getRange(ctx, a.address, a.sheet);
    range.load("rowCount,columnCount");
    await ctx.sync();
    return range.rowCount * range.columnCount;
  }).catch(() => null);
}

/** Cảnh báo cho thao tác rủi ro (hiện hộp xác nhận) */
export async function excelRisk(name: string, a: any): Promise<string | null> {
  if (name === "excel_write_range") {
    // Công thức gọi ra mạng, chạy mã ngoài, tham chiếu gián tiếp, liên kết tệp khác: hỏi trước khi ghi (kể cả vào ô trống)
    const tl = topLeft(String(a.address || "A1"));
    // Quét và đếm trên ĐÚNG khối mà công cụ sẽ ghi (values có thể tới dưới dạng chuỗi JSON — soát mã 16/11/2026, #2)
    const vals = normalize2D(a.values);
    const formulaRisk = formulaRiskMessage(vals, (r, c) => cellAddress(tl.col + c, tl.row + r));
    const overwrite = await Excel.run(async (ctx) => {
      const rows = vals.length;
      const cols = vals[0]?.length || 1;
      const { range } = getRange(ctx, a.address, a.sheet);
      const target = range.getCell(0, 0).getResizedRange(Math.max(rows, 1) - 1, Math.max(cols, 1) - 1);
      target.load("address,formulas,rowCount,columnCount");
      await ctx.sync();
      const filled = target.formulas.flat().filter((v) => v !== "" && v !== null).length;
      if (!filled) return null;
      // 4.12.0: nêu vài ô sẽ bị ghi đè kèm giá trị đang có, để người dùng thấy cái gì sẽ mất (bản chính thức: báo danh sách ô)
      const shown: string[] = [];
      target.formulas.forEach((row, r) =>
        row.forEach((v, c) => {
          if (shown.length < 5 && v !== "" && v !== null) shown.push(`${cellAddress(tl.col + c, tl.row + r)}: “${String(v).length > 30 ? String(v).slice(0, 30) + "…" : String(v)}”`);
        })
      );
      return `Ghi đè ${filled} ô đang có dữ liệu tại ${target.address} (${shown.join("; ")}${filled > shown.length ? "; …" : ""})${undoNote(target.rowCount * target.columnCount)}.`;
    }).catch(() => OVERWRITE_UNCHECKED);
    return [overwrite, formulaRisk].filter(Boolean).join(" ") || null;
  }
  if (name === "excel_clear_range") {
    const cells = await rangeCells(a);
    const note = cells === null ? " (không kiểm được cỡ vùng; vùng trên 10.000 ô thì KHÔNG hoàn tác được)" : undoNote(cells);
    return `Xóa ${a.what === "all" ? "nội dung và định dạng" : a.what === "formats" ? "định dạng" : "nội dung"} vùng ${sheetPrefixed(a.sheet, a.address)}${note}.`;
  }
  // B1: sắp xếp vùng lớn không chụp được để Hoàn tác → hỏi; vùng nhỏ có Hoàn tác thì không hỏi như trước
  if (name === "excel_sort_range") {
    const cells = await rangeCells(a);
    if (cells === null) return `Sắp xếp vùng ${sheetPrefixed(a.sheet, a.address)}: không kiểm được cỡ vùng; vùng trên 10.000 ô thì KHÔNG hoàn tác được.`;
    return cells > MAX_UNDO_CELLS ? `Sắp xếp vùng ${sheetPrefixed(a.sheet, a.address)}${undoNote(cells)}.` : null;
  }
  if (name === "excel_insert_delete" && String(a.action).startsWith("delete")) {
    const what = await readLines(a);
    return `Xóa ${a.count || 1} ${String(a.action).includes("rows") ? "hàng" : "cột"} từ ${a.at}${a.sheet ? " ở sheet " + a.sheet : ""}${what ? ` — đang chứa: ${what}` : ""}. Công thức đang tham chiếu tới đó sẽ báo #REF!; Hoàn tác chỉ khôi phục nội dung.`;
  }
  // 5/12/2026: bỏ trộn ô (center_across) — vùng lớn không chụp được để Hoàn tác thì hỏi, như sắp xếp
  if (name === "excel_format_range") {
    // Chỉ bỏ trộn: Hoàn tác chụp riêng từng vùng trộn (nhỏ) nên không hỏi; kèm định dạng khác thì bản chụp là cả vùng
    // Mỗi vùng (mỗi phần của address, mỗi mục của more) chạy như một lệnh riêng với bản chụp và Hoàn tác riêng → so ngưỡng theo từng vùng
    // (trong một vùng, tổng ô các vùng trộn so ngưỡng ở excel_format_range: centerAcrossTooBig)
    // Kiểm toán nhóm 2, 6/12/2026: p có thể đã kèm tên sheet ("Sheet2!A1:Z1000") → ghép tên sheet qua sheetPrefixed
    for (const it of centerAcrossRiskItems(a)) {
      for (const p of splitAreas(it.address)) {
        const cells = await rangeCells({ address: p, sheet: it.sheet });
        if (cells === null) return `Bỏ trộn ô ở ${sheetPrefixed(it.sheet, p)}: không kiểm được cỡ vùng; vùng trên 10.000 ô thì KHÔNG hoàn tác được.`;
        if (cells > MAX_UNDO_CELLS) return `Bỏ trộn ô, căn giữa qua vùng chọn ở ${sheetPrefixed(it.sheet, p)}${undoNote(cells)}.`;
      }
    }
    return null;
  }
  if (name === "excel_sheet" && a.action === "delete") return `Xóa sheet "${a.sheet || "đang mở"}" — KHÔNG hoàn tác được.`;
  return null;
}

export async function executeExcelAdvanced(name: string, a: any, log: UndoEntry[]): Promise<any> {
  switch (name) {
    case "excel_find":
      return Excel.run(async (ctx) => {
        const sheets = ctx.workbook.worksheets;
        sheets.load("items/name");
        await ctx.sync();
        const list = a.sheet ? sheets.items.filter((w) => w.name === a.sheet) : sheets.items;
        const found: { sheet: string; areas: Excel.RangeAreas }[] = [];
        for (const ws of list) {
          const r = ws.findAllOrNullObject(String(a.text), { completeMatch: !!a.whole_cell, matchCase: !!a.match_case });
          r.load("address,cellCount");
          found.push({ sheet: ws.name, areas: r });
        }
        await ctx.sync();
        const hits = found.filter((f) => !f.areas.isNullObject);
        return {
          ok: true,
          total_cells: hits.reduce((n, f) => n + f.areas.cellCount, 0),
          results: hits.map((f) => ({ sheet: f.sheet, addresses: truncate(f.areas.address, 1500) })),
          message: hits.length ? `Tìm thấy ở ${hits.length} sheet` : `Không thấy "${a.text}"`,
        };
      });

    case "excel_find_errors":
      return Excel.run(async (ctx) => {
        const sheets = ctx.workbook.worksheets;
        sheets.load("items/name");
        await ctx.sync();
        const list = a.sheet ? sheets.items.filter((w) => w.name === a.sheet) : sheets.items;
        const out: any[] = [];
        let total = 0;
        for (const ws of list) {
          const used = ws.getUsedRangeOrNullObject();
          await ctx.sync();
          if (used.isNullObject) continue;
          const errs = used.getSpecialCellsOrNullObject("Formulas" as any, "Errors" as any);
          errs.load("address,cellCount");
          await ctx.sync();
          if (errs.isNullObject) continue;
          total += errs.cellCount;
          const areas = errs.areas;
          areas.load("items/address,items/values,items/formulas");
          await ctx.sync();
          const cells: any[] = [];
          for (const ar of areas.items) {
            const { address } = splitAddress(ar.address);
            const [tl] = address.split(":");
            const m = tl.match(/^([A-Z]+)(\d+)$/)!;
            ar.values.forEach((row, i) =>
              row.forEach((v, j) => {
                if (cells.length < 80) cells.push({ cell: `${ws.name}!${colPlus(m[1], j)}${Number(m[2]) + i}`, error: v, formula: ar.formulas[i][j] });
              })
            );
          }
          out.push({ sheet: ws.name, count: errs.cellCount, cells });
        }
        return { ok: true, total_errors: total, sheets: out, message: total ? `Có ${total} ô lỗi` : "Không có ô lỗi công thức" };
      });

    case "excel_trace":
      return Excel.run(async (ctx) => {
        const dir = a.direction === "dependents" ? "dependents" : "precedents";
        const maxDepth = Math.min(Math.max(Number(a.depth) || 3, 1), 6);
        const nodes: any[] = [];
        const seen = new Set<string>();
        const queue: { address: string; level: number }[] = [];
        const first = getRange(ctx, a.cell);
        first.range.load("address");
        await ctx.sync();
        queue.push({ address: first.range.address, level: 0 });
        while (queue.length && nodes.length < 60) {
          const cur = queue.shift()!;
          if (seen.has(cur.address)) continue;
          seen.add(cur.address);
          const { range } = getRange(ctx, cur.address);
          range.load("address,formulas,values,cellCount");
          await ctx.sync();
          const node: any = {
            cell: range.address,
            level: cur.level,
            ...(range.cellCount === 1 ? { value: range.values[0][0], formula: range.formulas[0][0] } : { cells: range.cellCount }),
          };
          let links: string[] = [];
          if (range.cellCount === 1 && cur.level < maxDepth) {
            try {
              const r = dir === "precedents" ? range.getDirectPrecedents() : range.getDirectDependents();
              r.load("addresses");
              await ctx.sync();
              links = r.addresses.flatMap((x) => x.split(",")).map((x) => x.trim()).filter(Boolean);
            } catch {
              links = [];
            }
          }
          node[dir] = links;
          nodes.push(node);
          for (const l of links) if (!seen.has(l) && !l.includes(":")) queue.push({ address: l, level: cur.level + 1 });
        }
        const arrow = dir === "precedents" ? "←" : "→";
        const chain = nodes
          .filter((n) => n[dir]?.length)
          .slice(0, 4)
          .map((n) => `${n.cell.split("!").pop()} ${arrow} ${n[dir].map((x: string) => x.split("!").pop()).join(", ")}`)
          .join("; ");
        return {
          ok: true,
          direction: dir,
          nodes,
          message: `${dir === "precedents" ? "Nguồn" : "Ô phụ thuộc"} của ${first.range.address}: ${chain || "không có"}`,
        };
      });

    case "excel_filter":
      return Excel.run(async (ctx) => {
        const ws = sheetOf(ctx, a.sheet ? splitAddress(a.address || "", a.sheet).sheet : splitAddress(a.address || "").sheet);
        if (a.clear) {
          ws.autoFilter.remove();
          await ctx.sync();
          return { ok: true, message: "Đã bỏ lọc" };
        }
        const { range } = getRange(ctx, a.address, a.sheet);
        range.load("address,columnIndex,columnCount");
        await ctx.sync();
        const key = lettersToCol(String(a.column || "A")) - range.columnIndex;
        if (key < 0 || key >= range.columnCount) throw new Error(`Cột ${a.column} không nằm trong ${range.address}.`);
        let criteria: any;
        if (Array.isArray(a.values) && a.values.length) criteria = { filterOn: "Values", values: a.values.map(String) };
        else if (a.top) criteria = { filterOn: "TopItems", criterion1: String(a.top) };
        else if (a.condition) criteria = { filterOn: "Custom", criterion1: String(a.condition) };
        else throw new Error("Cần values, condition hoặc top.");
        ws.autoFilter.apply(range, key, criteria);
        await ctx.sync();
        const wsName = (ws.load("name"), await ctx.sync(), ws.name);
        log.push({
          label: `Lọc ${range.address}`,
          undo: () =>
            Excel.run(async (c) => {
              c.workbook.worksheets.getItem(wsName).autoFilter.remove();
              await c.sync();
            }),
        });
        return { ok: true, message: `Đã lọc ${range.address} theo cột ${a.column}` };
      });

    case "excel_create_pivot":
      return Excel.run(async (ctx) => {
        const { range } = getRange(ctx, a.source_address, a.sheet);
        const header = range.getRow(0);
        header.load("values");
        range.load("address");
        await ctx.sync();
        const headers = header.values[0].map((v) => String(v).trim());
        const need = [...(a.rows || []), ...(a.columns || []), ...(a.filters || []), ...(a.values || []).map((v: any) => v.field)];
        const missing = need.filter((f: string) => !headers.includes(String(f).trim()));
        if (missing.length) throw new Error(`Không có cột: ${missing.join(", ")}. Tiêu đề hiện có: ${headers.join(", ")}`);
        let destWs: Excel.Worksheet;
        let dest: Excel.Range;
        let createdSheet: string | null = null;
        if (!a.destination || a.destination === "new_sheet") {
          const sheets = ctx.workbook.worksheets;
          sheets.load("items/name");
          await ctx.sync();
          let nm = sanitizeSheetName(a.name || "Pivot");
          let i = 2;
          while (sheets.items.some((s) => s.name === nm)) nm = sanitizeSheetName(`${a.name || "Pivot"} ${i++}`);
          destWs = ctx.workbook.worksheets.add(nm);
          dest = destWs.getRange("A3");
          createdSheet = nm;
        } else {
          const d = getRange(ctx, a.destination);
          destWs = d.ws;
          dest = d.range;
        }
        const pname = String(a.name || "PivotAIDN" + Date.now().toString(36).slice(-4)).replace(/[^\p{L}\p{N}_]/gu, "_");
        const pt = destWs.pivotTables.add(pname, range, dest);
        for (const f of a.rows || []) pt.rowHierarchies.add(pt.hierarchies.getItem(String(f).trim()));
        for (const f of a.columns || []) pt.columnHierarchies.add(pt.hierarchies.getItem(String(f).trim()));
        for (const f of a.filters || []) pt.filterHierarchies.add(pt.hierarchies.getItem(String(f).trim()));
        const agg: Record<string, string> = { sum: "Sum", count: "Count", average: "Average", max: "Max", min: "Min" };
        for (const v of a.values || []) {
          const dh = pt.dataHierarchies.add(pt.hierarchies.getItem(String(v.field).trim()));
          dh.summarizeBy = (agg[v.summarize] || "Sum") as any;
        }
        destWs.activate();
        destWs.load("name");
        await ctx.sync();
        const wsName = destWs.name;
        log.push({
          label: `PivotTable ${pname}`,
          undo: () =>
            Excel.run(async (c) => {
              if (createdSheet) c.workbook.worksheets.getItem(createdSheet).delete();
              else c.workbook.pivotTables.getItem(pname).delete();
              await c.sync();
            }),
        });
        return { ok: true, message: `Đã tạo PivotTable "${pname}" ở sheet ${wsName}`, sheet: wsName, pivot: pname };
      });

    case "excel_conditional_format":
      return Excel.run(async (ctx) => {
        const { ws, range } = getRange(ctx, a.address, a.sheet);
        range.load("address");
        ws.load("name");
        await ctx.sync();
        const fill = a.fill_color || "#FFC7CE";
        const font = a.font_color || "#9C0006";
        let cf: Excel.ConditionalFormat;
        switch (a.type) {
          case "color_scale":
            cf = range.conditionalFormats.add("ColorScale" as any);
            cf.colorScale.criteria = {
              minimum: { formula: null as any, type: "LowestValue" as any, color: "#F8696B" },
              midpoint: { formula: "50", type: "Percentile" as any, color: "#FFEB84" },
              maximum: { formula: null as any, type: "HighestValue" as any, color: "#63BE7B" },
            };
            break;
          case "data_bar":
            cf = range.conditionalFormats.add("DataBar" as any);
            cf.dataBar.positiveFormat.fillColor = a.fill_color || "#5B9BD5";
            break;
          case "cell_value":
            cf = range.conditionalFormats.add("CellValue" as any);
            cf.cellValue.format.fill.color = fill;
            cf.cellValue.format.font.color = font;
            cf.cellValue.rule = {
              formula1: String(a.value1 ?? "0"),
              ...(a.value2 !== undefined ? { formula2: String(a.value2) } : {}),
              operator: (a.operator || "GreaterThan") as any,
            };
            break;
          case "text_contains":
            cf = range.conditionalFormats.add("ContainsText" as any);
            cf.textComparison.format.fill.color = fill;
            cf.textComparison.format.font.color = font;
            cf.textComparison.rule = { operator: "Contains" as any, text: String(a.text || "") };
            break;
          case "top_bottom":
            cf = range.conditionalFormats.add("TopBottom" as any);
            cf.topBottom.format.fill.color = fill;
            cf.topBottom.rule = { rank: Number(a.rank) || 10, type: (a.bottom ? "BottomItems" : "TopItems") as any };
            break;
          case "duplicates":
            cf = range.conditionalFormats.add("PresetCriteria" as any);
            cf.preset.format.fill.color = fill;
            cf.preset.format.font.color = font;
            cf.preset.rule = { criterion: "DuplicateValues" as any };
            break;
          default:
            throw new Error(`Kiểu định dạng có điều kiện không hỗ trợ: ${a.type}`);
        }
        cf.load("id");
        await ctx.sync();
        const id = cf.id;
        const wsName = ws.name;
        const { address } = splitAddress(range.address);
        log.push({
          label: `Định dạng có điều kiện ${range.address}`,
          undo: () =>
            Excel.run(async (c) => {
              c.workbook.worksheets.getItem(wsName).getRange(address).conditionalFormats.getItem(id).delete();
              await c.sync();
            }),
        });
        return { ok: true, message: `Đã thêm định dạng có điều kiện (${a.type}) cho ${range.address}` };
      });

    case "excel_data_validation":
      return Excel.run(async (ctx) => {
        const { ws, range } = getRange(ctx, a.address, a.sheet);
        range.load("address");
        ws.load("name");
        range.dataValidation.load("type");
        await ctx.sync();
        const hadRule = range.dataValidation.type !== "None";
        range.dataValidation.clear();
        if (!a.clear) {
          if (Array.isArray(a.list) && a.list.length) {
            range.dataValidation.rule = { list: { inCellDropDown: true, source: a.list.map(String).join(",") } };
          } else if (a.source_range) {
            const src = String(a.source_range).startsWith("=") ? a.source_range : `=${a.source_range}`;
            range.dataValidation.rule = { list: { inCellDropDown: true, source: src } };
          } else if (a.min !== undefined || a.max !== undefined) {
            const rule = {
              formula1: a.min ?? -1e15,
              formula2: a.max ?? 1e15,
              operator: "Between" as any,
            };
            range.dataValidation.rule = a.whole_number ? { wholeNumber: rule } : { decimal: rule };
          } else throw new Error("Cần list, source_range, hoặc min/max.");
          if (a.error_message) {
            range.dataValidation.errorAlert = { message: a.error_message, showAlert: true, style: "Stop" as any, title: "Giá trị không hợp lệ" };
          }
        }
        await ctx.sync();
        const wsName = ws.name;
        const { address } = splitAddress(range.address);
        log.push({
          label: `Kiểm soát nhập liệu ${range.address}`,
          undo: () =>
            Excel.run(async (c) => {
              c.workbook.worksheets.getItem(wsName).getRange(address).dataValidation.clear();
              await c.sync();
            }),
        });
        return {
          ok: true,
          message: a.clear ? `Đã bỏ kiểm soát nhập liệu ở ${range.address}` : `Đã đặt kiểm soát nhập liệu cho ${range.address}`,
          ...(hadRule ? { note: "Ô đã có quy tắc cũ; Hoàn tác sẽ xóa quy tắc (không khôi phục quy tắc cũ)." } : {}),
        };
      });

    case "excel_add_comment":
      return Excel.run(async (ctx) => {
        const { ws, range } = getRange(ctx, a.cell);
        ws.load("name");
        range.load("address");
        await ctx.sync();
        const cellAddr = range.address.split(":")[0];
        const full = cellAddr.includes("!") ? cellAddr : `${ws.name}!${cellAddr}`;
        ctx.workbook.comments.add(full, String(a.text || ""));
        await ctx.sync();
        log.push({
          label: `Nhận xét ${full}`,
          undo: () =>
            Excel.run(async (c) => {
              c.workbook.comments.getItemByCell(full).delete();
              await c.sync();
            }),
        });
        return { ok: true, message: `Đã thêm nhận xét vào ${full}` };
      });

    case "excel_insert_delete":
      return Excel.run(async (ctx) => {
        const ws = sheetOf(ctx, a.sheet);
        ws.load("name");
        const at = parseAt(a.at);
        const n = Math.max(1, Number(a.count) || 1);
        const isRows = String(a.action).includes("rows");
        if (isRows !== (at.kind === "row")) throw new Error(isRows ? "Thao tác hàng cần at là số hàng." : "Thao tác cột cần at là chữ cột.");
        const addr = at.kind === "row" ? `${at.n}:${at.n + n - 1}` : `${at.letters}:${colPlus(at.letters, n - 1)}`;
        await ctx.sync();
        const wsName = ws.name;
        if (/^(un)?group_/.test(String(a.action))) {
          const un = String(a.action).startsWith("un");
          const by = (isRows ? "ByRows" : "ByColumns") as any;
          if (un) ws.getRange(addr).ungroup(by);
          else ws.getRange(addr).group(by);
          await ctx.sync();
          log.push({
            label: `${un ? "Bỏ nhóm" : "Nhóm"} ${addr}`,
            undo: () =>
              Excel.run(async (c) => {
                const r = c.workbook.worksheets.getItem(wsName).getRange(addr);
                if (un) r.group(by);
                else r.ungroup(by);
                await c.sync();
              }),
          });
          return { ok: true, message: `Đã ${un ? "bỏ nhóm" : "nhóm"} ${n} ${isRows ? "hàng" : "cột"} từ ${a.at} (${addr})` };
        }
        if (String(a.action).startsWith("insert")) {
          ws.getRange(addr).insert((isRows ? "Down" : "Right") as any);
          await ctx.sync();
          log.push({
            label: `Chèn ${addr}`,
            undo: () =>
              Excel.run(async (c) => {
                c.workbook.worksheets.getItem(wsName).getRange(addr).delete((isRows ? "Up" : "Left") as any);
                await c.sync();
              }),
          });
          return { ok: true, message: `Đã chèn ${n} ${isRows ? "hàng" : "cột"} tại ${a.at}` };
        }
        // Xóa: nêu nội dung đã xóa trong kết quả để model tự soát đúng hàng chưa; chụp phần có dữ liệu để Hoàn tác
        const gone = await readLines(a);
        const used = ws.getUsedRangeOrNullObject();
        used.load("address,columnCount,rowCount,columnIndex,rowIndex");
        await ctx.sync();
        let snap = null as any;
        if (!used.isNullObject) {
          const part =
            at.kind === "row"
              ? ws.getRangeByIndexes(at.n - 1, 0, n, used.columnIndex + used.columnCount)
              : ws.getRangeByIndexes(0, lettersToCol(at.letters), used.rowIndex + used.rowCount, n);
          snap = await snapshot(ctx, part);
        }
        ws.getRange(addr).delete((isRows ? "Up" : "Left") as any);
        await ctx.sync();
        log.push({
          label: `Xóa ${addr}`,
          undo: async () => {
            await Excel.run(async (c) => {
              c.workbook.worksheets.getItem(wsName).getRange(addr).insert((isRows ? "Down" : "Right") as any);
              await c.sync();
            });
            const r = restoreFrom(snap, "");
            if (r) await r.undo();
          },
        });
        return { ok: true, message: `Đã xóa ${n} ${isRows ? "hàng" : "cột"} tại ${a.at}${gone ? ` (nội dung đã xóa — ${gone}; nếu không phải hàng/cột định xóa thì Hoàn tác ngay)` : ""}${!used.isNullObject && !snap ? " (phần có dữ liệu trên 10.000 ô: Hoàn tác chỉ chèn lại hàng/cột trống, KHÔNG khôi phục nội dung)" : ""}` };
      });

    case "excel_sheet":
      return Excel.run(async (ctx) => {
        const ws = sheetOf(ctx, a.sheet);
        ws.load("name");
        await ctx.sync();
        const old = ws.name;
        switch (a.action) {
          case "rename": {
            const nm = sanitizeSheetName(a.new_name);
            ws.name = nm;
            await ctx.sync();
            log.push({
              label: `Đổi tên sheet ${old}`,
              undo: () =>
                Excel.run(async (c) => {
                  c.workbook.worksheets.getItem(nm).name = old;
                  await c.sync();
                }),
            });
            return { ok: true, message: `Đã đổi tên "${old}" → "${nm}"` };
          }
          case "freeze_rows":
          case "freeze_columns": {
            const n = Math.max(1, Number(a.count) || 1);
            if (a.action === "freeze_rows") ws.freezePanes.freezeRows(n);
            else ws.freezePanes.freezeColumns(n);
            await ctx.sync();
            log.push({
              label: `Cố định ${old}`,
              undo: () =>
                Excel.run(async (c) => {
                  c.workbook.worksheets.getItem(old).freezePanes.unfreeze();
                  await c.sync();
                }),
            });
            return { ok: true, message: `Đã cố định ${n} ${a.action === "freeze_rows" ? "hàng đầu" : "cột đầu"} ở "${old}"` };
          }
          case "unfreeze":
            ws.freezePanes.unfreeze();
            await ctx.sync();
            return { ok: true, message: `Đã bỏ cố định ở "${old}"` };
          case "activate":
            ws.activate();
            await ctx.sync();
            return { ok: true, message: `Đã mở sheet "${old}"` };
          case "delete":
            ws.delete();
            await ctx.sync();
            return { ok: true, message: `Đã xóa sheet "${old}"` };
        }
        throw new Error(`Thao tác sheet không hỗ trợ: ${a.action}`);
      });
  }
  return undefined;
}
