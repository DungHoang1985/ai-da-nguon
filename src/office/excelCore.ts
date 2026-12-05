/* global Excel */
/** Hàm dùng chung cho các công cụ Excel: lấy vùng, chụp trạng thái và tạo thao tác Hoàn tác. */
import { UndoEntry } from "../core/agent/types";
import { MAX_UNDO_CELLS, splitAddress } from "./util";
import { MergeArea, parseArea, partialUndoMessage, remergePlan } from "../core/mergedcells";

export function getRange(ctx: Excel.RequestContext, address: string, sheet?: string) {
  if (!address) throw new Error("Thiếu địa chỉ ô (address).");
  const a = splitAddress(address, sheet);
  const ws = a.sheet ? ctx.workbook.worksheets.getItem(a.sheet) : ctx.workbook.worksheets.getActiveWorksheet();
  return { ws, range: ws.getRange(a.address) };
}

export interface Snapshot {
  sheet: string;
  address: string;
  formulas: any[][];
  numberFormat: any[][];
  props: any;
  columns?: any;
}

/** Thuộc tính định dạng ô được chụp để Hoàn tác */
const SNAP_PROPS = {
  format: {
    font: { bold: true, italic: true, underline: true, color: true, size: true, name: true },
    fill: { color: true, pattern: true },
    horizontalAlignment: true,
    verticalAlignment: true,
    wrapText: true,
    borders: { style: true, color: true, weight: true },
  },
};

const colName = (n: number): string => (n >= 26 ? colName(Math.floor(n / 26) - 1) : "") + String.fromCharCode(65 + (n % 26));
const indexAddress = (row: number, col: number, rows: number, cols: number) =>
  rows * cols === 1 ? `${colName(col)}${row + 1}` : `${colName(col)}${row + 1}:${colName(col + cols - 1)}${row + rows}`;

/** Chụp lại nội dung + định dạng trước khi sửa (giới hạn 10.000 ô). */
export async function snapshot(ctx: Excel.RequestContext, range: Excel.Range, withColumns = false): Promise<Snapshot | null> {
  range.load("address,rowCount,columnCount,rowIndex,columnIndex");
  await ctx.sync();
  if (range.rowCount * range.columnCount > MAX_UNDO_CELLS) return null;
  range.load("formulas,numberFormat");
  const props = range.getCellProperties(SNAP_PROPS);
  const cols = withColumns ? range.getColumnProperties({ format: { columnWidth: true } }) : null;
  await ctx.sync();
  // Đo 5/12/2026: vùng trùng khít một vùng trộn đọc `address` chỉ ra ô đầu ("A1" thay vì "A1:D1") trong khi formulas là 1×4 →
  // Hoàn tác ghi mảng vào một ô và lỗi kích thước. Địa chỉ tính lại từ chỉ số hàng, cột.
  const { sheet } = splitAddress(range.address);
  const address = indexAddress(range.rowIndex, range.columnIndex, range.rowCount, range.columnCount);
  return {
    sheet: sheet || "",
    address,
    formulas: range.formulas,
    numberFormat: range.numberFormat,
    props: props.value,
    columns: cols ? cols.value : undefined,
  };
}

/** Chụp nhiều vùng của MỘT sheet trong một lần đồng bộ (phản biện Gemini V6: bỏ trộn nhiều vùng không chụp từng vùng một).
 *  Địa chỉ tính từ chỉ số (vùng đang trộn đọc address chỉ ra ô đầu). Kèm `values` cho câu kết quả (vùng General chứa SỐ nằm bên phải,
 *  `centerAcrossMessage`); Hoàn tác không dùng `values` (trả bằng `formulas`).
 *  Người gọi tự giới hạn tổng số ô (MAX_UNDO_CELLS). */
export async function snapshotMany(
  ctx: Excel.RequestContext,
  ws: Excel.Worksheet,
  areas: { row: number; col: number; rows: number; cols: number }[]
): Promise<(Snapshot & { values: any[][] })[]> {
  ws.load("name");
  const got = areas.map((a) => {
    const r = ws.getRangeByIndexes(a.row, a.col, a.rows, a.cols);
    r.load("formulas,numberFormat,values");
    return { a, r, props: r.getCellProperties(SNAP_PROPS) };
  });
  await ctx.sync();
  return got.map(({ a, r, props }) => ({
    sheet: ws.name,
    address: indexAddress(a.row, a.col, a.rows, a.cols),
    formulas: r.formulas,
    numberFormat: r.numberFormat,
    props: props.value,
    values: r.values,
  }));
}

/** Hoàn tác trong MỘT Excel.run: trả nội dung, định dạng số, định dạng ô (cố gắng hết mức) của các bản chụp rồi trộn lại `merges`.
 *  Thứ tự như restoreFrom (định dạng số trước khi ghi nội dung); định dạng ô lỗi thì vẫn trộn lại. */
export function restoreThenMerge(snaps: Snapshot[], merges: { row: number; col: number; rows: number; cols: number }[], label: string): UndoEntry {
  return {
    label,
    undo: async () => {
      await Excel.run(async (ctx) => {
        const sheetOf = (s: Snapshot) => (s.sheet ? ctx.workbook.worksheets.getItem(s.sheet) : ctx.workbook.worksheets.getActiveWorksheet());
        // Kiểm định ChatGPT 5/12/2026: từng bản chụp một lần đồng bộ, lỗi một bản không dừng các bản khác; chỉ trộn lại vùng đã trả được
        // nội dung; chưa trọn thì ném câu "Hoàn tác một phần" nêu đúng vùng lỗi.
        const restored = new Set<number>();
        const fail = { content: [] as string[], format: [] as string[], skipped: [] as MergeArea[], mergeFailed: [] as MergeArea[] };
        for (const [k, snap] of snaps.entries()) {
          try {
            const r = sheetOf(snap).getRange(snap.address);
            r.numberFormat = snap.numberFormat.map((row, i) => row.map((f, j) => (f === "@" && typeof snap.formulas[i]?.[j] === "string" && String(snap.formulas[i][j]).startsWith("=") ? "General" : f)));
            r.formulas = snap.formulas;
            r.numberFormat = snap.numberFormat;
            await ctx.sync();
            restored.add(k);
          } catch {
            fail.content.push(snap.address);
          }
        }
        for (const [k, snap] of snaps.entries()) {
          if (!restored.has(k)) continue;
          try {
            const r = sheetOf(snap).getRange(snap.address);
            r.setCellProperties(settableProps(snap.props));
            if (snap.columns) r.setColumnProperties(snap.columns.map((c: any) => (c?.format?.columnWidth ? { format: { columnWidth: c.format.columnWidth } } : {})));
            await ctx.sync();
          } catch {
            fail.format.push(snap.address);
          }
        }
        if (merges.length && snaps.length) {
          const ws = sheetOf(snaps[0]);
          const plan = remergePlan(snaps.map((s) => parseArea(s.address)), restored, merges);
          fail.skipped = plan.skipped;
          for (const m of plan.merge) {
            try {
              ws.getRangeByIndexes(m.row, m.col, m.rows, m.cols).merge(false);
              await ctx.sync();
            } catch {
              fail.mergeFailed.push(m);
            }
          }
        }
        const partial = partialUndoMessage(fail);
        if (partial) throw new Error(partial);
      });
    },
  };
}

/** Dữ liệu trước / sau của một thao tác hàng loạt, cho nhật ký soát lại (lớp bọc excelTrail gỡ khỏi kết quả trước khi trả model).
 *  Gọi SAU khi thao tác đã chạy. Vùng quá lớn (không có bản chụp) thì trả undefined: nhật ký chỉ ghi một dòng nêu thao tác. */
export async function bulkTrail(ctx: Excel.RequestContext, range: Excel.Range, snap: Snapshot | null) {
  if (!snap) return undefined;
  range.load("formulas");
  await ctx.sync();
  return { sheet: snap.sheet, address: snap.address, before: snap.formulas, after: range.formulas, undoable: true, maxRows: 200 };
}

/** Chỉ giữ các thuộc tính ghi lại được (bỏ address, viền trong, giá trị rỗng) — nếu không setCellProperties báo lỗi tham số. */
export function settableProps(props: any[][]): any[][] {
  const clean = (o: any) => {
    const out: any = {};
    for (const [k, v] of Object.entries(o || {})) if (v !== null && v !== undefined && v !== "") out[k] = v;
    return out;
  };
  return (props || []).map((row) =>
    (row || []).map((cell: any) => {
      const f = cell?.format || {};
      const format: any = {};
      const font = clean(f.font);
      if (Object.keys(font).length) format.font = font;
      if (f.fill) format.fill = f.fill.pattern === "None" || !f.fill.color ? { pattern: "None" } : clean({ color: f.fill.color, pattern: f.fill.pattern });
      for (const k of ["horizontalAlignment", "verticalAlignment", "wrapText"]) if (f[k] !== null && f[k] !== undefined) format[k] = f[k];
      if (f.borders) {
        const b: any = {};
        for (const edge of ["top", "bottom", "left", "right"]) {
          const e = f.borders[edge];
          if (!e) continue;
          b[edge] = !e.style || e.style === "None" ? { style: "None" } : clean({ style: e.style, color: e.color, weight: e.weight });
        }
        if (Object.keys(b).length) format.borders = b;
      }
      return { format };
    })
  );
}

export function restoreFrom(snap: Snapshot | null, label: string): UndoEntry | null {
  if (!snap) return null;
  return {
    label,
    undo: async () => {
      // Bước 1: nội dung + định dạng số (bắt buộc)
      await Excel.run(async (ctx) => {
        const ws = snap.sheet ? ctx.workbook.worksheets.getItem(snap.sheet) : ctx.workbook.worksheets.getActiveWorksheet();
        const r = ws.getRange(snap.address);
        // Định dạng số TRƯỚC rồi mới ghi nội dung: ghi chữ "05/03/2026" vào ô còn định dạng ngày thì Excel đổi ngay thành ngày
        // (Đợt 12, Tự kiểm tra bài X3); trả ô về "@" trước thì chữ được giữ là chữ
        // Soát mã 22/11: ô công thức có định dạng "@" — ghi công thức vào ô "@" thì Excel giữ thành chữ, nên trả General trước,
        // ghi nội dung, rồi mới đặt lại đúng định dạng số cũ
        r.numberFormat = snap.numberFormat.map((row, i) => row.map((f, j) => (f === "@" && typeof snap.formulas[i]?.[j] === "string" && String(snap.formulas[i][j]).startsWith("=") ? "General" : f)));
        r.formulas = snap.formulas;
        r.numberFormat = snap.numberFormat;
        await ctx.sync();
      });
      // Bước 2: định dạng ô và độ rộng cột (cố gắng hết mức)
      await Excel.run(async (ctx) => {
        const ws = snap.sheet ? ctx.workbook.worksheets.getItem(snap.sheet) : ctx.workbook.worksheets.getActiveWorksheet();
        const r = ws.getRange(snap.address);
        r.setCellProperties(settableProps(snap.props));
        if (snap.columns) {
          r.setColumnProperties(
            snap.columns.map((c: any) => (c?.format?.columnWidth ? { format: { columnWidth: c.format.columnWidth } } : {}))
          );
        }
        await ctx.sync();
      }).catch(() => undefined);
    },
  };
}

