/* global Excel, Office */
/** Tiện ích chữ tiếng Việt cho Excel chạy bằng mã, không cần AI (2/12/2026, `tasks/viec-le/tien-ich-khong-ai/ke-hoach.md`):
 *  chuẩn hóa chữ, đổi kiểu chữ, chuyển mã TCVN3/VNI → Unicode, tách / ghép họ tên, đọc số thành chữ, chữ dạng ngày → ngày thật.
 *  Một công cụ `excel_text_tools` (tham số action) — dùng cho cả trang Tiện ích (bấm là chạy) lẫn AI (gọi một lệnh thay vì viết lại từng ô).
 *  Quy tắc: docs/quy-tac/excel.md — hỏi trước khi ghi đè ô có dữ liệu, Hoàn tác bằng bản chụp (tới 10.000 ô), ô công thức không đụng. */
import { ToolSpec, UndoEntry } from "../core/agent/types";
import { CaseMode, changeCase, normalizeText, retone } from "../core/vn/vntext";
import { LegacyEncoding, guessLegacy, isUpperVariantFont, legacyFontEncoding, legacyToUnicode, unicodeFontFor } from "../core/vn/vnlegacy";
import { numberToWords, parseCellNumber } from "../core/vn/vnnumber";
import { joinName, splitFullName } from "../core/vn/vnname";
import { dateTextToSerial } from "../core/datetext";
import { bulkTrail, getRange, restoreFrom, snapshot } from "./excelCore";
import { MAX_UNDO_CELLS, OVERWRITE_UNCHECKED, cellAddress, noUndoSuffix, topLeft, undoNote } from "./util";

export const EXCEL_TEXT_TOOL = "excel_text_tools";

/** Thao tác sửa tại chỗ (ghi lại vào chính vùng) và thao tác ghi ra cột bên phải */
const IN_PLACE = ["normalize", "change_case", "convert_legacy", "retone", "text_to_date", "text_to_number"] as const;
const TO_RIGHT = ["split_name", "join_name", "number_to_words"] as const;
export type ExcelTextAction = (typeof IN_PLACE)[number] | (typeof TO_RIGHT)[number];

export const EXCEL_TEXT_SPECS: ToolSpec[] = [
  {
    name: EXCEL_TEXT_TOOL,
    description:
      "Vietnamese text utilities run by code (no rewriting by you): normalize (spaces, punctuation, quotes, Unicode), change_case, convert_legacy (TCVN3/VNI → Unicode, sets the table's Unicode font), retone (tone mark style), text_to_date (dd/mm/yyyy text → real date), text_to_number (number text like 150.000.000 / 120,5 → real number with #,##0 format so SUM works; codes with leading 0 kept as text), split_name (full name → 2 columns to the right: family+middle, given name), join_name (columns → 1 column to the right), number_to_words (amount → Vietnamese words, column to the right). Next column is overwritten: use output for an empty one. Formula cells are skipped. Prefer this over excel_write_range for these jobs.",
    parameters: {
      type: "object",
      properties: {
        action: { type: "string", enum: [...IN_PLACE, ...TO_RIGHT] },
        address: { type: "string", description: "Source range, e.g. 'B2:B200'." },
        sheet: { type: "string" },
        case: { type: "string", enum: ["upper", "lower", "sentence", "title"], description: "For change_case: upper = ALL CAPS (a title asked 'in hoa'), title = Each Word (person names)." },
        style: { type: "string", enum: ["old", "new"], description: "For retone: old = hoà, new = hòa." },
        encoding: { type: "string", enum: ["tcvn3", "vni"], description: "For convert_legacy; default: detect by font and text." },
        unit: { type: "string", description: "For number_to_words, e.g. 'đồng'. Default 'đồng'." },
        output: { type: "string", description: "First result cell for split_name/join_name/number_to_words, e.g. 'I4'." },
        decimal: { type: "string", enum: ["comma", "dot"], description: "For text_to_number: decimal mark. Default comma (Vietnamese: 1.250,5)." },
        preview: { type: "boolean", description: "In-place actions: count + samples, no writing." },
      },
      required: ["action", "address"],
    },
    write: true,
  },
];

const isFormula = (v: any) => typeof v === "string" && v.startsWith("=");
const isText = (v: any) => typeof v === "string" && v !== "" && !isFormula(v);

/** Số cột kết quả của thao tác ghi ra bên phải */
function outColumns(action: string, srcCols: number): number {
  if (action === "split_name") return 2;
  if (action === "join_name" || action === "number_to_words") return 1;
  return srcCols;
}

/** Vùng ghi kết quả: thao tác tại chỗ = chính vùng; ghi ra phải = các cột ngay sau vùng, cùng số hàng — hoặc bắt đầu từ ô `output`
 *  (Chạy thật 2/12/2026: model muốn ghi số tiền bằng chữ vào cột trống I nhưng tiện ích chỉ ghi được cột kế bên, đè cột Ghi chú) */
function targetOf(ctx: Excel.RequestContext, range: Excel.Range, a: any, rows: number, cols: number): Excel.Range {
  const action = String(a.action);
  if ((IN_PLACE as readonly string[]).includes(action)) return range;
  const start = a.output ? getRange(ctx, String(a.output), a.sheet).range.getCell(0, 0) : range.getCell(0, cols - 1).getOffsetRange(0, 1);
  return start.getResizedRange(rows - 1, outColumns(action, cols) - 1);
}

function checkArgs(a: any) {
  const action = String(a?.action || "");
  if (![...IN_PLACE, ...TO_RIGHT].includes(action as any)) throw new Error(`action không hỗ trợ: ${action || "(trống)"}.`);
  if (!a?.address) throw new Error("Thiếu address: vùng cần xử lý, ví dụ 'B2:B200'.");
  if (action === "change_case" && !["upper", "lower", "sentence", "title"].includes(String(a.case))) throw new Error("change_case cần case: upper, lower, sentence hoặc title.");
  if (action === "retone" && !["old", "new"].includes(String(a.style))) throw new Error("retone cần style: old (hoà) hoặc new (hòa).");
  return action as ExcelTextAction;
}

/** Hỏi trước khi chạy: ghi ra cột bên phải mà cột đó đang có dữ liệu; vùng quá lớn không Hoàn tác được */
export async function excelTextRisk(a: any): Promise<string | null> {
  let action: ExcelTextAction;
  try {
    action = checkArgs(a);
  } catch {
    return null; // công cụ sẽ tự báo lỗi tham số
  }
  return Excel.run(async (ctx) => {
    const { range } = getRange(ctx, a.address, a.sheet);
    range.load("address,rowCount,columnCount");
    await ctx.sync();
    const target = targetOf(ctx, range, a, range.rowCount, range.columnCount);
    target.load("address,formulas,rowCount,columnCount");
    await ctx.sync();
    const cells = target.rowCount * target.columnCount;
    if ((IN_PLACE as readonly string[]).includes(action)) return cells > MAX_UNDO_CELLS ? `Sửa chữ tại chỗ vùng ${target.address}${undoNote(cells)}.` : null;
    const filled = target.formulas.flat().filter((v) => v !== "" && v !== null).length;
    if (!filled) return cells > MAX_UNDO_CELLS ? `Ghi kết quả vào ${target.address}${undoNote(cells)}.` : null;
    const tl = topLeft(target.address.split("!").pop() || "A1");
    const shown: string[] = [];
    target.formulas.forEach((row, r) =>
      row.forEach((v, c) => {
        if (shown.length < 5 && v !== "" && v !== null) shown.push(`${cellAddress(tl.col + c, tl.row + r)}: “${String(v).slice(0, 30)}”`);
      })
    );
    return `Ghi kết quả vào ${target.address}: ghi đè ${filled} ô đang có dữ liệu (${shown.join("; ")}${filled > shown.length ? "; …" : ""})${undoNote(cells)}.`;
  }).catch(() => OVERWRITE_UNCHECKED);
}

/** Chữ mà Excel có thể tự đổi kiểu khi ghi vào ô định dạng General: không có chữ cái (số, ngày, giờ, %, tiền, "(100)"),
 *  đúng/sai, tên tháng tiếng Anh kèm số ("Jan 5", "5-Jan"), hoặc bắt đầu bằng = + - @ */
export function mayReinterpret(s: string): boolean {
  const v = s.trim();
  return /^[=+\-@]/.test(v) || !/\p{L}/u.test(v) || /^(true|false)$/i.test(v) || /^[a-z]{3,9}[\s.-]+\d/i.test(v) || /^\d+[\s./-]+[a-z]{3,9}$/i.test(v);
}

/** Phép biến đổi một ô chữ cho các thao tác tại chỗ; null = không đổi */
function transformCell(action: ExcelTextAction, v: any, a: any, enc: LegacyEncoding | null, upper: boolean): any {
  if (action === "text_to_date") {
    if (!isText(v)) return null;
    const serial = dateTextToSerial(v.trim());
    return serial === null ? null : serial;
  }
  if (action === "text_to_number") {
    if (!isText(v)) return null;
    return parseCellNumber(v, a.decimal === "dot" ? "dot" : "comma"); // { value, decimals } | null
  }
  if (!isText(v)) return null;
  let out: string = v;
  // Ô Excel: cắt cả dấu cách đầu ô (normalizeText giữ dấu cách đầu đoạn theo luật Word — soát mã 2/12/2026)
  if (action === "normalize") out = normalizeText(v).replace(/^[ \t ]+/, "");
  else if (action === "change_case") out = changeCase(v, a.case as CaseMode);
  else if (action === "retone") out = retone(v, a.style);
  else if (action === "convert_legacy") {
    if (!enc) return null;
    out = legacyToUnicode(v, enc, upper);
  }
  return out === v ? null : out;
}

export async function executeExcelText(a: any, log: UndoEntry[]): Promise<any> {
  const action = checkArgs(a);
  return Excel.run(async (ctx) => {
    const { range } = getRange(ctx, a.address, a.sheet);
    range.load("address,rowCount,columnCount,formulas,values");
    await ctx.sync();
    const rows = range.rowCount;
    const cols = range.columnCount;
    if (rows * cols > 100000) throw new Error(`Vùng ${range.address} quá lớn (trên 100.000 ô): chia nhỏ rồi làm từng phần.`);
    const f = range.formulas;
    const vals = range.values;

    if ((IN_PLACE as readonly string[]).includes(action)) {
      // Phông của từng ô: chỉ cần cho chuyển mã
      let fonts: string[][] | null = null;
      let normalFont = "";
      if (action === "convert_legacy") {
        const props = range.getCellProperties({ format: { font: { name: true } } });
        await ctx.sync();
        fonts = props.value.map((row) => row.map((c: any) => String(c?.format?.font?.name || "")));
        // Phông kiểu Normal của sổ (ExcelApi 1.7): dùng khi cả vùng đều là phông cũ
        if (Office.context.requirements.isSetSupported("ExcelApi", "1.7")) {
          try {
            const nf = ctx.workbook.styles.getItem("Normal").font;
            nf.load("name");
            await ctx.sync();
            normalFont = String(nf.name || "");
          } catch {
            normalFont = "";
          }
        }
      }
      const newFont = fonts ? unicodeFontFor(fonts.flat(), normalFont) : "";
      const changes: { r: number; c: number; v: any }[] = [];
      for (let r = 0; r < rows; r++)
        for (let c = 0; c < cols; c++) {
          const v = f[r][c];
          let enc: LegacyEncoding | null = null;
          let upper = false;
          if (action === "convert_legacy" && isText(v)) {
            const font = fonts?.[r]?.[c] || "";
            enc = (a.encoding === "tcvn3" || a.encoding === "vni" ? a.encoding : null) || legacyFontEncoding(font) || guessLegacy(v);
            upper = isUpperVariantFont(font);
          }
          const nv = transformCell(action, v, a, enc, upper);
          if (nv !== null) changes.push({ r, c, v: nv });
        }
      // Ô con của mảng tràn (spill) đọc ra như hằng số: ghi đè là gây #SPILL! ở ô cha → bỏ qua (ExcelApi 1.12)
      let spillSkipped = 0;
      if (changes.length && Office.context.requirements.isSetSupported("ExcelApi", "1.12")) {
        const parents = changes.map((x) => {
          const sp = range.getCell(x.r, x.c).getSpillParentOrNullObject();
          sp.load("address");
          return sp;
        });
        await ctx.sync();
        const keep = changes.filter((_, k) => parents[k].isNullObject);
        spillSkipped = changes.length - keep.length;
        changes.splice(0, changes.length, ...keep);
      }
      const spillNote = spillSkipped ? `; bỏ qua ${spillSkipped} ô thuộc mảng tràn (kết quả công thức)` : "";
      if (!changes.length) return { ok: true, changed: 0, message: `Không có ô nào cần đổi ở ${range.address}${spillNote}` };
      const tl0 = topLeft(range.address.split("!").pop() || "A1");
      // Chữ số → số: số chữ số thập phân lớn nhất của từng cột, để định dạng hiển thị không làm tròn (75,25 không thành 75,3)
      const colDec = new Map<number, number>();
      if (action === "text_to_number") for (const x of changes) colDec.set(x.c, Math.min(6, Math.max(colDec.get(x.c) || 0, x.v.decimals)));
      const shownV = (x: { v: any }) => (action === "text_to_number" ? x.v.value : x.v);
      const sample = changes.slice(0, 5).map((x) => `${cellAddress(tl0.col + x.c, tl0.row + x.r)}: “${String(f[x.r][x.c]).slice(0, 40)}” → “${String(shownV(x)).slice(0, 40)}”`);
      if (a.preview === true) return { ok: true, preview: true, would_change: changes.length, sample, message: `Sẽ đổi ${changes.length} ô ở ${range.address}${spillNote}` };
      const snap = await snapshot(ctx, range);
      for (const x of changes) {
        const cell = range.getCell(x.r, x.c);
        if (action === "text_to_date") {
          cell.numberFormat = [["dd/mm/yyyy;@"]];
          cell.values = [[x.v]];
        } else if (action === "text_to_number") {
          const d = colDec.get(x.c) || 0;
          cell.numberFormat = [[d ? "#,##0." + "0".repeat(d) : "#,##0"]];
          cell.values = [[x.v.value]];
        } else {
          // Chữ mới Excel có thể tự hiểu thành số, ngày, giờ, %, đúng/sai hay công thức thì giữ là chữ
          // ("001" → 1, "12%" → 0,12, "(100)" → -100, "1:30" → giờ, "TRUE" → đúng/sai, "=…" → công thức)
          if (mayReinterpret(String(x.v))) cell.numberFormat = [["@"]];
          cell.values = [[x.v]];
          if (action === "convert_legacy") cell.format.font.name = newFont;
        }
      }
      await ctx.sync();
      const label = { normalize: "Chuẩn hóa chữ", change_case: "Đổi kiểu chữ", convert_legacy: "Chuyển mã sang Unicode", retone: "Đổi kiểu bỏ dấu", text_to_date: "Đổi chữ thành ngày", text_to_number: "Đổi chữ số thành số" }[action as string];
      const u = restoreFrom(snap, `${label} ${range.address}`);
      if (u) log.push(u);
      // Nhật ký AI: giá trị cũ / mới từng ô như các lệnh hàng loạt khác
      const trail = await bulkTrail(ctx, range, snap);
      const skipped = action === "text_to_date" || action === "text_to_number" ? f.flat().filter((v) => isText(v)).length - changes.length : 0;
      const kept = action === "text_to_number" ? f.flat().filter((v) => isText(v) && /^\s*0\d/.test(v) && /^[\d\s.,]+$/.test(v)).length : 0;
      const skipNote =
        skipped > 0
          ? action === "text_to_date"
            ? `; ${skipped} ô chữ không nhận ra là ngày, để nguyên`
            : `; ${skipped} ô chữ không phải số, để nguyên${kept ? ` (trong đó ${kept} ô có số 0 đầu như mã số, CCCD)` : ""}`
          : "";
      return {
        ok: true,
        changed: changes.length,
        __trail: trail,
        message: `${label}: đã đổi ${changes.length} ô ở ${range.address}${action === "convert_legacy" ? `, đặt phông ${newFont}` : ""}${skipNote}${spillNote}${noUndoSuffix(!!snap)}`,
        sample,
      };
    }

    // Ghi ra cột bên phải
    const out: any[][] = [];
    let made = 0;
    for (let r = 0; r < rows; r++) {
      const row = f[r];
      if (action === "split_name") {
        const v = row[0];
        if (!isText(v)) {
          out.push(["", ""]);
          continue;
        }
        const s = splitFullName(v);
        out.push([s.hoDem, s.ten]);
        made++;
      } else if (action === "join_name") {
        const parts = vals[r].map((v) => (v === null || v === undefined ? "" : String(v))).filter((x) => x.trim());
        out.push([parts.length ? joinName(...parts) : ""]);
        if (parts.length) made++;
      } else {
        // Số thật (kể cả kết quả công thức) hoặc chữ dạng số "1.250.000"; ô trống, chữ thường thì để trống
        const v = vals[r][0];
        const num = typeof v === "number" ? v : typeof v === "string" && /^\s*-?[\d.,\s]+\s*$/.test(v) ? v.trim() : null;
        let words = "";
        if (num !== null) {
          try {
            words = numberToWords(num, { unit: a.unit === undefined ? "đồng" : String(a.unit) });
            made++;
          } catch {
            words = "";
          }
        }
        out.push([words]);
      }
    }
    if (action === "split_name" && cols !== 1) throw new Error("Tách họ tên: chọn đúng MỘT cột họ tên.");
    if (action === "number_to_words" && cols !== 1) throw new Error("Đọc số thành chữ: chọn đúng MỘT cột số.");
    if (!made) return { ok: true, changed: 0, message: `Không có ô nào xử lý được ở ${range.address}` };
    const target = targetOf(ctx, range, a, rows, cols);
    target.load("address");
    const snap = await snapshot(ctx, target);
    target.numberFormat = out.map((row) => row.map(() => "@"));
    target.values = out;
    await ctx.sync();
    const label = { split_name: "Tách họ tên", join_name: "Ghép họ tên", number_to_words: "Đọc số thành chữ" }[action as string];
    const u = restoreFrom(snap, `${label} → ${target.address}`);
    if (u) log.push(u);
    const trail = await bulkTrail(ctx, target, snap);
    return { ok: true, __trail: trail, changed: made, address: target.address, message: `${label}: đã ghi ${made} dòng vào ${target.address}${noUndoSuffix(!!snap)}`, sample: out.slice(0, 3) };
  });
}
