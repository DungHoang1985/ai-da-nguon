/** Đợt kiểm định văn phòng (5/12/2026), Excel nhóm 2 — CHỈ BÁO (quyết định Q8, ngưỡng là ước lượng):
 *  1. bảng dài chưa cố định dòng tiêu đề (excel_check_table, not_frozen);
 *  2. cột tràn sang trang in thứ hai (soát bản in của excel_page_setup, src/core/printcheck.ts columnSpill);
 *  3. ô chữ bị cắt vì ô bên cạnh có dữ liệu (excel_check_table, clipped_text).
 *  Mỗi phép kiểm có ca cố ý sai phải bắt và ca giống mà không được báo. */
import * as assert from "assert";
import { checkPrint, columnSpill, PageInfo, PrintCell, PrintInput, printableWidth } from "../../src/core/printcheck";
import { checkTable, DisplayCell, frozenRowsOf, TableCheckInput } from "../../src/core/tablecheck";
import * as fs from "fs";
import * as path from "path";
import {
  alignAfterUnmerge,
  areaAddress,
  centerAcrossMessage,
  centerAcrossRiskItems,
  centerAcrossTooBig,
  parseArea,
  partialUndoMessage,
  remergePlan,
} from "../../src/core/mergedcells";
import { auditModel, periodOf } from "../../src/core/modelaudit";

const kinds = (r: ReturnType<typeof checkTable>, k: string) => r.issues.filter((i) => i.kind === k);

describe("Nhóm 2 · 1. Bảng dài chưa cố định dòng tiêu đề", () => {
  const long = (n: number, title = false): any[][] => [
    ...(title ? [["DANH SÁCH HỘ ĐƯỢC BỒI THƯỜNG", "", ""], ["", "", ""]] : []),
    ["STT", "Họ và tên", "Số tiền"],
    ...Array.from({ length: n }, (_, i) => [i + 1, `Người ${i + 1}`, (i + 1) * 1000]),
  ];
  const run = (values: any[][], frozenRows?: number, extra: Partial<TableCheckInput> = {}) => checkTable({ values, origin: { row: 0, col: 0 }, frozenRows, ...extra });

  it("frozenRowsOf đọc địa chỉ vùng cố định (đo 5/12/2026: null khi chưa cố định, \"'Sheet'!1:2\" sau freezeRows(2))", () => {
    assert.strictEqual(frozenRowsOf(null), 0);
    assert.strictEqual(frozenRowsOf("'Bảng 1'!1:2"), 2);
    assert.strictEqual(frozenRowsOf("Sheet1!$1:$3"), 3);
    assert.strictEqual(frozenRowsOf("Sheet1!A:B"), 0, "chỉ cố định cột: không có hàng nào cố định");
    assert.strictEqual(frozenRowsOf("Sheet1!A1:B2"), 2);
    // Đo trong Office 5/12/2026 (tham-do-nhom2-excel.js): ba dạng địa chỉ
    assert.strictEqual(frozenRowsOf("'thamdo nhom2'!1:1"), 1, "freezeRows(1)");
    assert.strictEqual(frozenRowsOf("'thamdo nhom2'!A:B"), 0, "freezeColumns(2)");
    // CỐ Ý SAI theo bản trước: "B3" (freezeAt B3) đọc thành 3 hàng; đúng là các hàng TRÊN B3 = 2 hàng
    // Đo COM 6/12/2026 (kiểm toán nhóm 2, Gemini N5): một ô → khung cố định chứa chính hàng đó (B3 → hàng 3; A1 → hàng 1)
    assert.strictEqual(frozenRowsOf("'thamdo nhom2'!B3"), 3, "freezeAt(B3)");
    assert.strictEqual(frozenRowsOf("Sheet1!A1"), 1, "freezeAt(A1): hàng 1 đứng yên, không phải chưa cố định");
    assert.strictEqual(frozenRowsOf("Sheet1!A1:B3"), 3, "freezeAt(A1:B3)");
    assert.strictEqual(frozenRowsOf("'thamdo nhom2'!B1"), 1, "freezeAt(B1): hàng 1 đứng yên");
    assert.strictEqual(frozenRowsOf(undefined), undefined);
    assert.strictEqual(frozenRowsOf("không đọc được"), undefined);
  });

  it("CỐ Ý SAI: 40 dòng, chưa cố định → báo, gợi ý cố định 1 hàng", () => {
    const f = kinds(run(long(40), 0), "not_frozen");
    assert.strictEqual(f.length, 1);
    assert.match(f[0].message, /40 dòng dữ liệu nhưng chưa cố định/);
    assert.match(f[0].message, /freeze_rows, count 1/);
    assert.strictEqual(f[0].cell, "A1");
  });

  it("CỐ Ý SAI: cố định hàng 1 (tên bảng) mà tiêu đề ở hàng 3 → báo chưa tới; cố định lấn vào dữ liệu → báo quá", () => {
    const t = kinds(run(long(40, true), 1), "not_frozen");
    assert.strictEqual(t.length, 1);
    assert.match(t[0].message, /chưa tới dòng tiêu đề \(hàng 3\).*count 3/);
    const q = kinds(run(long(40), 6), "not_frozen");
    assert.strictEqual(q.length, 1);
    assert.match(q[0].message, /quá dòng tiêu đề/);
  });

  it("không báo: đã cố định đúng dòng tiêu đề; bảng ngắn; không đọc được vùng cố định; tiêu đề quá sâu trong sheet", () => {
    assert.strictEqual(kinds(run(long(40), 1), "not_frozen").length, 0);
    assert.strictEqual(kinds(run(long(40, true), 3), "not_frozen").length, 0);
    assert.strictEqual(kinds(run(long(30), 0), "not_frozen").length, 0, "30 dòng chưa quá ngưỡng");
    assert.strictEqual(kinds(run(long(40), undefined), "not_frozen").length, 0);
    // Kiểm toán nhóm 2 (Gemini N5): cố định bằng MỘT ô đọc qua frozenRowsOf — tiêu đề hàng 3 cố định bằng freezeAt(B3), tiêu đề hàng 1
    // cố định bằng freezeAt(A1) → KHÔNG báo (bản cũ trừ 1 hàng nên báo nhầm "chưa tới dòng tiêu đề" / "chưa cố định")
    assert.strictEqual(kinds(run(long(40, true), frozenRowsOf("Sheet1!B3")), "not_frozen").length, 0, "freezeAt(B3), tiêu đề hàng 3");
    assert.strictEqual(kinds(run(long(40), frozenRowsOf("Sheet1!A1")), "not_frozen").length, 0, "freezeAt(A1), tiêu đề hàng 1");
    const deep = checkTable({ values: long(40), origin: { row: 20, col: 0 }, frozenRows: 0 });
    assert.strictEqual(kinds(deep, "not_frozen").length, 0, "bảng thứ hai ở hàng 21: cố định tới đó chiếm gần hết màn hình");
  });

  it("tiêu đề hai tầng (STT trộn dọc A1:A2): cố định 2 hàng là đúng", () => {
    const values = [["STT", "Họ và tên", "Tiền"], ["", "Họ", "Đồng"], ...Array.from({ length: 40 }, (_, i) => [i + 1, `Người ${i + 1}`, i * 10])];
    const merges = [parseArea("A1:A2")!];
    assert.strictEqual(kinds(run(values, 2, { merges }), "not_frozen").length, 0);
    assert.strictEqual(kinds(run(values, 0, { merges }), "not_frozen").length, 1);
  });
});

describe("Nhóm 2 · 2. Cột tràn sang trang in thứ hai", () => {
  const A4 = (o: Partial<PageInfo> = {}): PageInfo => ({ paper: "A4", orientation: "Portrait", left: 51, right: 51, scale: 100, fitWide: null, fitTall: null, ...o });

  it("bề ngang in được theo khổ, hướng, lề", () => {
    assert.ok(Math.abs(printableWidth(A4())! - 493.3) < 0.1);
    assert.ok(Math.abs(printableWidth(A4({ orientation: "Landscape" }))! - 739.9) < 0.1);
    assert.strictEqual(printableWidth(A4({ paper: "Paper10x14" })), null, "khổ lạ → không xét");
    assert.strictEqual(printableWidth(A4({ paper: null })), printableWidth(A4()), "khổ chưa đặt (null) → tính theo A4");
    assert.strictEqual(printableWidth(A4({ left: null })), null);
  });

  it("CỐ Ý SAI: A4 dọc, 8 cột × 80pt (640pt > 493pt) → cột G–H sang trang 2; gợi ý xoay ngang là vừa", () => {
    const w = columnSpill(Array(8).fill(80), 0, A4());
    assert.ok(w, "phải báo");
    assert.match(w!, /^cột G–H tràn sang trang in thứ 2/);
    assert.match(w!, /xoay giấy ngang \(orientation landscape\) là vừa một trang/);
    assert.match(w!, /fit_width 1\): chữ co còn ~77%/);
    // vùng bắt đầu ở cột C: chữ cái cột theo sheet
    assert.match(columnSpill(Array(8).fill(80), 2, A4())!, /^cột I–J/);
  });

  it("CỐ Ý SAI: bảng dòng tiền 20 năm (20 × 60pt) A4 ngang → nhiều trang, co vừa thì chữ rất nhỏ", () => {
    const w = columnSpill(Array(20).fill(60), 0, A4({ orientation: "Landscape" }));
    assert.match(w!, /trang in thứ 2–2|trang in thứ 2 /);
    assert.match(w!, /chữ co còn ~61% — bảng rộng/);
    assert.doesNotMatch(w!, /xoay giấy ngang/, "đã ngang thì không gợi ý xoay");
    const w3 = columnSpill(Array(40).fill(60), 0, A4({ orientation: "Landscape" }));
    assert.match(w3!, /trang in thứ 2–4/);
  });

  it("không báo: đã co vừa trang ngang hoặc theo chiều cao, tỷ lệ nhỏ đã vừa, vừa khít trong dung sai, cột ẩn, thiếu khổ/lề/tỷ lệ", () => {
    const wide = Array(8).fill(80);
    assert.strictEqual(columnSpill(wide, 0, A4({ fitWide: 1 })), null);
    assert.strictEqual(columnSpill(wide, 0, A4({ fitTall: 1, scale: null })), null);
    assert.strictEqual(columnSpill(wide, 0, A4({ scale: 70 })), null, "640 × 70% = 448pt vừa");
    assert.strictEqual(columnSpill([493.3, 1], 0, A4()), null, "lố 1pt nằm trong dung sai");
    assert.strictEqual(columnSpill([400, 0, 0, 90], 0, A4()), null, "cột ẩn rộng 0 không in");
    assert.strictEqual(columnSpill(wide, 0, A4({ right: null })), null);
    assert.strictEqual(columnSpill(wide, 0, A4({ scale: null })), null);
    assert.strictEqual(columnSpill(wide, 0, A4({ orientation: null })), null);
  });

  it("số đo 5/12/2026: sheet mới đọc paperSize null, lề 50,4pt, zoom {scale 100} → vẫn xét, tính theo A4; co vừa 1 trang ngang đọc scale null → không báo", () => {
    const fresh: PageInfo = { paper: null, orientation: "Portrait", left: 50.4, right: 50.4, scale: 100, fitWide: null, fitTall: null };
    const w = columnSpill(Array(8).fill(80), 0, fresh);
    // CỐ Ý SAI theo bản trước: paperSize null làm bỏ qua phép kiểm ở trường hợp phổ biến nhất
    assert.ok(w, "khổ chưa đặt vẫn phải báo");
    assert.match(w!, /khổ giấy chưa đặt, tính theo A4 dọc/);
    assert.strictEqual(columnSpill(Array(8).fill(80), 0, { ...fresh, paper: "A4", scale: null, fitWide: 1, fitTall: null }), null);
    assert.strictEqual(columnSpill(Array(8).fill(80), 0, { ...fresh, scale: null, fitWide: 1, fitTall: 0 }), null);
  });

  it("checkPrint: tính tràn trang theo độ rộng SAU khi thu cột rộng quá mức", () => {
    const c = (text: string): PrintCell => ({ text, value: text, format: "General", font: { name: "Aptos", color: "#000000", size: 11 }, fill: "" });
    const g: PrintInput = {
      row0: 0,
      col0: 0,
      cells: [
        ["STT", "Họ và tên", "Ghi chú"].map(c),
        ["1", "An", "x"].map(c),
        ["2", "Bình", "y"].map(c),
      ],
      widths: [500, 80, 80],
      above: [],
      tables: [],
      page: A4(),
    };
    const r = checkPrint(g);
    assert.ok(r.fixes.some((f) => f.kind === "col_width" && f.col === 0), "cột A phải được thu");
    assert.ok(!r.warnings.some((w) => /tràn sang trang/.test(w)), `thu cột A xong thì vừa trang: ${r.warnings.join(" | ")}`);
    // CỐ Ý SAI: cột rộng thật (có chữ dài) thì vẫn tràn
    const g2: PrintInput = { ...g, cells: g.cells.map((row, i) => row.map((x, j) => (j === 0 && i > 0 ? c("x".repeat(120)) : x))) };
    assert.ok(checkPrint(g2).warnings.some((w) => /^cột B–C tràn sang trang in thứ 2/.test(w)), checkPrint(g2).warnings.join(" | "));
    // Không có thông tin trang → không xét
    assert.ok(!checkPrint({ ...g2, page: undefined }).warnings.some((w) => /tràn sang trang/.test(w)));
  });
});

describe("Nhóm 2 · 3. Ô chữ bị cắt", () => {
  // Cột A "Họ và tên" hẹp 30pt, cột B "Ghi chú", cột C "Số tiền"
  const values: any[][] = [
    ["Họ và tên", "Ghi chú", "Số tiền"],
    ["Nguyễn Văn An", "đã nhận", 1000],
    ["Trần Thị Bình", "", 2000],
    ["Lê An", "x", 3000],
  ];
  const dc = (o: Partial<DisplayCell> = {}): DisplayCell => ({ wrap: false, shrink: false, size: 11, align: "General", ...o });
  const disp = (widths = [30, 60, 60], cells?: DisplayCell[][]) => ({
    text: values.map((r) => r.map((v) => String(v))),
    widths,
    cells: cells || values.map((r) => r.map(() => dc())),
  });
  const run = (d = disp(), extra: Partial<TableCheckInput> = {}, v = values) => checkTable({ values: v, origin: { row: 0, col: 0 }, display: d, ...extra });

  it("CỐ Ý SAI: chữ dài ở cột hẹp, ô bên phải có dữ liệu → báo; ô bên phải trống → không", () => {
    const f = kinds(run(), "clipped_text");
    assert.strictEqual(f.length, 1);
    // A1 "Họ và tên" (~54pt) và A2 "Nguyễn Văn An" (~78pt) đều quá 30pt + 3 ký tự (~18pt); A3 bên phải trống; A4 "Lê An" (~32pt) trong dung sai
    assert.deepStrictEqual(f[0].cells, ["A1", "A2"]);
    assert.match(f[0].message, /bị cắt khi xem và in.*wrap_text/);
  });

  it("không báo: xuống dòng, co chữ, cột đủ rộng, ô số, ô trong vùng trộn, cột sát mép vùng soát, Căn giữa qua vùng chọn", () => {
    const all = (o: Partial<DisplayCell>) => values.map((r) => r.map(() => dc(o)));
    assert.strictEqual(kinds(run(disp(undefined, all({ wrap: true }))), "clipped_text").length, 0);
    assert.strictEqual(kinds(run(disp(undefined, all({ shrink: true }))), "clipped_text").length, 0);
    assert.strictEqual(kinds(run(disp(undefined, all({ align: "CenterAcrossSelection" }))), "clipped_text").length, 0);
    assert.strictEqual(kinds(run(disp([90, 60, 60])), "clipped_text").length, 0);
    assert.strictEqual(kinds(run(disp(), { merges: [parseArea("A1:A2")!] }), "clipped_text").length, 0);
    // Số dài ở cột hẹp: Excel hiện "####", không phải chữ bị cắt
    const nums = values.map((r, i) => (i === 0 ? ["Mã", r[1], r[2]] : [123456789012, r[1], r[2]]));
    assert.strictEqual(kinds(run({ ...disp(), text: nums.map((r) => r.map(String)) }, {}, nums), "clipped_text").length, 0);
    // Cột cuối vùng soát: không biết ô bên phải → bỏ qua
    const last = values.map((r) => [r[1], r[0]]);
    const d2 = { text: last.map((r) => r.map(String)), widths: [60, 40], cells: last.map((r) => r.map(() => dc())) };
    assert.strictEqual(kinds(checkTable({ values: last, origin: { row: 0, col: 0 }, display: d2 }), "clipped_text").length, 0);
    // Không có dữ liệu hiển thị → không xét
    assert.strictEqual(kinds(checkTable({ values, origin: { row: 0, col: 0 } }), "clipped_text").length, 0);
  });

  it("CỐ Ý SAI: căn phải thì xét ô bên trái; căn giữa thì một trong hai bên", () => {
    const v = [
      ["Mã", "Họ và tên", "Ghi chú"],
      ["01", "Nguyễn Văn An", ""],
      ["", "Trần Thị Bình", ""],
    ];
    const cells = (align: string) => v.map((r) => r.map((_, j) => dc({ align: j === 1 ? align : "General" })));
    const d = (align: string) => ({ text: v.map((r) => r.map(String)), widths: [60, 30, 60], cells: cells(align) });
    const at = (align: string) => kinds(checkTable({ values: v, origin: { row: 0, col: 0 }, display: d(align) }), "clipped_text").flatMap((i) => i.cells);
    assert.deepStrictEqual(at("Right"), ["B1", "B2"], "căn phải: ô A có dữ liệu chặn chữ");
    assert.deepStrictEqual(at("General"), ["B1"], "căn trái: chỉ B1 có ô C bên phải có chữ");
    assert.deepStrictEqual(at("Center"), ["B1", "B2"]);
  });

  it("ô công thức trả chuỗi rỗng ở bên phải vẫn chặn chữ", () => {
    const v = [
      ["Họ và tên", "Ghi chú", "x"],
      ["Nguyễn Văn An", "", 1],
    ];
    const d = { text: v.map((r) => r.map(String)), widths: [30, 60, 60], cells: v.map((r) => r.map(() => dc())) };
    const f = (formulas?: any[][]) => kinds(checkTable({ values: v, formulas, origin: { row: 0, col: 0 }, hasHeaders: true, display: d }), "clipped_text").flatMap((i) => i.cells);
    assert.deepStrictEqual(f(), ["A1"]);
    assert.deepStrictEqual(f([v[0], ["Nguyễn Văn An", '=IF(C2>5,"có","")', 1]]), ["A1", "A2"]);
  });
});

describe("Phản biện Gemini vòng 2 (5/12/2026)", () => {
  it("1. center_across kèm horizontal_alignment: cách căn người dùng chọn thắng", () => {
    // CỐ Ý SAI theo bản cũ: vùng Center bị đè thành CenterAcrossSelection dù người dùng chọn Right
    assert.strictEqual(alignAfterUnmerge("Center", "Right"), "Right");
    assert.strictEqual(alignAfterUnmerge("General", "Left"), "Left");
    assert.strictEqual(alignAfterUnmerge("Center"), "CenterAcrossSelection");
    assert.strictEqual(alignAfterUnmerge("Right"), null);
    const m = centerAcrossMessage([{ area: parseArea("A1:D1")!, align: "Center", center: false }], "Right");
    assert.match(m, /căn theo yêu cầu: Right/);
    assert.doesNotMatch(m, /Căn giữa qua vùng chọn/);
  });

  it("2. câu kết quả tách: không đọc được căn cũ / căn phải / General chứa số / căn trái", () => {
    const d = (a: string, align: any, value?: any) => ({ area: parseArea(a)!, align, center: false, value });
    const m = centerAcrossMessage([d("A1:B1", undefined), d("A2:B2", "Right", "Tổng"), d("A3:B3", "General", 1500), d("A4:B4", "General", "Tên"), d("A5:B5", "Left", "x")]);
    assert.match(m, /^bỏ trộn 5 vùng: /);
    assert.match(m, /2 vùng căn trái chỉ bỏ trộn, giữ căn lề \(A4:B4, A5:B5\)/);
    assert.match(m, /1 vùng căn phải chỉ bỏ trộn, giữ căn lề \(A2:B2\) — chữ dời về mép phải ô đầu/);
    assert.match(m, /1 vùng chứa số \(căn General nên số nằm bên phải\) chỉ bỏ trộn \(A3:B3\) — số vẫn căn phải nhưng dời về mép ô đầu/);
    assert.match(m, /1 vùng không đọc được căn cũ chỉ bỏ trộn, giữ căn lề \(A1:B1\)/);
    // CỐ Ý SAI theo bản cũ: vùng không đọc được căn cũ bị gọi là "căn trái"
    assert.doesNotMatch(centerAcrossMessage([d("A1:B1", undefined)]), /căn trái/);
  });

  it("3. tiêu đề nhiều tầng: chuỗi vùng trộn nối đuôi (A1:A3, B3:B5, C5:C7) không kéo phần tiêu đề xuống thân bảng", () => {
    const values: any[][] = [
      ["STT", "Họ và tên", "Thửa", "Tiền"],
      ["", "Họ", "Số", "Đồng"],
      ["", "", "", ""],
      ...Array.from({ length: 6 }, (_, i) => [i + 1, `Người ${i + 1}`, `T${i + 1}`, i * 10]),
    ];
    values[2] = ["", "Tên", "Tờ", "VNĐ"];
    const merges = ["A1:A3", "B3:B5", "C5:C7"].map((a) => parseArea(a)!);
    const r = checkTable({ values, origin: { row: 0, col: 0 }, merges });
    const body = r.issues.filter((i) => i.kind === "merged_cells").flatMap((i) => i.cells);
    // A1:A3 là tiêu đề ba tầng (không báo); B3:B5 và C5:C7 chạm xuống dữ liệu → báo (bản cũ nới top theo chuỗi nên bỏ sót cả hai)
    assert.deepStrictEqual(body.sort(), ["B3:B5", "C5:C7"]);
    assert.ok(!body.includes("A1:A3"));
  });

  it("4. snapshotMany giữ values vì câu kết quả cần biết vùng General chứa số (xem ca 2); Hoàn tác không dùng values", () => {
    const src = fs.readFileSync(path.join(__dirname, "../../src/office/excelCore.ts"), "utf8");
    const undo = src.slice(src.indexOf("export function restoreThenMerge"), src.indexOf("export function restoreThenMerge") + 2000);
    assert.doesNotMatch(undo, /\.values/, "Hoàn tác trả bằng formulas, không ghi values");
    const tools = fs.readFileSync(path.join(__dirname, "../../src/office/excelTools.ts"), "utf8");
    assert.match(tools, /value: mergeSnaps\[i\]\?\.values\?\.\[0\]\?\.\[0\]/, "values của bản chụp phải được dùng cho câu kết quả");
  });

  it("5. periodOf dùng RegExp mức mô-đun, gọi lặp không lệch kết quả (RegExp có cờ g sẽ trả xen kẽ null)", () => {
    for (let k = 0; k < 4; k++) assert.strictEqual(periodOf("Năm 3"), 3);
    const src = fs.readFileSync(path.join(__dirname, "../../src/core/modelaudit.ts"), "utf8");
    const body = src.slice(src.indexOf("export function periodOf"), src.indexOf("export function periodOf") + 400);
    assert.doesNotMatch(body.slice(0, body.indexOf("\n}")), /new RegExp/, "không dựng RegExp trong thân periodOf");
  });
});

describe("Kiểm định ChatGPT (5/12/2026)", () => {
  const addrOf = (c: number, r: number) => {
    let s = "";
    for (let n = c + 1; n > 0; n = Math.floor((n - 1) / 26)) s = String.fromCharCode(65 + ((n - 1) % 26)) + s;
    return `${s}${r + 1}`;
  };
  /** Cột D = dòng tiền D4:D9 (D4 = −1000), cột C = nhãn kỳ, H1 = lãi suất; công thức ở F4 */
  const sheetOf = (labels: any[], title: any = "Năm") => {
    const values: any[][] = Array.from({ length: 10 }, () => Array(8).fill(""));
    values[0][7] = 0.1;
    values[2][2] = title;
    const flows = [-1000, 300, 400, 500, 200, 100];
    flows.forEach((v, i) => {
      values[3 + i][3] = v;
      values[3 + i][2] = labels[i];
    });
    return values;
  };
  const audit = (formula: string, values: any[][], sheet = "Dòng tiền") => {
    const formulas = values.map((r) => r.slice());
    formulas[3][5] = formula;
    return auditModel({ r1c1: formulas, formulas, values, sheet, origin: { col: 0, row: 0 }, addr: addrOf }).findings.filter((f) => f.kind === "npv_year0");
  };
  const K0 = [0, 1, 2, 3, 4, 5];

  it("1. gợi ý giữ dấu $ (tuyệt đối, hỗn hợp, tham chiếu kèm tên sheet)", () => {
    assert.strictEqual(audit("=NPV($H$1,$D$4:$D$9)", sheetOf(K0))[0]?.suggestion, "=$D$4+NPV($H$1,$D$5:$D$9)");
    assert.strictEqual(audit("=NPV(H$1,D$4:D$9)", sheetOf(K0))[0]?.suggestion, "=D$4+NPV(H$1,D$5:D$9)");
    assert.strictEqual(audit("=NPV($H1,$D4:$D9)", sheetOf(K0))[0]?.suggestion, "=$D4+NPV($H1,$D5:$D9)");
    assert.strictEqual(audit("=NPV(H1,$D$4:D9)", sheetOf(K0))[0]?.suggestion, "=$D$4+NPV(H1,$D$5:D9)");
    assert.strictEqual(audit("=NPV('Dòng tiền'!$H$1,'Dòng tiền'!$D$4:$D$9)", sheetOf(K0))[0]?.suggestion, "='Dòng tiền'!$D$4+NPV('Dòng tiền'!$H$1,'Dòng tiền'!$D$5:$D$9)");
    // CỐ Ý SAI theo bản cũ: bỏ mất $ → chép công thức sang ô khác sẽ lệch vùng
    assert.notStrictEqual(audit("=NPV($H$1,$D$4:$D$9)", sheetOf(K0))[0]?.suggestion, "=D4+NPV($H$1,D5:D9)");
    // Sheet khác (không đọc được giá trị) → không báo
    assert.strictEqual(audit("=NPV(H1,'Sheet khác'!$D$4:$D$9)", sheetOf(K0)).length, 0);
  });

  it("3. chỉ đoán theo độ lớn → câu hỏi, level possible; có nhãn kỳ 0 → khẳng định, không có level", () => {
    const sure = audit("=NPV(H1,D4:D9)", sheetOf(K0))[0];
    assert.ok(sure && sure.level === undefined && /NPV\(\) coi giá trị đầu tiên/.test(sure.detail));
    const guess = audit("=NPV(H1,D4:D9)", sheetOf(["", "", "", "", "", ""], ""))[0];
    assert.ok(guess, "phải báo (ô đầu lớn hơn hẳn)");
    assert.strictEqual(guess.level, "possible");
    assert.match(guess.detail, /có thể dòng tiền đầu là khoản đầu tư năm 0 — kiểm tra lại/);
    assert.doesNotMatch(guess.detail, /NPV\(\) coi giá trị đầu tiên là cuối kỳ 1 nên/);
  });

  it("5. dãy số trơn 1, 2, 3… bên trái không có tiêu đề kỳ là cột STT, không phải nhãn kỳ", () => {
    // CỐ Ý SAI theo bản cũ: cột STT 1..6 bị coi là "kỳ 1" → bỏ qua, không báo dù D4 = −1000 lớn hơn hẳn
    const stt = audit("=NPV(H1,D4:D9)", sheetOf([1, 2, 3, 4, 5, 6], "STT"));
    assert.strictEqual(stt.length, 1);
    assert.strictEqual(stt[0].level, "possible");
    // Tiêu đề "Năm" / "Kỳ" ở đầu cột → là dãy kỳ từ 1 → không báo
    assert.strictEqual(audit("=NPV(H1,D4:D9)", sheetOf([1, 2, 3, 4, 5, 6], "Năm")).length, 0);
    assert.strictEqual(audit("=NPV(H1,D4:D9)", sheetOf([1, 2, 3, 4, 5, 6], "Kỳ")).length, 0);
    // Nhãn có chữ dính kèm ("Năm 1") tính ngay, không cần tiêu đề
    assert.strictEqual(audit("=NPV(H1,D4:D9)", sheetOf(["Năm 1", "Năm 2", "Năm 3", "Năm 4", "Năm 5", "Năm 6"], "")).length, 0);
    // Dãy số trơn từ 0: là kỳ 0 dù không có tiêu đề → khẳng định
    const z = audit("=NPV(H1,D4:D9)", sheetOf(K0, ""));
    assert.ok(z.length === 1 && z[0].level === undefined);
  });

  it("2. Hoàn tác bỏ trộn: chỉ trộn lại vùng đã trả được nội dung, câu báo nêu đúng vùng lỗi", () => {
    const snaps = [parseArea("A1:D1"), parseArea("F1:H1"), parseArea("A3:C3")];
    const merges = snaps.map((s) => s!);
    const all = remergePlan(snaps, new Set([0, 1, 2]), merges);
    assert.strictEqual(all.skipped.length, 0);
    assert.strictEqual(partialUndoMessage({ content: [], format: [], skipped: [], mergeFailed: [] }), null);
    // CỐ Ý SAI: bản chụp F1:H1 trả nội dung lỗi → không trộn lại F1:H1, câu báo "Hoàn tác một phần"
    const p = remergePlan(snaps, new Set([0, 2]), merges);
    assert.deepStrictEqual(p.merge.map(areaAddress), ["A1:D1", "A3:C3"]);
    assert.deepStrictEqual(p.skipped.map(areaAddress), ["F1:H1"]);
    const msg = partialUndoMessage({ content: ["F1:H1"], format: ["A3:C3"], skipped: p.skipped, mergeFailed: [] });
    assert.match(msg!, /^Hoàn tác một phần: không trả lại được nội dung F1:H1; không trả lại được định dạng A3:C3; không trộn lại F1:H1/);
    // Một bản chụp cả vùng (kèm định dạng khác) chứa mọi vùng trộn
    const whole = remergePlan([parseArea("A1:H5")], new Set([0]), merges);
    assert.strictEqual(whole.merge.length, 3);
  });

  it("4. ngưỡng Hoàn tác: tổng ô các vùng trộn trong một lệnh; excelRisk xét cả mục trong more", () => {
    assert.strictEqual(centerAcrossTooBig([parseArea("A1:ZZ1")!, parseArea("A2:ZZ2")!, parseArea("A3:ZZ3")!, parseArea("A4:ZZ4")!, parseArea("A5:ZZ5")!, parseArea("A6:ZZ6")!, parseArea("A7:ZZ7")!, parseArea("A8:ZZ8")!, parseArea("A9:ZZ9")!, parseArea("A10:ZZ10")!, parseArea("A11:ZZ11")!, parseArea("A12:ZZ12")!, parseArea("A13:ZZ13")!, parseArea("A14:ZZ14")!, parseArea("A15:ZZ15")!], 10000), true, "15 vùng × 702 ô: từng vùng < 10.000 nhưng tổng > 10.000");
    // CỐ Ý SAI theo bản cũ: mục trong more có center_across kèm in đậm không được kiểm cỡ vùng
    const items = centerAcrossRiskItems({ address: "A1:B2", bold: true, sheet: "S", more: [{ address: "A1:Z900", center_across: true, bold: true }, { address: "C1:D1", center_across: true }] });
    assert.deepStrictEqual(items, [{ address: "A1:Z900", sheet: "S" }]);
    assert.deepStrictEqual(centerAcrossRiskItems({ address: "A1:D4", center_across: true, fill_color: "#FFFF00" }), [{ address: "A1:D4", sheet: undefined }]);
    assert.deepStrictEqual(centerAcrossRiskItems({ address: "A1:D4", center_across: true }), [], "chỉ bỏ trộn: chụp riêng các vùng trộn, không hỏi");
  });
});
