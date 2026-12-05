/** Bảng, ảnh tràn vùng trình bày; bảng dài chưa lặp hàng tiêu đề (src/core/pageobjects.ts, đợt kiểm định văn phòng 5/12/2026).
 *  Mỗi luật có ca PHẢI bắt và ca giống mà KHÔNG được bắt. */
import * as assert from "assert";
import { describeCall } from "../../src/office/tools";
import {
  LONG_TABLE_ROWS,
  MIN_PIC_ROOM,
  PageObj,
  WIDTH_TOL_PT,
  applyOrRollback,
  fitChangedCount,
  fitErrorMessage,
  fitPlan,
  fitUndo,
  fitUndoPlan,
  fullScale,
  headerUndo,
  inChunks,
  keepHeaderNote,
  needsHeader,
  objectWarnings,
  oddIndent,
  okWidth,
  pictureRoom,
  restoreEach,
  rowsPartial,
  rowsWidth,
  runThenRestore,
  setPageResult,
  tableHeaderXml,
  tableWidthBefore,
  tooWide,
  unmeasuredFixNote,
  unmeasuredNote,
} from "../../src/core/pageobjects";

// Vùng trình bày A4 lề 30 / 15 mm ≈ 165 mm ≈ 467,7 pt
const C = 467.7;
const tbl = (o: Partial<PageObj> = {}): PageObj => ({ kind: "table", n: 1, p: 3, width: 400, content: C, rows: 3, headerRows: 0, ...o });
const pic = (o: Partial<PageObj> = {}): PageObj => ({ kind: "picture", n: 1, p: 8, width: 300, content: C, ...o });

describe("Bảng, ảnh tràn lề (pageobjects.ts)", () => {
  it("bắt bảng và ảnh rộng hơn vùng trình bày quá sai số", () => {
    assert.ok(tooWide(tbl({ width: 700 })));
    assert.ok(tooWide(pic({ width: C + WIDTH_TOL_PT + 0.5 })));
    const w = objectWarnings([tbl({ width: 700 }), pic({ n: 2, width: 600 })]);
    assert.deepStrictEqual(w.map((x) => [x.what, x.element, x.p]), [["table_width", "Bảng 1", 3], ["picture_width", "Ảnh 2", 8]]);
    assert.match(w[0].actual, /mm$/);
    assert.match(w[0].expected, /165/);
  });

  it("không bắt: vừa khít, lệch trong sai số, bảng không viền, bảng lồng, ảnh trong ô, chưa đo được vùng trình bày", () => {
    for (const o of [
      tbl({ width: C }),
      tbl({ width: C + WIDTH_TOL_PT }),
      pic({ width: C + 1 }),
      tbl({ width: 700, borderless: true }),
      tbl({ width: 700, nested: true }),
      pic({ width: 700, inCell: true }),
      tbl({ width: 700, content: 0 }),
    ]) {
      assert.strictEqual(tooWide(o), false, JSON.stringify(o));
      assert.deepStrictEqual(objectWarnings([o]), [], JSON.stringify(o));
    }
  });

  it("bảng có viền từ 10 hàng mà chưa lặp hàng tiêu đề thì báo", () => {
    assert.ok(needsHeader(tbl({ rows: LONG_TABLE_ROWS })));
    const w = objectWarnings([tbl({ rows: 25 })]);
    assert.deepStrictEqual(w.map((x) => x.what), ["table_header"]);
    assert.match(w[0].actual, /25 hàng/);
  });

  it("không báo hàng tiêu đề: 9 hàng, đã có hàng tiêu đề, bảng không viền (khối ký), bảng lồng, ảnh", () => {
    for (const o of [
      tbl({ rows: LONG_TABLE_ROWS - 1 }),
      tbl({ rows: 30, headerRows: 1 }),
      tbl({ rows: 30, borderless: true }),
      tbl({ rows: 30, nested: true }),
      tbl({ rows: 30, headerRows: -1 }),
      pic({ rows: 30 }),
    ]) assert.strictEqual(needsHeader(o), false, JSON.stringify(o));
  });

  it("kế hoạch sửa: hệ số thu nhỏ để vừa (không vượt), hàng tiêu đề cho bảng dài; vị trí theo danh sách đầu vào", () => {
    const objs = [tbl({ width: 300 }), tbl({ n: 2, width: 700, rows: 12 }), pic({ width: 935.4 }), tbl({ n: 3, width: 700, borderless: true })];
    const plan = fitPlan(objs);
    assert.deepStrictEqual(plan.map((s) => s.k), [1, 2]);
    assert.strictEqual(plan[0].header, true);
    for (const s of plan) {
      const o = objs[s.k];
      assert.ok(s.scale! < 1 && o.width * s.scale! <= o.content, `k=${s.k}`);
      assert.ok(o.width * s.scale! > o.content - 0.5, `thu quá tay k=${s.k}`);
    }
    assert.ok(Math.abs(plan[1].scale! - 0.5) < 0.001);
  });

  it("đã vừa thì kế hoạch rỗng (chạy lại không đổi gì)", () => {
    assert.deepStrictEqual(fitPlan([tbl({ width: C, rows: 12, headerRows: 1 }), pic({ width: 200 })]), []);
  });

  // OOXML theo đo 5/12/2026: bảng mới chèn có tblLook firstRow="1" nhưng KHÔNG có <w:tblHeader/>
  const row = (hdr = "") => `<w:tr>${hdr ? `<w:trPr>${hdr}</w:trPr>` : ""}<w:tc><w:p/></w:tc></w:tr>`;
  const table = (look: string, rows: string[]) => `<w:tbl><w:tblPr><w:tblStyle w:val="TableGrid"/>${look}</w:tblPr><w:tblGrid/>${rows.join("")}</w:tbl>`;
  const pkg = (inner: string) => `<pkg:package><pkg:part><w:document><w:body>${inner}<w:sectPr/></w:body></w:document></pkg:part><pkg:part><w:styles><w:tblHeader/></w:styles></pkg:part></pkg:package>`;
  const LOOK_ON = `<w:tblLook w:val="04A0" w:firstRow="1" w:lastRow="0"/>`;

  it("OOXML: đếm hàng lặp tiêu đề thật (<w:tblHeader/>), không theo kiểu dáng hàng đầu; đọc kiểu dáng", () => {
    assert.deepStrictEqual(tableHeaderXml(pkg(table(LOOK_ON, [row(), row(), row()]))), { repeat: 0, firstRowLook: true });
    assert.deepStrictEqual(tableHeaderXml(pkg(table(LOOK_ON, [row("<w:tblHeader/>"), row(), row()]))), { repeat: 1, firstRowLook: true });
    assert.deepStrictEqual(tableHeaderXml(pkg(table(`<w:tblLook w:val="0480" w:firstRow="0"/>`, [row("<w:tblHeader/>"), row("<w:tblHeader/>"), row()]))), { repeat: 2, firstRowLook: false });
    // tblLook dạng cũ chỉ có w:val (bit 0x0020 = hàng đầu)
    assert.strictEqual(tableHeaderXml(pkg(table(`<w:tblLook w:val="04A0"/>`, [row()]))).firstRowLook, true);
    assert.strictEqual(tableHeaderXml(pkg(table(`<w:tblLook w:val="0480"/>`, [row()]))).firstRowLook, false);
    assert.strictEqual(tableHeaderXml(pkg(table("", [row()]))).firstRowLook, null);
  });

  it("OOXML: không đếm tblHeader đã tắt, trong bảng lồng, hay ở phần kiểu (styles)", () => {
    assert.strictEqual(tableHeaderXml(pkg(table(LOOK_ON, [row(`<w:tblHeader w:val="0"/>`), row(`<w:tblHeader w:val="false"/>`)]))).repeat, 0);
    const nested = `<w:tr><w:tc>${table(`<w:tblLook w:firstRow="0"/>`, [row("<w:tblHeader/>")])}<w:p/></w:tc></w:tr>`;
    assert.deepStrictEqual(tableHeaderXml(pkg(table(LOOK_ON, [nested, row()]))), { repeat: 0, firstRowLook: true });
    // ca đối chứng: cùng bảng lồng nhưng hàng ngoài có tblHeader thì đếm 1
    assert.strictEqual(tableHeaderXml(pkg(table(LOOK_ON, [row("<w:tblHeader/>"), nested]))).repeat, 1);
  });

  it("Hoàn tác hàng tiêu đề: chỉ tắt khi kiểu dáng hàng đầu vốn tắt; bật hoặc không rõ thì giữ", () => {
    assert.strictEqual(headerUndo(false), "off");
    assert.strictEqual(headerUndo(true), "keep");
    assert.strictEqual(headerUndo(null), "keep");
    assert.strictEqual(headerUndo(undefined), "keep");
  });

  it("V9: nhãn word_set_page_format — chỉ fit_objects thì nhãn ngắn; kèm lề / khổ giấy thì nêu cả hai", () => {
    const d = (args: any) => describeCall({ id: "x", name: "word_set_page_format", args } as any);
    assert.strictEqual(d({ fit_objects: true }), "Thu bảng, ảnh tràn lề; lặp hàng tiêu đề bảng dài");
    assert.match(d({ fit_objects: true, left_mm: 30 }), /khổ giấy và lề.*thu bảng, ảnh/);
    assert.match(d({ fit_objects: true, a4: true }), /khổ giấy và lề.*thu bảng, ảnh/);
    assert.strictEqual(d({ left_mm: 30 }), "Đặt khổ giấy và lề theo chuẩn");
  });

  // Gemini rà độc lập 5/12/2026 (N5, N6, V4)
  it("N5: Hoàn tác bước chỉ thu bề rộng KHÔNG đụng hàng tiêu đề; bước bật lặp chỉ tắt lại khi kiểu dáng hàng đầu vốn tắt", () => {
    const o = tbl({ width: 700, rows: 12, firstRowLook: false });
    assert.deepStrictEqual(fitUndoPlan({ k: 0, scale: 0.6 }, o), { cells: true, headerOff: false });
    assert.deepStrictEqual(fitUndoPlan({ k: 0, header: true }, o), { cells: false, headerOff: true });
    assert.deepStrictEqual(fitUndoPlan({ k: 0, scale: 0.6, header: true }, { ...o, firstRowLook: true }), { cells: true, headerOff: false });
    assert.deepStrictEqual(fitUndoPlan({ k: 0, header: true }, { ...o, firstRowLook: null }), { cells: false, headerOff: false });
  });

  it("N6: Hoàn tác từng đối tượng độc lập — một cái lỗi không chặn cái sau, nêu tên cái không trả được", async () => {
    const done: string[] = [];
    const failed = await restoreEach([{ name: "bảng 1" }, { name: "ảnh 2" }, { name: "bảng 3" }], async (x) => {
      if (x.name === "ảnh 2") throw new Error("ItemNotFound");
      done.push(x.name);
    });
    assert.deepStrictEqual(failed, ["ảnh 2"]);
    assert.deepStrictEqual(done, ["bảng 1", "bảng 3"]);
  });

  it("V4: bề rộng ô không hữu hạn / không dương bị bỏ khi cộng (trước đây NaN làm mất cả cảnh báo)", () => {
    assert.strictEqual(rowsWidth([[100, NaN, 200], [150, 0, -5, 120]]), 300);
    assert.strictEqual(rowsWidth([]), 0);
    for (const v of [NaN, Infinity, 0, -1, "5", null]) assert.ok(!okWidth(v), String(v));
    assert.ok(tooWide(tbl({ width: rowsWidth([[400, NaN, 300]]) })));
  });

  it("V4: chỗ cho ảnh trừ thụt lề trái, phải và thụt dòng đầu dương của đoạn; thụt âm (treo) không cộng thêm", () => {
    assert.strictEqual(pictureRoom(C, 0, 0, 0), C);
    assert.strictEqual(pictureRoom(C, 36, 18, 28.35), C - 36 - 18 - 28.35);
    assert.strictEqual(pictureRoom(C, -18, undefined, -18), C);
    // ảnh vừa vùng trình bày nhưng đoạn thụt trái 1 cm: tràn
    assert.ok(tooWide(pic({ width: C, content: pictureRoom(C, 28.35, 0, 0) })));
  });

  // Gemini rà vòng 2 và ChatGPT rà 5/12/2026 — mỗi mục có ca cố ý sai phải trượt
  describe("Bảng, ảnh tràn lề — rà vòng 2 (Gemini, ChatGPT)", () => {
    it("G1: ảnh trong đoạn thụt lề bất thường (chỗ < 72 pt) hoặc bề rộng ảnh không đọc được thì KHÔNG thu; chỗ ≥ 72 pt thì thu", () => {
      const odd = pic({ width: 300, content: MIN_PIC_ROOM - 1 });
      assert.ok(tooWide(odd) && oddIndent(odd));
      assert.deepStrictEqual(fitPlan([odd]), []);
      assert.deepStrictEqual(fitPlan([pic({ width: Infinity })]), [], "bề rộng ảnh không hữu hạn: không chia");
      const ok = fitPlan([pic({ width: 300, content: MIN_PIC_ROOM })]);
      assert.ok(ok.length === 1 && ok[0].scale! > 0 && ok[0].scale! < 1);
      assert.ok(!oddIndent(tbl({ content: 50 })), "chỉ xét ảnh");
    });

    it("G4: hệ số thu tính lại theo MỌI hàng (hàng dưới rộng hơn mẫu thì thu thêm, không bao giờ thu ít đi)", () => {
      assert.strictEqual(fullScale(0.8, 400, 600), 0.6666);
      assert.strictEqual(fullScale(0.8, 400, 450), 0.8);
      assert.strictEqual(fullScale(0.5, 400, 600), 0.5);
      assert.strictEqual(fullScale(0.8, 400, NaN), 0.8);
      assert.strictEqual(fullScale(0.8, 0, 600), 0.8);
    });

    it("G4: nạp theo lô — cứ 600 phần tử một lần sync, phần lẻ cuối một lần, không có gì thì không sync", async () => {
      const run = async (n: number) => {
        let flushes = 0;
        const out = await inChunks(Array.from({ length: n }, (_, i) => i), (x) => x * 2, async () => void flushes++);
        return { flushes, len: out.length, last: out[n - 1] };
      };
      assert.deepStrictEqual(await run(1250), { flushes: 3, len: 1250, last: 2498 });
      assert.deepStrictEqual(await run(1200), { flushes: 2, len: 1200, last: 2398 });
      assert.deepStrictEqual(await run(5), { flushes: 1, len: 5, last: 8 });
      assert.strictEqual((await run(0)).flushes, 0);
    });

    it("G4 + C1: không có gì để trả thì không có bước Hoàn tác; có thì Hoàn tác xong NHẮN phần giữ lặp hàng tiêu đề", async () => {
      assert.strictEqual(fitUndo([], async () => undefined, [2]), null);
      const u = fitUndo([{ name: "bảng 1" }], async () => undefined, [2]);
      assert.ok(u);
      const m = await u!();
      assert.match(String(m), /Hoàn tác trả bề rộng; hàng tiêu đề lặp của bảng 2 vẫn giữ vì Office.js không tắt riêng được/);
      assert.strictEqual(await fitUndo([{ name: "bảng 1" }], async () => undefined, [])!(), undefined);
      // kiểu dáng hàng đầu không rõ (null) → giữ lặp → bảng đó vào danh sách giữ (fitUndoPlan không tắt)
      assert.strictEqual(fitUndoPlan({ k: 0, header: true }, tbl({ rows: 12, firstRowLook: null })).headerOff, false);
      assert.strictEqual(keepHeaderNote([]), "");
    });

    it("C1/C2: Hoàn tác — đối tượng lỗi thì nêu tên; không bật lại được Theo dõi thay đổi thì nhắn kèm", async () => {
      const warns: string[] = [];
      const u = fitUndo([{ name: "bảng 1" }, { name: "ảnh 2" }], async (x) => {
        if (x.name === "ảnh 2") throw new Error("ItemNotFound");
        warns.push("Không bật lại được Theo dõi thay đổi");
      }, [1], warns);
      await assert.rejects(u!(), /Không trả lại được ảnh 2.*Không bật lại được Theo dõi thay đổi/);
    });

    it("C2: lỗi giữa lượt ghi → trả lại mọi đối tượng đã chụp, báo cái đã trả và cái không trả được", async () => {
      const back: string[] = [];
      const olds = [{ name: "bảng 1" }, { name: "ảnh 2" }, { name: "bảng 3" }];
      await assert.rejects(
        applyOrRollback(async () => { throw new Error("GeneralException"); }, olds, async (x) => {
          if (x.name === "ảnh 2") throw new Error("ItemNotFound");
          back.push(x.name);
        }),
        (e: Error) => /lỗi giữa chừng \(GeneralException\)/.test(e.message) && /Đã trả lại bảng 1, bảng 3/.test(e.message) && /KHÔNG trả lại được ảnh 2/.test(e.message)
      );
      assert.deepStrictEqual(back, ["bảng 1", "bảng 3"]);
      let restored = 0;
      await applyOrRollback(async () => undefined, olds, async () => void restored++);
      assert.strictEqual(restored, 0, "ghi được thì không trả lại gì");
    });

    it("C2: bật lại Theo dõi thay đổi lỗi — KHÔNG che lỗi gốc, không nuốt kết quả; báo qua warn", async () => {
      const warns: string[] = [];
      const after = async () => { throw new Error("AccessDenied"); };
      await assert.rejects(runThenRestore(async () => { throw new Error("lỗi gốc"); }, after, (m) => warns.push(m)), /lỗi gốc/);
      assert.strictEqual(await runThenRestore(async () => 7, after, (m) => warns.push(m)), 7);
      assert.strictEqual(warns.length, 2);
      assert.match(warns[0], /Không bật lại được Theo dõi thay đổi \(AccessDenied\)/);
      let ran = 0;
      assert.strictEqual(await runThenRestore(async () => "x", async () => void ran++, (m) => warns.push(m)), "x");
      assert.strictEqual(ran, 1);
    });

    it("C3: bảng có ô không đọc được bề rộng — không đo đủ: không kết luận vừa, không tự thu, nêu trong ghi chú", () => {
      assert.ok(rowsPartial([[100, NaN, 200]]) && rowsPartial([[100], [0]]));
      assert.ok(!rowsPartial([[100, 200], [150]]) && !rowsPartial([]));
      const p = tbl({ width: 400, partial: true });
      assert.match(unmeasuredNote([p]), /Bảng 1: có ô không đọc được bề rộng \(không đo đủ\) — chưa kết luận/);
      assert.strictEqual(unmeasuredNote([tbl({ width: 400 })]), "", "đo đủ thì không ghi chú");
      assert.strictEqual(unmeasuredNote([tbl({ width: 400, partial: true, borderless: true })]), "", "bảng không viền không xét");
      // phần đo được đã tràn: chắc chắn tràn (bề rộng ô dương) → vẫn cảnh báo bề rộng, nhưng không tự thu
      const wide = tbl({ width: 700, partial: true });
      assert.deepStrictEqual(objectWarnings([wide]).map((w) => w.what), ["table_width"]);
      assert.strictEqual(unmeasuredNote([wide]), "");
      assert.deepStrictEqual(fitPlan([wide]), []);
      assert.deepStrictEqual(fitPlan([{ ...wide, rows: 12 }]).map((s) => [s.scale, s.header]), [[undefined, true]], "vẫn đặt lặp hàng tiêu đề");
      assert.match(unmeasuredFixNote([1, 3]), /^Không thu bảng 1, 3: có ô không đọc được bề rộng \(không đo đủ\)/);
      assert.strictEqual(unmeasuredFixNote([]), "");
    });

    it("C4: OOXML — chỉ đếm hàng tiêu đề liền nhau từ hàng 1; <w:tblHeader/> ở hàng giữa không tính", () => {
      const H = "<w:tblHeader/>";
      assert.strictEqual(tableHeaderXml(pkg(table(LOOK_ON, [row(), row(H), row()]))).repeat, 0);
      assert.strictEqual(tableHeaderXml(pkg(table(LOOK_ON, [row(H), row(), row(H)]))).repeat, 1);
      assert.strictEqual(tableHeaderXml(pkg(table(LOOK_ON, [row(H), row(H), row(), row(H)]))).repeat, 2);
      assert.strictEqual(tableHeaderXml(pkg(table(LOOK_ON, [row(`<w:tblHeader w:val="0"/>`), row(H)]))).repeat, 0);
      // hàng có thuộc tính khác trong trPr (trHeight) vẫn tách đúng hàng
      assert.strictEqual(tableHeaderXml(pkg(table(LOOK_ON, [row(`<w:trHeight w:val="400"/>${H}`), row(`<w:trHeight w:val="400"/>`)]))).repeat, 1);
    });

    it("C5: cảnh báo bảng dài là khuyến nghị — nên lặp hàng tiêu đề nếu hàng đầu là tiêu đề", () => {
      const w = objectWarnings([tbl({ rows: 25 })]);
      assert.match(w[0].expected, /^nên lặp hàng tiêu đề .*nếu hàng đầu là tiêu đề/);
    });
  });
});

describe("word_set_page_format — bước con lỗi (ChatGPT rà nd30check mục 9)", () => {
  const page = { note: "đã đặt lề 20/20/30/15 mm.", changed: true };
  it("thu bảng, ảnh lỗi sau khi đã đổi thể thức trang: KHÔNG ok, nêu phần đã làm và phần lỗi, nhắc Hoàn tác", () => {
    const r = setPageResult({ onlyFit: false, page, fit: null, fitError: "GeneralException" });
    assert.strictEqual(r.ok, false);
    assert.strictEqual(r.partial, true);
    assert.strictEqual(r.changed, true);
    assert.match(r.message, /Thể thức trang: đã đặt lề.*Thu bảng, ảnh LỖI: GeneralException.*ĐÃ đổi — nút Hoàn tác/);
    assert.match(r.brief, /đã đặt lại thể thức trang; thu bảng, ảnh LỖI/);
    // chỉ fit_objects mà lỗi: không có phần đã làm
    const only = setPageResult({ onlyFit: true, page: { note: "", changed: false }, fit: null, fitError: "x" });
    assert.deepStrictEqual([only.ok, only.partial, only.changed], [false, undefined, false]);
  });
  it("không lỗi: ok như trước", () => {
    const r = setPageResult({ onlyFit: false, page, fit: { note: "Thu vừa vùng trình bày: bảng 1.", changed: 1 } });
    assert.strictEqual(r.ok, true);
    assert.strictEqual(r.brief, "đã đặt lại thể thức trang; đã chỉnh 1 bảng/ảnh");
    assert.match(r.message, /^Thể thức trang: .*Thu vừa vùng trình bày: bảng 1\. Thay đổi này không ghi thành sửa đổi/);
    assert.strictEqual(setPageResult({ onlyFit: true, page: { note: "", changed: false }, fit: { note: "Không thu bảng, ảnh nào.", changed: 0 } }).brief, "không có bảng, ảnh cần chỉnh");
  });
});

describe("fit_objects — kiểm toán nhóm 2 (6/12/2026, Gemini/ChatGPT)", () => {
  it("6a. đếm đối tượng duy nhất: bảng vừa thu bề rộng vừa bật lặp hàng tiêu đề là MỘT", () => {
    const done = [
      { name: "bảng 1", text: "bảng 1: 200 → 165 mm" },
      { name: "bảng 1", text: "bảng 1: lặp hàng tiêu đề" },
      { name: "ảnh 2", text: "ảnh 2: 180 → 165 mm" },
    ];
    assert.strictEqual(fitChangedCount(done), 2);
    assert.strictEqual(fitChangedCount([]), 0);
  });

  it("6b. bề rộng báo: đọc đủ hàng thì theo hàng rộng nhất cả bảng, không theo mẫu 50 hàng đầu", () => {
    // Mẫu 50 hàng đầu rộng 500 pt, hàng 51 rộng 600 pt
    const full = [...Array.from({ length: 50 }, () => [250, 250]), [300, 300]];
    assert.strictEqual(tableWidthBefore(500, full), 600);
    // Không đọc đủ (bảng ngắn dùng mẫu) / số đo lạ: giữ bề rộng mẫu
    assert.strictEqual(tableWidthBefore(500), 500);
    assert.strictEqual(tableWidthBefore(500, [[0, -1]]), 500);
  });

  it("6c. lỗi giữa lô: lời lỗi nhắc bảng đã bật lặp hàng tiêu đề có thể không được trả lại", () => {
    const m = fitErrorMessage(new Error("Thu bảng, ảnh lỗi giữa chừng (GeneralException)."), ["Không bật lại được Theo dõi thay đổi.", "Không bật lại được Theo dõi thay đổi."], [2, 5]);
    assert.match(m, /^Thu bảng, ảnh lỗi giữa chừng \(GeneralException\)\. Không bật lại được Theo dõi thay đổi\. Bảng 2, 5: đã bật lặp hàng tiêu đề, có thể không được trả lại/);
    assert.strictEqual((m.match(/Theo dõi thay đổi/g) || []).length, 1, "cảnh báo trùng chỉ nêu một lần");
    // Không bảng nào giữ lặp hàng tiêu đề: không nhắc
    assert.strictEqual(fitErrorMessage(new Error("x"), [], []), "x");
  });
});
