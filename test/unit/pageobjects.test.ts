/** Bảng, ảnh tràn vùng trình bày; bảng dài chưa lặp hàng tiêu đề (src/core/pageobjects.ts, đợt kiểm định văn phòng 5/12/2026).
 *  Mỗi luật có ca PHẢI bắt và ca giống mà KHÔNG được bắt. */
import * as assert from "assert";
import { LONG_TABLE_ROWS, PageObj, WIDTH_TOL_PT, fitPlan, headerUndo, needsHeader, objectWarnings, tableHeaderXml, tooWide } from "../../src/core/pageobjects";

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
});
