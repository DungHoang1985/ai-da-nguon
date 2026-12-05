/* global Word */
/** Hai công cụ Word của Đợt 3 cho văn bản hành chính: dựng trọn một văn bản đúng thể thức theo bản vẽ của core/adminDoc.ts,
 *  và đặt thể thức trang (khổ giấy, lề, số trang). Các API dùng ở đây đã thăm dò trong Word 16/11/2026
 *  (kiem-thu/cdp-bai/tham-do-3-vbhc.js): ghi pageSetup, trường PAGE ở đầu trang, bảng không viền, viền dưới của đoạn (items[2]). */
import { ToolSpec } from "../core/agent/types";
import {
  ADMIN_PAGE,
  AdminDocPlan,
  DOC_TYPES,
  Para,
  adminDocBrief,
  planAdminDocument,
} from "../core/adminDoc";
import { PT_PER_MM, ptToMm } from "../core/pageformat";
import { SrcLine, reformatAdminDocument } from "../core/adminReformat";
import { fitObjects } from "./wordObjects";
import { guessLegacy, isUpperVariantFont, legacyFontEncoding, legacyToUnicode } from "../core/vn/vnlegacy";

const mm = (v: number) => v * PT_PER_MM;
const FONT = "Times New Roman";

export const WORD_ADMIN_SPECS: ToolSpec[] = [
  {
    name: "word_create_admin_document",
    description:
      "Build a complete Vietnamese administrative document (công văn, tờ trình, báo cáo, quyết định, nghị quyết, thông báo, giấy mời, biên bản, kế hoạch) or a contract (hop_dong) in the correct formal layout in ONE call: header, number, date, title, subject, Kính gửi, body, signatures, Nơi nhận. On an empty document also sets A4, margins, page number. ALWAYS use it instead of inserting parts by hand. body = content only, never the header, title, number, date or signature lines. Omit unknown facts (number, date, signer): blanks are left and reported; never invent.",
    parameters: {
      type: "object",
      properties: {
        doc_type: {
          type: "string",
          enum: DOC_TYPES as unknown as string[],
          description:
            "cong_van: no title line, subject shown as 'V/v …'. hop_dong: contract, two-party signatures.",
        },
        org: {
          type: "string",
          description:
            "Issuing organisation, full official name. Required except hop_dong (optional, top-left).",
        },
        parent_org: {
          type: "string",
          description:
            "Organisation directly above the issuing one, if any.",
        },
        number: {
          type: "string",
          description: "Normally omit.",
        },
        symbol: {
          type: "string",
          description:
            "e.g. 'TTr-ABC', 'ABC-PC'.",
        },
        place: { type: "string", description: "Place name, e.g. 'Hà Nội'." },
        date: {
          type: "string",
          description: "e.g. 'ngày 05 tháng 01 năm 2026'. Omit = blanks.",
        },
        title: {
          type: "string",
          description:
            "For 'khac'; contract name for hop_dong.",
        },
        subject: {
          type: "string",
          description: "Trích yếu (công văn: text after 'V/v').",
        },
        to: { type: "array", items: { type: "string" }, description: "'Kính gửi' addressees." },
        body: {
          type: "string",
          description:
            "One string, one paragraph per line. '# ' centred bold ('# QUYẾT ĐỊNH:'), '## ' bold ('## Điều 1. …'), whole line _underscored_ italic ('Căn cứ …;'). No other markdown.",
        },
        signer_authority: {
          type: "string",
          description:
            "Only TM./KT./TL./TUQ./Q. + name, e.g. 'TM. HỘI ĐỒNG QUẢN TRỊ', 'KT. TỔNG GIÁM ĐỐC'. Omit if head signs. hop_dong: default 'ĐẠI DIỆN BÊN B'.",
        },
        signer_title: {
          type: "string",
          description: "e.g. 'GIÁM ĐỐC'.",
        },
        signer_name: { type: "string" },
        left_signer_title: {
          type: "string",
          description: "Left signer (biên bản: 'THƯ KÝ'; hop_dong: Bên A).",
        },
        left_signer_name: { type: "string" },
        left_signer_authority: { type: "string", description: "hop_dong: default 'ĐẠI DIỆN BÊN A'." },
        recipients: {
          type: "array",
          items: { type: "string" },
          description: "Nơi nhận lines ('Như trên', 'Lưu: VT' auto-added).",
        },
        font_size: { type: "number", enum: [13, 14], description: "Body size (default 14; hop_dong 13)." },
        page_setup: {
          type: "boolean",
          description:
            "Set A4, margins, page number. Default: true only on an empty document.",
        },
        position: { type: "string", enum: ["end", "after_paragraph"], description: "Default end." },
        paragraph_index: { type: "number" },
        expect: {
          type: "string",
          description: "First ~30 characters of that paragraph.",
        },
      },
      required: ["doc_type", "body"],
    },
    write: true,
  },
  {
    name: "word_set_page_format",
    description:
      "Set paper and margins for the whole document (not tracked; undoable). Default: A4 portrait, top 20, bottom 20, left 30, right 20 mm.",
    parameters: {
      type: "object",
      properties: {
        top_mm: { type: "number" },
        bottom_mm: { type: "number" },
        left_mm: { type: "number" },
        right_mm: { type: "number" },
        a4: { type: "boolean", description: "A4 portrait. Default true." },
        page_number: {
          type: "boolean",
          description: "Top centre, hidden on page 1. Default false.",
        },
        fit_objects: { type: "boolean", description: "Fit wide tables/pictures to text width; header row on long tables. Alone: margins kept." },
      },
    },
    write: true,
  },
  {
    name: "word_reformat_admin_document",
    description:
      "Re-layout the admin document ALREADY open (messy order/format) to NĐ30 in ONE call, by code: finds every part, sorts Điều, converts TCVN3, fixes spacing and certain spelling, keeps wording, rebuilds tracked with A4 margins. Refuses if a word would be lost. Use instead of deleting and rebuilding. preview=true: no writing.",
    parameters: {
      type: "object",
      properties: {
        doc_type: { type: "string", enum: DOC_TYPES as unknown as string[], description: "Only if no title line." },
        font_size: { type: "number", enum: [13, 14] },
        preview: { type: "boolean" },
      },
    },
    write: true,
  },
];

type UndoStep = () => Promise<void>;
interface Deps {
  supports: (v: string, set?: string) => boolean;
  tracked: <T>(ctx: Word.RequestContext, fn: () => Promise<T>) => Promise<T>;
  resolvePara: (
    ctx: Word.RequestContext,
    index: any,
    expect?: string
  ) => Promise<{ p: Word.Paragraph; index: number }>;
}

interface PageOptions {
  topMm: number;
  bottomMm: number;
  leftMm: number;
  rightMm: number;
  a4: boolean;
  pageNumber: boolean;
}

/** Model yếu hay truyền "true", 1, "yes" thay cho true */
export const asBool = (v: any): boolean | undefined => {
  if (v === undefined || v === null || v === "") return undefined;
  if (typeof v === "boolean") return v;
  if (typeof v === "number") return v !== 0;
  const t = String(v).trim().toLowerCase();
  if (["true", "1", "yes", "y", "có", "co"].includes(t)) return true;
  if (["false", "0", "no", "n", "không", "khong"].includes(t)) return false;
  return undefined;
};

const num = (v: any, d: number, lo: number, hi: number) => {
  const n = Number(v);
  return Number.isFinite(n) && n >= lo && n <= hi ? n : d;
};

export function createWordAdminTools(d: Deps) {
  const names = new Set(WORD_ADMIN_SPECS.map((s) => s.name));

  /** Chạy với Theo dõi thay đổi tắt (thể thức trang và đầu trang không phải nội dung để duyệt), xong trả lại chế độ cũ */
  async function untracked<T>(ctx: Word.RequestContext, fn: () => Promise<T>): Promise<T> {
    if (!d.supports("1.4")) return fn();
    ctx.document.load("changeTrackingMode");
    await ctx.sync();
    const mode = ctx.document.changeTrackingMode;
    if (mode !== "Off") {
      ctx.document.changeTrackingMode = "Off" as any;
      await ctx.sync();
    }
    try {
      return await fn();
    } finally {
      if (mode !== "Off") {
        ctx.document.changeTrackingMode = mode;
        await ctx.sync();
      }
    }
  }

  /** Đặt khổ giấy, lề, số trang; trả mô tả và bước hoàn tác */
  async function applyPage(
    ctx: Word.RequestContext,
    o: PageOptions
  ): Promise<{ note: string; undo: UndoStep | null; changed: boolean }> {
    if (!d.supports("1.3", "WordApiDesktop")) {
      return {
        note: "Word trên máy này không cho add-in đặt lề và khổ giấy (cần WordApiDesktop 1.3): hãy đặt tay ở thẻ Layout.",
        undo: null,
        changed: false,
      };
    }
    return untracked(ctx, async () => {
      const secs = ctx.document.sections;
      secs.load("items");
      await ctx.sync();
      const setups = secs.items.slice(0, 30).map((s) => s.pageSetup);
      setups.forEach((p) =>
        p.load(
          "topMargin,bottomMargin,leftMargin,rightMargin,paperSize,orientation,pageWidth,pageHeight,differentFirstPageHeaderFooter"
        )
      );
      await ctx.sync();
      const before = setups.map((p) => ({
        top: p.topMargin,
        bottom: p.bottomMargin,
        left: p.leftMargin,
        right: p.rightMargin,
        w: p.pageWidth,
        h: p.pageHeight,
        orientation: String(p.orientation),
        first: p.differentFirstPageHeaderFooter,
      }));
      for (const p of setups) {
        if (o.a4) {
          p.orientation = "Portrait" as any;
          p.paperSize = "A4" as any;
        }
        p.topMargin = mm(o.topMm);
        p.bottomMargin = mm(o.bottomMm);
        p.leftMargin = mm(o.leftMm);
        p.rightMargin = mm(o.rightMm);
      }
      await ctx.sync();
      let numbered = false;
      let numberNote = "";
      if (o.pageNumber) {
        try {
          const first = secs.items[0];
          const h = first.getHeader("Primary" as any);
          h.load("text");
          // Đầu trang chỉ có ảnh hoặc hình (logo) thì chữ rỗng: phải đếm cả ảnh, hình, nếu không số trang và "trang đầu khác" làm mất logo
          const pics = h.inlinePictures;
          pics.load("items");
          const floats = d.supports("1.2", "WordApiDesktop") ? h.shapes : null;
          floats?.load("items");
          await ctx.sync();
          if (h.text.replace(/[\s\u0001-\u001f]/g, "") || pics.items.length || floats?.items.length)
            numberNote = " Đầu trang đang có nội dung nên không chèn số trang.";
          else {
            const hp = h.paragraphs.getFirst();
            hp.alignment = "Centered" as any;
            hp.getRange("Start").insertField("Start" as any, "Page" as any);
            hp.font.name = FONT;
            hp.font.size = 13;
            first.pageSetup.differentFirstPageHeaderFooter = true;
            await ctx.sync();
            numbered = true;
          }
        } catch (e: any) {
          numberNote = ` Không chèn được số trang (${e?.message || e}).`;
        }
      }
      const b0 = before[0];
      const same =
        !!b0 &&
        before.every(
          (b) =>
            Math.abs(b.top - mm(o.topMm)) < 0.5 &&
            Math.abs(b.bottom - mm(o.bottomMm)) < 0.5 &&
            Math.abs(b.left - mm(o.leftMm)) < 0.5 &&
            Math.abs(b.right - mm(o.rightMm)) < 0.5 &&
            (!o.a4 || (Math.abs(b.w - 595.3) < 1.5 && b.orientation === "Portrait"))
        );
      const undo: UndoStep = () =>
        Word.run(async (c2) =>
          untracked(c2, async () => {
            const ss = c2.document.sections;
            ss.load("items");
            await c2.sync();
            if (numbered) {
              ss.items[0].getHeader("Primary" as any).clear();
              await c2.sync();
            }
            ss.items.slice(0, before.length).forEach((s, k) => {
              const b = before[k];
              const p = s.pageSetup;
              if (o.a4) {
                p.orientation = b.orientation as any;
                p.pageWidth = b.w;
                p.pageHeight = b.h;
              }
              p.topMargin = b.top;
              p.bottomMargin = b.bottom;
              p.leftMargin = b.left;
              p.rightMargin = b.right;
              if (numbered && k === 0) p.differentFirstPageHeaderFooter = b.first;
            });
            await c2.sync();
          })
        );
      const was = b0
        ? `trước đó: trên ${ptToMm(b0.top)}, dưới ${ptToMm(b0.bottom)}, trái ${ptToMm(b0.left)}, phải ${ptToMm(b0.right)} mm`
        : "";
      return {
        note: `${o.a4 ? "A4 dọc, " : ""}lề trên ${o.topMm}, dưới ${o.bottomMm}, trái ${o.leftMm}, phải ${o.rightMm} mm${same ? " (đã đúng từ trước)" : was ? ` (${was})` : ""}${numbered ? "; số trang ở giữa đầu trang, ẩn ở trang 1" : ""}.${numberNote}`,
        undo: same && !numbered ? null : undo,
        changed: !same || numbered,
      };
    });
  }

  const pageOptions = (a: any, pageNumber: boolean): PageOptions => ({
    topMm: num(a.top_mm, ADMIN_PAGE.topMm, 5, 80),
    bottomMm: num(a.bottom_mm, ADMIN_PAGE.bottomMm, 5, 80),
    leftMm: num(a.left_mm, ADMIN_PAGE.leftMm, 5, 80),
    rightMm: num(a.right_mm, ADMIN_PAGE.rightMm, 5, 80),
    a4: asBool(a.a4) !== false,
    pageNumber,
  });

  /** Văn bản trống = không đoạn nào có chữ và không có bảng */
  async function isEmptyDoc(ctx: Word.RequestContext): Promise<{ empty: boolean; paras: number }> {
    const ps = ctx.document.body.paragraphs;
    ps.load("items/text");
    const ts = ctx.document.body.tables;
    ts.load("items");
    // Văn bản chỉ có ảnh, ô điền mẫu hay hình thì không phải "trống"
    const pics = ctx.document.body.inlinePictures;
    pics.load("items");
    const ccs = ctx.document.body.contentControls;
    ccs.load("items");
    const floats = d.supports("1.2", "WordApiDesktop") ? ctx.document.body.shapes : null;
    floats?.load("items");
    await ctx.sync();
    return {
      empty:
        !ts.items.length &&
        !pics.items.length &&
        !ccs.items.length &&
        !floats?.items.length &&
        ps.items.every((p) => !p.text.trim()),
      paras: ps.items.filter((p) => p.text.trim()).length,
    };
  }

  function fmt(p: Word.Paragraph, x: Para, widthMm: number, rules: { p: Word.Paragraph }[]) {
    p.font.name = FONT;
    p.font.size = x.size;
    p.font.bold = !!x.bold;
    p.font.italic = !!x.italic;
    p.font.underline = "None" as any;
    p.font.color = "#000000";
    // "Điều 1." đậm, phần lời văn sau chữ thường
    if (x.boldLead && !x.bold) {
      const hit = p.search(x.boldLead, { matchCase: true }).getFirstOrNullObject();
      hit.font.bold = true;
    }
    p.alignment = x.align as any;
    p.firstLineIndent = x.indent ? mm(10) : 0;
    p.spaceAfter = x.after || 0;
    p.spaceBefore = x.before || 0;
    p.lineSpacing = 12 * (x.line || 1);
    if (x.ruleMm) {
      const side = Math.max(0, (widthMm - x.ruleMm) / 2);
      p.leftIndent = mm(side);
      p.rightIndent = mm(side);
      rules.push({ p });
    } else {
      p.leftIndent = x.leftMm ? mm(x.leftMm) : 0;
      p.rightIndent = 0;
    }
  }

  async function build(
    ctx: Word.RequestContext,
    plan: AdminDocPlan,
    anchor: Word.Paragraph,
    where: "Before" | "After",
    textWidthMm: number,
    bag: { plain: Word.Paragraph[]; tables: Word.Table[] }
  ) {
    const rules: { p: Word.Paragraph }[] = [];
    // Ghi vào `bag` ngay khi chèn: nếu lỗi giữa chừng, bên gọi gỡ được phần đã chèn dở
    const plain = bag.plain;
    const tables = bag.tables;
    /** Định dạng làm SAU, khi Theo dõi thay đổi đã tắt: phần chèn là sửa đổi được theo dõi, còn định dạng của chính phần mới chèn
     *  không ghi thành một loạt sửa đổi "Formatted" riêng (xem ảnh thử 16/11/2026: mỗi đoạn một ô chú thích ở lề, rất rối khi duyệt) */
    const later: (() => void)[] = [];
    // Đoạn đứng ngay sau chỗ chèn (trước khi chèn): để nhận ra đoạn rỗng Word tự sinh sau bảng cuối (đo 23/11/2026 với phần ký
    // của hợp đồng: Word thêm một đoạn "Normal" rỗng sau bảng, không thuộc phần đã chèn nên Hoàn tác để sót)
    let nextAt: Word.Paragraph | null = null;
    if (d.supports("1.6") && plan.blocks[plan.blocks.length - 1]?.kind === "table") {
      nextAt = where === "Before" ? anchor : anchor.getNextOrNullObject();
      nextAt.load("uniqueLocalId,tableNestingLevel");
      await ctx.sync();
    }
    /** Đoạn rỗng Word sinh để ngăn bảng ký với một bảng có sẵn đứng ngay sau (giữ lại, Hoàn tác gỡ) */
    let sepId = "";
    // Chỗ chèn đứng ngay trước một bảng có sẵn: tự chèn đoạn ngăn TRƯỚC khi dựng, rồi dựng vào trước nó. Trông vào đoạn rỗng Word tự
    // sinh sau bảng ký là không chắc: Tự kiểm tra trên văn bản dựng bằng kiem-thu/soat-thu.mjs (5/12/2026) Word không sinh, bảng ký
    // dính vào bảng có sẵn ("số bảng tăng 1"); văn bản mới thì có sinh.
    if (where === "After" && nextAt && !nextAt.isNullObject && nextAt.tableNestingLevel > 0) {
      const sep = anchor.insertParagraph("", "After");
      sep.load("uniqueLocalId,isListItem");
      await ctx.sync();
      if (sep.isListItem) sep.detachFromList();
      sep.styleBuiltIn = "Normal" as any;
      await ctx.sync();
      sepId = sep.uniqueLocalId;
      nextAt = sep;
    }
    const nextId = nextAt && !nextAt.isNullObject ? nextAt.uniqueLocalId : "";
    let prev: Word.Paragraph | Word.Table | null = null;
    for (const b of plan.blocks) {
      if (b.kind === "table") {
        // Ô nhiều đoạn: đoạn sẵn có của ô mang chữ của đoạn CUỐI, các đoạn trước chèn "Before" nó (đã đo: "After" rơi sang ô kế)
        const values = b.rows.map((r) => [r[0][r[0].length - 1].text, r[1][r[1].length - 1].text]);
        const t: Word.Table = prev
          ? prev.insertTable(values.length, 2, "After", values)
          : anchor.insertTable(values.length, 2, where, values);
        later.push(() => {
          t.headerRowCount = 0;
          t.getBorder("All" as any).type = "None" as any;
          t.alignment = "Centered" as any;
          t.setCellPadding("Left" as any, 0);
          t.setCellPadding("Right" as any, 0);
          t.getCell(0, 0).columnWidth = mm(b.widths[0]);
          t.getCell(0, 1).columnWidth = mm(b.widths[1]);
        });
        b.rows.forEach((r, ri) =>
          r.forEach((cell, ci) => {
            let cur = t.getCell(ri, ci).body.paragraphs.getFirst();
            const last = cur;
            later.push(() => fmt(last, cell[cell.length - 1], b.widths[ci], rules));
            for (let k = cell.length - 2; k >= 0; k--) {
              const np = cur.insertParagraph(cell[k].text, "Before");
              later.push(() => fmt(np, cell[k], b.widths[ci], rules));
              cur = np;
            }
          })
        );
        prev = t;
        tables.push(t);
        await ctx.sync();
      } else {
        const p: Word.Paragraph = prev
          ? prev.insertParagraph(b.text, "After")
          : anchor.insertParagraph(b.text, where);
        later.push(() => {
          p.styleBuiltIn = "Normal" as any;
          fmt(p, b, textWidthMm, rules);
        });
        plain.push(p);
        prev = p;
      }
    }
    await ctx.sync();
    return { finish };

    async function finish() {
      later.forEach((f) => f());
      await ctx.sync();
      // Bảng là khối cuối: đoạn rỗng Word tự sinh ngay sau nó (không phải đoạn vốn có của văn bản) thì bỏ
      const lastBlock = plan.blocks[plan.blocks.length - 1];
      if (nextId && lastBlock?.kind === "table" && tables.length) {
        const extra = tables[tables.length - 1].getParagraphAfterOrNullObject();
        extra.load("text,uniqueLocalId,tableNestingLevel");
        await ctx.sync();
        // Chỉ bỏ khi ngay sau nó là đúng đoạn vốn đứng sau chỗ chèn, ngoài bảng: đoạn rỗng ngăn bảng ký với một bảng có sẵn của
        // người dùng thì giữ (bỏ đi là hai bảng dính nhau — soát mã 4.11.8, T2)
        let follows = false;
        if (!extra.isNullObject && extra.uniqueLocalId !== nextId && !extra.text.trim() && extra.tableNestingLevel === 0) {
          const nx = extra.getNextOrNullObject();
          nx.load("uniqueLocalId,tableNestingLevel");
          await ctx.sync();
          follows = !nx.isNullObject && nx.uniqueLocalId === nextId && nx.tableNestingLevel === 0;
          // Đoạn ngăn bảng ký với bảng có sẵn: giữ, nhưng ghi lại để Hoàn tác gỡ nó ngay sau khi gỡ bảng ký
          if (!follows) sepId = extra.uniqueLocalId;
        }
        if (follows) {
          extra.delete();
          await ctx.sync();
        }
      }
      // Đoạn chèn sau một mục danh sách thừa hưởng danh sách của nó: gỡ ra
      plain.forEach((p) => p.load("isListItem"));
      await ctx.sync();
      const inList = plain.filter((p) => p.isListItem);
      if (inList.length) {
        inList.forEach((p) => p.detachFromList());
        await ctx.sync();
      }
      // Đường kẻ = viền dưới của một đoạn rỗng (items: 0 trên, 1 trái, 2 dưới, 3 phải — đã đo)
      if (rules.length && d.supports("1.3", "WordApiDesktop")) {
        rules.forEach((r) => r.p.borders.load("items"));
        await ctx.sync();
        for (const r of rules) {
          const bottom = r.p.borders.items[2];
          if (!bottom) continue;
          bottom.lineStyle = "Single" as any;
          bottom.lineWidth = "Pt075" as any;
        }
        await ctx.sync();
      }
      // Định danh của thứ đã chèn — cho cách hoàn tác thay thế khi Word gộp phần chèn vào một sửa đổi có từ trước
      const made: { id: string; head: string; table: boolean }[] = [];
      if (d.supports("1.6")) {
        const marks: { p: Word.Paragraph; table: boolean }[] = [];
        // Theo đúng thứ tự trong văn bản: khi gỡ (từ cuối lên) không đoạn rỗng nào còn đứng ngay trước một bảng
        // (đã đo: xóa đoạn rỗng đứng ngay trước bảng thì Word giữ lại đoạn đó)
        let k = 0;
        let j = 0;
        for (const b of plan.blocks) {
          if (b.kind === "table")
            marks.push({ p: tables[k++].getCell(0, 0).body.paragraphs.getFirst(), table: true });
          else marks.push({ p: plain[j++], table: false });
        }
        marks.forEach((m) => m.p.load("uniqueLocalId,text"));
        await ctx.sync();
        marks.forEach((m) =>
          made.push({ id: m.p.uniqueLocalId, head: m.p.text.slice(0, 20), table: m.table })
        );
        // Gỡ từ cuối lên: đoạn ngăn đứng trước mục bảng ký trong danh sách → được gỡ ngay sau bảng ký
        if (sepId) made.splice(made.length - 1, 0, { id: sepId, head: "", table: false });
      }
      return { rules: rules.length, made };
    }
  }

  /** Gỡ hẳn các bảng và đoạn công cụ đã chèn (tìm theo định danh, đối chiếu chữ đầu); thứ không còn thì bỏ qua.
   *  `rep.left`: số đoạn còn đó nhưng chữ đầu đã khác (người dùng / AI đã sửa) nên không gỡ */
  const removeMade =
    (made: { id: string; head: string; table: boolean }[], rep?: { left: number }): UndoStep =>
    async () => {
      for (const m of made.slice().reverse()) {
        await Word.run(async (ctx) =>
          untracked(ctx, async () => {
            try {
              const p = ctx.document.getParagraphByUniqueLocalId(m.id);
              p.load("text");
              await ctx.sync();
              if (m.head ? !p.text.includes(m.head) : !!p.text.trim()) {
                if (rep) rep.left++;
                return;
              }
              if (m.table) p.parentTable.delete();
              else p.delete();
              await ctx.sync();
            } catch {
              /* đã không còn (sửa đổi đã bị từ chối) */
            }
          })
        );
      }
    };

  async function createDocument(
    a: any,
    extra: UndoStep[],
    inverse: UndoStep[],
    touched: string[],
    after: UndoStep[]
  ) {
    const plan = planAdminDocument({ ...a, year: new Date().getFullYear() });
    return Word.run(async (ctx) => {
      const state = await isEmptyDoc(ctx);
      const wantPage = asBool(a.page_setup) ?? state.empty;
      let pageNote = "";
      if (wantPage) {
        const pg = await applyPage(ctx, { ...pageOptions({}, true) });
        pageNote = ` Thể thức trang: ${pg.note}`;
        if (pg.undo) extra.push(pg.undo);
      }
      // Bề rộng vùng trình bày thật của trang (để canh đường kẻ dưới trích yếu)
      let width = 160;
      if (d.supports("1.3", "WordApiDesktop")) {
        const ps = ctx.document.sections.getFirst().pageSetup;
        ps.load("pageWidth,leftMargin,rightMargin");
        await ctx.sync();
        width = ptToMm(ps.pageWidth - ps.leftMargin - ps.rightMargin);
      }
      const bag = { plain: [] as Word.Paragraph[], tables: [] as Word.Table[] };
      const res = await (async () => {
        const built = await d.tracked(ctx, async () => {
          let anchor: Word.Paragraph;
          let where: "Before" | "After" = "After";
          if (a.position === "after_paragraph")
            anchor = (await d.resolvePara(ctx, a.paragraph_index, a.expect)).p;
          else if (state.empty) {
            anchor = ctx.document.body.paragraphs.getFirst();
            where = "Before";
          } else anchor = ctx.document.body.paragraphs.getLast();
          // Đã đo: chèn bảng ngay SAU một đoạn rỗng thì bảng nuốt đoạn đó và thứ tự bị đảo → gặp đoạn neo rỗng thì chèn TRƯỚC nó
          if (where === "After") {
            anchor.load("text");
            await ctx.sync();
            if (!anchor.text.trim()) where = "Before";
          }
          return build(ctx, plan, anchor, where, width, bag);
        });
        const res = await untracked(ctx, () => built.finish());
        return res;
      })().catch(async (e) => {
        // Lỗi giữa chừng: gỡ phần đã chèn dở (nếu không, model thử lại sẽ thành văn bản chèn đôi mà Hoàn tác không gỡ được)
        await untracked(ctx, async () => {
          bag.tables.forEach((t) => t.delete());
          await ctx.sync();
          bag.plain
            .slice()
            .reverse()
            .forEach((p) => p.delete());
          await ctx.sync();
        }).catch(() => undefined);
        throw e;
      });
      if (res.made.length) {
        // Hoàn tác = gỡ thẳng theo định danh (đứng trước bước trả lại thể thức trang trong danh sách, nên chạy sau nó)
        extra.push(removeMade(res.made));
        void inverse;
        void after;
        res.made.forEach((m) => touched.push(m.id));
      }
      const narrow =
        width < 150
          ? ` Lưu ý: vùng trình bày của trang chỉ rộng ${width} mm (chuẩn 160 mm), các bảng thể thức có thể tràn lề — đặt lại lề bằng word_set_page_format.`
          : "";
      return {
        ok: true,
        brief: adminDocBrief(plan),
        message: `Đã dựng văn bản đúng thể thức (ghi có theo dõi): phần đầu, ${plan.type === "cong_van" ? "V/v" : plan.type === "hop_dong" ? "tên hợp đồng" : "tên loại và trích yếu"}, nội dung ${plan.blocks.filter((b) => b.kind === "para").length} đoạn, ${plan.type === "hop_dong" ? "phần ký hai bên" : "phần ký và nơi nhận"}; ${res.rules} đường kẻ.${pageNote}${narrow}`,
        blanks: plan.blanks,
        ...(plan.notes.length ? { notes: plan.notes } : {}),
        ...(plan.foreign?.length
          ? {
              foreign_text: plan.foreign,
              fix_now: "Nội dung vừa dựng lẫn chữ không phải tiếng Việt (foreign_text: mỗi mục là cụm chữ lạ, trong ngoặc là chữ đứng trước để định vị). Trừ khi đó là tên riêng người dùng đưa, sửa NGAY từng cụm thành tiếng Việt bằng word_replace_text, find = chỉ cụm chữ lạ (không kèm phần trong ngoặc), trước khi trả lời.",
            }
          : {}),
        ...(plan.checks?.length
          ? {
              check_now: plan.checks,
              fix_now_checks:
                "Công cụ phát hiện các chỗ nghi sai ở check_now (thứ trong tuần lệch ngày, từ không phải tiếng Việt, quyền hạn ký…). Kiểm từng mục và sửa NGAY bằng word_replace_text hoặc word_set_paragraph_text trước khi trả lời; mục nào là tên riêng, thuật ngữ người dùng đưa thì giữ và nói rõ.",
            }
          : {}),
        next: "Báo người dùng các chỗ còn trống (blanks) cần điền trước khi ký; còn chỗ trống hoặc còn mục check_now chưa sửa thì KHÔNG nói văn bản đã sẵn sàng để ký. Muốn sửa câu chữ thì dùng word_set_paragraph_text trên đoạn tương ứng; không dựng lại cả văn bản. Phần đầu và phần ký là bảng không viền hai cột (các đoạn có trường cell khi đọc): bên trái và bên phải nằm ngang hàng nhau là đúng thể thức; bớt hay sửa một dòng ở đó thì chỉ xóa hoặc sửa đúng đoạn đó, không xóa rồi chèn lại để đổi chỗ.",
      };
    });
  }

  /** Đọc văn bản đang mở thành các dòng cho bộ tách (adminReformat.ts): chữ hiện tại, số tự đánh của danh sách, chuyển mã phông
   *  TCVN3/VNI; kèm các lý do không trình bày lại được (sửa đổi chờ duyệt, ảnh, ô điền mẫu, hình) */
  async function readForReformat(ctx: Word.RequestContext) {
    const body = ctx.document.body;
    const ps = body.paragraphs;
    ps.load("items/text,items/tableNestingLevel,items/isListItem,items/uniqueLocalId,items/font/name");
    const tc = body.getTrackedChanges();
    tc.load("items");
    const pics = body.inlinePictures;
    pics.load("items");
    const ccs = body.contentControls;
    ccs.load("items");
    const floats = d.supports("1.2", "WordApiDesktop") ? body.shapes : null;
    floats?.load("items");
    const comments = d.supports("1.4") ? body.getComments() : null;
    comments?.load("items");
    const notes = d.supports("1.5") ? [body.footnotes, body.endnotes] : [];
    notes.forEach((n) => n.load("items"));
    await ctx.sync();
    const block: string[] = [];
    if (comments?.items.length) block.push(`văn bản có ${comments.items.length} nhận xét — giải quyết hoặc xóa nhận xét trước (dựng lại sẽ mất chỗ neo của nhận xét)`);
    if (notes.some((n) => n.items.length)) block.push("văn bản có chú thích cuối trang / cuối văn bản — công cụ chưa dựng lại được chú thích");
    if (tc.items.length) block.push(`văn bản đang có ${tc.items.length} sửa đổi chờ duyệt — chấp nhận hoặc từ chối hết trước (thẻ Review), rồi trình bày lại`);
    if (pics.items.length || floats?.items.length) block.push("văn bản có ảnh hoặc hình (logo, chữ ký, con dấu) — công cụ chưa dựng lại được ảnh");
    if (ccs.items.length) block.push("văn bản có ô điền mẫu (content control) — điền xong hoặc gỡ ô rồi trình bày lại");
    const lists = ps.items.map((p) => (p.isListItem ? p.listItemOrNullObject : null));
    lists.forEach((l) => l?.load("listString"));
    await ctx.sync();
    let converted = 0;
    const src: SrcLine[] = ps.items.map((p, i) => {
      let t = p.text || "";
      const font = String(p.font.name || "");
      const enc = legacyFontEncoding(font) || guessLegacy(t);
      if (enc && t.trim()) {
        const u = legacyToUnicode(t, enc, isUpperVariantFont(font));
        if (u !== t) {
          converted++;
          t = u;
        }
      }
      const li = lists[i];
      let ls = li && !li.isNullObject ? String(li.listString || "").trim() : "";
      // Dấu đầu dòng không phải chữ / số (•, ký tự Symbol U+F0B7…) → "-" để bộ tách nhận ra gạch đầu dòng (Nơi nhận, Kính gửi)
      if (ls && !/[\p{L}\p{N}]/u.test(ls)) ls = "-";
      return { text: ls ? `${ls} ${t}` : t, table: p.tableNestingLevel > 0 ? 0 : -1 };
    });
    return { src, ids: ps.items.map((p) => p.uniqueLocalId), count: ps.items.filter((p) => p.text.trim()).length, block, converted };
  }

  /** Trình bày lại văn bản đang mở (2/12/2026): mã đọc, tách, dựng lại bằng cùng bản vẽ với word_create_admin_document; bản mới chèn
   *  ở đầu (có theo dõi), cả phần cũ xóa có theo dõi. Hoàn tác: gỡ phần mới theo định danh, từ chối các chỗ xóa ở đoạn cũ, trả thể thức trang. */
  async function reformatDocument(a: any, extra: UndoStep[], touched: string[]) {
    return Word.run(async (ctx) => {
      if (!d.supports("1.6")) throw new Error("Cần Word hỗ trợ WordApi 1.6 (Word 365 / 2021 trở lên) để trình bày lại có theo dõi và hoàn tác được.");
      const rd = await readForReformat(ctx);
      if (rd.block.length) throw new Error(`Chưa trình bày lại được: ${rd.block.join("; ")}.`);
      if (!rd.count) throw new Error("Văn bản đang trống: dùng word_create_admin_document để soạn mới.");
      const r = reformatAdminDocument(rd.src, { docType: a.doc_type, fontSize: Number(a.font_size) === 13 ? 13 : undefined, year: new Date().getFullYear() });
      const fixes = (rd.converted ? [`chuyển mã TCVN3/VNI → Unicode ${rd.converted} đoạn`] : []).concat(r.fixes);
      if (r.refuse.length) throw new Error(`Chưa trình bày lại tự động được: ${r.refuse.join("; ")}. Không ghi gì.`);
      if (r.tableBody.length)
        throw new Error(`Văn bản có bảng nội dung (${r.tableBody.slice(0, 3).map((x) => `“${x.slice(0, 40)}”`).join(", ")}…): công cụ chưa dựng lại được bảng nội dung — trình bày lại bằng tay hoặc tách bảng ra trước.`);
      if (r.missing.length)
        throw new Error(`Dựng lại sẽ mất chữ (${r.missing.join(", ")}) nên KHÔNG ghi gì. Báo người dùng; không tự xóa văn bản để dựng lại.`);
      const parts = {
        doc_type: r.type,
        org: r.input.org,
        ...(r.input.parent_org ? { parent_org: r.input.parent_org } : {}),
        number: r.input.number || "(để trống)",
        symbol: r.input.symbol || "",
        place_date: r.input.place || r.input.date ? `${r.input.place || "…"}, ${r.input.date || "…"}` : "(để trống)",
        subject: r.input.subject || "",
        signer: [r.input.signer_authority, r.input.signer_title, r.input.signer_name].filter(Boolean).join(" / "),
        recipients: r.input.recipients || [],
        body_lines: String(r.input.body || "").split("\n").length,
      };
      const common = {
        parts,
        fixes,
        ...(r.unplaced.length ? { unplaced: r.unplaced.map((x) => x.slice(0, 80)) } : {}),
        blanks: r.plan.blanks,
        ...(r.plan.notes.length ? { notes: r.plan.notes } : {}),
        ...(r.plan.checks?.length ? { check_now: r.plan.checks } : {}),
      };
      if (asBool(a.preview) === true)
        return { ok: true, preview: true, ...common, message: `Xem trước trình bày lại: ${r.type}, ${parts.body_lines} dòng nội dung, ${fixes.length} chỗ sửa chữ; chưa ghi gì.` };

      const pg = await applyPage(ctx, pageOptions({}, true));
      if (pg.undo) extra.push(pg.undo);
      let width = 160;
      if (d.supports("1.3", "WordApiDesktop")) {
        const ps = ctx.document.sections.getFirst().pageSetup;
        ps.load("pageWidth,leftMargin,rightMargin");
        await ctx.sync();
        width = ptToMm(ps.pageWidth - ps.leftMargin - ps.rightMargin);
      }
      const bag = { plain: [] as Word.Paragraph[], tables: [] as Word.Table[] };
      const anchorBox: { p: Word.Paragraph | null } = { p: null };
      const res = await (async () => {
        const built = await d.tracked(ctx, async () => {
          // Đoạn neo rỗng ở ĐẦU thân văn bản (kể cả khi đoạn đầu nằm trong bảng): bản mới chèn trước nó, phần cũ tính từ nó tới hết
          const anchor = ctx.document.body.insertParagraph("", "Start");
          anchor.load("uniqueLocalId");
          anchorBox.p = anchor;
          await ctx.sync();
          return build(ctx, r.plan, anchor, "Before", width, bag);
        });
        return untracked(ctx, () => built.finish());
      })().catch(async (e) => {
        // Dựng hỏng giữa chừng: gỡ phần đã chèn và đoạn neo (ngoài theo dõi) — văn bản về như cũ
        await untracked(ctx, async () => {
          bag.tables.forEach((t) => t.delete());
          await ctx.sync();
          bag.plain.slice().reverse().forEach((p) => p.delete());
          anchorBox.p?.delete();
          await ctx.sync();
        }).catch(() => undefined);
        throw e;
      });
      // Xóa có theo dõi toàn bộ phần cũ: từ đoạn cũ ĐẦU TIÊN (theo định danh) tới cuối thân văn bản. Không tính từ đoạn neo:
      // đo 2/12/2026 trong Word, đoạn chèn "After" bảng đầu rơi SAU đoạn neo nên xóa từ neo thì mất cả phần thân mới.
      // Đoạn neo rỗng (chèn có theo dõi) xóa riêng → biến mất hẳn. Hỏng thì gỡ bản mới và neo, báo lỗi
      try {
        await d.tracked(ctx, async () => {
          const old = ctx.document.getParagraphByUniqueLocalId(rd.ids[0]).getRange("Start").expandTo(ctx.document.body.getRange("End"));
          old.delete();
          const anchor = anchorBox.p!;
          anchor.load("text");
          await ctx.sync();
          if (!anchor.text.trim()) anchor.delete();
          await ctx.sync();
        });
      } catch (e: any) {
        await removeMade(res.made)();
        await untracked(ctx, async () => {
          anchorBox.p?.delete();
          await ctx.sync();
        }).catch(() => undefined);
        throw new Error(`Không đánh dấu xóa được phần cũ (${e?.message || e}); đã gỡ bản mới, văn bản giữ như trước.`);
      }
      const oldIds = rd.ids.slice();
      const made = res.made.slice();
      made.forEach((m) => touched.push(m.id));
      // Đoạn neo đã xóa có theo dõi vẫn còn lại một đoạn rỗng mang sửa đổi chờ duyệt (đo 2/12/2026): Hoàn tác gỡ nó đầu tiên
      made.push({ id: anchorBox.p!.uniqueLocalId, head: "", table: false });
      // Hoàn tác MỘT bước, theo thứ tự an toàn: (1) phần cũ còn đủ mới làm tiếp — người dùng đã “Chấp nhận hết” thì phần cũ không còn,
      // giữ nguyên bản mới và báo; (2) từ chối các chỗ xóa ở đoạn cũ, đếm đoạn hỏng; (3) chỉ khi phần cũ đã về đủ mới gỡ bản mới
      extra.push(async () => {
        const present = await Word.run(async (c) => {
          const ps = c.document.body.paragraphs;
          ps.load("items/uniqueLocalId");
          await c.sync();
          const have = new Set(ps.items.map((p) => p.uniqueLocalId));
          return oldIds.filter((id) => have.has(id)).length;
        });
        if (present < oldIds.length)
          throw new Error(
            `${oldIds.length - present}/${oldIds.length} đoạn của văn bản cũ không còn (đã chấp nhận xóa ở thẻ Review?) nên không trả lại được; bản trình bày mới được GIỮ NGUYÊN. Lấy lại bản cũ bằng Ctrl+Z của Word hoặc tệp đã lưu.`
          );
        let failed = 0;
        for (let k = 0; k < oldIds.length; k += 40) {
          const chunk = oldIds.slice(k, k + 40);
          const ok = await Word.run(async (c2) => {
            for (const id of chunk) c2.document.getParagraphByUniqueLocalId(id).getRange("Whole").getTrackedChanges().rejectAll();
            await c2.sync();
            return true;
          }).catch(() => false);
          if (ok) continue;
          for (const id of chunk)
            await Word.run(async (c3) => {
              c3.document.getParagraphByUniqueLocalId(id).getRange("Whole").getTrackedChanges().rejectAll();
              await c3.sync();
            }).catch(() => failed++);
        }
        if (failed) throw new Error(`Hoàn tác chưa trọn: ${failed} đoạn cũ không trả lại được (xem thẻ Review); bản mới CHƯA gỡ để không mất chữ.`);
        const rep = { left: 0 };
        await removeMade(made, rep)();
        if (rep.left) throw new Error(`Đã trả lại văn bản cũ, nhưng ${rep.left} đoạn của bản mới đã bị sửa sau đó nên không tự gỡ — xóa tay các đoạn đó.`);
      });
      return {
        ok: true,
        ...common,
        brief: adminDocBrief(r.plan),
        message: `Đã trình bày lại văn bản theo thể thức (ghi có theo dõi: bản mới ở trên, ${rd.count} đoạn cũ đánh dấu xóa — chấp nhận hết ở thẻ Review để giữ bản mới). Chữ giữ nguyên trừ ${fixes.length} chỗ sửa trong fixes. Thể thức trang: ${pg.note}`,
        next: "Báo người dùng các chỗ đã sửa (fixes), dòng chưa nhận ra (unplaced) và chỗ còn trống (blanks). Không dựng lại hay xóa thêm; sửa câu chữ thì dùng word_set_paragraph_text trên đoạn mới.",
      };
    });
  }

  async function setPage(a: any, extra: UndoStep[]) {
    // fit_objects (5/12/2026): thu bảng, ảnh tràn lề về vừa vùng trình bày, lặp hàng tiêu đề bảng dài (wordObjects.ts). Chỉ nêu
    // fit_objects mà không nêu lề, khổ giấy, số trang thì GIỮ thể thức trang (không tự đặt về chuẩn hành chính).
    const fit = asBool(a?.fit_objects) === true;
    const onlyFit = fit && ["top_mm", "bottom_mm", "left_mm", "right_mm", "a4", "page_number"].every((k) => a?.[k] === undefined || a?.[k] === null || a?.[k] === "");
    return Word.run(async (ctx) => {
      const pg = onlyFit ? { note: "", undo: null, changed: false } : await applyPage(ctx, pageOptions(a || {}, asBool(a?.page_number) === true));
      if (pg.undo) extra.push(pg.undo);
      // from / to (không công bố cho model): Tự kiểm tra chỉ thu đối tượng trong vùng thử
      const fo = fit ? await fitObjects(ctx, d.supports, { from: a?.from, to: a?.to }) : null;
      if (fo?.undo) extra.push(fo.undo);
      const changed = pg.changed || !!fo?.changed;
      return {
        ok: true,
        changed,
        brief: [pg.changed ? "đã đặt lại thể thức trang" : onlyFit ? "" : "thể thức trang đã đúng từ trước", fo ? (fo.changed ? `đã chỉnh ${fo.changed} bảng/ảnh` : "không có bảng, ảnh cần chỉnh") : ""].filter(Boolean).join("; "),
        message: `${onlyFit ? "" : `Thể thức trang: ${pg.note} `}${fo ? `${fo.note} ` : ""}${changed ? "Thay đổi này không ghi thành sửa đổi được theo dõi; hoàn tác bằng nút Hoàn tác của khung." : ""}`.trim(),
      };
    });
  }

  return {
    has: (name: string) => names.has(name),
    run: (
      name: string,
      a: any,
      u: { extra: UndoStep[]; inverse: UndoStep[]; touched: string[]; after?: UndoStep[] }
    ) =>
      name === "word_set_page_format"
        ? setPage(a, u.extra)
        : name === "word_reformat_admin_document"
          ? reformatDocument(a || {}, u.extra, u.touched)
          : createDocument(a || {}, u.extra, u.inverse, u.touched, u.after || []),
    /** Cảnh báo rủi ro: đổi thể thức trang của một văn bản đang có nội dung khi dựng văn bản mới vào đó */
    risk: {
      // Đổi khổ giấy của văn bản nhiều phần hoặc có trang ngang: xoay trang, dồn lại bố cục — hỏi trước
      word_set_page_format: (a: any) =>
        Word.run(async (ctx) => {
          if (!d.supports("1.3", "WordApiDesktop")) return null;
          // Chỉ thu bảng, ảnh (fit_objects, không nêu lề, khổ giấy): không đổi thể thức trang, có Hoàn tác — không hỏi
          if (asBool(a?.fit_objects) === true && ["top_mm", "bottom_mm", "left_mm", "right_mm", "a4", "page_number"].every((k) => a?.[k] === undefined || a?.[k] === null || a?.[k] === "")) return null;
          const secs = ctx.document.sections;
          secs.load("items");
          await ctx.sync();
          const setups = secs.items.slice(0, 30).map((s) => s.pageSetup);
          setups.forEach((p) => p.load("orientation"));
          await ctx.sync();
          const land = setups.filter((p) => String(p.orientation) === "Landscape").length;
          const s = await isEmptyDoc(ctx);
          if (s.empty) return null;
          const a4 = asBool(a?.a4) !== false;
          if (secs.items.length > 1 || (land && a4))
            return `Đặt lại lề${a4 ? " và khổ giấy A4 dọc" : ""} cho CẢ văn bản (${secs.items.length} phần${land ? `, trong đó ${land} phần đang là trang ngang${a4 ? " sẽ bị xoay dọc" : ""}` : ""}). Thay đổi này không hiện trong thẻ Review; gỡ bằng nút Hoàn tác của khung.`;
          return null;
        }),
      // Thay cả văn bản: luôn hỏi (trừ xem trước)
      word_reformat_admin_document: (a: any) =>
        asBool(a?.preview) === true
          ? null
          : "Trình bày lại CẢ văn bản theo NĐ30: dựng bản mới ở đầu văn bản và đánh dấu xóa toàn bộ phần cũ (đều ghi có theo dõi), đặt lại khổ giấy, lề. Lời văn giữ nguyên; chỉ sửa khoảng trắng, dấu câu, chính tả chắc chắn sai, vị trí các phần. Hoàn tác được.",
      word_create_admin_document: (a: any) =>
        Word.run(async (ctx) => {
          if (asBool(a?.page_setup) !== true) return null;
          const s = await isEmptyDoc(ctx);
          return s.empty
            ? null
            : `Văn bản đang có ${s.paras} đoạn nội dung: thao tác này đổi khổ giấy, lề và đầu trang của CẢ văn bản, rồi chèn văn bản mới vào.`;
        }),
    } as Record<string, (a: any) => Promise<string | null> | string | null>,
  };
}
