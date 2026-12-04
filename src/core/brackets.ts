/** Soát ngoặc và dấu nháy mở quên đóng, đóng thừa, đóng ngược chiều (hàm thuần, không gọi model).
 *  Kế hoạch: tasks/viec-le/soat-nhat-quan-mo-rong/ke-hoach.md mục B1 và phần "Sửa theo phản biện ngoài".
 *  - Mỗi loại ngoặc một ngăn xếp riêng: ( ) · [ ] · “ ” · « » · nháy thẳng ".
 *  - Nháy thẳng xét trong một đoạn. Ngoặc vuông xét trong một đoạn.
 *  - Ngoặc tròn và nháy cong được mang sang ĐOẠN LIỀN KỀ (chuỗi đoạn thân văn bản không rỗng, không nằm trong bảng), tối đa
 *    một số đoạn: phụ lục sửa đổi trích nguyên nhiều điều trong một cặp nháy, liệt kê "(gồm: … ; …)" kéo qua vài dòng.
 *  - Mỗi đoạn trong bảng là một phạm vi riêng (ngoặc mở ở ô này, đóng ở ô kia là lỗi trình bày, báo cả hai).
 *  - Chỉ BÁO, không bao giờ tự sửa. */
import { OutlineItem, ParaRow, buildOutline, clauseAt, clauseLabel } from "./outline";

export interface BracketIssue {
  p: number;
  clause: string;
  message: string;
  excerpt: string;
}

/** Số đoạn tối đa một ngoặc tròn / nháy cong được mang sang */
export const CARRY_PAREN = 12;
export const CARRY_QUOTE = 40;
/** Trần số điểm báo của phép này */
export const MAX_BRACKET_ISSUES = 40;

const clean = (s: string) =>
  String(s ?? "")
    .replace(/[\u0001\u0002]/g, "")
    .replace(/ /g, " ");

function around(text: string, at: number, pad = 40): string {
  const s = Math.max(0, at - pad);
  const e = Math.min(text.length, at + 1 + pad);
  return (s > 0 ? "…" : "") + text.slice(s, e) + (e < text.length ? "…" : "");
}

const count = (s: string, ch: string) => s.split(ch).length - 1;
const isTocStyle = (style?: string) => !!style && /^(toc|mục lục)\s*\d/i.test(style.trim());

/** ")" đứng sau một ký hiệu liệt kê ngắn ("a)", "1)", "iv)", "đ)", "A)", "1.1)") và ký hiệu đó đứng ở đầu đoạn, sau dấu câu,
 *  sau khoảng trắng — kiểu "điểm a)", "các điểm a, b và c)": không phải ngoặc đóng thừa */
const LIST_MARK_BEFORE = /(?:^|[\s;:,.(\-–—])(?:[a-zđ]|[A-ZĐ]|[ivxlc]{1,5}|[IVXLC]{1,5}|\d{1,3}(?:\.\d{1,3})*)$/u;

interface Open {
  p: number;
  at: number;
  text: string;
  /** Nháy cong mở một đoạn trích nhiều đoạn (đoạn mở kết thúc bằng ":" hoặc đã có đoạn nối tiếp) */
  multi?: boolean;
}

interface Chain {
  /** Ngoặc tròn còn mở */
  paren: Open[];
  /** Nháy cong “ còn mở (lồng được: “Điều 5 sửa thành: “Giá là …”” trong phụ lục sửa đổi) */
  quote: Open[];
  /** Nháy « còn mở */
  guil: Open | null;
  /** Số đoạn đã đi qua trong chuỗi liền kề hiện tại */
  len: number;
}

export function checkBrackets(rows: ParaRow[], outline: OutlineItem[] = buildOutline(rows)): BracketIssue[] {
  const out: BracketIssue[] = [];
  const add = (p: number, text: string, at: number, message: string) => {
    out.push({ p, clause: clauseLabel(outline, clauseAt(outline, p)), message, excerpt: around(text, at) });
  };
  const fresh = (): Chain => ({ paren: [], quote: [], guil: null, len: 0 });
  let chain = fresh();
  /** Đóng chuỗi: mọi dấu còn mở là thiếu dấu đóng */
  const flush = () => {
    for (const o of chain.paren) add(o.p, o.text, o.at, "Thiếu ngoặc đóng “)”: ngoặc mở ở đây không có ngoặc đóng.");
    for (const o of chain.quote) add(o.p, o.text, o.at, "Thiếu dấu nháy đóng “””: dấu nháy mở ở đây không có dấu đóng.");
    if (chain.guil) add(chain.guil.p, chain.guil.text, chain.guil.at, "Thiếu dấu » đóng: dấu « ở đây không có dấu đóng.");
    chain = fresh();
  };

  for (const r of rows) {
    if (r.deleted) continue;
    const text = clean(r.text);
    if (!text.trim()) {
      // Đoạn rỗng không cắt chuỗi trích dẫn (văn bản hay để dòng trống giữa các khoản được trích)
      continue;
    }
    if (isTocStyle(r.style)) continue;
    const own = !!r.inTable;
    if (own || chain.len >= (chain.quote.length ? CARRY_QUOTE : CARRY_PAREN)) flush();
    chain.len++;
    const bracket: Open[] = [];
    const straight: number[] = [];
    for (let k = 0; k < text.length; k++) {
      const c = text[k];
      const prev = k > 0 ? text[k - 1] : "";
      const next = k + 1 < text.length ? text[k + 1] : "";
      if (c === "(") chain.paren.push({ p: r.i, at: k, text });
      else if (c === ")") {
        // Ký hiệu liệt kê ở đầu đoạn ("a) …") luôn là ký hiệu, kể cả khi đang có ngoặc mở từ đoạn trước ("(gồm: ↵ a) …; ↵ b) …)")
        if (/^\s*(?:[a-zđA-ZĐ]|[ivxlcIVXLC]{1,5}|\d{1,3}(?:\.\d{1,3})*)$/u.test(text.slice(0, k))) continue;
        if (chain.paren.length) chain.paren.pop();
        else if (!LIST_MARK_BEFORE.test(text.slice(0, k))) add(r.i, text, k, "Ngoặc đóng “)” thừa: không có ngoặc mở tương ứng.");
      } else if (c === "[") bracket.push({ p: r.i, at: k, text });
      else if (c === "]") {
        if (bracket.length) bracket.pop();
        else add(r.i, text, k, "Ngoặc vuông đóng “]” thừa: không có ngoặc mở tương ứng.");
      } else if (c === "“") {
        const top = chain.quote[chain.quote.length - 1];
        if (top && /[\p{L}\p{N}.,;:!?…)]/u.test(prev) && (!next || /[\s.,;:!?)]/u.test(next))) {
          // “ đứng sau chữ, trước khoảng trắng / dấu câu / hết đoạn: dấu ĐÓNG viết ngược chiều (“ABC“)
          add(r.i, text, k, "Dấu nháy đóng viết ngược chiều (“…“): nên là ”.");
          chain.quote.pop();
        } else if (top && top.p !== r.i && k === text.search(/\S/) && (top.multi || count(text, "“") > count(text, "”"))) {
          // Trích nhiều đoạn: mỗi đoạn được trích mở bằng “, chỉ đoạn cuối có ” — không phải lỗi, giữ dấu mở của đoạn đầu.
          // Đoạn tự đủ cặp ("“Bên Bán” là …" trong danh sách định nghĩa) thì không phải đoạn nối tiếp: dấu mở trước đó thiếu dấu đóng.
          top.multi = true;
        } else {
          if (top && top.p !== r.i && k === text.search(/\S/)) {
            add(top.p, top.text, top.at, "Thiếu dấu nháy đóng “”” trước đoạn sau.");
            chain.quote.pop();
          }
          chain.quote.push({ p: r.i, at: k, text });
        }
      } else if (c === "”") {
        if (chain.quote.length) chain.quote.pop();
        else if (/\d/.test(prev)) continue; // 55” (inch)
        else if ((!prev || /\s/.test(prev)) && /[\p{L}\p{N}]/u.test(next)) {
          add(r.i, text, k, "Dấu nháy mở viết ngược chiều (”…): nên là “.");
          chain.quote.push({ p: r.i, at: k, text });
        } else add(r.i, text, k, "Dấu nháy đóng “”” thừa: không có dấu nháy mở tương ứng.");
      } else if (c === "«") {
        if (chain.guil) add(chain.guil.p, chain.guil.text, chain.guil.at, "Thiếu dấu » trước dấu « tiếp theo.");
        chain.guil = { p: r.i, at: k, text };
      } else if (c === "»") {
        if (chain.guil) chain.guil = null;
        else add(r.i, text, k, "Dấu » thừa: không có dấu « tương ứng.");
      } else if (c === '"') {
        straight.push(k);
      }
    }
    for (const o of bracket) add(o.p, o.text, o.at, "Thiếu ngoặc vuông đóng “]”.");
    // Nháy thẳng sau chữ số có thể là giây / inch (21°01'30", 15"): chỉ báo khi bỏ các dấu đó đi mà số dấu vẫn lẻ
    const afterDigit = straight.filter((k) => /[\d'′°]/.test(text[k - 1] || "")).length;
    if (straight.length % 2 === 1 && (straight.length - afterDigit) % 2 === 1) {
      const at = straight[straight.length - 1];
      add(r.i, text, at, `Dấu nháy thẳng (") lẻ trong đoạn (${straight.length} dấu): thiếu một dấu mở hoặc đóng.`);
    }
    // Đoạn mở trích dẫn kết thúc bằng ":" ("Điều 6 được sửa như sau: “…:") — các đoạn sau là phần trích
    if (/:\s*$/.test(text)) chain.quote.forEach((o) => o.p === r.i && (o.multi = true));
    if (own) flush();
    else if (!chain.paren.length && !chain.quote.length && !chain.guil) chain.len = 0;
  }
  flush();
  out.sort((a, b) => a.p - b.p);
  return out.slice(0, MAX_BRACKET_ISSUES);
}
