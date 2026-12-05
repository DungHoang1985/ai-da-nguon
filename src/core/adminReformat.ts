/** Trình bày lại một văn bản hành chính ĐÃ CÓ bằng mã, không cần AI (2/12/2026, `tasks/viec-le/tien-ich-khong-ai/trinh-bay-lai.md`).
 *  Chạy thật Quyết định UBND tỉnh lộn xộn: model miễn phí lần thì dựng lại mất chữ (số, TM., thẩm quyền), lần thì giữ chữ nhưng
 *  trình bày sai — nên việc này do mã làm trọn: đọc từng dòng của văn bản → nhận ra từng phần (cơ quan, số, ngày, tên loại, trích yếu,
 *  thẩm quyền, căn cứ, Điều, Nơi nhận, phần ký) → chuẩn hóa chữ, sửa lỗi chính tả CHẮC CHẮN sai → dựng lại bằng `planAdminDocument`
 *  (cùng bản vẽ với word_create_admin_document). Chữ nội dung giữ nguyên; phép so từ trước / sau (`lostWords`) chặn việc mất chữ.
 *  Phần Office (đọc đoạn, chuyển mã phông TCVN3, ghi có theo dõi): `readForReformat`, `reformatDocument` trong `src/office/wordAdmin.ts`. */
import { AdminDocInput, AdminDocPlan, DOC_TYPES, DocType, TYPE_TITLE, expandOrgAbbr, ndDate, planAdminDocument } from "./adminDoc";
import { normalizeText, changeCase } from "./vn/vntext";
import { spellCheck } from "./vn/vnspell";

/** Một dòng đọc từ văn bản: chữ (đã chuyển mã nếu phông TCVN3/VNI) và bảng chứa nó (-1 = ngoài bảng) */
export interface SrcLine {
  text: string;
  table?: number;
}

export interface ReformatResult {
  type: DocType;
  input: AdminDocInput;
  plan: AdminDocPlan;
  /** Chỗ chữ đã sửa (chuẩn hóa, chính tả, dấu câu căn cứ, ngày tháng) — để báo người dùng */
  fixes: string[];
  /** Dòng không nhận ra loại: giữ trong nội dung theo vị trí cũ, cần người dùng xem lại */
  unplaced: string[];
  /** Dòng bỏ vì công cụ tự dựng lại (Quốc hiệu, Tiêu ngữ, nhãn "Nơi nhận:", đường kẻ) */
  dropped: string[];
  /** Từ có trong văn bản cũ mà bản dựng lại không có — khác rỗng thì KHÔNG được ghi */
  missing: string[];
  /** Dòng nằm trong bảng mà là nội dung (bảng số liệu…): công cụ chưa dựng lại được bảng nội dung */
  tableBody: string[];
  /** Lý do không trình bày lại tự động được (Điều trùng số: văn bản kèm quy chế / phụ lục…) — khác rỗng thì KHÔNG được ghi */
  refuse: string[];
}

const noAccent = (s: string) =>
  s
    .normalize("NFD")
    .replace(/[̀-ͯ]/g, "")
    .replace(/đ/g, "d")
    .replace(/Đ/g, "D");
export const key = (s: string) =>
  noAccent(s)
    .toLowerCase()
    .replace(/[^a-z0-9]+/g, " ")
    .trim();
const up = (s: string) => s.toLocaleUpperCase("vi-VN");
/** Dòng viết hoa toàn bộ (có ít nhất 3 chữ cái, không chữ thường) */
export const isCaps = (s: string) => /\p{L}.*\p{L}.*\p{L}/u.test(s) && s === up(s);

export const TITLE_OF = new Map<string, DocType>(
  (DOC_TYPES as readonly DocType[]).filter((t) => TYPE_TITLE[t]).map((t) => [key(TYPE_TITLE[t]), t] as [string, DocType])
);
TITLE_OF.set("giay uy quyen", "giay_uy_quyen");

export const RE = {
  // "Số: 12/QĐ-UBND", "Số: …/TB", "Số: 12" (không ký hiệu: số phải có chữ số)
  so: /^Số\s*:?\s*([^/\s]*)\s*(?:\/\s*(\S+))?\s*$/iu,
  placeDate: /^([^,\d]{2,40}),\s*((?:ngày\s+)?(\d{1,2})\s+tháng\s+(\d{1,2})\s+năm\s+(\d{4})|(\d{1,2})\s*[/.-]\s*(\d{1,2})\s*[/.-]\s*(\d{4}))\s*\.?$/iu,
  canCu: /^Căn cứ(?=\s)/iu,
  deNghi: /^(Theo|Xét) đề nghị(?=\s)/iu,
  heading: /^(QUYẾT ĐỊNH|QUYẾT NGHỊ)\s*:?$/u,
  dieu: /^Điều\s+(\d+)\s*[.:]/u,
  noiNhan: /^Nơi nhận\s*:?\s*$/iu,
  kinhGui: /^Kính gửi\s*:?\s*(.*)$/iu,
  subject: /^(V\/v|Về việc)\s*:?\s*/iu,
  auth: /^(TM|KT|TL|TUQ|Q)\.\s*\S/u,
  rule: /^[\s_\-–—=.*]+$/u,
};

/** Quốc hiệu, Tiêu ngữ (mọi kiểu viết HÒA / HOÀ, gạch nối) */
export const isQuocHieu = (s: string) => key(s) === "cong hoa xa hoi chu nghia viet nam";
export const isTieuNgu = (s: string) => key(s) === "doc lap tu do hanh phuc";

/** Chuẩn hóa một dòng: khoảng trắng, dấu câu, ngoặc kép, Unicode; sửa lỗi chính tả chắc chắn sai (COMMON_ERRORS) */
function cleanLine(s: string, fixes: string[]): string {
  let t = normalizeText(s.replace(/\s+/g, " ").trim()).trim();
  const errs = spellCheck(t)
    .filter((x) => x.kind === "common" && x.suggest)
    .sort((a, b) => b.index - a.index);
  for (const e of errs) {
    fixes.push(`chính tả: “${e.word}” → “${e.suggest}”`);
    t = t.slice(0, e.index) + e.suggest + t.slice(e.index + e.length);
  }
  return t;
}

/** Tên người ký: 2–5 từ, mỗi từ viết hoa chữ đầu, không chữ số; `caps`: nhận cả tên viết HOA toàn bộ (chỉ khi đã biết chức vụ ngay trên) */
export const isPersonName = (s: string, caps = false) =>
  !/\d/.test(s) && (/^(\p{Lu}[\p{Ll}\p{M}]*\s+){1,4}\p{Lu}[\p{Ll}\p{M}]*$/u.test(s) || (caps && /^(\p{Lu}[\p{Lu}\p{M}]*\s+){1,4}\p{Lu}[\p{Lu}\p{M}]*$/u.test(s)));
/** Dòng ghi chú chỗ ký tay: "(Đã ký)", "(Ký tên, đóng dấu)" */
export const isSignNote = (s: string) => /^\(.{1,40}\)$/u.test(s);
const words = (s: string) => s.split(/\s+/).filter(Boolean).length;
/** Ngày có thật */
const realDate = (d: number, m: number, y: number) => {
  const t = new Date(Date.UTC(y, m - 1, d));
  return t.getUTCFullYear() === y && t.getUTCMonth() === m - 1 && t.getUTCDate() === d;
};

/**
 * Tách văn bản đã có thành các trường của `planAdminDocument` rồi dựng bản vẽ mới.
 * Không đổi lời văn: chỉ xếp lại vị trí (Điều theo số, căn cứ trước "QUYẾT ĐỊNH:"), chuẩn hóa khoảng trắng / dấu câu, sửa chính tả
 * chắc chắn sai, viết đúng ngày tháng, dấu câu cuối dòng căn cứ. Mọi thay đổi ghi vào `fixes`.
 */
export function reformatAdminDocument(src: SrcLine[], o: { docType?: string; fontSize?: number; year?: number } = {}): ReformatResult {
  const fixes: string[] = [];
  const dropped: string[] = [];
  // Ngắt dòng mềm (Shift+Enter, \v) trong một đoạn: mỗi dòng là một dòng riêng (phần ký, Nơi nhận hay gõ kiểu này)
  const lines = src
    .flatMap((l) => l.text.split(/[\v\n\r]+/).map((t) => ({ text: cleanLine(t, fixes), table: l.table ?? -1, raw: t })))
    .filter((l) => l.text);
  const tidy = lines.filter((l) => l.text !== l.raw.replace(/\s+/g, " ").trim()).length;
  if (tidy) fixes.unshift(`chuẩn hóa khoảng trắng, dấu câu, ngoặc kép ở ${tidy} dòng`);
  const used = new Array(lines.length).fill(false);
  const take = (i: number) => (used[i] = true);

  // 1. Mốc cố định: Quốc hiệu, Tiêu ngữ, đường kẻ → bỏ (công cụ tự dựng)
  lines.forEach((l, i) => {
    if (isQuocHieu(l.text) || isTieuNgu(l.text) || RE.rule.test(l.text)) {
      dropped.push(l.text);
      take(i);
    }
  });

  // 2. Số, ký hiệu; địa danh, ngày tháng
  let number = "";
  let symbol = "";
  let place = "";
  let date = "";
  const iSo = lines.findIndex((l, i) => {
    const m = !used[i] && RE.so.exec(l.text);
    return !!m && (!!m[2] || /\d/.test(m[1]));
  });
  if (iSo >= 0) {
    const m = RE.so.exec(lines[iSo].text)!;
    number = /^[.…_]*$/.test(m[1]) ? "" : m[1];
    symbol = m[2] || "";
    take(iSo);
  }
  const dmy = (m: RegExpExecArray) => (m[3] ? [m[3], m[4], m[5]] : [m[6], m[7], m[8]]).map(Number);
  const iDate = lines.findIndex((l, i) => {
    const m = !used[i] && RE.placeDate.exec(l.text);
    if (!m) return false;
    const [d, mo, y] = dmy(m);
    if (realDate(d, mo, y)) return true;
    fixes.push(`ngày không có thật, giữ nguyên dòng: “${l.text}”`);
    return false;
  });
  if (iDate >= 0) {
    const m = RE.placeDate.exec(lines[iDate].text)!;
    // Địa danh viết tắt có dấu chấm ("TP. Hồ Chí Minh", "TP.HCM") giữ nguyên; còn lại viết hoa chữ đầu mỗi tiếng
    place = /\./.test(m[1]) ? m[1].trim() : changeCase(m[1].trim(), "title");
    const [d, mo, y] = dmy(m);
    date = ndDate(String(d), String(mo), String(y));
    const was = lines[iDate].text;
    const now = `${place}, ${date}`;
    if (key(was) !== key(now) || was !== now) fixes.push(`dòng ngày tháng: “${was}” → “${now}”`);
    take(iDate);
  }

  // 3. Tên loại (dòng riêng, không có dấu hai chấm — "QUYẾT ĐỊNH:" là đề mục của nội dung)
  let type: DocType | null = null;
  const forced = o.docType && (DOC_TYPES as readonly string[]).includes(o.docType) ? (o.docType as DocType) : null;
  const iTitle = lines.findIndex((l, i) => !used[i] && !/:\s*$/.test(l.text) && TITLE_OF.has(key(l.text)));
  if (iTitle >= 0) {
    type = TITLE_OF.get(key(lines[iTitle].text))!;
    take(iTitle);
  }
  // Trích yếu: dòng "V/v …" / "Về việc …", không có thì dòng ngay sau tên loại (chữ thường, không phải phần nội dung)
  // Chỉ tìm ở phần đầu: trước dòng căn cứ / Kính gửi / Điều / đề mục đầu tiên ("Về việc …" trong thân là nội dung)
  let subject = "";
  const bodyStart = lines.findIndex((l, i) => !used[i] && (RE.canCu.test(l.text) || RE.deNghi.test(l.text) || RE.kinhGui.test(l.text) || RE.dieu.test(l.text) || RE.heading.test(l.text)));
  const iSubj = lines.findIndex((l, i) => !used[i] && (bodyStart < 0 || i < bodyStart) && RE.subject.test(l.text));
  if (iSubj >= 0) {
    subject = lines[iSubj].text.replace(RE.subject, "");
    take(iSubj);
  } else if (iTitle >= 0) {
    const n = iTitle + 1;
    const t = n < lines.length ? lines[n].text : "";
    const other = [RE.canCu, RE.deNghi, RE.dieu, RE.kinhGui, RE.noiNhan, RE.auth, RE.heading, RE.subject].some((re) => re.test(t));
    // Trích yếu ngắn, không kết bằng dấu câu (đoạn văn đầu tiên của nội dung thì kết bằng dấu chấm)
    if (t && !used[n] && !isCaps(t) && !other && t.length <= 250 && !/[.;:!?]$/.test(t)) {
      subject = lines[n].text;
      take(n);
    }
  }
  if (!type) type = forced || (iSubj >= 0 ? "cong_van" : "khac");
  if (forced) type = forced;

  // 4. Tên cơ quan: các dòng chưa dùng đứng TRƯỚC tên loại / số / trích yếu (phần đầu văn bản)
  const marks = [iTitle, iSubj].filter((i) => i >= 0);
  const firstMarker = marks.length ? Math.min(...marks) : Math.max(iSo, iDate, -1) + 1;
  const orgLines: number[] = [];
  for (let i = 0; i < firstMarker && orgLines.length < 2; i++) {
    if (used[i]) continue;
    const t = lines[i].text;
    if (RE.canCu.test(t) || RE.deNghi.test(t) || RE.dieu.test(t) || RE.kinhGui.test(t) || RE.auth.test(t) || RE.heading.test(t)) break;
    // Dòng trùng tên cơ quan ngay trước: đó là dòng thẩm quyền ban hành của nội dung, không phải cơ quan cấp trên
    if (orgLines.some((j) => key(lines[j].text) === key(t))) break;
    orgLines.push(i);
  }
  orgLines.forEach(take);
  const orgTexts = orgLines.map((i) => up(lines[i].text));
  orgLines.forEach((i, k) => {
    if (orgTexts[k] !== lines[i].text) fixes.push(`viết hoa tên cơ quan: “${lines[i].text}” → “${orgTexts[k]}”`);
  });
  const org = orgTexts.length ? orgTexts[orgTexts.length - 1] : "";
  const parent = orgTexts.length > 1 ? orgTexts[0] : "";

  // 5. Kính gửi
  const to: string[] = [];
  const iTo = lines.findIndex((l, i) => !used[i] && RE.kinhGui.test(l.text));
  if (iTo >= 0) {
    const first = RE.kinhGui.exec(lines[iTo].text)![1].trim();
    take(iTo);
    if (first) to.push(first.replace(/^[-–•+]\s*/, "").replace(/[;.,]+$/, ""));
    for (let i = iTo + 1; i < lines.length && /^[-–•+]\s*/.test(lines[i].text) && !used[i]; i++) {
      to.push(lines[i].text.replace(/^[-–•+]\s*/, "").replace(/[;.,]+$/, ""));
      take(i);
    }
  }

  // 6. Phần ký: dòng TM./KT./TL./TUQ./Q. (có thể hai cấp), chức vụ (dòng HOA ngay sau), họ tên (dòng cuối dạng tên người)
  // Dòng quyền hạn ký: viết HOA (hoặc trong 10 dòng cuối), ngắn, không kết bằng dấu câu — "Q. 1 là quận trung tâm." trong thân không phải
  const authIdx = lines
    .map((l, i) => (!used[i] && RE.auth.test(l.text) && (isCaps(l.text) || i >= lines.length - 10) && words(l.text) <= 10 && !/[.;,:]$/.test(l.text) ? i : -1))
    .filter((i) => i >= 0);
  const authority = authIdx.map((i) => up(lines[i].text)).join(" ");
  authIdx.forEach((i) => {
    if (up(lines[i].text) !== lines[i].text) fixes.push(`viết hoa dòng ký: “${lines[i].text}”`);
    take(i);
  });
  let signerTitle = "";
  let signerName = "";
  /** Dòng chưa dùng kế tiếp sau `i`, bỏ qua (và bỏ hẳn) dòng ghi chú chỗ ký "(Đã ký)" */
  const nextFree = (i: number) => {
    let j = i;
    while (j < lines.length && (used[j] || isSignNote(lines[j].text))) {
      if (!used[j]) {
        dropped.push(lines[j].text);
        fixes.push(`bỏ dòng ghi chú chỗ ký “${lines[j].text}”`);
        take(j);
      }
      j++;
    }
    return j;
  };
  const isTitleLine = (t: string) => words(t) <= 8 && !/[.;,:]$/.test(t) && !RE.heading.test(t) && !RE.dieu.test(t);
  if (authIdx.length) {
    // Chức vụ ngay sau dòng quyền hạn: HOA, hoặc ngắn viết thường ("Phó Giám đốc") → viết HOA
    const ti = nextFree(authIdx[authIdx.length - 1] + 1);
    if (ti < lines.length && isTitleLine(lines[ti].text) && /^\p{Lu}/u.test(lines[ti].text) && (isCaps(lines[ti].text) || words(lines[ti].text) <= 5) && !isPersonName(lines[ti].text)) {
      signerTitle = up(lines[ti].text);
      if (signerTitle !== lines[ti].text) fixes.push(`viết hoa chức vụ người ký: “${lines[ti].text}”`);
      take(ti);
    }
    const ni = nextFree((signerTitle ? ti : authIdx[authIdx.length - 1]) + 1);
    if (ni < lines.length && isPersonName(lines[ni].text, !!signerTitle)) {
      signerName = lines[ni].text;
      take(ni);
    }
  } else {
    // Thủ trưởng ký trực tiếp: dòng cuối là họ tên VÀ ngay trên là chức vụ viết HOA (không có chức vụ thì không đoán)
    let last = lines.length - 1;
    while (last >= 0 && (used[last] || isSignNote(lines[last].text))) last--;
    let ti = last - 1;
    while (ti >= 0 && !used[ti] && isSignNote(lines[ti].text)) ti--;
    if (last > 0 && ti >= 0 && !used[ti] && isCaps(lines[ti].text) && isTitleLine(lines[ti].text) && isPersonName(lines[last].text, true) && key(lines[ti].text) !== key(lines[last].text)) {
      signerTitle = lines[ti].text;
      signerName = lines[last].text;
      take(ti);
      nextFree(ti + 1);
      take(last);
    }
  }

  // 7. Nơi nhận: nhãn "Nơi nhận:" + các dòng gạch đầu dòng sau nó (dòng "Điều …" lạc vào đây thì trả về nội dung)
  const recipients: string[] = [];
  const iNN = lines.findIndex((l, i) => !used[i] && RE.noiNhan.test(l.text));
  if (iNN >= 0) {
    dropped.push(lines[iNN].text);
    take(iNN);
    for (let i = iNN + 1; i < lines.length; i++) {
      if (used[i]) continue;
      const t = lines[i].text;
      // Gạch đầu dòng, hoặc dòng ngắn kết bằng ";" / "." (Nơi nhận gõ không gạch: "Như trên;", "Lưu: VT.")
      if (/^[-–•+]\s*/.test(t) || (/[;.]$/.test(t) && words(t) <= 12 && !RE.auth.test(t))) {
        recipients.push(t.replace(/^[-–•+]\s*/, "").replace(/[;.,]+$/, ""));
        take(i);
      } else if (RE.dieu.test(t) || RE.canCu.test(t)) continue;
      else break;
    }
  }

  // 8. Nội dung: các dòng còn lại
  const rest = lines.map((l, i) => ({ ...l, i })).filter((l) => !used[l.i]);
  const tableBody = rest.filter((l) => l.table >= 0).map((l) => l.text);
  const unplaced: string[] = [];
  const refuse: string[] = [];
  let body: string[];
  const isDecision = type === "quyet_dinh" || type === "nghi_quyet";
  if (isDecision) {
    const authLines: string[] = [];
    const bases: string[] = [];
    let heading = "";
    const pre: string[] = [];
    const groups: { n: number; lines: string[]; at: number }[] = [];
    let cur: { n: number; lines: string[]; at: number } | null = null;
    for (const l of rest) {
      const t = l.text;
      const d = RE.dieu.exec(t);
      if (d) {
        cur = { n: Number(d[1]), lines: [`## ${t}`], at: groups.length };
        groups.push(cur);
      } else if (RE.heading.test(t)) {
        heading = t.replace(/\s*:?\s*$/, ":");
        cur = null;
      } else if ((RE.canCu.test(t) || RE.deNghi.test(t)) && !groups.length) {
        // Chỉ khi chưa tới Điều nào: "Căn cứ kết quả thẩm định, …" nằm trong một Điều là nội dung của Điều đó
        bases.push(t);
        cur = null;
      } else if (!groups.length && !bases.length && isCaps(t) && t.split(/\s+/).length <= 12) {
        // Dòng thẩm quyền ban hành ("ỦY BAN NHÂN DÂN TỈNH …", "CHỦ TỊCH …") đứng trước căn cứ
        authLines.push(`# ${t}`);
      } else if (cur) cur.lines.push(t);
      else {
        pre.push(t);
        unplaced.push(t);
      }
    }
    // Căn cứ trước, "Theo đề nghị" sau; mỗi dòng kết bằng ";" trừ dòng cuối kết bằng "."
    const ordered = [...bases.filter((b) => RE.canCu.test(b)), ...bases.filter((b) => !RE.canCu.test(b))];
    if (ordered.join("|") !== bases.join("|")) fixes.push("xếp các dòng căn cứ trước dòng “Theo đề nghị”");
    const hAt = rest.findIndex((l) => RE.heading.test(l.text));
    const late = hAt >= 0 ? rest.slice(hAt + 1).filter((l) => bases.includes(l.text)).length : 0;
    if (late) fixes.push(`đưa ${late} dòng căn cứ / “Theo đề nghị” lên trước “QUYẾT ĐỊNH:”`);
    const punct = ordered.map((b, k) => {
      const end = k === ordered.length - 1 ? "." : ";";
      const nb = b.replace(/[\s;.,:]+$/u, "") + end;
      if (nb !== b) fixes.push(`dấu câu cuối dòng căn cứ: “…${b.slice(-25)}” → “…${nb.slice(-25)}”`);
      return `_${nb}_`;
    });
    // Điều trùng số (văn bản kèm quy chế, phụ lục đánh số lại từ Điều 1): không biết Điều nào thuộc phần nào → không tự xếp
    const dup = groups.map((g) => g.n).filter((n, k, a) => a.indexOf(n) !== k);
    if (dup.length) refuse.push(`văn bản có Điều trùng số (Điều ${Array.from(new Set(dup)).join(", ")}) — có thể kèm quy chế / phụ lục đánh số riêng: trình bày lại tự động sẽ trộn các phần`);
    const sorted = groups.slice().sort((x, y) => x.n - y.n || x.at - y.at);
    if (sorted.some((g, k) => g !== groups[k])) fixes.push(`xếp lại các Điều theo số (${groups.map((g) => g.n).join(", ")} → ${sorted.map((g) => g.n).join(", ")})`);
    if (!heading && groups.length) heading = type === "nghi_quyet" ? "QUYẾT NGHỊ:" : "QUYẾT ĐỊNH:";
    if (heading && heading !== rest.find((l) => RE.heading.test(l.text))?.text) fixes.push(`đề mục “${heading}”`);
    body = [...authLines, ...punct, ...pre, ...(heading ? [`# ${heading}`] : []), ...sorted.flatMap((g) => g.lines)];
  } else {
    body = rest.map((l) => {
      const t = l.text;
      if (RE.dieu.test(t)) return `## ${t}`;
      if (RE.canCu.test(t)) return `_${t}_`;
      return t;
    });
  }

  const input: AdminDocInput = {
    doc_type: type,
    org,
    ...(parent ? { parent_org: parent } : {}),
    ...(number ? { number } : {}),
    ...(symbol ? { symbol } : {}),
    ...(place ? { place } : {}),
    ...(date ? { date } : {}),
    ...(subject ? { subject } : {}),
    ...(to.length ? { to } : {}),
    body: body.join("\n"),
    ...(authority ? { signer_authority: authority } : {}),
    ...(signerTitle ? { signer_title: signerTitle } : {}),
    ...(signerName ? { signer_name: signerName } : {}),
    ...(recipients.length ? { recipients } : {}),
    ...(o.fontSize ? { font_size: o.fontSize } : {}),
    ...(o.year ? { year: o.year } : {}),
  };
  const plan = planAdminDocument(input);
  // Từ của văn bản cũ (trừ dòng bỏ, dòng số / ngày đã dựng lại theo trường) phải còn đủ trong bản dựng lại
  // (nhãn "V/v", "Về việc" của trích yếu: Quyết định không in nhãn này — so phần sau nhãn)
  const kept = lines
    .map((l, i) => (i === iSubj ? subject : i === iSo || i === iDate || dropped.includes(l.text) ? "" : l.text))
    .filter(Boolean);
  const missing = lostWords(kept, plan);
  return { type, input, plan, fixes: dedupe(fixes), unplaced, dropped, missing, tableBody, refuse };
}

const dedupe = (a: string[]) => Array.from(new Set(a));

/** Chữ của mọi khối trong bản vẽ (đoạn và ô bảng) */
export function planText(plan: AdminDocPlan): string[] {
  const out: string[] = [];
  for (const b of plan.blocks) {
    if (b.kind === "para") out.push(b.text);
    else for (const r of b.rows) for (const cell of r) for (const p of cell) out.push(p.text);
  }
  return out;
}

/** Viết tắt công cụ tự viết đủ (expandOrgAbbr) — so theo dạng đủ */
const ABBR: Record<string, string> = { ubnd: "uy ban nhan dan", hdnd: "hoi dong nhan dan" };

/**
 * Từ có trong `before` mà `plan` không có (so không dấu, không phân biệt hoa thường, đếm số lần xuất hiện).
 * Dùng để CHẶN ghi khi bản dựng lại làm mất chữ. Trả tối đa 12 từ, mỗi từ kèm số lần thiếu.
 */
export function lostWords(before: string[], plan: AdminDocPlan): string[] {
  const count = (texts: string[]) => {
    const m = new Map<string, number>();
    for (const t of texts)
      for (const w of key(t.replace(/(?<!\p{L})(UBND|HĐND)(?!\p{L})/giu, (x) => ABBR[key(x)] || x)).split(" ")) if (w) m.set(w, (m.get(w) || 0) + 1);
    return m;
  };
  const a = count(before);
  const b = count(planText(plan));
  const lost: string[] = [];
  for (const [w, n] of a) {
    const k = n - (b.get(w) || 0);
    if (k > 0) lost.push(k > 1 ? `${w} (×${k})` : w);
  }
  return lost.slice(0, 12);
}
