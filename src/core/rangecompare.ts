/** Đối chiếu hai bảng Excel bằng mã, chỉ đọc (4/12/2026 — đề xuất Kutools #1 `excel_compare`; bài đo B2 trượt đúng các lỗi này).
 *  Ghép dòng theo cột khóa (mã hợp đồng, CCCD, mã căn…), báo:
 *  - only_a / only_b: khóa chỉ có ở một bảng;
 *  - loose_match: khóa chỉ khớp sau khi bỏ hoa thường, dấu cách ("hd-002 " với "HD-002") — VLOOKUP, SUMIFS, XLOOKUP sẽ KHÔNG khớp;
 *  - multi: một khóa có nhiều dòng ở một bảng (VLOOKUP chỉ lấy dòng đầu; cần SUMIFS / COUNTIFS);
 *  - diff: khóa có ở cả hai, ô khác nhau ở các cột cùng tên (hoặc cùng vị trí khi không có tiêu đề);
 *  - type_diff: cùng giá trị nhưng một bên là số, bên kia là chữ số ("150.000.000") — tính toán, so khớp sẽ lệch.
 *  Không sửa, không gộp gì. */
import { parseCellNumber } from "./vn/vnnumber";
import { foldVi } from "./tablecheck";

export type CompareKind = "only_a" | "only_b" | "loose_match" | "multi" | "diff" | "type_diff";
export const COMPARE_KINDS: CompareKind[] = ["loose_match", "only_a", "only_b", "multi", "diff", "type_diff"];

export interface CompareSide {
  values: any[][];
  /** Ô trên trái (0-based) */
  origin: { row: number; col: number };
  /** Tên hiện cho người đọc, ví dụ "HD!A1:C7" */
  name: string;
}

export interface CompareInput {
  a: CompareSide;
  b: CompareSide;
  /** Cột khóa trong từng vùng (0-based); không có thì tự chọn */
  keyA?: number;
  keyB?: number;
  /** true / false / undefined = tự đoán dòng tiêu đề (dòng đầu toàn chữ) */
  hasHeaders?: boolean;
}

export interface CompareIssue {
  kind: CompareKind;
  key: string;
  /** Ô ở bảng A / B (địa chỉ không kèm sheet) */
  cellA?: string;
  cellB?: string;
  message: string;
}

export interface CompareResult {
  keyA: number;
  keyB: number;
  /** Các cặp cột được so (theo tên tiêu đề hoặc vị trí) */
  pairs: { a: number; b: number; name: string }[];
  rowsA: number;
  rowsB: number;
  matched: number;
  issues: CompareIssue[];
  counts: Partial<Record<CompareKind, number>>;
}

export const MAX_COMPARE_ISSUES = 80;

const colLetters = (c: number): string => {
  let s = "";
  let n = c + 1;
  while (n > 0) {
    const m = (n - 1) % 26;
    s = String.fromCharCode(65 + m) + s;
    n = Math.floor((n - 1) / 26);
  }
  return s;
};
const isEmpty = (v: any) => v === "" || v === null || v === undefined;
const isNum = (v: any) => typeof v === "number" && Number.isFinite(v);
/** Khóa đúng như Excel so khi tra: số 123 và chữ "123" là KHÁC nhau với VLOOKUP / XLOOKUP */
const exactKey = (v: any) => (isNum(v) ? `n:${v}` : `s:${String(v ?? "").normalize("NFC")}`);
/** Khóa nới: bỏ mọi khoảng trắng, chữ thường, NFC; số và chữ số cùng giá trị thì như nhau ("0123" giữ số 0) */
const looseKey = (v: any) => {
  if (isNum(v)) return String(v);
  const s = String(v ?? "").normalize("NFC").replace(/\s+/g, "").toLowerCase();
  return /^[1-9]\d{0,14}$/.test(s) ? String(Number(s)) : s;
};
const TOTAL = /^(?:tong cong|tong so|tong|cong|total)(?:\s*[:(-].*|\s+(?:[ivxlc]+|[a-d]|\d+)\.?)?$/;
const KEY_HEADER = /(\bma\b|ma hd|so hop dong|so hd\b|cccd|cmnd|can cuoc|ma so thue|\bmst\b|ma can|ma khach|so thua|ho chieu|\bid\b|\bcode\b|ma so)/;

const isWord = (v: any) => typeof v === "string" && v.trim() !== "" && parseCellNumber(v) === null;

function headerRow(values: any[][], hasHeaders?: boolean): boolean {
  if (hasHeaders !== undefined) return hasHeaders;
  const row = values[0] || [];
  const filled = row.filter((v) => !isEmpty(v));
  if (filled.length < 1 || !filled.every(isWord) || values.length < 2) return false;
  // Dòng đầu toàn chữ mà dòng dưới cũng toàn chữ ở mọi cột: chỉ nhận là tiêu đề khi có chữ quen của tiêu đề
  const below = values[1] || [];
  const differs = row.some((_, c) => !isEmpty(below[c]) && !isWord(below[c]));
  return differs || filled.some((v) => KEY_HEADER.test(foldVi(v)) || /\b(ten|ngay|so tien|tien|gia|dia chi|ghi chu|stt)\b/.test(foldVi(v)));
}

/** Chọn cột khóa: cột có tiêu đề mã (ưu tiên cùng tên ở hai bảng), không thì cột có nhiều giá trị khác nhau nhất trong hai cột đầu */
function pickKey(values: any[][], head: boolean, names: string[]): number {
  const byHeader = names.findIndex((n) => KEY_HEADER.test(foldVi(n)));
  if (byHeader >= 0) return byHeader;
  // Mã thường là chữ ("HD-001", "K1"): đếm giá trị chữ khác nhau, bỏ dòng tổng; hòa thì lấy cột bên trái
  const rows = values.slice(head ? 1 : 0).filter((r) => !(r || []).some((v) => typeof v === "string" && TOTAL.test(foldVi(v))));
  const width = Math.max(0, ...values.map((r) => r.length));
  let best = 0;
  let bestN = -1;
  for (let c = 0; c < Math.min(2, width); c++) {
    const n = new Set(rows.map((r) => r?.[c]).filter((v) => typeof v === "string" && v.trim()).map(looseKey)).size;
    if (n > bestN) [best, bestN] = [c, n];
  }
  return best;
}

interface Row {
  r: number;
  key: any;
  exact: string;
  loose: string;
}

function rowsOf(values: any[][], head: boolean, key: number): Row[] {
  const out: Row[] = [];
  for (let r = head ? 1 : 0; r < values.length; r++) {
    const row = values[r] || [];
    if (row.every(isEmpty)) continue;
    const k = row[key];
    if (isEmpty(k)) continue;
    if (row.some((v) => typeof v === "string" && TOTAL.test(foldVi(v)))) continue;
    out.push({ r, key: k, exact: exactKey(k), loose: looseKey(k) });
  }
  return out;
}

const same = (x: any, y: any): "same" | "type" | "diff" => {
  if (isEmpty(x) && isEmpty(y)) return "same";
  if (isNum(x) && isNum(y)) return Math.abs(x - y) <= 1e-9 * Math.max(1, Math.abs(x), Math.abs(y)) ? "same" : "diff";
  if (isNum(x) !== isNum(y)) {
    const n = isNum(x) ? x : y;
    const t = String(isNum(x) ? y : x);
    const p = parseCellNumber(t) ?? parseCellNumber(t, "dot");
    if (p && Math.abs(p.value - n) <= 1e-9 * Math.max(1, Math.abs(n))) return "type";
    return "diff";
  }
  const a = String(x ?? "").normalize("NFC").replace(/\s+/g, " ").trim();
  const b = String(y ?? "").normalize("NFC").replace(/\s+/g, " ").trim();
  return a === b ? "same" : "diff";
};

const show = (v: any) => (isEmpty(v) ? "(trống)" : `“${String(v).slice(0, 40)}”`);

export function compareRanges(input: CompareInput): CompareResult {
  const A = input.a.values || [];
  const B = input.b.values || [];
  const headA = headerRow(A, input.hasHeaders);
  const headB = headerRow(B, input.hasHeaders);
  const namesA = headA ? (A[0] || []).map((v) => String(v ?? "").replace(/\s+/g, " ").trim()) : [];
  const namesB = headB ? (B[0] || []).map((v) => String(v ?? "").replace(/\s+/g, " ").trim()) : [];
  let keyA = input.keyA ?? -1;
  let keyB = input.keyB ?? -1;
  if (keyA < 0 && keyB >= 0 && namesB[keyB]) keyA = namesA.findIndex((n) => foldVi(n) === foldVi(namesB[keyB]));
  if (keyB < 0 && keyA >= 0 && namesA[keyA]) keyB = namesB.findIndex((n) => foldVi(n) === foldVi(namesA[keyA]));
  if (keyA < 0) keyA = pickKey(A, headA, namesA);
  if (keyB < 0 && !headA && !headB && keyA < Math.max(0, ...B.map((r) => r.length))) keyB = keyA; // không tiêu đề: cùng vị trí
  if (keyB < 0) keyB = namesA[keyA] && namesB.some((n) => foldVi(n) === foldVi(namesA[keyA])) ? namesB.findIndex((n) => foldVi(n) === foldVi(namesA[keyA])) : pickKey(B, headB, namesB);

  // Cặp cột so: cùng tên tiêu đề (bỏ dấu, hoa thường); không có tiêu đề ở cả hai thì theo vị trí tính từ cột khóa
  const pairs: { a: number; b: number; name: string }[] = [];
  const widthA = Math.max(0, ...A.map((r) => r.length));
  const widthB = Math.max(0, ...B.map((r) => r.length));
  if (headA && headB) {
    namesA.forEach((n, c) => {
      if (!n || c === keyA) return;
      const j = namesB.findIndex((m, k) => k !== keyB && m && foldVi(m) === foldVi(n));
      if (j >= 0) pairs.push({ a: c, b: j, name: n });
    });
  } else if (!headA && !headB) {
    for (let d = 1; keyA + d < widthA && keyB + d < widthB; d++) pairs.push({ a: keyA + d, b: keyB + d, name: `cột ${colLetters(input.a.origin.col + keyA + d)}` });
  }

  const atA = (r: number, c: number) => `${colLetters(input.a.origin.col + c)}${input.a.origin.row + r + 1}`;
  const atB = (r: number, c: number) => `${colLetters(input.b.origin.col + c)}${input.b.origin.row + r + 1}`;
  const rowsA = rowsOf(A, headA, keyA);
  const rowsB = rowsOf(B, headB, keyB);
  const group = (rows: Row[], f: (x: Row) => string) => {
    const m = new Map<string, Row[]>();
    for (const x of rows) {
      const g = m.get(f(x));
      if (g) g.push(x);
      else m.set(f(x), [x]);
    }
    return m;
  };
  const exA = group(rowsA, (x) => x.exact);
  const exB = group(rowsB, (x) => x.exact);
  const loA = group(rowsA, (x) => x.loose);
  const loB = group(rowsB, (x) => x.loose);

  const issues: CompareIssue[] = [];
  const counts: Partial<Record<CompareKind, number>> = {};
  const add = (i: CompareIssue) => {
    counts[i.kind] = (counts[i.kind] || 0) + 1;
    issues.push(i);
  };
  const keyName = (k: any) => String(k).trim().slice(0, 40);

  // Khóa chỉ khớp khi nới (viết khác hoa thường, dấu cách, số với chữ số)
  const told = new Set<string>();
  const sheetA = input.a.name.split("!")[0];
  const sheetB = input.b.name.split("!")[0];
  const pairLoose = (x: Row, y: Row) => {
    if (told.has(`${x.r}|${y.r}`)) return;
    told.add(`${x.r}|${y.r}`);
    add({ kind: "loose_match", key: keyName(x.key), cellA: atA(x.r, keyA), cellB: atB(y.r, keyB), message: `Mã ${show(x.key)} (${sheetA}!${atA(x.r, keyA)}) và ${show(y.key)} (${sheetB}!${atB(y.r, keyB)}) chỉ khác hoa thường / dấu cách / kiểu số: VLOOKUP, SUMIFS, XLOOKUP sẽ KHÔNG khớp. Sửa mã cho giống hệt (nút “Chuẩn hóa chữ”).` });
  };
  // Dòng ở bảng này không có mã giống hệt ở bảng kia, nhưng có mã viết khác (kể cả khi bảng kia có thêm dòng viết đúng: "HD-002" và "hd-002 ")
  for (const x of rowsA) if (!exB.has(x.exact)) for (const y of loB.get(x.loose) || []) if (y.exact !== x.exact) pairLoose(x, y);
  for (const y of rowsB) if (!exA.has(y.exact)) for (const x of loA.get(y.loose) || []) if (x.exact !== y.exact) pairLoose(x, y);
  // Chỉ có ở một bên (so theo khóa nới để không báo hai lần cái đã báo "viết khác")
  for (const [k, xs] of loA) if (!loB.has(k)) add({ kind: "only_a", key: keyName(xs[0].key), cellA: atA(xs[0].r, keyA), message: `${show(xs[0].key)} có ở ${input.a.name} (${atA(xs[0].r, keyA)}) nhưng không có ở ${input.b.name}.` });
  for (const [k, ys] of loB) if (!loA.has(k)) add({ kind: "only_b", key: keyName(ys[0].key), cellB: atB(ys[0].r, keyB), message: `${show(ys[0].key)} có ở ${input.b.name} (${atB(ys[0].r, keyB)}) nhưng không có ở ${input.a.name}.` });

  // Một khóa nhiều dòng
  for (const [side, groups, at, key, name] of [
    ["A", loA, atA, keyA, input.a.name],
    ["B", loB, atB, keyB, input.b.name],
  ] as const) {
    for (const xs of groups.values()) {
      if (xs.length < 2) continue;
      const cells = xs.map((x) => at(x.r, key));
      add({ kind: "multi", key: keyName(xs[0].key), ...(side === "A" ? { cellA: cells[0] } : { cellB: cells[0] }), message: `${show(xs[0].key)} có ${xs.length} dòng ở ${name} (${cells.slice(0, 5).join(", ")}): VLOOKUP / XLOOKUP chỉ lấy dòng đầu — muốn cộng hết dùng SUMIFS; cột so chi tiết bỏ qua mã này.` });
    }
  }

  // Khác nhau từng ô (chỉ mã có đúng một dòng ở mỗi bên)
  let matched = 0;
  for (const [k, xs] of loA) {
    const ys = loB.get(k);
    if (!ys) continue;
    matched++;
    if (xs.length !== 1 || ys.length !== 1) continue;
    const x = xs[0];
    const y = ys[0];
    for (const p of pairs) {
      const va = A[x.r]?.[p.a];
      const vb = B[y.r]?.[p.b];
      const s = same(va, vb);
      if (s === "same") continue;
      add({
        kind: s === "type" ? "type_diff" : "diff",
        key: keyName(x.key),
        cellA: atA(x.r, p.a),
        cellB: atB(y.r, p.b),
        message:
          s === "type"
            ? `${show(x.key)} · ${p.name}: cùng giá trị nhưng một bên là số, một bên là chữ (${atA(x.r, p.a)} ${show(va)} / ${atB(y.r, p.b)} ${show(vb)}) — tính toán, so khớp sẽ lệch.`
            : `${show(x.key)} · ${p.name}: ${atA(x.r, p.a)} ${show(va)} ≠ ${atB(y.r, p.b)} ${show(vb)}.`,
      });
    }
  }

  const order = (k: CompareKind) => COMPARE_KINDS.indexOf(k);
  issues.sort((p, q) => order(p.kind) - order(q.kind));
  return { keyA, keyB, pairs, rowsA: rowsA.length, rowsB: rowsB.length, matched, issues: issues.slice(0, MAX_COMPARE_ISSUES), counts };
}

export const COMPARE_KIND_VI: Record<CompareKind, string> = {
  loose_match: "mã viết khác (không khớp khi tra)",
  only_a: "chỉ có ở bảng thứ nhất",
  only_b: "chỉ có ở bảng thứ hai",
  multi: "một mã nhiều dòng",
  diff: "ô khác nhau",
  type_diff: "số với chữ số",
};

export function compareBrief(counts: Partial<Record<CompareKind, number>>): string {
  const parts = COMPARE_KINDS.filter((k) => counts[k]).map((k) => `${COMPARE_KIND_VI[k]}: ${counts[k]}`);
  return parts.length ? parts.join("; ") : "hai bảng khớp nhau";
}
