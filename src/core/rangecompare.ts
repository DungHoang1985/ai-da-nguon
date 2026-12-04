/** Đối chiếu hai bảng Excel bằng mã, chỉ đọc (4/12/2026 — đề xuất Kutools #1 `excel_compare`; bài đo B2 trượt đúng các lỗi này).
 *  Ghép dòng theo cột khóa (mã hợp đồng, CCCD, mã căn, tờ + thửa…), báo:
 *  - loose_match: mã chỉ khớp sau khi bỏ dấu cách / ký tự ẩn, số 0 đầu, số với chữ, bảng mã Unicode — VLOOKUP, XLOOKUP, MATCH sẽ KHÔNG khớp
 *    (khác hoa thường thì Excel vẫn khớp: không báo);
 *  - only_a / only_b: mã chỉ có ở một bảng;
 *  - multi: một mã nhiều dòng ở một bảng (VLOOKUP chỉ lấy dòng đầu);
 *  - no_key: dòng có số liệu mà ô mã trống hoặc lỗi (#N/A) — tra cứu bỏ sót;
 *  - diff: ô khác nhau ở cột cùng tên (hoặc cùng vị trí khi cả hai bảng không có tiêu đề);
 *  - type_diff: cùng giá trị nhưng một bên là số / ngày, bên kia là chữ ("150.000.000", "05/03/2026", "5%").
 *  Không sửa, không gộp gì. Phản biện mã 4/12 (15 điểm) đã sửa: xem test/unit/rangecompare.test.ts. */
import { parseCellNumber } from "./vn/vnnumber";
import { dateTextToSerial } from "./datetext";
import { foldVi } from "./tablecheck";

export type CompareKind = "loose_match" | "only_a" | "only_b" | "no_key" | "multi" | "diff" | "type_diff";
export const COMPARE_KINDS: CompareKind[] = ["loose_match", "only_a", "only_b", "no_key", "multi", "diff", "type_diff"];

export interface CompareSide {
  values: any[][];
  /** Chữ hiển thị (range.text) để nêu ngày, phần trăm đúng như người dùng thấy; không có thì dùng giá trị */
  text?: any[][];
  /** Ô trên trái (0-based) */
  origin: { row: number; col: number };
  /** Tên hiện cho người đọc, ví dụ "HD!A1:C7" */
  name: string;
}

export interface CompareInput {
  a: CompareSide;
  b: CompareSide;
  /** Cột khóa trong từng vùng (0-based); nhiều cột = khóa ghép (Số tờ + Số thửa). Không có thì tự chọn */
  keyA?: number[];
  keyB?: number[];
  /** true / false / undefined = tự đoán dòng tiêu đề */
  hasHeaders?: boolean;
}

export interface CompareIssue {
  kind: CompareKind;
  key: string;
  cellA?: string;
  cellB?: string;
  /** Số dòng / cặp gộp trong điểm này */
  count?: number;
  message: string;
}

export interface CompareResult {
  keyA: number[];
  keyB: number[];
  headerA: number;
  headerB: number;
  pairs: { a: number; b: number; name: string }[];
  rowsA: number;
  rowsB: number;
  matched: number;
  issues: CompareIssue[];
  counts: Partial<Record<CompareKind, number>>;
  /** Số điểm bị cắt bớt khi liệt kê (mỗi loại tối đa PER_KIND) */
  hidden: number;
  /** Cảnh báo về khóa ghép, cột không so được */
  warnings: string[];
}

/** Mỗi loại liệt kê tối đa ngần này điểm, để loại nhiều không che mất loại ít (phản biện #13) */
export const PER_KIND = 15;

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
const isErr = (v: any) => typeof v === "string" && /^#[A-Z0-9/!?_]+$/.test(v.trim());
const INVISIBLE = new RegExp("[" + [0xa0, 0x2007, 0x202f, 0x200b, 0x200c, 0x200d, 0x2060, 0xfeff].map((c) => String.fromCharCode(c)).join("") + "]", "g");

/** Khóa như Excel so khi tra (VLOOKUP / XLOOKUP / MATCH): không phân biệt hoa thường; số 123 khác chữ "123"; dấu cách, NFC/NFD là khác */
const exactOne = (v: any) => (isNum(v) ? `n:${v}` : `s:${String(v ?? "").toLowerCase()}`);
/** Khóa nới: bỏ mọi khoảng trắng và ký tự ẩn, NFC, chữ thường; chuỗi toàn chữ số bỏ số 0 đầu (mã mất số 0 — phản biện #10) */
const looseOne = (v: any) => {
  if (isNum(v)) return String(v);
  const s = String(v ?? "").normalize("NFC").replace(INVISIBLE, "").replace(/\s+/g, "").toLowerCase();
  return /^\d{1,30}$/.test(s) ? s.replace(/^0+(?=\d)/, "") : s;
};

const TOTAL = /^(?:tong cong|tong so|tong|cong|total|grand total|sub ?total)(?:\s*[:(-].*|\s+(?:[ivxlc]+|[a-d]|\d+)\.?)?$/;
const KEY_HEADER =
  /(?:^|[^a-z])(?:ma|ma hd|so hop dong|so hd|cccd|cmnd|can cuoc|ma so thue|mst|ma can|ma khach|so thua|thua dat so|ho chieu|id|code|ma so|so tk|so tai khoan|so gcn|so seri|so hieu|so giao dich|ma gd)(?:$|[^a-z])/;
const PARCEL_SHEET = /(?:^|[^a-z])(?:to ban do|so to|to so)(?:$|[^a-z])/;
const PARCEL_LOT = /(?:^|[^a-z])(?:so thua|thua dat so|thua so|thua)(?:$|[^a-z])/;
const HEADER_WORD = /(?:^|[^a-z])(?:stt|tt|ma|so|ten|ho ten|ngay|tien|gia|dia chi|ghi chu|dien tich|thua|can|loai|noi dung|ben mua|da thu|con lai|so tien)(?:$|[^a-z])/;

const isWord = (v: any) => typeof v === "string" && v.trim() !== "" && parseCellNumber(v) === null && dateTextToSerial(v) === null;

/** Dòng tiêu đề trong 5 dòng đầu (bỏ dòng tên bảng ở trên — phản biện #6): dòng đầu tiên ≥ 2 ô, toàn chữ, có chữ quen của tiêu đề
 *  hoặc dòng dưới khác kiểu. -1 = không có tiêu đề */
function headerRow(values: any[][], hasHeaders?: boolean): number {
  if (hasHeaders === false) return -1;
  for (let r = 0; r < Math.min(5, values.length - 1); r++) {
    const row = values[r] || [];
    const filled = row.filter((v) => !isEmpty(v));
    if (!filled.length) continue;
    if (!filled.every(isWord)) break;
    if (filled.length < 2 && (values[0] || []).length > 1) continue; // dòng tên bảng
    const below = values[r + 1] || [];
    const differs = row.some((_, c) => !isEmpty(below[c]) && !isWord(below[c]));
    if (hasHeaders || differs || filled.some((v) => HEADER_WORD.test(foldVi(v)))) return r;
    break;
  }
  return hasHeaders ? 0 : -1;
}

/** Cột số thứ tự 1, 2, 3… (số hoặc chữ số): không bao giờ là khóa (phản biện #9) */
function isSequence(vals: any[]): boolean {
  const n = vals.filter((v) => !isEmpty(v)).map((v) => (isNum(v) ? v : /^\s*\d+\s*$/.test(String(v)) ? Number(v) : NaN));
  if (n.length < 3 || n.some((x) => !Number.isInteger(x))) return false;
  let up = 0;
  for (let i = 1; i < n.length; i++) if (n[i] === n[i - 1] + 1) up++;
  return up >= 0.8 * (n.length - 1);
}

interface Row {
  r: number;
  exact: string;
  loose: string;
  shown: string;
}

const keyCells = (row: any[], key: number[]) => key.map((c) => row?.[c]);
/** Mã như trong ô, giữ dấu cách thừa để người đọc thấy (“hd-002 ”) */
const shownKey = (vals: any[]) => vals.map((v) => String(v ?? "")).join(" + ").slice(0, 60);

/** Dòng dữ liệu: bỏ dòng trống, dòng tổng (nhãn tổng ở ô khóa hoặc ô chữ đầu tiên khi ô khóa trống — phản biện #2);
 *  dòng có số liệu mà ô khóa trống / lỗi → noKey (phản biện #12) */
function rowsOf(values: any[][], head: number, key: number[]): { rows: Row[]; noKey: number[] } {
  const rows: Row[] = [];
  const noKey: number[] = [];
  for (let r = head + 1; r < values.length; r++) {
    const row = values[r] || [];
    if (row.every(isEmpty)) continue;
    const kv = keyCells(row, key);
    if (kv.some((v) => typeof v === "string" && TOTAL.test(foldVi(v)))) continue;
    if (kv.every(isEmpty) || kv.some(isErr)) {
      const firstText = row.find((v) => typeof v === "string" && v.trim() !== "");
      if (kv.every(isEmpty) && firstText && TOTAL.test(foldVi(firstText))) continue;
      if (row.some((v, c) => !key.includes(c) && !isEmpty(v))) noKey.push(r);
      continue;
    }
    rows.push({ r, exact: kv.map(exactOne).join("|"), loose: kv.map(looseOne).join("|"), shown: shownKey(kv) });
  }
  return { rows, noKey };
}

const group = (rows: Row[], f: (x: Row) => string) => {
  const m = new Map<string, Row[]>();
  for (const x of rows) {
    const g = m.get(f(x));
    if (g) g.push(x);
    else m.set(f(x), [x]);
  }
  return m;
};

/** Ứng viên cột khóa của một bảng: tiêu đề mã + cột gần như không trùng (≥ 80% giá trị khác nhau), không phải cột STT */
function candidates(values: any[][], head: number, names: string[]): number[] {
  const width = Math.max(0, ...values.map((r) => r.length));
  const data = values.slice(head + 1);
  const out: number[] = [];
  for (let c = 0; c < width; c++) {
    const col = data.map((r) => r?.[c]);
    const filled = col.filter((v) => !isEmpty(v) && !isErr(v));
    if (filled.length < 1 || isSequence(col)) continue;
    const distinct = new Set(filled.map(looseOne)).size;
    if ((names[c] && KEY_HEADER.test(foldVi(names[c]))) || (filled.length >= 2 && distinct >= 0.8 * filled.length && filled.some((v) => !isNum(v) || Number.isInteger(v)))) out.push(c);
  }
  return out.slice(0, 12);
}

const tol = (x: number, y: number) => Math.abs(x - y) <= Math.max(1e-6, 1e-12 * Math.max(Math.abs(x), Math.abs(y)));

/** Giá trị số của chữ: số kiểu Việt / Anh, "5%" → 0,05, ngày "05/03/2026" → số ngày Excel */
function textNumber(t: string): number | null {
  const s = t.trim();
  const d = dateTextToSerial(s);
  if (d !== null) return d;
  const pct = /%$/.test(s);
  const core = s.replace(/%$/, "").replace(/^\((.+)\)$/, "-$1");
  const p = parseCellNumber(core) ?? parseCellNumber(core, "dot");
  return p ? (pct ? p.value / 100 : p.value) : null;
}

const same = (x: any, y: any): "same" | "type" | "diff" => {
  const ex = isEmpty(x) || x === 0;
  const ey = isEmpty(y) || y === 0;
  if (ex && ey) return "same"; // trống với 0: như nhau (phản biện #14)
  if (isNum(x) && isNum(y)) return tol(x, y) ? "same" : "diff";
  if (isNum(x) !== isNum(y) && !isEmpty(x) && !isEmpty(y)) {
    const n = isNum(x) ? x : y;
    const v = textNumber(String(isNum(x) ? y : x));
    return v !== null && tol(v, n) ? "type" : "diff";
  }
  const a = String(x ?? "").normalize("NFC").replace(/\s+/g, " ").trim();
  const b = String(y ?? "").normalize("NFC").replace(/\s+/g, " ").trim();
  return a === b ? "same" : "diff";
};

export function compareRanges(input: CompareInput): CompareResult {
  const A = input.a.values || [];
  const B = input.b.values || [];
  const TA = input.a.text || A;
  const TB = input.b.text || B;
  const headA = headerRow(A, input.hasHeaders);
  const headB = headerRow(B, input.hasHeaders);
  const namesOf = (V: any[][], h: number) => (h >= 0 ? (V[h] || []).map((v) => String(v ?? "").replace(/\s+/g, " ").trim()) : []);
  const namesA = namesOf(A, headA);
  const namesB = namesOf(B, headB);
  const warnings: string[] = [];
  const looseSet = (V: any[][], h: number, key: number[]) => new Set(rowsOf(V, h, key).rows.map((x) => x.loose));

  // Chọn khóa
  let keyA = input.keyA?.length ? input.keyA : null;
  let keyB = input.keyB?.length ? input.keyB : null;
  const fA = namesA.map(foldVi);
  const fB = namesB.map(foldVi);
  // Tờ + thửa: khóa ghép khi cả hai bảng có hai cột này (phản biện #5)
  if (!keyA && !keyB) {
    const ps = (f: string[]) => [f.findIndex((n) => PARCEL_SHEET.test(n)), f.findIndex((n) => PARCEL_LOT.test(n) && !PARCEL_SHEET.test(n))];
    const [sa, la] = ps(fA);
    const [sb, lb] = ps(fB);
    if (sa >= 0 && la >= 0 && sb >= 0 && lb >= 0) [keyA, keyB] = [[sa, la], [sb, lb]];
  }
  if (keyA && !keyB && keyA.every((c) => fA[c])) {
    const m = keyA.map((c) => fB.indexOf(fA[c]));
    if (m.every((c) => c >= 0)) keyB = m;
  }
  if (keyB && !keyA && keyB.every((c) => fB[c])) {
    const m = keyB.map((c) => fA.indexOf(fB[c]));
    if (m.every((c) => c >= 0)) keyA = m;
  }
  if (!keyA || !keyB) {
    // Cặp cột ứng viên có nhiều mã chung nhất (phản biện #8); hòa thì ưu tiên cùng tên tiêu đề, rồi tiêu đề mã
    const ca = keyA ? [keyA] : candidates(A, headA, namesA).map((c) => [c]);
    const cb = keyB ? [keyB] : candidates(B, headB, namesB).map((c) => [c]);
    let best: { a: number[]; b: number[]; score: number } | null = null;
    for (const a of ca) {
      const sa = looseSet(A, headA, a);
      for (const b of cb) {
        if (a.length !== b.length) continue;
        const sb = looseSet(B, headB, b);
        let common = 0;
        for (const k of sa) if (sb.has(k)) common++;
        const sameName = a.length === 1 && fA[a[0]] && fA[a[0]] === fB[b[0]] ? 0.5 : 0;
        const known = a.length === 1 && KEY_HEADER.test(fA[a[0]] || "") && KEY_HEADER.test(fB[b[0]] || "") ? 0.25 : 0;
        const score = common + sameName + known;
        if (!best || score > best.score) best = { a, b, score };
      }
    }
    keyA = best?.a || keyA || [0];
    keyB = best?.b || keyB || [0];
  }

  // Cặp cột so: cùng tên tiêu đề; không tiêu đề ở cả hai thì theo vị trí tính từ cột khóa đầu
  const pairs: { a: number; b: number; name: string }[] = [];
  const widthA = Math.max(0, ...A.map((r) => r.length));
  const widthB = Math.max(0, ...B.map((r) => r.length));
  if (headA >= 0 && headB >= 0) {
    namesA.forEach((n, c) => {
      if (!n || keyA!.includes(c)) return;
      const j = namesB.findIndex((m, k) => !keyB!.includes(k) && m && foldVi(m) === foldVi(n));
      if (j >= 0) pairs.push({ a: c, b: j, name: n });
    });
  } else if (headA < 0 && headB < 0 && keyA.length === 1) {
    for (let d = 1; keyA[0] + d < widthA && keyB[0] + d < widthB; d++) pairs.push({ a: keyA[0] + d, b: keyB[0] + d, name: `cột ${colLetters(input.a.origin.col + keyA[0] + d)}` });
  }
  if (!pairs.length) warnings.push(headA >= 0 !== headB >= 0 ? "Một bảng có dòng tiêu đề, bảng kia không: chỉ so mã, không so ô nào." : "Không có cột cùng tên ngoài cột mã: chỉ so mã, không so ô nào.");

  const atA = (r: number, c: number) => `${colLetters(input.a.origin.col + c)}${input.a.origin.row + r + 1}`;
  const atB = (r: number, c: number) => `${colLetters(input.b.origin.col + c)}${input.b.origin.row + r + 1}`;
  const { rows: rowsA, noKey: noKeyA } = rowsOf(A, headA, keyA);
  const { rows: rowsB, noKey: noKeyB } = rowsOf(B, headB, keyB);
  const exA = group(rowsA, (x) => x.exact);
  const exB = group(rowsB, (x) => x.exact);
  const loA = group(rowsA, (x) => x.loose);
  const loB = group(rowsB, (x) => x.loose);

  const all: CompareIssue[] = [];
  const add = (i: CompareIssue) => all.push(i);
  const sheetA = input.a.name.split("!")[0];
  const sheetB = input.b.name.split("!")[0];

  // Mã viết khác: gộp theo nhóm khóa nới — mỗi cặp cách viết báo MỘT lần, kèm số dòng (phản biện #1: lặp mã từng gây tràn bộ nhớ)
  const why = (x: string, y: string) => {
    const nx = x.startsWith("n:");
    const ny = y.startsWith("n:");
    const sx = x.slice(2);
    const sy = y.slice(2);
    if (nx !== ny) return "một bên là số, một bên là chữ";
    if (/^\d+$/.test(sx.trim()) && /^\d+$/.test(sy.trim()) && sx.trim().replace(/^0+/, "") === sy.trim().replace(/^0+/, "")) return "một bên mất số 0 đầu";
    if (sx.normalize("NFC") === sy.normalize("NFC")) return "khác bảng mã Unicode (dựng sẵn / tổ hợp)";
    return "khác dấu cách hoặc ký tự ẩn";
  };
  for (const [k, xs] of loA) {
    const ys = loB.get(k);
    if (!ys) continue;
    const ea = group(xs, (x) => x.exact);
    const eb = group(ys, (y) => y.exact);
    for (const [ka, gx] of ea)
      for (const [kb, gy] of eb) {
        if (ka === kb || exB.has(ka) || exA.has(kb)) continue; // một cách viết đã khớp hẳn ở bảng kia: tra cứu vẫn tìm được
        add({
          kind: "loose_match",
          key: gx[0].shown,
          cellA: atA(gx[0].r, keyA[0]),
          cellB: atB(gy[0].r, keyB[0]),
          count: gx.length + gy.length,
          message: `Mã ${sheetA}!${atA(gx[0].r, keyA[0])} “${gx[0].shown}”${gx.length > 1 ? ` (${gx.length} dòng)` : ""} và ${sheetB}!${atB(gy[0].r, keyB[0])} “${gy[0].shown}”${gy.length > 1 ? ` (${gy.length} dòng)` : ""}: ${why(ka, kb)} — công thức tra cứu (VLOOKUP, XLOOKUP, MATCH) sẽ KHÔNG khớp. Sửa mã cho giống hệt.`,
        });
      }
  }
  // Trong cùng một bảng, cùng mã viết hai kiểu mà chỉ một kiểu khớp bảng kia: dòng viết khác bị tra cứu / cộng bỏ sót ("HD-002" và "hd-002 ")
  for (const [k, ys] of loB) {
    const eb = group(ys, (y) => y.exact);
    if (eb.size < 2 || !loA.has(k)) continue;
    const hit = [...eb.keys()].find((e) => exA.has(e));
    if (!hit) continue;
    for (const [e, gy] of eb) {
      if (e === hit) continue;
      add({ kind: "loose_match", key: gy[0].shown, cellB: atB(gy[0].r, keyB[0]), count: gy.length, message: `${sheetB}!${atB(gy[0].r, keyB[0])} “${gy[0].shown}” viết khác “${eb.get(hit)![0].shown}” (${why(e, hit)}): tra cứu, SUMIFS theo mã của ${sheetA} sẽ bỏ sót ${gy.length} dòng này.` });
    }
  }
  for (const [k, xs] of loA) {
    const ea = group(xs, (x) => x.exact);
    if (ea.size < 2 || !loB.has(k)) continue;
    const hit = [...ea.keys()].find((e) => exB.has(e));
    if (!hit) continue;
    for (const [e, gx] of ea) {
      if (e === hit) continue;
      add({ kind: "loose_match", key: gx[0].shown, cellA: atA(gx[0].r, keyA[0]), count: gx.length, message: `${sheetA}!${atA(gx[0].r, keyA[0])} “${gx[0].shown}” viết khác “${ea.get(hit)![0].shown}” (${why(e, hit)}): tra cứu theo mã này sang ${sheetB} sẽ trượt.` });
    }
  }

  for (const [k, xs] of loA) if (!loB.has(k)) add({ kind: "only_a", key: xs[0].shown, cellA: atA(xs[0].r, keyA[0]), message: `“${xs[0].shown}” có ở ${input.a.name} (${atA(xs[0].r, keyA[0])}) nhưng không có ở ${input.b.name}.` });
  for (const [k, ys] of loB) if (!loA.has(k)) add({ kind: "only_b", key: ys[0].shown, cellB: atB(ys[0].r, keyB[0]), message: `“${ys[0].shown}” có ở ${input.b.name} (${atB(ys[0].r, keyB[0])}) nhưng không có ở ${input.a.name}.` });

  for (const [rows, at, key, name, side] of [
    [noKeyA, atA, keyA, input.a.name, "A"],
    [noKeyB, atB, keyB, input.b.name, "B"],
  ] as const) {
    if (!rows.length) continue;
    const cells = rows.map((r) => at(r, key[0]));
    add({ kind: "no_key", key: "", ...(side === "A" ? { cellA: cells[0] } : { cellB: cells[0] }), count: rows.length, message: `${rows.length} dòng ở ${name} có số liệu mà ô mã trống hoặc lỗi (${cells.slice(0, 5).join(", ")}${rows.length > 5 ? "…" : ""}): tra cứu, cộng theo mã sẽ bỏ sót.` });
  }

  for (const [groups, at, key, name, side] of [
    [loA, atA, keyA, input.a.name, "A"],
    [loB, atB, keyB, input.b.name, "B"],
  ] as const) {
    for (const xs of groups.values()) {
      if (xs.length < 2) continue;
      const cells = xs.map((x) => at(x.r, key[0]));
      add({ kind: "multi", key: xs[0].shown, ...(side === "A" ? { cellA: cells[0] } : { cellB: cells[0] }), count: xs.length, message: `“${xs[0].shown}” có ${xs.length} dòng ở ${name} (${cells.slice(0, 5).join(", ")}): VLOOKUP / XLOOKUP chỉ lấy dòng đầu — muốn cộng hết dùng SUMIFS; không so từng ô cho mã này.` });
    }
  }

  // Khác từng ô (mã có đúng một dòng mỗi bên)
  let matched = 0;
  const showA = (r: number, c: number) => (isEmpty(A[r]?.[c]) ? "(trống)" : `“${String(TA[r]?.[c] ?? A[r]?.[c]).slice(0, 40)}”`);
  const showB = (r: number, c: number) => (isEmpty(B[r]?.[c]) ? "(trống)" : `“${String(TB[r]?.[c] ?? B[r]?.[c]).slice(0, 40)}”`);
  for (const [k, xs] of loA) {
    const ys = loB.get(k);
    if (!ys) continue;
    matched++;
    if (xs.length !== 1 || ys.length !== 1) continue;
    const x = xs[0];
    const y = ys[0];
    for (const p of pairs) {
      const s = same(A[x.r]?.[p.a], B[y.r]?.[p.b]);
      if (s === "same") continue;
      add({
        kind: s === "type" ? "type_diff" : "diff",
        key: x.shown,
        cellA: atA(x.r, p.a),
        cellB: atB(y.r, p.b),
        message:
          s === "type"
            ? `“${x.shown}” · ${p.name}: cùng giá trị nhưng một bên là số / ngày, một bên là chữ (${atA(x.r, p.a)} ${showA(x.r, p.a)} / ${atB(y.r, p.b)} ${showB(y.r, p.b)}) — tính toán, lọc sẽ lệch.`
            : `“${x.shown}” · ${p.name}: ${atA(x.r, p.a)} ${showA(x.r, p.a)} ≠ ${atB(y.r, p.b)} ${showB(y.r, p.b)}.`,
      });
    }
  }

  // Khóa có vẻ chưa đủ: hơn 20% dòng ở cả hai bảng là mã lặp (thiếu cột ghép như Số tờ) — phản biện #5
  const dupShare = (rows: Row[], g: Map<string, Row[]>) => (rows.length ? [...g.values()].filter((x) => x.length > 1).reduce((n, x) => n + x.length, 0) / rows.length : 0);
  if (rowsA.length >= 5 && rowsB.length >= 5 && dupShare(rowsA, loA) > 0.2 && dupShare(rowsB, loB) > 0.2)
    warnings.push("Mã lặp ở hơn 20% số dòng cả hai bảng: khóa có thể chưa đủ (ví dụ cần Số tờ + Số thửa). Gọi lại với key_column ghép, ví dụ \"A+B\".");
  const minRows = Math.min(rowsA.length, rowsB.length);
  if (minRows >= 3 && matched < 0.2 * minRows)
    warnings.push(`Chỉ ${matched} mã có ở cả hai bảng: có thể ghép sai cột mã (${colLetters(input.a.origin.col + keyA[0])} ↔ ${colLetters(input.b.origin.col + keyB[0])}). Nêu key_column / key_column_b nếu cần.`);

  const counts: Partial<Record<CompareKind, number>> = {};
  for (const i of all) counts[i.kind] = (counts[i.kind] || 0) + 1;
  const issues: CompareIssue[] = [];
  for (const k of COMPARE_KINDS) issues.push(...all.filter((i) => i.kind === k).slice(0, PER_KIND));
  return { keyA, keyB, headerA: headA, headerB: headB, pairs, rowsA: rowsA.length, rowsB: rowsB.length, matched, issues, counts, hidden: all.length - issues.length, warnings };
}

export const COMPARE_KIND_VI: Record<CompareKind, string> = {
  loose_match: "mã viết khác (tra cứu trượt)",
  only_a: "chỉ có ở bảng thứ nhất",
  only_b: "chỉ có ở bảng thứ hai",
  no_key: "dòng thiếu mã",
  multi: "một mã nhiều dòng",
  diff: "ô khác nhau",
  type_diff: "số với chữ số",
};

export function compareBrief(r: Pick<CompareResult, "counts" | "pairs">): string {
  const parts = COMPARE_KINDS.filter((k) => r.counts[k]).map((k) => `${COMPARE_KIND_VI[k]}: ${r.counts[k]}`);
  if (parts.length) return parts.join("; ");
  return r.pairs.length ? "hai bảng khớp nhau" : "mã hai bảng khớp nhau (không so ô nào)";
}
