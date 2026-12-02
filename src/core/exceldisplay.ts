/** Đã đo trong Excel 26/11/2026: Office.js `range.text` trả chữ đã định dạng ("123.456.789") nhưng KHÔNG trả "####" khi cột hẹp
 *  (cột 12pt vẫn ra đủ chữ). Vì vậy ô cột hẹp phải tự ước: độ rộng chữ theo cỡ chữ so với độ rộng cột. */

/** Chữ hiển thị sau khi định dạng ô Excel (mức 2 việc 5, 26/11/2026): lệnh định dạng làm đổi cách hiện (định dạng số, độ rộng cột,
 *  cỡ chữ) tự trả chữ người dùng thấy và các ô hiện "####" (cột hẹp), để model không phải gọi thêm lệnh đọc — `excel_read_range`
 *  trả giá trị, không trả chữ hiển thị. Lời nhắc hệ thống coi kết quả lệnh ghi có nội dung sau khi ghi là đã đọc lại. */

/** Phần xem trước gửi model: tối đa ngần này hàng × cột (giữ kết quả công cụ nhỏ cho chế độ Miễn phí) */
export const DISPLAY_PREVIEW_ROWS = 6;
export const DISPLAY_PREVIEW_COLS = 8;
/** Tối đa số ô "####" nêu tên trong kết quả */
export const NARROW_LIST_MAX = 8;

export interface DisplayCheck {
  /** Chữ hiển thị của góc trên trái vùng */
  preview: string[][];
  /** Địa chỉ các ô số mà chữ ước rộng hơn cột (Excel sẽ hiện "####") */
  narrow: string[];
  narrowTotal: number;
}

/** Độ rộng ước (pt) của chữ một ô số, theo số đo "tự giãn cột" trong Excel 26/11/2026 (Calibri cỡ 11 → hệ số ×cỡ chữ):
 *  chữ số 5,4pt (0,49·cỡ); dấu chấm, phẩy, khoảng trắng 2,7–3pt (0,26); "/" và ":" 4,2pt (0,38); "%" 7,5pt (0,68); ký tự khác 0,55;
 *  lề ô 5,4pt (0,49). Đo: "12345678" 48,6 · "09/12/2025" 57 · "123.456.789" 60 · "1.234,50" 43,2 · "12,5%" 31,8 · cỡ 20 "12345678" 90. */
export function estimateWidth(text: string, size = 11): number {
  let em = 0.49;
  for (const ch of String(text)) em += /[0-9]/.test(ch) ? 0.49 : /[.,\s]/.test(ch) ? 0.26 : /[/:]/.test(ch) ? 0.38 : ch === "%" ? 0.68 : 0.55;
  return em * size;
}

/** text, values: ma trận cùng cỡ của vùng (Office.js `range.text`, `range.values`); addr(i, j): địa chỉ ô ở hàng i, cột j của vùng;
 *  widths[j]: độ rộng cột j (pt), null = không biết (không xét cột đó); size: cỡ chữ của vùng (null = trộn nhiều cỡ → 11).
 *  Chỉ xét ô có giá trị là số (số, ngày, giờ): chữ thường tràn sang ô bên cạnh chứ không hiện "####". Dư 1pt để không báo nhầm sát mép. */
export function checkDisplay(text: string[][], values: any[][], addr: (i: number, j: number) => string, widths: (number | null)[] = [], size: number | null = 11): DisplayCheck {
  const narrow: string[] = [];
  let narrowTotal = 0;
  text.forEach((r, i) =>
    r.forEach((t, j) => {
      const w = widths[j];
      if (typeof values?.[i]?.[j] !== "number" || typeof w !== "number" || w <= 0) return;
      if (estimateWidth(String(t ?? ""), size || 11) > w + 1) {
        narrowTotal++;
        if (narrow.length < NARROW_LIST_MAX) narrow.push(addr(i, j));
      }
    })
  );
  const preview = text.slice(0, DISPLAY_PREVIEW_ROWS).map((r) => r.slice(0, DISPLAY_PREVIEW_COLS).map((t) => String(t ?? "").slice(0, 40)));
  return { preview, narrow, narrowTotal };
}

/** Câu nối vào kết quả lệnh định dạng khi có ô "####" */
export function narrowNote(d: DisplayCheck): string {
  if (!d.narrowTotal) return "";
  return `; CHÚ Ý: ${d.narrowTotal} ô số có thể hiện "####" vì cột hẹp hơn chữ (ước theo cỡ chữ) (${d.narrow.join(", ")}${d.narrowTotal > d.narrow.length ? ", …" : ""}) — nới cột (column_width hoặc autofit_columns) rồi mới báo xong`;
}

/** Số chữ số thập phân thật của một số (tối đa 10), bỏ sai số dấu phẩy động: 75.25 → 2, 120.5 → 1, 98 → 0 */
export function decimalsOf(v: number): number {
  for (let d = 0; d <= 10; d++) {
    const x = v * 10 ** d;
    if (Math.abs(Math.round(x) - x) < 1e-7 * Math.max(1, Math.abs(x))) return d;
  }
  return 10;
}

/** Số chữ số thập phân định dạng số hiện ra (phần cho số dương): "#,##0" → 0, "#,##0.0" → 1, "0.00%" → 2 (+ cờ phần trăm).
 *  Định dạng ngày giờ, chữ (@), General, khoa học (E) → null: không xét. */
export function formatDecimals(fmt: string): { decimals: number; percent: boolean } | null {
  const first = String(fmt || "").split(";")[0].replace(/"[^"]*"/g, "").replace(/\\./g, "").replace(/\[[^\]]*\]/g, "");
  if (!/[0#?]/.test(first) || /[@Ee]|[dmyhs]/i.test(first) || /^general$/i.test(first.trim())) return null;
  const m = /\.([0#?]+)/.exec(first);
  return { decimals: m ? m[1].length : 0, percent: first.includes("%") };
}

/** Chạy thật 2/12/2026 (bảng bồi thường): model đặt "#,##0.0" cho cột diện tích có 75,25 → in ra 75,3 mà không ai thấy. Lệnh định dạng
 *  tự báo các ô số mà định dạng làm tròn khi hiện / in, kèm số chữ số thập phân cần có. */
export function roundingNote(fmt: string, text: string[][], values: any[][], addr: (i: number, j: number) => string): string {
  const fd = formatDecimals(fmt);
  if (!fd) return "";
  const hit: string[] = [];
  let total = 0;
  let need = fd.decimals;
  values.forEach((r, i) =>
    r.forEach((v, j) => {
      if (typeof v !== "number" || !Number.isFinite(v)) return;
      const d = decimalsOf(fd.percent ? v * 100 : v);
      if (d <= fd.decimals) return;
      total++;
      need = Math.max(need, Math.min(d, 6));
      if (hit.length < 3) hit.push(`${addr(i, j)}: ${String(fd.percent ? +(v * 100).toFixed(10) : v).replace(".", ",")}${fd.percent ? "%" : ""} hiện “${String(text?.[i]?.[j] ?? "")}”`);
    })
  );
  if (!total) return "";
  return `; CHÚ Ý: định dạng "${fmt}" làm tròn khi hiện và in ${total} ô (${hit.join("; ")}${total > hit.length ? "; …" : ""}) — cần hiện đúng số thì dùng ${need} chữ số thập phân, ví dụ "#,##0.${"0".repeat(need)}"`;
}
