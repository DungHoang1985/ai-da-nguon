/**
 * Tách và ghép họ tên người Việt. Hàm thuần, không phụ thuộc Office.
 * Quy ước: họ = từ đầu, tên = từ cuối, đệm = phần giữa; một từ → chỉ có tên.
 * Không đoán họ kép (Tôn Nữ, Nguyễn Phước…): từ thứ hai luôn tính vào đệm.
 */

/** Chuẩn hóa khoảng trắng (kể cả khoảng trắng không ngắt, tab, xuống dòng) và dạng Unicode NFC */
function cleanSpaces(s: string): string {
  return String(s ?? "")
    .normalize("NFC")
    .replace(/[\s  -​  　﻿]+/g, " ")
    .trim();
}

/**
 * Tách họ tên: "Nguyễn  Văn An" → { hoDem: "Nguyễn Văn", ten: "An", ho: "Nguyễn", dem: "Văn" }.
 * Một từ ("An") → chỉ có tên; chuỗi rỗng → mọi phần rỗng.
 */
export function splitFullName(full: string): { hoDem: string; ten: string; ho: string; dem: string } {
  const parts = cleanSpaces(full).split(" ").filter(Boolean);
  if (parts.length === 0) return { hoDem: "", ten: "", ho: "", dem: "" };
  const ten = parts[parts.length - 1];
  if (parts.length === 1) return { hoDem: "", ten, ho: "", dem: "" };
  const ho = parts[0];
  const dem = parts.slice(1, -1).join(" ");
  return { hoDem: parts.slice(0, -1).join(" "), ten, ho, dem };
}

/** Ghép các phần họ tên, bỏ phần rỗng, chuẩn hóa khoảng trắng: joinName("Nguyễn", "", " Văn  An ") → "Nguyễn Văn An" */
export function joinName(...parts: string[]): string {
  return parts
    .map(cleanSpaces)
    .filter(Boolean)
    .join(" ");
}
