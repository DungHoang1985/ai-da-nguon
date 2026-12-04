// Tổng hợp kết quả bộ bài Excel từ các tệp <nhan>-<bài>-<lần>.json (kiem-thu/bo-bai-excel.mjs).
//   node kiem-thu/bo-bai-excel-tong.mjs [thư mục] [nhãn1,nhãn2…]   → bảng: nhãn · bài · lượt đạt / số lượt · tiêu chí đạt · lần gọi AI TB · model khác Nemotron
import { readdirSync, readFileSync } from "node:fs";
import { join, dirname } from "node:path";
import { fileURLToPath } from "node:url";

const here = dirname(fileURLToPath(import.meta.url));
const dir = process.argv[2] || join(here, "..", "_luu-cuc-bo", "bo-bai-excel");
const chon = process.argv[3] ? process.argv[3].split(",") : null;
const runs = readdirSync(dir)
  .map((f) => f.match(/^(.+)-(b[0-9a-z])-(\d+)\.json$/))
  .filter(Boolean)
  .filter((m) => !chon || chon.includes(m[1]))
  .map((m) => ({ nhan: m[1], bai: m[2], lan: +m[3], ...JSON.parse(readFileSync(join(dir, m[0]), "utf8")) }));
const g = {};
for (const r of runs) {
  const k = `${r.nhan}|${r.bai}`;
  (g[k] = g[k] || []).push(r);
}
const rows = [];
const tongNhan = {};
for (const [k, rs] of Object.entries(g).sort()) {
  const [nhan, bai] = k.split("|");
  const dat = rs.filter((r) => r.dat).length;
  const tc = rs.reduce((s, r) => s + (r.tieuChi || []).filter((t) => t.dat).length, 0);
  const tcN = rs.reduce((s, r) => s + (r.tieuChi || []).length, 0);
  const goi = rs.filter((r) => r.lanGoi).map((r) => r.lanGoi);
  // Model thật trả lời: khung ghi "Trả lời bởi …" khi tự đổi nguồn (OpenRouter lỗi → Cohere…)
  const khac = rs.filter((r) => /Trả lời bởi (?!.*Nemotron)/.test(r.hoiThoai || "") || (r.model && !/Nemotron/i.test(r.model))).length;
  const loi = rs.filter((r) => r.loi).length;
  rows.push(`${nhan} · ${bai} · đạt ${dat}/${rs.length} · tiêu chí ${tc}/${tcN} · gọi TB ${goi.length ? (goi.reduce((a, b) => a + b, 0) / goi.length).toFixed(1) : "?"}${khac ? ` · ${khac} lượt model khác` : ""}${loi ? ` · ${loi} lượt lỗi chạy` : ""}`);
  const t = (tongNhan[nhan] = tongNhan[nhan] || { dat: 0, n: 0, tc: 0, tcN: 0 });
  t.dat += dat;
  t.n += rs.length;
  t.tc += tc;
  t.tcN += tcN;
}
console.log(rows.join("\n"));
for (const [n, t] of Object.entries(tongNhan)) console.log(`TỔNG ${n}: đạt ${t.dat}/${t.n} lượt · tiêu chí ${t.tc}/${t.tcN}`);
