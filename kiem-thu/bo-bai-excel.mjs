// Chạy bộ bài Excel cố định (kiem-thu/cdp-bai/bo-bai-excel/) nhiều lần trên khung add-in đang mở (cổng 9229), chấm bằng mã.
//   node kiem-thu/bo-bai-excel.mjs --nhan <tên lần đo> --lan 3 [--tu 1] [--bai b1,b2,b3,b4] [--model free|giu] --ra <thư mục kết quả>
// Mỗi lượt: dựng lại sheet của bài → (chọn model miễn phí Nemotron) → giao việc trong hội thoại mới (tự bấm Cho phép, Làm tiếp) → chấm.
// Kết quả: <ra>/<nhan>-<bài>-<lần>.json và <ra>/<nhan>-tong.json (tỷ lệ đạt, tiêu chí đạt, lần gọi AI, token).
import { execFileSync } from "node:child_process";
import { mkdirSync, readFileSync, writeFileSync, readdirSync } from "node:fs";
import { join, dirname } from "node:path";
import { fileURLToPath } from "node:url";
import { tmpdir } from "node:os";

const here = dirname(fileURLToPath(import.meta.url));
const arg = (k, d) => {
  const i = process.argv.indexOf(`--${k}`);
  return i > 0 ? process.argv[i + 1] : d;
};
const nhan = arg("nhan", "do");
const lan = +arg("lan", "3");
const tu = +arg("tu", "1"); // số thứ tự lần đầu (chạy bù thêm lần mà không ghi đè)
const ra = arg("ra", join(here, "..", "_luu-cuc-bo", "bo-bai-excel")); // có lời AI: ngoài Git
const model = arg("model", "free");
const dir = join(here, "cdp-bai", "bo-bai-excel");
const baiFiles = Object.fromEntries(readdirSync(dir).filter((f) => /^b[0-9a-z]-.*\.js$/.test(f)).map((f) => [f.slice(0, 2), join(dir, f)]));
const bai = (arg("bai", Object.keys(baiFiles).sort().join(","))).split(",");
mkdirSync(ra, { recursive: true });
const tmp = join(tmpdir(), `aidn-bo-bai-${process.pid}`);
mkdirSync(tmp, { recursive: true });
const lib = join(here, "cdp-lib.js");
const chung = join(dir, "chung.js");
const vf = (name, body) => {
  const p = join(tmp, name);
  writeFileSync(p, body);
  return p;
};
const buocDung = vf("buoc-dung.js", 'var BUOC = "dung";\n');
const buocCham = vf("buoc-cham.js", 'var BUOC = "cham";\n');
// Hết giờ (lượt AI quá 8 phút mỗi lần gửi): bấm Dừng để lượt sau không chạy chồng, ghi nhận hetGio
const dungLai = vf(
  "dung-lai.js",
  ["const dang = busy();", "if (dang) { btn(/^Dừng$/)?.click(); for (let i = 0; i < 30 && busy(); i++) await sleep(1000); }", "return { hetGio: dang, conChay: busy() };", ""].join("\n")
);
const cheDoFree = vf("che-do-free.js", 'var CHE_DO = "free";\n');
const pickFree = vf(
  "pick-free.js",
  'const r0 = await pick("openrouter", /nemotron.*ultra.*free/i);\nif (document.querySelector(\'select[aria-label="Nhà cung cấp"]\')) btn(/^Model đang dùng/).click();\nreturn r0;\n'
);
function evalJs(files, timeoutMs = 120000) {
  const out = execFileSync(process.execPath, [join(here, "cdp.mjs"), "eval", "9229", lib, ...files], { encoding: "utf8", timeout: timeoutMs, maxBuffer: 64 << 20 });
  try {
    return JSON.parse(out);
  } catch {
    return { loiDoc: out.slice(-800) };
  }
}
const tong = {};
for (let l = tu; l < tu + lan; l++) {
  for (const b of bai) {
    const f = baiFiles[b];
    const src = readFileSync(f, "utf8");
    const m = src.match(new RegExp(`var YEU_CAU_${b.toUpperCase()} =[\\s\\S]*?;\\n`));
    const yc = vf(`yc-${b}.js`, `${m[0]}var YEU_CAU = YEU_CAU_${b.toUpperCase()};\n`);
    const t0 = Date.now();
    let kq;
    try {
      const d = evalJs([chung, buocDung, f]);
      if (model === "free") {
        evalJs([cheDoFree, join(here, "cdp-bai", "dot-9-chon.js")]); // chế độ Miễn phí (trần bước, nạp công cụ theo việc)
        evalJs([pickFree]);
      }
      const g = evalJs([yc, join(here, "cdp-bai", "tien-ich-giao-viec.js")], 2700000);
      const st = evalJs([dungLai]);
      const c = evalJs([chung, buocCham, f]);
      kq = { nhan, bai: b, lan: l, dung: d, hetGio: !!st.hetGio, giay: g.giay, lamTiep: g.lamTiep, daHoi: g.daHoi, ...c, hoiThoai: g.hoiThoai };
    } catch (e) {
      kq = { nhan, bai: b, lan: l, loi: String(e.message || e).slice(0, 600) };
    }
    const ok = kq.tieuChi ? kq.tieuChi.filter((t) => t.dat).length : 0;
    const n = kq.tieuChi ? kq.tieuChi.length : 0;
    kq.dat = n > 0 && ok === n;
    writeFileSync(join(ra, `${nhan}-${b}-${l}.json`), JSON.stringify(kq, null, 1));
    tong[b] = tong[b] || [];
    tong[b].push({ lan: l, dat: kq.dat, tieuChiDat: `${ok}/${n}`, lanGoi: kq.lanGoi, tokenVao: kq.tokenVao, giay: kq.giay, model: kq.model, loi: kq.loi });
    console.log(`${nhan} ${b} lần ${l}: ${kq.dat ? "ĐẠT" : "không đạt"} ${ok}/${n} · ${kq.lanGoi ?? "?"} lần gọi · ${Math.round((Date.now() - t0) / 1000)}s${kq.loi ? " · LỖI " + kq.loi.slice(0, 120) : ""}`);
    writeFileSync(join(ra, `${nhan}-tong-${bai.join("")}-tu${tu}.json`), JSON.stringify(tong, null, 1));
  }
}
