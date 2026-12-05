import * as assert from "assert";
import * as fs from "fs";
import * as os from "os";
import * as path from "path";
import { spawnSync } from "child_process";

// 3/12/2026: lỗi lặp lại ba lần trong một phiên — sửa tệp .mjs của kiem-thu/ bằng đoạn Python/heredoc làm "\n" trong chuỗi JS thành
// dấu xuống dòng thật (SyntaxError chỉ lộ khi chạy bài thử, sau khi đã mở Office). Chặn bằng máy: mọi tệp .mjs của kiem-thu/ phải qua
// `node --check` trong npm test.
const check = (file: string) => spawnSync(process.execPath, ["--check", file], { encoding: "utf8" });

describe("Cú pháp các tệp chạy bài thử (kiem-thu/*.mjs)", () => {
  const dir = path.join(__dirname, "..", "..", "kiem-thu");
  const files = fs.readdirSync(dir).filter((f) => f.endsWith(".mjs"));
  it("có tệp để kiểm", () => assert.ok(files.length >= 5, String(files.length)));
  for (const f of files) {
    it(`node --check ${f}`, () => {
      const r = check(path.join(dir, f));
      assert.strictEqual(r.status, 0, r.stderr.slice(0, 400));
    });
  }
  it("Ca cố ý sai: chuỗi JS bị xuống dòng thật phải trượt", () => {
    const tmp = path.join(os.tmpdir(), `aidn-cu-phap-${process.pid}.mjs`);
    fs.writeFileSync(tmp, 'const a = "dong 1\ndong 2";\n');
    try {
      assert.notStrictEqual(check(tmp).status, 0);
    } finally {
      fs.unlinkSync(tmp);
    }
  });
});

// 4/12/2026: lỗi đó lặp lại ở bài thử .js (cdp-bai/doi-chieu-tien-ich.js: "\n" trong biểu thức chính quy thành xuống dòng thật).
// cdp.mjs ghép cdp-lib.js với bài thành thân một hàm async (có await, return ở ngoài cùng) nên không qua được node --check:
// biên dịch bằng AsyncFunction, không chạy. Lấy AsyncFunction lúc chạy vì ts-node dịch "async function" của tệp này sang hàm thường.
const AsyncFunction = new Function("return (async function () {}).constructor")() as new (body: string) => unknown;
const compileError = (body: string): string | null => {
  try {
    new AsyncFunction(body);
    return null;
  } catch (e: any) {
    return String(e?.message || e);
  }
};

// 5/12/2026: cdp.mjs eval không chạy bài khi khung đang chạy bản khác package.json (serve chưa gắn → thử nhầm bản đã phát hành).
describe("cdp.mjs eval: khung phải chạy đúng bản đang dựng (kiem-thu/phien-ban-khung.mjs)", () => {
  const mod = path.join(__dirname, "..", "..", "kiem-thu", "phien-ban-khung.mjs").replace(/\\/g, "/");
  const run = (khung: string, ban: string) => {
    const code = `import { kiemPhienBan } from "file:///${mod}"; console.log(JSON.stringify(kiemPhienBan(${JSON.stringify(khung)}, ${JSON.stringify(ban)})));`;
    const r = spawnSync(process.execPath, ["--input-type=module", "-e", code], { encoding: "utf8" });
    assert.strictEqual(r.status, 0, r.stderr);
    return JSON.parse(r.stdout);
  };
  it("khớp: bản x.y.0 hiện x.y", () => assert.strictEqual(run("AI Đa Nguồn\nv4.21\nTrò chuyện", "4.21.0"), null));
  it("khớp: bản vá hiện đủ", () => assert.strictEqual(run("AI Đa Nguồn v4.19.1", "4.19.1"), null));
  it("không đọc được số thì không chặn", () => assert.strictEqual(run("Cài đặt", "4.21.0"), null));
  it("Ca cố ý sai: khung chạy bản đã phát hành phải bị chặn", () => assert.match(String(run("AI Đa Nguồn\nv4.20\n", "4.21.0")), /v4\.20.*v4\.21/));
});

describe("Cú pháp bài thử trong khung add-in (kiem-thu/cdp-bai/*.js)", () => {
  const kt = path.join(__dirname, "..", "..", "kiem-thu");
  const lib = fs.readFileSync(path.join(kt, "cdp-lib.js"), "utf8");
  const files = fs.readdirSync(path.join(kt, "cdp-bai")).filter((f) => f.endsWith(".js"));
  it("có tệp để kiểm", () => assert.ok(files.length >= 20, String(files.length)));
  it("cdp-lib.js ghép với từng bài biên dịch được", () => {
    const bad = files.map((f) => [f, compileError(lib + "\n" + fs.readFileSync(path.join(kt, "cdp-bai", f), "utf8"))]).filter(([, e]) => e);
    assert.deepStrictEqual(bad, []);
  });
  it("Ca cố ý sai: biểu thức chính quy bị xuống dòng giữa chừng phải trượt", () => {
    assert.notStrictEqual(compileError(lib + "\nconst x = !/\nBên mua\n/.test(s);\nreturn x;"), null);
  });
});
