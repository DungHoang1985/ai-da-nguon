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
