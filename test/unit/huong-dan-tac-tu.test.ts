/** Tệp hướng dẫn tác tử (18/12/2026): AGENTS.md khớp CLAUDE.md + .claude/rules, đủ tệp rule, glob paths khớp tệp thật,
 *  quy tắc an toàn/hội thoại/git ở CLAUDE.md gốc (tools/dong_bo_agents.py). Sửa CLAUDE.md hoặc rules thì chạy lại lệnh sinh. */
import * as assert from "assert";
import { spawnSync } from "child_process";
import * as path from "path";

const ROOT = path.join(__dirname, "..", "..");

function chay(co: string) {
  const py = process.platform === "win32" ? "python" : "python3";
  return spawnSync(py, ["-I", "-B", path.join("tools", "dong_bo_agents.py"), co], { cwd: ROOT, encoding: "utf8" });
}

describe("Tệp hướng dẫn tác tử (CLAUDE.md, .claude/rules, AGENTS.md)", function () {
  this.timeout(60000);
  for (const [co, ten] of [["--kiem", "khớp bản sinh và đúng luật"], ["--tu-kiem", "mọi ca cố ý sai đều bị bắt"]]) {
    it(ten, () => {
      const r = chay(co);
      assert.strictEqual(r.status, 0, `${r.stdout}${r.stderr}${r.error ?? ""}`);
    });
  }
});
