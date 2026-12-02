/** Tài liệu Markdown không bị ký tự thoát làm hỏng (2/12/2026). Lỗi lặp lại ba lần: `n của PowerShell nháy đơn ghi nguyên văn,
 *  \n trong heredoc bash thành xuống dòng giữa một mã nội dòng (docs/quy-tac/word.md: "báo `" + xuống dòng + "ot_checked`").
 *  Dấu hiệu chung: một dòng có số dấu ` lẻ (mã nội dòng bị cắt đôi). Bỏ qua dòng rào ``` và đoạn ``…`` (viết dấu ` đứng riêng
 *  thì đặt trong ``…``, không dùng \` vì trong mã nội dòng gạch chéo không thoát). */
import * as assert from "assert";
import * as fs from "fs";
import * as path from "path";

const ROOT = path.join(__dirname, "..", "..");

export function brokenCodeLines(text: string): number[] {
  const bad: number[] = [];
  let fence = false;
  text.split("\n").forEach((line, i) => {
    if (/^\s*```/.test(line)) {
      fence = !fence;
      return;
    }
    if (fence) return;
    const rest = line.replace(/``[^`].*?``/g, "");
    if ((rest.match(/`/g) || []).length % 2 === 1) bad.push(i + 1);
  });
  return bad;
}

const mdFiles = (): string[] => {
  const out = ["CLAUDE.md", path.join("tasks", "HANDOFF.md")];
  const walk = (rel: string) => {
    for (const e of fs.readdirSync(path.join(ROOT, rel), { withFileTypes: true })) {
      const r = path.join(rel, e.name);
      if (e.isDirectory()) walk(r);
      else if (e.name.endsWith(".md")) out.push(r);
    }
  };
  walk("docs");
  return out;
};

describe("Tài liệu Markdown không bị ký tự thoát làm hỏng", () => {
  it("ca cố ý sai: \\n thành xuống dòng giữa mã nội dòng thì bị bắt", () => {
    const hong = "đoạn không định vị được thì báo `\not_checked`, không im lặng.";
    assert.deepStrictEqual(brokenCodeLines(hong), [1, 2]);
    assert.deepStrictEqual(brokenCodeLines("báo `not_checked`; ghi `` `n `` và `\\` là được"), []);
    assert.deepStrictEqual(brokenCodeLines("```\nmột `dòng lẻ trong rào\n```"), []);
  });
  it("mã nguồn, bài thử, tài liệu không chứa ký tự điều khiển lạc (backspace, U+2028/2029 — script vá làm rơi dấu \\ hay công cụ sửa đổi \\uXXXX thành ký tự thật)", () => {
    const BAD = /[\u0000-\u0008\u000b\u000c\u000e-\u001f\u2028\u2029]/;
    assert.ok(BAD.test("a" + String.fromCharCode(8) + "b") && BAD.test("/[\\v" + String.fromCharCode(0x2028) + "]/"), "ca cố ý sai phải bị bắt");
    const files: string[] = [];
    const walk = (rel: string) => {
      for (const e of fs.readdirSync(path.join(ROOT, rel), { withFileTypes: true })) {
        const r = path.join(rel, e.name);
        if (e.isDirectory()) walk(r);
        else if (/\.(ts|tsx|js|mjs|md)$/.test(e.name)) files.push(r);
      }
    };
    ["src", "test/unit", "kiem-thu/cdp-bai", "docs"].forEach(walk);
    // Chuỗi TCVN3 thật trong bài thử dùng ký tự 0x80–0xFF, không phải ký tự điều khiển; \v thật (Shift+Enter) viết bằng \v trong mã
    const bad = files.filter((f) => BAD.test(fs.readFileSync(path.join(ROOT, f), "utf8")));
    assert.deepStrictEqual(bad, []);
  });
  it("CLAUDE.md, tasks/HANDOFF.md, docs/**/*.md: không dòng nào có mã nội dòng bị cắt đôi", () => {
    const loi = mdFiles().flatMap((f) => brokenCodeLines(fs.readFileSync(path.join(ROOT, f), "utf8").replace(/\r/g, "")).map((n) => `${f}:${n}`));
    assert.deepStrictEqual(loi, []);
  });
});
