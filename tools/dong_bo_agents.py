"""Sinh AGENTS.md (cho Codex, Antigravity) từ CLAUDE.md + .claude/rules/*.md, và kiểm không lệch.

Vì sao: Claude Code nạp quy tắc theo mảng từ .claude/rules/ (khung `paths:`), còn Codex không hiểu thư mục đó và chỉ
đọc AGENTS.md. Nên AGENTS.md là bản ĐỦ: CLAUDE.md rồi toàn bộ từng tệp rules (bỏ khung `paths:`, thay bằng một dòng
ghi phạm vi). Sửa CLAUDE.md hoặc rules rồi chạy lại; không sửa AGENTS.md bằng tay.

    python tools/dong_bo_agents.py            # sinh lại AGENTS.md
    python tools/dong_bo_agents.py --kiem     # AGENTS.md khớp bản sinh, khung rules hợp lệ, mỗi glob khớp tệp thật,
                                              # mã nội dòng không bị cắt đôi, dưới 32 KiB (mã thoát 1 nếu lỗi)
    python tools/dong_bo_agents.py --tu-kiem  # ca đúng và các ca cố ý sai (mỗi ca sai phải bị bắt)

Trần 32 KiB: project_doc_max_bytes mặc định của Codex; quá trần thì Codex cắt cuối tệp, tức mất quy tắc.
"""
import re
import subprocess
import sys
from pathlib import Path

GOC = Path(__file__).resolve().parents[1]
TRAN_BYTE = 32 * 1024
DAU = ("<!-- SINH TỰ ĐỘNG bằng tools/dong_bo_agents.py từ CLAUDE.md + .claude/rules/*.md, cho Codex và Antigravity (agy). "
       "Không sửa tay: sửa CLAUDE.md hoặc .claude/rules rồi chạy lại `python tools/dong_bo_agents.py`. "
       "Bản này đủ: phần gốc rồi từng quy tắc theo mảng (Claude Code chỉ nạp mảng khi đụng tệp khớp; ở đây luôn có mặt). -->\n\n")


def doc_rule(text: str):
    """Tách khung `paths:` và thân. Trả (danh sách paths, thân). Khung hỏng → ValueError."""
    m = re.match(r"---\n(.*?)\n---\n", text, re.S)
    if not m:
        raise ValueError("thiếu khung --- ... --- ở đầu tệp")
    khung = m.group(1).splitlines()
    if not khung or khung[0].strip() != "paths:":
        raise ValueError("khung phải mở đầu bằng 'paths:'")
    paths = []
    for dong in khung[1:]:
        k = re.fullmatch(r'\s+- "([^"]+)"', dong)
        if not k:
            raise ValueError(f"dòng paths không đúng dạng '  - \"glob\"': {dong!r}")
        paths.append(k.group(1))
    if not paths:
        raise ValueError("paths rỗng")
    return paths, text[m.end():]


def khop(glob: str, tep: str) -> bool:
    """`**` qua nhiều thư mục, `*` trong một thư mục."""
    mau = "".join(".*" if x == "**" else "[^/]*" if x == "*" else re.escape(x) for x in re.split(r"(\*\*|\*)", glob))
    return re.fullmatch(mau, tep) is not None


def tep_that() -> list:
    r = subprocess.run(["git", "ls-files", "-z"], cwd=GOC, capture_output=True, check=True)
    return r.stdout.decode("utf-8").split("\0")


def ma_cat_doi(text: str) -> list:
    """Dòng có số dấu ` lẻ (như test/unit/tai-lieu.test.ts, phép đó không quét .claude/rules)."""
    kq, rao = [], False
    for i, d in enumerate(text.split("\n"), 1):
        if re.match(r"\s*```", d):
            rao = not rao
        elif not rao and re.sub(r"``[^`].*?``", "", d).count("`") % 2:
            kq.append(i)
    return kq


def nap(goc: Path = GOC):
    claude = (goc / "CLAUDE.md").read_text(encoding="utf-8")
    rules = [(p.name, p.read_text(encoding="utf-8")) for p in sorted((goc / ".claude" / "rules").glob("*.md"))]
    return claude, rules


def sinh(claude: str, rules) -> str:
    kq = DAU + claude.rstrip("\n") + "\n"
    for ten, text in rules:
        paths, than = doc_rule(text)
        kq += (f"\n---\n\n<!-- Quy tắc theo mảng: .claude/rules/{ten}. Claude Code nạp khi đụng: {', '.join(paths)}. "
               f"Với bạn thì luôn áp dụng. -->\n\n" + than.rstrip("\n") + "\n")
    return kq


def kiem(agents: str, claude: str, rules, tep: list) -> list:
    try:
        mong = sinh(claude, rules)
    except ValueError as e:
        return [f"khung rules hỏng: {e}"]
    loi = []
    if agents != mong:
        loi.append("AGENTS.md lệch bản sinh từ CLAUDE.md + rules (chạy lại tools/dong_bo_agents.py)")
    for ten, text in rules:
        paths, than = doc_rule(text)
        if than.strip() not in agents:
            loi.append(f"thân .claude/rules/{ten} không có đủ trong AGENTS.md")
        loi += [f".claude/rules/{ten}: glob không khớp tệp nào: {g}" for g in paths if not any(khop(g, t) for t in tep)]
        loi += [f".claude/rules/{ten}:{n}: mã nội dòng bị cắt đôi" for n in ma_cat_doi(text)]
    if claude.strip() not in agents:
        loi.append("CLAUDE.md không có đủ trong AGENTS.md")
    n = len(agents.encode("utf-8"))
    if n > TRAN_BYTE:
        loi.append(f"AGENTS.md {n} byte vượt trần Codex {TRAN_BYTE}: Codex sẽ cắt cuối tệp")
    return loi


def tu_kiem() -> int:
    tep = ["x/a.ts", "y/s/b.ts", "z/c.py"]
    claude = "# T\n\n- quy tắc gốc một\n"
    r1 = ("a.md", '---\npaths:\n  - "x/**"\n---\n## A\n\n- quy tắc mảng a\n')
    r2 = ("b.md", '---\npaths:\n  - "y/**"\n  - "z/*.py"\n---\n## B\n\n- quy tắc mảng b\n')
    rules = [r1, r2]
    ag = sinh(claude, rules)
    sua_b = lambda cu, moi: [r1, (r2[0], r2[1].replace(cu, moi, 1))]
    ca = [("ĐÚNG: bản sinh khớp", ag, rules, True),
          ("SAI: AGENTS.md thiếu hẳn thân rule b", sinh(claude, [r1]), rules, False),
          ("SAI: AGENTS.md sửa một chữ", ag.replace("mảng a", "mảng A"), rules, False),
          ("SAI: rules thêm quy tắc mà AGENTS.md chưa sinh lại", ag, [r1, (r2[0], r2[1] + "- quy tắc mới\n")], False),
          ("SAI: vượt trần 32 KiB", None, [r1, (r2[0], r2[1] + "- " + "x" * TRAN_BYTE + "\n")], False),
          ("SAI: khung paths thiếu dấu đóng", ag, sua_b("\n---\n", "\n"), False),
          ("SAI: khung paths rỗng", ag, [r1, (r2[0], "---\npaths:\n---\n## B\n")], False),
          ("SAI: glob không khớp tệp thật", None, sua_b("z/*.py", "khong-co/*.py"), False),
          ("SAI: mã nội dòng cắt đôi trong rule", None, sua_b("mảng b", "mảng `b"), False)]
    hong = 0
    for ten, agents, rl, mong_dat in ca:
        if agents is None:                       # AGENTS.md sinh đúng, lỗi nằm ở rules
            agents = sinh(claude, rl)
        loi = kiem(agents, claude, rl, tep)
        ok = (not loi) == mong_dat
        hong += not ok
        print(("  ok  " if ok else " HỎNG ") + ten + ("" if ok else f"  (kiểm trả: {loi})"))
    print("TỰ KIỂM:", "đạt, mọi ca sai đều bị bắt" if not hong else f"KHÔNG ĐẠT ({hong} ca)")
    return 1 if hong else 0


def main(argv) -> int:
    sys.stdout.reconfigure(encoding="utf-8")
    if "--tu-kiem" in argv:
        return tu_kiem()
    claude, rules = nap()
    dich = GOC / "AGENTS.md"
    if "--kiem" in argv:
        loi = kiem(dich.read_text(encoding="utf-8") if dich.exists() else "", claude, rules, tep_that())
        for l in loi:
            print("LỖI:", l)
        print("AGENTS.md:", "khớp" if not loi else "KHÔNG đạt")
        return 1 if loi else 0
    dich.write_bytes(sinh(claude, rules).encode("utf-8"))
    print(f"Đã sinh AGENTS.md ({dich.stat().st_size} byte, trần Codex {TRAN_BYTE})")
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))
