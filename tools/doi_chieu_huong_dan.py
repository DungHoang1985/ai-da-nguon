"""Chứng minh làm gọn CLAUDE.md không mất quy tắc: so bản cũ (commit mốc) với CLAUDE.md + .claude/rules và AGENTS.md.

"Quy tắc" = dòng không trống, không phải tiêu đề, không phải vạch bảng. Đạt khi:
  1. Tập dòng (có đếm số lần) của bản cũ = tập dòng của bản mới trừ các dòng thêm khai ở THEM.
  2. Mọi dòng cũ có trong AGENTS.md.
  3. Mỗi khối ``` của bản cũ còn liền mạch, đúng thứ tự dòng.

    python tools/doi_chieu_huong_dan.py             # kiểm; mã thoát 1 nếu lệch
    python tools/doi_chieu_huong_dan.py --bang      # in bảng dòng cũ → chỗ mới
    python tools/doi_chieu_huong_dan.py --tu-kiem   # ca cố ý sai phải trượt
"""
import re
import subprocess
import sys
from collections import Counter
from pathlib import Path

sys.dont_write_bytecode = True   # không để __pycache__ lọt vào kho công khai
from dong_bo_agents import GOC, doc_rule, nap

MOC = "f2a1cf6"   # commit trước khi làm gọn (18/12/2026)
# Dòng được thêm ở bản mới (đầu dòng → lý do). Không dòng cũ nào bị đổi chữ hay bỏ.
THEM = {"4. Sơ đồ mã và quy tắc kỹ thuật khi sửa mã:": "chỉ đường tới .claude/rules/ma-nguon.md"}


def la_quy_tac(d: str) -> bool:
    return bool(d.strip()) and not re.match(r"#{1,6} ", d) and not re.fullmatch(r"[-| :]+", d.strip())


def cu() -> str:
    return subprocess.run(["git", "show", f"{MOC}:CLAUDE.md"], cwd=GOC, capture_output=True, text=True,
                          encoding="utf-8", check=True).stdout.replace("\r", "")


def moi(claude: str, rules):
    """(tệp, số dòng trong tệp, nội dung) của CLAUDE.md + thân từng rule."""
    kq = [("CLAUDE.md", i, d) for i, d in enumerate(claude.split("\n"), 1)]
    for ten, text in rules:
        than = doc_rule(text)[1]
        lech = text[: len(text) - len(than)].count("\n")
        kq += [(f".claude/rules/{ten}", i, d) for i, d in enumerate(than.split("\n"), 1 + lech)]
    return kq


def so(ban_cu: str, ban_moi: list, agents: str):
    """Trả (lỗi, số quy tắc cũ, số quy tắc mới)."""
    loi = []
    a = Counter(d for d in ban_cu.split("\n") if la_quy_tac(d))
    b = Counter(d for _, _, d in ban_moi if la_quy_tac(d))
    them = Counter({d: n for d, n in b.items() if d.startswith(tuple(THEM))})
    if sum(them.values()) != len(THEM):
        loi.append(f"số dòng thêm {sum(them.values())} ≠ số đã khai {len(THEM)}")
    loi += [f"mất: {d[:70]}" for d in (a - (b - them))]
    loi += [f"thừa, chưa khai: {d[:70]}" for d in ((b - them) - a)]
    trong_ag = Counter(agents.split("\n"))
    loi += [f"mất ở AGENTS.md: {d[:70]}" for d in (a - trong_ag)]
    van = {}
    for tep, _, d in ban_moi:
        van.setdefault(tep, []).append(d)
    for khoi in re.findall(r"^```.*?^```$", ban_cu, re.S | re.M):
        if not any(khoi in "\n".join(v) for v in van.values()):
            loi.append(f"khối mã không còn liền mạch: {khoi.splitlines()[1][:50]}")
    return loi, sum(a.values()), sum((b - them).values())


def bang(ban_cu: str, ban_moi: list) -> str:
    cho = {}
    for tep, i, d in ban_moi:
        cho.setdefault(d, []).append((tep, i))
    hang = []
    for n, d in enumerate(ban_cu.split("\n"), 1):
        if not la_quy_tac(d) or not cho.get(d):
            continue
        tep, i = cho[d].pop(0)
        c = hang[-1] if hang else None
        if c and c[2] == tep and 0 < n - c[1] <= 2 and 0 < i - c[4] <= 2:
            c[1], c[4] = n, i
        else:
            hang.append([n, n, tep, i, i])
    khoang = lambda x, y: str(x) if x == y else f"{x}–{y}"
    return "\n".join([f"| Dòng cũ (CLAUDE.md @{MOC}) | Chỗ mới | Ghi chú |", "| --- | --- | --- |"]
                     + [f"| {khoang(a, b)} | `{t}` dòng {khoang(i, j)} | y nguyên |" for a, b, t, i, j in hang])


def tu_kiem(ban_cu, ban_moi, agents) -> int:
    hong = 0
    wef = next(x for x in ban_moi if "`Wef`" in x[2])
    rui_ro = "Word luôn ghi Track Changes."
    dong_khoi = next(x for x in ban_moi if x[2].startswith("src/office/"))
    ca = [("ĐÚNG: bản thật không mất gì", ban_moi, agents, False),
          ("SAI: bỏ quy tắc thư mục Wef", [x for x in ban_moi if x != wef], agents, True),
          ("SAI: đổi chữ một quy tắc", [(t, i, d.replace(rui_ro, "Word ghi Track Changes khi cần.")) for t, i, d in ban_moi], agents, True),
          ("SAI: thêm quy tắc chưa khai", ban_moi + [("CLAUDE.md", 999, "- quy tắc lạ")], agents, True),
          ("SAI: AGENTS.md thiếu một quy tắc", ban_moi, agents.replace(rui_ro, ""), True),
          ("SAI: sơ đồ mã bị xáo dòng", [x for x in ban_moi if x != dong_khoi] + [dong_khoi], agents, True)]
    for ten, m, ag, mong_loi in ca:
        ok = bool(so(ban_cu, m, ag)[0]) == mong_loi
        hong += not ok
        print(("  ok  " if ok else " HỎNG ") + ten)
    print("TỰ KIỂM:", "đạt, mọi ca sai đều bị bắt" if not hong else f"KHÔNG ĐẠT ({hong} ca)")
    return 1 if hong else 0


def main(argv) -> int:
    sys.stdout.reconfigure(encoding="utf-8")
    ban_cu, ban_moi = cu(), moi(*nap())
    agents = (GOC / "AGENTS.md").read_text(encoding="utf-8")
    if "--tu-kiem" in argv:
        return tu_kiem(ban_cu, ban_moi, agents)
    if "--bang" in argv:
        print(bang(ban_cu, ban_moi))
        return 0
    loi, truoc, sau = so(ban_cu, ban_moi, agents)
    for l in loi:
        print("LỖI:", l)
    print(f"Quy tắc trước {truoc} · sau {sau} (chưa tính {len(THEM)} dòng thêm) · lỗi {len(loi)}")
    return 1 if loi else 0


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))
