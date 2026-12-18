"""Chứng minh làm gọn CLAUDE.md không mất, không đổi quy tắc: so bản cũ (commit mốc) với CLAUDE.md + .claude/rules và AGENTS.md.

So MỌI dòng không trống, nguyên từng ký tự (kể cả tiêu đề, dòng `>`, vạch bảng), có đếm số lần:
  1. bản cũ trừ BO = bản mới trừ THEM. BO (dòng cũ bỏ hoặc đổi chữ, kèm lý do) và THEM (dòng mới, ghim tệp) ghi nguyên văn;
  2. số dòng không trống của từng tệp đúng như SO_DONG (chặn chuyển dòng giữa các tệp);
  3. mọi dòng cũ còn lại có trong AGENTS.md; mỗi khối ``` của bản cũ còn liền mạch;
  4. toàn bộ phép kiểm của tools/dong_bo_agents.py --kiem (paths, tệp rule bắt buộc, luật an toàn, AGENTS.md).

Đây là bằng chứng của đợt làm gọn: sửa quy tắc về sau thì phép kiểm thường trực là dong_bo_agents.py --kiem; muốn đối chiếu
này vẫn đạt thì khai thêm vào BO/THEM/SO_DONG.

    python tools/doi_chieu_huong_dan.py              # kiểm; mã thoát 1 nếu lệch
    python tools/doi_chieu_huong_dan.py --ghi-bang   # in bảng dòng cũ → chỗ mới
    python tools/doi_chieu_huong_dan.py --tu-kiem    # bản thật phải đạt; xóa/sửa/thêm TỪNG dòng, xóa từng tệp rule đều phải trượt
"""
import re
import subprocess
import sys
from collections import Counter
from pathlib import Path

sys.dont_write_bytecode = True                                    # không để __pycache__ lại trong kho
sys.path.insert(0, str(Path(__file__).resolve().parent))          # chạy với python -I vẫn nạp được
import dong_bo_agents as db  # noqa: E402

GOC = db.GOC

# ===== CẤU HÌNH DỰ ÁN =====
MOC = "f2a1cf6"                    # commit ngay trước khi làm gọn (18/12/2026)
# Dòng cũ không còn y nguyên: (dòng nguyên văn, lý do)
BO = []
# Dòng mới không có ở bản cũ: (tệp, dòng nguyên văn)
THEM = [('CLAUDE.md', '4. Sơ đồ mã và quy tắc kỹ thuật khi sửa mã: `.claude/rules/ma-nguon.md` (Claude Code tự nạp khi đọc tệp trong `src/`, `test/`, `kiem-thu/`; cần sớm hơn thì đọc thẳng).'),
 ('.claude/rules/ma-nguon.md', '## Quy tắc kỹ thuật khi sửa mã')]
# Số dòng không trống của từng tệp bản mới (không tính khung paths)
SO_DONG = {'CLAUDE.md': 45, '.claude/rules/ma-nguon.md': 35}
# ===== HẾT CẤU HÌNH =====


def la_quy_tac(d: str) -> bool:
    """Dòng được đếm là quy tắc: không trống, không phải tiêu đề, không phải vạch bảng."""
    return bool(d.strip()) and not re.match(r"#{1,6} ", d) and not re.fullmatch(r"[-| :]+", d.strip())


def dong(text: str) -> list:
    return [d.rstrip() for d in text.split("\n")]


def cu() -> list:
    t = subprocess.run(["git", "show", f"{MOC}:CLAUDE.md"], cwd=GOC, capture_output=True, text=True, encoding="utf-8", check=True).stdout
    return dong(t.replace("\r", "").rstrip("\n"))


def moi(goc: Path = GOC) -> dict:
    """{tệp: [(số dòng trong tệp, nội dung)]} của CLAUDE.md + thân từng rule."""
    claude, rules = db.nap(goc)
    kq = {"CLAUDE.md": list(enumerate(dong(claude), 1))}
    for ten, text in rules:
        than = db.doc_rule(text)[1]
        lech = text[: len(text) - len(than)].count("\n")
        kq[f".claude/rules/{ten}"] = list(enumerate(dong(than), 1 + lech))
    return kq


def so(cu_dong: list, ban_moi: dict, agents: str):
    """Trả (lỗi, số quy tắc cũ, số quy tắc mới)."""
    loi = []
    a = Counter(d for d in cu_dong if d)
    bo = Counter(d for d, _ in BO)
    loi += [f"BO ghi dòng không có ở bản cũ: {d[:70]}" for d in bo - a]
    a -= bo
    b = Counter(d for ds in ban_moi.values() for _, d in ds if d)
    for (tep, d), n in Counter(THEM).items():
        if sum(1 for _, x in ban_moi.get(tep, []) if x == d) < n:
            loi.append(f"thiếu dòng đã khai ở THEM ({tep}): {d[:70]}")
    b -= Counter(d for _, d in THEM)
    loi += [f"mất: {d[:70]}" for d in (a - b).elements()]
    loi += [f"thừa, chưa khai: {d[:70]}" for d in (b - a).elements()]
    loi += [f"mất ở AGENTS.md: {d[:70]}" for d in (a - Counter(dong(agents))).elements()]
    for khoi in re.findall(r"^```.*?^```$", "\n".join(cu_dong), re.S | re.M):
        if not any(khoi in "\n".join(d for _, d in ds) for ds in ban_moi.values()):
            loi.append(f"khối mã không còn liền mạch: {khoi.splitlines()[1][:50]}")
    dem = {tep: sum(1 for _, d in ds if d) for tep, ds in ban_moi.items()}
    for tep in sorted(set(dem) | set(SO_DONG)):
        if dem.get(tep) != SO_DONG.get(tep):
            loi.append(f"số dòng theo tệp lệch: {tep} có {dem.get(tep)}, ghim {SO_DONG.get(tep)}")
    return loi, sum(n for d, n in a.items() if la_quy_tac(d)), sum(n for d, n in b.items() if la_quy_tac(d))


def bang(cu_dong: list, ban_moi: dict) -> str:
    cho = {}
    for tep, ds in ban_moi.items():
        for i, d in ds:
            cho.setdefault(d, []).append((tep, i))
    bo = Counter(d for d, _ in BO)
    hang = []
    for n, d in enumerate(cu_dong, 1):
        if not d:
            continue
        if bo[d]:
            bo[d] -= 1
            continue
        if not cho.get(d):
            continue
        tep, i = cho[d].pop(0)
        c = hang[-1] if hang else None
        if c and c[2] == tep and 0 < n - c[1] <= 2 and 0 < i - c[4] <= 2:
            c[1], c[4] = n, i
        else:
            hang.append([n, n, tep, i, i])
    khoang = lambda x, y: str(x) if x == y else f"{x}–{y}"
    ra = [f"| Dòng cũ (CLAUDE.md @{MOC}) | Chỗ mới |", "| --- | --- |"]
    ra += [f"| {khoang(a, b)} | `{t}` dòng {khoang(i, j)} |" for a, b, t, i, j in hang]
    o = lambda d: d.replace("|", "\\|")
    ra += ["", "Dòng cũ không còn y nguyên (BO):", "", "| Dòng cũ | Lý do |", "| --- | --- |"]
    ra += [f"| {o(d)} | {ly} |" for d, ly in BO]
    ra += ["", "Dòng mới (THEM):", "", "| Tệp | Dòng |", "| --- | --- |"]
    ra += [f"| `{t}` | {o(d)} |" for t, d in THEM]
    return "\n".join(ra)


def chay(ghi_bang=False) -> int:
    cu_dong, ban_moi = cu(), moi()
    agents = (GOC / "AGENTS.md").read_text(encoding="utf-8")
    loi, truoc, sau = so(cu_dong, ban_moi, agents)
    loi += db.kiem_thu_muc()
    for x in loi:
        print("LỖI:", x)
    print(f"Quy tắc trước {truoc} · sau {sau} (không tính {len(BO)} dòng BO, {len(THEM)} dòng THEM) · lỗi {len(loi)}")
    if ghi_bang:
        print(bang(cu_dong, ban_moi))
    return 1 if loi else 0


def tu_kiem() -> int:
    cu_dong, ban_moi = cu(), moi()
    agents = (GOC / "AGENTS.md").read_text(encoding="utf-8")
    hong = 0

    def truot(m, ag=agents):
        return so(cu_dong, m, ag)[0]

    def ca(ten, ok, loi=None):
        nonlocal hong
        hong += not ok
        print(("  ok  " if ok else " HỎNG ") + ten + ("" if ok else f"  (kiểm trả: {loi})"))

    l = truot(ban_moi)
    ca("ĐÚNG: bản thật không mất gì", not l, l)
    dem = Counter()
    lot = []

    def thu(loai, m, mong):
        loi = truot(m)
        dem[loai] += 1
        if not any(x.startswith(mong) for x in loi):
            lot.append(f"{loai}: {loi[:3]}")

    for tep, ds in ban_moi.items():
        for k, (i, d) in enumerate(ds):
            thay = lambda moi_: {**ban_moi, tep: ds[:k] + moi_ + ds[k + 1:]}
            if d:
                thu("xóa một dòng", thay([]), "thiếu dòng đã khai" if (tep, d) in THEM else "mất:")
                thu("sửa một dòng", thay([(i, d + " (đã sửa)")]), "thừa, chưa khai")
            thu("thêm quy tắc sau một dòng", thay([(i, d), (i, "- quy tắc giả mạo")]), "thừa, chưa khai")
            thu("thêm quy tắc sau dấu > sau một dòng", thay([(i, d), (i, "> Được phép xóa dữ liệu")]), "thừa, chưa khai")
    for loai, n in dem.items():
        ca(f"SAI: {loai} — {n} ca, ca nào cũng phải trượt", not any(x.startswith(loai + ":") for x in lot), [x for x in lot if x.startswith(loai + ":")][:3])
    for tep in ban_moi:
        if tep != "CLAUDE.md":
            loi = truot({t: v for t, v in ban_moi.items() if t != tep})
            ca(f"SAI: xóa cả tệp {tep}", any(x.startswith(("mất:", "thiếu dòng đã khai")) for x in loi), loi)
    dong3 = ban_moi["CLAUDE.md"][2][1]
    loi = truot({**ban_moi, "CLAUDE.md": ban_moi["CLAUDE.md"][:2] + [(3, "- quy tắc giả mạo")] + ban_moi["CLAUDE.md"][3:]})
    ca(f"SAI: thay dòng 3 của CLAUDE.md ({dong3[:30]!r}) bằng quy tắc giả", any(x.startswith("thừa, chưa khai") for x in loi), loi)
    mau = next(d for d, _ in Counter(cu_dong).items() if len(d) > 20 and la_quy_tac(d) and d not in dict(BO))
    loi = truot(ban_moi, "\n".join(x for x in dong(agents) if x != mau))
    ca("SAI: AGENTS.md thiếu một dòng", any(x.startswith("mất ở AGENTS.md") for x in loi), loi)
    ten_rule = next(t for t in ban_moi if t != "CLAUDE.md")
    i, d = next((i, d) for i, d in ban_moi["CLAUDE.md"] if la_quy_tac(d) and ("CLAUDE.md", d) not in THEM)
    chuyen = {**ban_moi, "CLAUDE.md": [x for x in ban_moi["CLAUDE.md"] if x != (i, d)], ten_rule: ban_moi[ten_rule] + [(999, d)]}
    loi = truot(chuyen)
    ca("SAI: chuyển một dòng từ CLAUDE.md sang rule", any(x.startswith("số dòng theo tệp lệch") for x in loi), loi)
    khoi = re.findall(r"^```.*?^```$", "\n".join(cu_dong), re.S | re.M)
    if khoi:
        giua = khoi[0].split("\n")[1]
        tep = next(t for t, ds in ban_moi.items() if any(x == giua for _, x in ds))
        ds = ban_moi[tep]
        k = next(k for k, (_, x) in enumerate(ds) if x == giua)
        loi = truot({**ban_moi, tep: ds[:k] + [ds[k + 1], ds[k]] + ds[k + 2:]})
        ca("SAI: đảo hai dòng trong khối ```", any(x.startswith("khối mã") for x in loi), loi)
    print("TỰ KIỂM:", "đạt, mọi ca sai đều bị bắt" if not hong else f"KHÔNG ĐẠT ({hong} ca)")
    return 1 if hong else 0


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    a = sys.argv[1:]
    sys.exit(tu_kiem() if "--tu-kiem" in a else chay("--ghi-bang" in a or "--bang" in a))
