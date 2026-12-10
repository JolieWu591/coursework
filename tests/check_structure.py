# -*- coding: utf-8 -*-
"""check_structure —— 仓库结构自检（frontmatter / 关键文件 / 档案未入库）

    python tests/check_structure.py

★ 零外部依赖，纯标准库。
★ 它检查的是「这个仓作为 skill 装到别人机器上还能不能正常用」：
  · SKILL.md 的 frontmatter 有没有 name / description
  · 关键脚本齐不齐
  · **个人档案有没有被误提交进仓**（这条最要紧）
"""
import os
import subprocess
import sys

REPO_ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))

# 本仓需要的文件（相对路径）
REQUIRED_FILES = [
    "SKILL.md",
    "README.md",
    "LICENSE",
    ".gitignore",
    "references/profile.md",
    "scripts/init_profile.py",
    "scripts/docx_fill.py",
    "scripts/check_docx.py",
    "scripts/doc_to_docx.py",
    "scripts/docx_to_pdf.py",
    "scripts/make_shot_spec.py",
    "scripts/cleanup_pending.py",
    "tests/check_no_pii.py",
    "tests/check_structure.py",
]

# **绝不能**被提交进仓的文件
FORBIDDEN_TRACKED = [
    "references/profile.local.md",
]

# frontmatter 必须有的字段
REQUIRED_FRONTMATTER = ["name:", "description:"]

fails = []


def check(name, ok, detail=""):
    print(("PASS  " if ok else "FAIL  ") + name + ("   " + detail if detail else ""))
    if not ok:
        fails.append(name)


def _git(*args):
    try:
        r = subprocess.run(["git", "-C", REPO_ROOT] + list(args),
                           capture_output=True, text=True,
                           encoding="utf-8", errors="replace", timeout=60)
        return r.returncode == 0, (r.stdout or "").strip()
    except Exception:
        return False, ""


def main():
    # 1 · 关键文件齐不齐
    missing = [f for f in REQUIRED_FILES
               if not os.path.isfile(os.path.join(REPO_ROOT, f.replace("/", os.sep)))]
    check("关键文件齐全", not missing, ("缺：" + ", ".join(missing)) if missing else
          "%d 个" % len(REQUIRED_FILES))

    # 2 · frontmatter
    sk = os.path.join(REPO_ROOT, "SKILL.md")
    if os.path.isfile(sk):
        txt = open(sk, encoding="utf-8").read()
        head = txt.split("---")[1] if txt.startswith("---") and "---" in txt[3:] else ""
        miss = [k for k in REQUIRED_FRONTMATTER if k not in head]
        check("SKILL.md frontmatter 完整", bool(head) and not miss,
              ("缺：" + ", ".join(miss)) if miss else ("%d 字符" % len(head)))
    else:
        check("SKILL.md frontmatter 完整", False, "SKILL.md 不存在")

    # 3 · 个人档案没被提交
    ok, tracked = _git("ls-files")
    if ok:
        bad = [f for f in FORBIDDEN_TRACKED if f in tracked.splitlines()]
        check("个人档案未入库", not bad, ("被跟踪了：" + ", ".join(bad)) if bad else
              "profile.local.md 不在跟踪列表")
        check("已跟踪文件数合理", len(tracked.splitlines()) > 0,
              "%d 个" % len(tracked.splitlines()))
    else:
        check("个人档案未入库", False, "不是 git 仓（git ls-files 失败）")

    # 4 · .gitignore 覆盖
    gi = os.path.join(REPO_ROOT, ".gitignore")
    if os.path.isfile(gi):
        g = open(gi, encoding="utf-8").read()
        need = ["__pycache__/", "*.pyc", "references/profile.local.md"]
        miss = [n for n in need if n not in g]
        check(".gitignore 覆盖关键项", not miss,
              ("缺：" + ", ".join(miss)) if miss else "ok")
    else:
        check(".gitignore 覆盖关键项", False, ".gitignore 不存在")

    # 5 · 脚本能被 Python 解析（语法自检）
    import ast
    bad_py = []
    for dirpath, dirnames, filenames in os.walk(REPO_ROOT):
        dirnames[:] = [d for d in dirnames
                       if d not in ("__pycache__", ".git", "out")]
        for fn in filenames:
            if not fn.endswith(".py"):
                continue
            p = os.path.join(dirpath, fn)
            try:
                ast.parse(open(p, encoding="utf-8").read(), filename=p)
            except SyntaxError as e:
                bad_py.append("%s: %s" % (os.path.relpath(p, REPO_ROOT), e))
    check("全部 .py 语法正确", not bad_py, "; ".join(bad_py[:5]))

    print("\n%s" % ("全部通过" if not fails else "失败：%s" % fails))
    return 1 if fails else 0


if __name__ == "__main__":
    sys.exit(main())
