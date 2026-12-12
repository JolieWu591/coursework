# -*- coding: utf-8 -*-
"""check_structure —— 仓库结构自检（frontmatter / 关键文件 / 档案未入库 / 格式门禁判据）

    python tests/check_structure.py

★ 主体零外部依赖，纯标准库。
★ 最后一条自检（格式门禁判据）需要 python-docx —— 没装就**跳过**（不算失败），
  因为本仓的 scripts/*.py 本身就依赖 python-docx，这条只是提前验它的判据。
★ 它检查的是「这个仓作为 skill 装到别人机器上还能不能正常用」：
  · SKILL.md 的 frontmatter 有没有 name / description
  · 关键脚本齐不齐
  · **个人档案有没有被误提交进仓**（这条最要紧）
  · **格式门禁能发现「模板留空、交付物填值」的字号漂移**
"""
import os
import shutil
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


# ---------------------------------------------------------------- 格式门禁判据自检

def _make_probe_docx(path, value_half_points, declare_mark=True):
    """造一张最小的 1x2 表：左格有文字，右格是**值格**。

    · value_half_points=None → 右格**留空**（模板的样子：空 run 但显式声明 14pt）
    · 否则 → 右格写上文字，run 上显式声明该字号
    · declare_mark=False → 值格**什么声明都不写**（纯继承）
    """
    import docx
    from docx.oxml.ns import qn

    d = docx.Document()
    t = d.add_table(rows=1, cols=2)
    t.cell(0, 0).text = "标签"
    cell = t.cell(0, 1)
    p = cell.paragraphs[0]

    def declare(el, half):
        """给一个 run（或段落标记）显式写上字号。

        ★ 必须**先清掉旧的** w:sz/w:szCs 再写 ——
          否则同一个 rPr 里会出现两个 w:sz，读取方只认第一个 ⇒ 改不动。
        """
        rPr = el.find(qn("w:rPr"))
        if rPr is None:
            rPr = el.makeelement(qn("w:rPr"), {})
            el.insert(0, rPr)
        for tag in ("w:sz", "w:szCs"):
            for old in rPr.findall(qn(tag)):
                rPr.remove(old)
            e = rPr.makeelement(qn(tag), {qn("w:val"): str(half)})
            rPr.append(e)

    if declare_mark:
        # 段落标记先声明 14pt —— 模板的空值格就是这样
        pPr = p._p.get_or_add_pPr()
        declare(pPr, 28)
        r = p.add_run("")
        declare(r._r, 28)
    else:
        r = p.add_run("")
    if value_half_points is not None:
        r.text = "取值"
        declare(r._r, value_half_points)
    d.save(path)


def check_format_gate_probe():
    """自检：**格式门禁必须能发现「模板留空、交付物填值」后的字号漂移**。

    ★ 为什么要有这条（2026-12 实测）：
      模板封面表的值格是**空 run 但显式声明了 14pt**。
      旧的门禁只从「有文字的 run」采集字号 ⇒ 值格一律记成 None
      ⇒ 整格被跳过 ⇒ 把交付物值格漂成 20pt，门禁仍报「与模板一致」（漏报）。
      ⇒ 这条自检把该判据钉死，防止以后再退化。

    ★ 用运行时构造的最小 docx，**不依赖任何外部路径**，也不用真实身份信息。
    """
    try:
        import docx
    except ImportError:
        print("SKIP  格式门禁判据自检     （没装 python-docx，跳过）")
        return
    sys.path.insert(0, os.path.join(REPO_ROOT, "scripts"))
    try:
        from docx_fill import _row_format_signature
        from check_docx import check_format_preserved
    except Exception as e:
        check("格式门禁判据自检", False, "导入失败：%s" % e)
        return

    import tempfile
    tmp = tempfile.mkdtemp(prefix="probe_gate_")
    try:
        tpl = os.path.join(tmp, "tpl.docx")
        _make_probe_docx(tpl, None)          # 模板：值格留空，声明 14pt

        # ① 模板侧必须采到值格的**显式声明**（否则比对无从谈起）
        sig = _row_format_signature(docx.Document(tpl))
        got = sig["fonts"][1] if len(sig["fonts"]) > 1 else None
        expl = (got or {}).get("explicit") if isinstance(got, dict) else None
        check("格式门禁采到模板空值格的显式声明字号", bool(expl) and expl[1] == 14.0,
              ("采到 %s" % (expl,)) if expl else "值格仍记为无声明（门禁会整格跳过）")

        # ② 交付物值格漂成 20pt ⇒ 必须判 FAIL
        bad = os.path.join(tmp, "bad.docx")
        _make_probe_docx(bad, 40)
        ok, detail = check_format_preserved(docx.Document(bad), tpl)
        check("格式门禁拦下值格字号漂移", not ok, detail[:90])

        # ③ 交付物值格与模板声明一致（14pt）⇒ 必须判 PASS
        good = os.path.join(tmp, "good.docx")
        _make_probe_docx(good, 28)
        ok2, detail2 = check_format_preserved(docx.Document(good), tpl)
        check("格式门禁放行与模板一致的字号", ok2, detail2[:90])

        # ④ ★ 防假红：模板侧**完全没声明**时 ⇒ 必须跳过（不拿继承值卡交付物）。
        #    否则公开仓的其他使用者会吃到「模板没要求、却报格式被破坏」的假红。
        tpl_nd = os.path.join(tmp, "tpl_nodec.docx")
        _make_probe_docx(tpl_nd, None, declare_mark=False)
        dlv_nd = os.path.join(tmp, "dlv_nodec.docx")
        _make_probe_docx(dlv_nd, 40, declare_mark=False)
        ok3, detail3 = check_format_preserved(docx.Document(dlv_nd), tpl_nd)
        check("模板无声明时门禁不误报", ok3, detail3[:90])
    finally:
        shutil.rmtree(tmp, ignore_errors=True)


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

    # 6 · 格式门禁判据自检（需要 python-docx，没装则跳过）
    check_format_gate_probe()

    print("\n%s" % ("全部通过" if not fails else "失败：%s" % fails))
    return 1 if fails else 0


if __name__ == "__main__":
    sys.exit(main())
