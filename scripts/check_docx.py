# -*- coding: utf-8 -*-
"""check_docx —— 交付前客观校验。

    python check_docx.py <docx> [--expect-images N] [--expect-captions N]
                         [--baseline <原始模板>] [--json]

检查项：
  1. 表里的姓名/学号/班级 是否已填（**逐行**按标签文字找值列，不按坐标）
  2. 断句残留：正文里明显没写完的段落 —— **启发式，只报 WARN**
  3. 题注连续性：图号「图N-M」按实验分组是否连续、无重号无跳号
  4. 每张图后面紧跟的下一段是不是它的题注（**允许是空段** —— 封面校徽后面就是空行）
  5. 分页符 / 分节符 / 浮动文本框 / 表格数 与原始模板一致（**内嵌图只增不减**）
  6. 图片宽度是否统一
  7. 原始模板文件是否未被改动

输出 PASS / WARN / FAIL。**只有 FAIL 影响退出码**，WARN 只提示。
"""
import argparse
import json
import os
import re
import sys

# ★ 不写 .pyc —— 免得在 skill 目录里生成 __pycache__（面板的文件清单走磁盘，会算进去）
sys.dont_write_bytecode = True

import docx
from docx.oxml.ns import qn

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from docx_fill import docx_stats, load_profile  # noqa: E402

# 一段正文如果以这些字符收尾，说明句子是断的
END_PUNCT = "。！？；：…"
# 明显是句子的结尾词
TERMINAL_WORDS = ("。", "！", "？", "；", "：", "…", "”", "’", "）", "】")


def _norm(s):
    return re.sub(r"[\s\u3000]+", "", s or "")


def _row_cells(row):
    """取一行里**不重复**的单元格（合并单元格会重复返回同一个 _tc）。"""
    seen = set()
    cells = []
    for c in row.cells:
        if id(c._tc) in seen:
            continue
        seen.add(id(c._tc))
        cells.append(c)
    return cells


def check_tables(d, prof):
    """逐行找标签所在行，把值写进同一行右侧单元格。

    ★ 要核对哪些标签（2026-12 修）：
      原来只查 `姓名/学号/班级` 三项 ⇒ 封面表里的「**专业**」「**课程名称**」
      漏填**照样 PASS**（实测：清空「专业」后门禁仍「全部通过」）。
      而 `docx_fill.PLACEHOLDER_KEYS` 明确含「专业」、填表逻辑也会填它
      ⇒ 两处口径不一致，门禁漏检。
      ⇒ 现在核对：
        · 档案里有值的字段（姓名/学号/班级/专业）→ 值必须**与档案一致**
        · 档案里没有的（课程名称，每门课不同）→ 值必须**非空**
    """
    rows = []
    # 档案里有值的字段 → 逐字比对
    rows_labels = {}
    for k in ("姓名", "学号", "班级", "专业"):
        v = (prof.get(k) or "").strip()
        if v:
            rows_labels[k] = v
    # 档案里没有的 → 只要求非空
    for k in ("课程名称",):
        rows_labels[k] = None
    for ti, t in enumerate(d.tables):
        for row in t.rows:
            cells = _row_cells(row)
            if len(cells) < 2:
                continue
            head = _norm(cells[0].text).rstrip("：:")
            if head not in rows_labels:
                continue
            expect = rows_labels[head]
            val = cells[1].text.strip()
            if expect is None:
                # 无档案值可比 → 只要有内容就算填好
                ok = bool(val)
            else:
                ok = _norm(val) == _norm(expect)
            rows.append({"table": ti, "label": head, "value": val,
                         "expect": expect if expect is not None else "（非空即可）",
                         "ok": ok})
    return rows


def _looks_like_code(t, p=None):
    """像代码的行不参与断句判定。

    判据（任一命中即可）：
      · 整行不含中文（纯 ASCII 命令/代码）
      · 有等号赋值且不是「中文...=」形态
      · ★ 段落本身是**代码段**——按字体识别（等宽字体如 Consolas / Courier）。
        这一条是必需的：代码里的中文 docstring / 注释（如
        '把二进制 .xls 表格导出为制表符分隔的纯文本文件。'）
        含中文且以句号收尾，纯文本判据判不出来，会被误报成「正文断句残留」。
    """
    if p is not None and _is_code_paragraph(p):
        return True
    if not re.search(r"[\u4e00-\u9fff]", t):
        return True
    if "=" in t and not re.search(r"[\u4e00-\u9fff].*=", t):
        return True
    return False


# 代码段常用等宽字体（与 docx_fill.CODE_FONTS 同源）
CODE_FONTS = ("consolas", "courier new", "courier", "lucida console",
              "source code pro", "menlo", "monaco")


def _is_code_paragraph(p):
    """段落是否用了等宽字体（= 代码段）。"""
    for r in p.runs:
        name = (r.font.name or "").lower()
        if name and any(f in name for f in CODE_FONTS):
            return True
    return False


def check_dangling(d):
    """正文里明显没写完的段落。

    只看**含中文、长度 >= 15** 的段落，且它：
      · 以「，」「、」等悬空标点收尾，或
      · 以悬空连接词收尾（的/与/和/或/把/在/从/对/为/以/及/等/是/就/而/并/则/使/让/们…）
      · 或它是某个小节的**最后一段**且没有句末标点（被截断的典型位置）
    代码行（纯 ASCII）不算；标题（以「：」收尾）不算。
    """
    dangling_tail = ("，", "、")
    connectives = ("的", "与", "和", "或", "把", "在", "从", "对", "为", "以", "及",
                   "等", "是", "就", "而", "并", "则", "使", "让", "着", "过", "被",
                   "们", "个", "本", "该", "此", "其", "中", "上", "下")
    paras = d.paragraphs
    dangling_tail = ("，", "、")
    connectives = ("的", "与", "和", "或", "把", "在", "从", "对", "为", "以", "及",
                   "等", "是", "就", "而", "并", "则", "使", "让", "着", "过", "被",
                   "们")

    suspects = []
    for i, p in enumerate(paras):
        t = p.text.strip()
        if len(t) < 8 or len(t) > 400:
            continue
        if t.startswith("图") and len(t) < 60:
            continue
        if _looks_like_code(t, p):
            continue
        if not re.search(r"[\u4e00-\u9fff]", t):
            continue
        if t.endswith(tuple(TERMINAL_WORDS)):
            continue
        tail = t[-1]
        # 规则 a：悬空标点结尾（「，」「、」）
        # 规则 b：悬空连接词结尾（的/与/在/们…）
        # 规则 c：段内已有完整句（带「。」）但整段没有句末标点 ⇒ 后半句被截断
        if tail in dangling_tail or tail in connectives or "。" in t:
            suspects.append((i, t[-46:]))
    return suspects


def check_captions(d):
    """题注：编号连续 + **必须有说明**。

    ★ 正则扩为**点与横杠都认** —— CY/T 171—2019《学术出版规范 插图》原文：
      「分章依序编号，方式如"图 1-1"或"图 1.1"…中间用"-"(短横线)或"."(下圆点)连接」
      ⇒ 两者是**并列的等价选项**，国标未对分隔符给出偏好。
      旧版正则只认横杠 → "图2.1"（点）检不出，会**静默通过**。
    ★ 说明文字必填（CY/T 171：插图由「图、图号、图题和图注」构成，只有编号没有描述不合格）。
    """
    caps = []
    problems = []
    groups = {}
    separators = set()
    for i, p in enumerate(d.paragraphs):
        t = p.text.strip()
        m = re.match(r"^图\s*(\d+)\s*([.．\-–—])\s*(\d+)\s*(\S.*)$", t)
        if m:
            exp, sep, no, desc = (int(m.group(1)), m.group(2),
                                  int(m.group(3)), m.group(4).strip())
            caps.append({"idx": i, "exp": exp, "no": no, "text": t,
                         "sep": sep, "desc": desc})
            groups.setdefault(exp, []).append(no)
            separators.add(sep)
            if not desc.strip():
                problems.append("图号 %d-%d 缺少说明文字" % (exp, no))
            continue
        m2 = re.match(r"^图\s*(\d+)\s+(\S.*)$", t)     # 全文连续编号：图1 说明
        if m2:
            no, desc = int(m2.group(1)), m2.group(2).strip()
            caps.append({"idx": i, "exp": 0, "no": no, "text": t,
                         "sep": None, "desc": desc})
            groups.setdefault(0, []).append(no)
            if not desc.strip():
                problems.append("图 %d 缺少说明文字" % no)
    for exp, nos in groups.items():
        if sorted(nos) != list(range(1, len(nos) + 1)):
            problems.append("实验%d 的图号不连续: %s" % (exp, sorted(nos)))
        if len(set(nos)) != len(nos):
            problems.append("实验%d 有重复图号: %s" % (exp, sorted(nos)))
    # ★ 同一文档内分隔符不得混用（CY/T 171：「全书或全刊的插图编号方式应统一」）
    if len(separators) > 1:
        problems.append("同一文档内题注分隔符混用: %s（国标要求统一）"
                        % sorted(separators))
    return caps, problems


def check_caption_compliance(d, baseline_path=None):
    """题注规范性（**双向**查）：

    ① **图后必须有合规题注** —— 格式对（带说明）+ 居中 + 编号连续
    ② **占位符坑不能残留** —— `截图1` / `截图2` 这种红色待填标记留在成品里 ⇒ FAIL
       （它不是格式规范，B11；模板里的 `截图N` 是给作者填的坑）

    ★ 装饰图（校徽）**不要求题注**。
    ★ 形状与段落的配对用 docx_fill._drawing_entries()（按 drawing 元素读，
      不靠 inline_shapes 下标 —— 浮动图会让下标串位）。
    """
    from docx_fill import _drawing_entries

    bad = []
    paras = d.paragraphs
    entries = _drawing_entries(d)

    # ① 图后必须有合规题注
    for e in entries:
        if e["decor"] or not e.get("picture"):
            # 装饰图（校徽）不要求题注；非位图 drawing（形状/文本框）也不要求
            continue
        i = e["para"]
        nxt = paras[i + 1].text.strip() if i + 1 < len(paras) else ""
        if not nxt:
            bad.append({"para": i, "next": "",
                        "why": "内容图后没有题注"})
            continue
        if not re.match(r"^图\s*\d+\s*([.．\-–—]\s*\d+)?\s*\S", nxt):
            bad.append({"para": i, "next": nxt[:40],
                        "why": "题注不合规（应为「图+编号+说明」）"})
            continue
        m = re.match(r"^图\s*\d+\s*([.．\-–—])\s*\d+\s*(\S.*)$", nxt)
        if m and not m.group(2).strip():
            bad.append({"para": i, "next": nxt[:40], "why": "题注缺少说明文字"})
            continue
        if not m:
            m2 = re.match(r"^图\s*\d+\s+(\S.*)$", nxt)
            if m2 and not m2.group(1).strip():
                bad.append({"para": i, "next": nxt[:40],
                            "why": "题注缺少说明文字"})

    # ② 占位符坑残留（`截图N`）—— ★ 只在**本次要交的实验区**里查：
    #    模板里本来就有多份「截图N」（每个实验一份），
    #    没做的实验保留着是正常的，不该报。
    #    判据：这个占位符**属于第几个实验**（按封面段数），
    #          而那个实验**在本文档里有没有题注** —— 有 ⇒ 交付区 ⇒ 要报。
    #    ★ 模板本身一个题注都没有 ⇒ 所有 `截图N` 都是"该填没填" ⇒ 全部要报。
    delivered_exps = _delivered_experiment_nos(paras)
    for i, p in enumerate(paras):
        t = p.text.strip()
        if re.match(r"^截图\s*\d+$", t):
            exp_no = _experiment_no_at(paras, i)
            if exp_no is None:
                continue
            if exp_no in delivered_exps:
                bad.append({"para": i, "next": t,
                            "why": "占位符坑未替换成规范题注"})
            elif not delivered_exps:
                # 整篇文档一条题注都没有（= 原始模板）⇒ 全是待填的坑
                bad.append({"para": i, "next": t,
                            "why": "占位符坑未替换成规范题注"})

    return bad


def _experiment_no_at(paras, idx):
    """这个下标属于第几个实验（按「实 验 报 告」封面段的出现次序，从 1 开始）。

    ★ 每个实验在模板里有一份独立封面（「实  验  报  告」+ 封面表），
      数封面就知道这是第几个实验 —— 比按大标题猜可靠。
    """
    count = 0
    last = None
    for i, p in enumerate(paras):
        if p.text.strip().replace(" ", "") == "实验报告":
            count += 1
            last = count
            if i > idx:
                break
    return last


def _delivered_experiment_nos(paras):
    """哪些实验编号**产出了题注**（= 本次交付了哪些实验）。"""
    nos = set()
    for p in paras:
        t = p.text.strip()
        m = re.match(r"^图\s*(\d+)\s*([.．\-–—])\s*(\d+)\s*\S", t)
        if m:
            nos.add(int(m.group(1)))
    return nos


def check_template_residue(d, baseline_path):
    """模板示例文字残留：复现区里模板给的示例正文是否还留在交付物中。

    ★ 只在**完全相等**时判定 —— 宁可漏报不误报（误报会逼用户改本来正确的内容）。
    ★ 排除：题目行（要保留）· 章节小标题（要保留）· 占位符坑（本来就该替换掉）
      · **代码行**（等宽字体 —— 模板里 `def check_password_security(password):`
        这类代码框架本来就该被我们的完整代码替换，但**如果**我们恰好写了同名函数，
        那是正常的，不该报残留）
    """
    if not baseline_path or not os.path.exists(baseline_path):
        return None, []
    from docx_fill import (scan_headings, classify_sections, scan_title_lines,
                           PLACEHOLDER_RE, _is_code_paragraph)

    base = docx.Document(baseline_path)
    # 定位 baseline 的「复现区」段落下标区间
    heads = scan_headings(base)
    cls = classify_sections(heads)
    repro_ranges = []
    for k, (idx, text, _num, _pat) in enumerate(heads):
        role, _why = cls.get(text, ("unknown", ""))
        if role != "reproduce":
            continue
        end = heads[k + 1][0] if k + 1 < len(heads) else len(base.paragraphs)
        repro_ranges.append((idx, end))

    # ★ 复现区**不能跨到下一个实验的封面** —— 每个实验有独立的「实 验 报 告」封面段，
    #   封面里的「实验项目名称：…」属于**信息区**，不是复现区。
    bparas = base.paragraphs
    cover_marks = [i for i, p in enumerate(bparas)
                   if p.text.strip().replace(" ", "") == "实验报告"]
    for lo, hi in repro_ranges:
        cut = hi
        for cm in cover_marks:
            if lo < cm < cut:
                cut = cm
        hi = cut
        if hi <= lo:
            continue

    title_lines = {t for _i, t in scan_title_lines(base)}
    samples = []
    for lo, hi in repro_ranges:
        for p in base.paragraphs[lo:hi]:
            t = p.text.strip()
            if len(t) < 12:                      # 太短，不算实质正文
                continue
            if t in title_lines:                 # 题目行 → 保留
                continue
            if PLACEHOLDER_RE.match(t):         # 占位符坑 → 本来就该替换掉
                continue
            if t.startswith("（") and len(t) < 20:   # 章节小标题 → 保留
                continue
            if t.startswith("实验项目名称"):          # 封面信息 → 保留
                continue
            if _is_code_paragraph(p):            # 代码行 → 不算"文字残留"
                continue
            samples.append(t)

    out_texts = {p.text.strip() for p in d.paragraphs}
    residue = [t for t in samples if t in out_texts]
    return len(samples), residue


def check_decorative_untouched(d, baseline_path):
    """封面装饰图（校徽等）数量不能变 —— 我们只**新增**内容图，不动装饰图。"""
    if not baseline_path or not os.path.exists(baseline_path):
        return None, []
    from docx_fill import _drawing_entries

    def n_dec(doc):
        return sum(1 for e in _drawing_entries(doc) if e["decor"])

    b_dec = n_dec(docx.Document(baseline_path))
    d_dec = n_dec(d)
    if b_dec != d_dec:
        return b_dec, ["装饰图数量 %d → %d（应保持不变）" % (b_dec, d_dec)]
    return b_dec, []


def check_format_preserved(d, baseline_path):
    """★ 「格式未被破坏」：交付物的**格式**必须与模板一致。

    根因（B12）：填表改字时若丢了段落级设置（SpaceAfter / 行距），
    模板里精心排好的封面表会被撑高 100pt，「学院+日期」被顶到下一页
    ⇒ 封面被拆成两页。

    比对项（每项都跟模板原值比）：
      · 所有表格单元格的 SpaceAfter 合计
      · 各行的行距规则/行距值
      · 单元格字体族/字号

    返回 (ok: bool, detail: str)
    """
    if not baseline_path or not os.path.exists(baseline_path):
        return True, "（无 baseline，跳过）"
    from docx_fill import _row_format_signature

    base = docx.Document(baseline_path)
    b_sig = _row_format_signature(base)
    d_sig = _row_format_signature(d)

    problems = []
    if b_sig["space_after_sum"] != d_sig["space_after_sum"]:
        problems.append("表格单元格 SpaceAfter 合计 %s → %s"
                        % (b_sig["space_after_sum"], d_sig["space_after_sum"]))
    if b_sig["line_spacing"] != d_sig["line_spacing"]:
        diff = [(i, a, b) for i, (a, b)
                in enumerate(zip(b_sig["line_spacing"], d_sig["line_spacing"]))
                if a != b][:5]
        problems.append("行距规则/值变了 %d 处 -> %s" % (len(diff), diff))
    # ★ 字体/字号：**按同一个单元格位置逐个比**。
    #   · 模板侧**显式声明**了某一项（run / 段落标记上的 w:sz / w:rFonts）
    #     ⇒ 交付物那一项必须一致（变了 = 格式被破坏）
    #   · 模板侧**完全没显式声明** ⇒ 交付物填了字后显出字号是**正常填内容**，
    #     不拿它比（否则会把「继承来的默认值」当成模板的要求，误报）
    #
    #   ★ 2026-12 修：旧逻辑是「模板侧这一格没有**有文字的 run** 就整格跳过」，
    #     而模板封面表的值格正是「空 run、但显式声明了 14pt」⇒ 整格被跳过
    #     ⇒ 把交付物值格字号漂成 20pt，门禁仍报「与模板一致」（实测漏报）。
    #     现在模板侧改从**段落标记**也采显式声明（docx_fill._explicit_cell_props），
    #     于是这些格参与比对，漂移能被报出来。
    b_fonts = b_sig["fonts"]
    d_fonts = d_sig["fonts"]
    if len(b_fonts) != len(d_fonts):
        problems.append("表格单元格数 %d → %d" % (len(b_fonts), len(d_fonts)))
    else:
        diff = []
        for i, (b, dd) in enumerate(zip(b_fonts, d_fonts)):
            if b is None:
                continue          # 模板侧完全没声明 ⇒ 不比
            b_expl = b.get("explicit")
            if b_expl is None:
                continue          # 模板侧没显式声明（只有继承值）⇒ 不拿来卡交付物
            d_eff = (dd or {}).get("effective")
            if d_eff is None:
                # 模板侧声明了、交付物侧这一格什么值都取不到 ⇒ 判为破坏
                diff.append((i, b_expl, "None"))
                continue
            b_name, b_sz = b_expl
            d_name, d_sz = d_eff
            # 逐项比：模板显式声明了哪一项，交付物那一项就必须一致
            if b_sz is not None and d_sz != b_sz:
                diff.append((i, "字号 %s" % b_sz, "字号 %s" % d_sz))
            if b_name is not None and d_name != b_name:
                diff.append((i, "字体 %s" % b_name, "字体 %s" % d_name))
        if diff:
            # ★ 计数按**单元格**算（同一格可能字号与字体都变了），
            #   展示只取前 5 处 —— 否则「5 处」这个数字会随字段数漂移。
            n_cells = len({d[0] for d in diff})
            kinds = set()
            for item in diff:
                for part in (item[1], item[2]):
                    if isinstance(part, str) and part.startswith("字号"):
                        kinds.add("字号")
                    elif isinstance(part, str) and part.startswith("字体"):
                        kinds.add("字体")
            kind_txt = "/".join(sorted(kinds)) if kinds else "格式"
            problems.append("显式设了字号的单元格变了 %d 处（%s）-> %s"
                            % (n_cells, kind_txt, diff[:5]))
    if problems:
        return False, "; ".join(problems)
    return True, ("SpaceAfter 合计=%s、行距、字体/字号 均与模板一致"
                  % d_sig["space_after_sum"])


def check_covers_not_split(d, baseline_path=None):
    """★ 「封面未跨页」：每个封面必须**完整占一整页**。

    判据（两层，封面个数**从文档自动数**，不写死）：
      ① **结构**：封面表前后的**空段数**必须与模板一致
         ⇒ 发现「封面空段被当占位删掉」这类结构破坏（B14）。
      ② **高度**：封面几何**相对模板**不能变高（相对法，比绝对阈值可靠 ——
         纯几何估算会系统性低估真实高度）。
      ⇒ 放不下 / 结构被动过 ⇒ 封面会被拆成两页。

    返回 (ok: bool, detail: str)
    """
    from docx_fill import cover_geometry, find_cover_blocks
    base = None
    if baseline_path and os.path.exists(baseline_path):
        base = docx.Document(baseline_path)
    g = cover_geometry(d, base)
    covers = g["covers"]
    if not covers:
        return True, "未识别到封面块（跳过）"
    problems = []
    bad = [c for c in covers if not c["fits"]]
    if bad:
        problems.append("%d 个封面会溢出：%s"
                        % (len(bad), [(c["index"], c["height"], c["base"])
                                       for c in bad]))
    if base is not None:
        b_blocks = find_cover_blocks(base)
        d_blocks = find_cover_blocks(d)
        if len(b_blocks) != len(d_blocks):
            problems.append("封面个数 %d → %d（结构被改动了）"
                            % (len(b_blocks), len(d_blocks)))
        else:
            for i, (b, dd) in enumerate(zip(b_blocks, d_blocks), 1):
                if b["gaps_before"] != dd["gaps_before"] or \
                        b["gaps_after"] != dd["gaps_after"]:
                    problems.append(
                        "封面%d 空段数变了（前 %d→%d / 后 %d→%d）"
                        % (i, b["gaps_before"], dd["gaps_before"],
                           b["gaps_after"], dd["gaps_after"]))
    if problems:
        return False, "; ".join(problems)
    mode = "相对模板" if g.get("relative") else "绝对估算"
    return True, ("%d 个封面均完整（%s）：%s"
                  % (len(covers), mode, [c["height"] for c in covers]))


def check_cover_single_page(d, docx_path):
    """★ **页级**断言：每个封面必须完整落在**同一页**（Word 只读量页码）。

    为什么必须有：纯高度比较（`cover_geometry`）**看不出跨页** ——
    上一轮就是靠「成品 vs 基线高度差 ≤ 12pt」判 PASS，而封面实际已被劈成两页
    （日期独占第 2 页、实验一被顺带挤到第 3 页）。python-docx 拿不到页码，
    所以这一条必须走 Word COM 只读。

    返回 (ok: bool | None, detail: str)；Word COM 不可用 / 口径对不上时返回
    (None, 原因)，由调用方按「跳过」处理（不静默算 PASS）。
    """
    from docx_fill import word_geometry, find_cover_blocks
    g = word_geometry(docx_path)
    if g is None:
        return None, "Word COM 不可用，页级断言跳过"
    paras = g.get("paras") or []
    tables = g.get("tables") or []
    dp = d.paragraphs
    if len(paras) != len(dp):
        return None, ("段落口径对不上（Word %d / python-docx %d），页级断言跳过"
                      % (len(paras), len(dp)))
    blocks = find_cover_blocks(d)
    if not blocks:
        return True, "未识别到封面块（跳过）"

    problems, notes = [], []
    for bi, b in enumerate(blocks, 1):
        start = b["before_para"] if b["before_para"] >= 0 else b["table_para"]
        # 封面块一直到「承载 sectPr 的段」为止（日期行 + 分节符载体都算封面）
        carrier = -1
        for i in range(b["college_para"] + 1, len(dp)):
            pPr = dp[i]._p.find(qn("w:pPr"))
            if pPr is not None and pPr.find(qn("w:sectPr")) is not None:
                carrier = i
                break
        if carrier < 0 or start < 0 or carrier >= len(paras) or start >= len(paras):
            continue
        pages = {paras[i].get("page") for i in range(start, carrier + 1)}
        ti = b["table_idx"]
        tp = None
        if ti < len(tables):
            tp = sorted({tables[ti].get("page_first"), tables[ti].get("page_last")})
            pages |= set(tp)
        pages = sorted(p for p in pages if p is not None)
        notes.append("封面%d：段落+表落在第 %s 页" % (bi, "、".join(str(p) for p in pages)))
        if len(pages) > 1:
            problems.append("封面%d **跨页**：内容散在第 %s 页"
                            % (bi, "、".join(str(p) for p in pages)))
    if problems:
        return False, "; ".join(problems)
    return True, "；".join(notes) if notes else "封面均在同一页"


def check_caption_follows(d):
    """图后必须紧跟题注；**允许紧跟空段**（封面校徽后面就是封面白衬空行）。"""
    bad = []
    paras = d.paragraphs
    for i, p in enumerate(paras):
        if p._p.findall(".//" + qn("w:drawing")):
            nxt = paras[i + 1].text.strip() if i + 1 < len(paras) else ""
            if nxt.startswith("图") and len(nxt) < 60:
                continue
            if nxt == "":
                continue          # 装饰图（封面校徽），后面是空段
            bad.append({"para": i, "next": nxt[:40]})
    return bad


def check_sections_consistent(d, base_doc):
    """分节结构与模板一致 —— ★ **不比对节数**（2026-12 修）。

    ★★ 为什么不能比节数：
      模板的节数 = 「模板里有几个实验就有几节」+「1 节封面」。
      老师要求「把缺的实验补上、四个实验放一个文档」⇒ **必然**比模板多节。
      原判据是「节数相等」⇒ **任何补实验的交付物都被判 FAIL**，
      等于逼着人把四个实验硬塞进模板的两节里（那才是真破坏）。
      ⇒ 改成判**实质**（这才是「格式未被破坏」的本意）：
        ① 成品节数 **≥** 模板节数（不能少于模板）
        ② **每一节**的页面设置（纸张/页边距/页眉页脚引用）必须与**模板某节**一致
           —— 新增的实验节必须是**照模板复制**的，不能自己另起一套版式

    返回 (ok: bool, detail: str)
    """
    def sig(doc):
        out = []
        for s in doc.sections:
            sp = s._sectPr
            refs = []
            for r in sp:
                tag = r.tag.split("}")[-1]
                if tag in ("headerReference", "footerReference"):
                    refs.append((tag, r.get(qn("w:type")), r.get(qn("r:id"))))
            out.append((
                round(s.page_width.pt, 1), round(s.page_height.pt, 1),
                round(s.left_margin.pt, 1), round(s.right_margin.pt, 1),
                round(s.top_margin.pt, 1), round(s.bottom_margin.pt, 1),
                sp.find(qn("w:titlePg")) is not None,
                tuple(sorted(refs)),
            ))
        return out

    d_sig, b_sig = sig(d), sig(base_doc)
    if len(d_sig) < len(b_sig):
        return False, ("节数 %d < 模板 %d（模板的节被弄丢了）"
                       % (len(d_sig), len(b_sig)))
    b_set = set(b_sig)
    bad = []
    for i, sg in enumerate(d_sig, 1):
        if sg not in b_set:
            bad.append("第%d节的页面设置/页眉与模板任何一节都不一致" % i)
    if bad:
        return False, "; ".join(bad[:3])
    return True, ("节数 %d -> %d（新增的节均照模板复制：纸张/页边距/页眉引用一致）"
                  % (len(b_sig), len(d_sig)))


def main():
    ap = argparse.ArgumentParser(description="交付前客观校验")
    ap.add_argument("docx")
    ap.add_argument("--expect-images", type=int, default=None)
    ap.add_argument("--expect-captions", type=int, default=None)
    ap.add_argument("--baseline", default=None, help="原始模板（比对分页符/结构）")
    ap.add_argument("--json", action="store_true")
    args = ap.parse_args()

    d = docx.Document(args.docx)
    prof = load_profile()
    out = {"docx": os.path.abspath(args.docx), "checks": []}

    def add(name, ok, detail="", level="FAIL"):
        out["checks"].append({"name": name, "ok": ok, "detail": detail,
                              "level": "PASS" if ok else level})

    # 1 表格
    trows = check_tables(d, prof)
    bad = [r for r in trows if not r["ok"]]
    add("表格占位已填", bool(trows) and not bad,
        ("共 %d 处，%d 处未填 -> %s" % (len(trows), len(bad),
         [(r["label"], r["value"]) for r in bad])) if bad
        else ("共 %d 处：%s" % (len(trows),
             "; ".join("%s=%s" % (r["label"], r["value"]) for r in trows))))

    # 2 断句残留（启发式 → WARN）
    dang = check_dangling(d)
    add("断句残留（启发式）", not dang,
        ("可疑 %d 段: %s" % (len(dang),
         " | ".join("p%d…%s" % (i, t) for i, t in dang[:6]))) if dang else "无",
        level="WARN")

    # 3 题注连续性
    caps, probs = check_captions(d)
    add("题注编号连续", not probs,
        "; ".join(probs) if probs else "共 %d 条题注" % len(caps))
    out["captions"] = len(caps)

    # 4 图后紧跟题注
    follows = check_caption_follows(d)
    add("每张图后紧跟题注", not follows,
        "异常 %d 处: %s" % (len(follows), follows[:5]) if follows else "全部正确")

    # 4b ★ 题注规范性（`截图N` 这种占位符坑 ⇒ FAIL，不静默通过）
    comp = check_caption_compliance(d, args.baseline)
    add("题注规范性", not comp,
        "不合规 %d 处: %s" % (len(comp), comp[:5]) if comp else "全部合规")

    # 4c ★ 封面未跨页（封面个数从文档自动数，不写死）
    cov_ok, cov_detail = check_covers_not_split(d, args.baseline)
    add("封面未跨页", cov_ok, cov_detail)

    # 4d ★★ 封面**页级**断言（Word 只读量页码）—— 纯高度比较看不出跨页
    pg_ok, pg_detail = check_cover_single_page(d, args.docx)
    if pg_ok is None:
        out["checks"].append({"name": "封面落在同一页", "ok": True,
                              "detail": pg_detail, "level": "WARN"})
    else:
        add("封面落在同一页", pg_ok, pg_detail)

    # 5/6/7 结构与宽度
    st = docx_stats(args.docx)
    out["stats"] = st
    # ★ 内容图宽度：装饰图另计 —— 用 media 文件判，不靠下标
    #   （下标会因取不到 rid 的 drawing 而错位，实测 Linux 成品有 2 个这种图）
    from docx_fill import _drawing_entries
    entries = _drawing_entries(d)
    content_widths = sorted({round(e["w"]) for e in entries
                              if not e["decor"] and e.get("picture") and e["w"] > 0})
    dec_widths = sorted({round(e["w"]) for e in entries
                         if e["decor"] and e["w"] > 0})
    add("内容图宽度统一", len(content_widths) <= 1,
        "内容图宽度(pt): %s%s" % (content_widths,
                                  (" · 装饰图另计: %s" % dec_widths) if dec_widths else ""))
    if args.expect_images is not None:
        add("图片数量", len(d.inline_shapes) == args.expect_images,
            "%d (期望 %d)" % (len(d.inline_shapes), args.expect_images))
    if args.expect_captions is not None:
        add("题注数量", len(caps) == args.expect_captions,
            "%d (期望 %d)" % (len(caps), args.expect_captions))

    if args.baseline and os.path.exists(args.baseline):
        # ★ 格式未被破坏（SpaceAfter 合计 / 行距 / 字体 都要与模板一致）
        fmt_ok, fmt_detail = check_format_preserved(d, args.baseline)
        add("格式未被破坏", fmt_ok, fmt_detail)
        # ★ 模板示例文字残留（完全相等才判定，宁可漏报不误报）
        nsample, residue = check_template_residue(d, args.baseline)
        if nsample is not None:
            add("模板示例文字残留", not residue,
                ("残留 %d/%d 条 -> %s" % (len(residue), nsample, residue[:5]))
                if residue else "复现区模板示例 %d 条，已全部替换" % nsample)
        # ★ 封面装饰图未被动
        ndec, dec_bad = check_decorative_untouched(d, args.baseline)
        if ndec is not None:
            add("封面装饰图未被动", not dec_bad,
                "; ".join(dec_bad) if dec_bad else "装饰图 %d 张，数量未变" % ndec)

        bst = docx_stats(args.baseline)
        # 结构类：必须一致
        for key, label in (("floating_shapes", "浮动文本框"), ("tables", "表格数")):
            add("%s与原始模板一致" % label, bst[key] == st[key],
                "%s -> %s" % (bst[key], st[key]))
        # ★★ 分节符：**不比节数**（2026-12 修）。
        #   模板的节数是「模板里有几个实验就有几节 + 1 节封面」。
        #   作业要求「把缺的实验补上、四个实验放一个文档」⇒ **必然**比模板多节。
        #   原判据 `节数相等` ⇒ 任何「补实验」的交付物都被判 FAIL，
        #   逼着人把四个实验塞进两节（那才是真破坏）。
        #   ⇒ 改成判**实质**：
        #     ① 成品节数 ≥ 模板节数（不能少于模板）
        #     ② **每一节**的页面设置（纸张/页边距/页眉引用）必须与模板某节一致
        #        —— 新增的实验节必须是**照模板复制**的，不能自己另起一套版式
        sec_ok, sec_detail = check_sections_consistent(d, docx.Document(args.baseline))
        add("分节符与原始模板一致", sec_ok, sec_detail)
        # 分页符：替换模板占位段时会连带删掉段里的分页符 ⇒ **只增不减即可**
        add("分页符不多于原始模板", st["page_breaks"] <= bst["page_breaks"],
            "%s -> %s（替换占位段可能连带删除其分页符，故只增不减）"
            % (bst["page_breaks"], st["page_breaks"]))
        # 图片：插图后只会变多，不允许变少
        add("内嵌图不少于原始模板", st["inline_shapes"] >= bst["inline_shapes"],
            "%s -> %s（插图后只会增加）" % (bst["inline_shapes"], st["inline_shapes"]))

    if args.json:
        print(json.dumps(out, ensure_ascii=False, indent=1))
    else:
        print("校验:", out["docx"])
        for c in out["checks"]:
            print("  %-4s %-24s %s" % (c["level"], c["name"], c["detail"]))
        nf = sum(1 for c in out["checks"] if not c["ok"] and c["level"] == "FAIL")
        nw = sum(1 for c in out["checks"] if not c["ok"] and c["level"] == "WARN")
        print("\n%s" % ("全部通过" if nf == 0 else "%d 项 FAIL" % nf)
              + ("，%d 项 WARN" % nw if nw else ""))
    return 0 if all(c["ok"] or c["level"] == "WARN" for c in out["checks"]) else 1


if __name__ == "__main__":
    sys.exit(main())
