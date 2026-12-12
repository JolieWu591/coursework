# -*- coding: utf-8 -*-
"""docx_fill —— 通用 docx 填充库。

三个能力：
  1. survey_workspace()      在当前工作区自行发现「实验报告模板」与「实验资料」
  2. resolve_deliver_name()  按模板名把占位词覆盖成真实值（其余字符原样保留）
  3. DocxEditor              按锚点往模板里补正文 / 插图 / 填表，格式 100% 继承模板

关键约定（前几轮实际踩出来的）：
  * **全程用元素引用 `para._p` 定位，禁止用数字下标** —— 插一段后所有下标都会漂
  * 克隆格式 = deepcopy 模板段落元素后替换首个 run 的 w:t，**不动 pPr / rPr**
  * `doc.add_paragraph()` 会挂到文末，必须 `anchor._p.addnext(p._p)` 搬走
  * 图片宽度按模板既有 inline_shapes 的实测 pt 值对齐，不拍脑袋
"""
import copy
import os
import re
import sys

import docx
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt
from docx.text.paragraph import Paragraph

__all__ = [
    "DocxEditor", "Survey", "survey_workspace", "resolve_deliver_name",
    "load_profile", "is_profiled", "find_profile_file", "parse_profile_text",
    "PROFILE_FALLBACK", "PROFILE_FIELDS", "PLACEHOLDER_KEYS",
    "docx_stats", "word_doc_stats",
]

_HERE = os.path.dirname(os.path.abspath(__file__))
_SKILL_DIR = os.path.dirname(_HERE)
# 仓内模板（无真值，所有人共用）
_PROFILE_TEMPLATE = os.path.join(_SKILL_DIR, "references", "profile.md")
# 本机档案（不入库；每个使用者自己填，填完就不再问）
_PROFILE_LOCAL = os.path.join(_SKILL_DIR, "references", "profile.local.md")

# 档案字段（空 = 未建档）
PROFILE_FIELDS = ("姓名", "学号", "班级", "专业", "学院", "学校")
# 占位词 → 档案字段（只这几个参与交付物改名）
PLACEHOLDER_KEYS = ("学号", "姓名", "班级", "专业")

# 兜底档案：**一律空** —— 档案没建好时不要编造任何人的真值
PROFILE_FALLBACK = {k: "" for k in PROFILE_FIELDS}

# 档案里代表「还没填」的值
_EMPTY_VALUES = {"", "（待填写）", "(待填写)", "待填写", "-", "—", "N/A", "n/a", "None"}

LANG_TAGS = ("bash", "ini", "xml", "html", "python", "json", "sql", "conf")


# --------------------------------------------------------------- 档案 / 命名

def find_profile_file(path=None):
    """按查找顺序返回第一个存在的档案文件；都不存在则返回 None。

    查找顺序：
      1) 显式传入的 path
      2) 环境变量 $COURSEWORK_PROFILE 指向的文件
      3) ~/.config/coursework/profile.md
      4) <skill目录>/references/profile.local.md   ← 本机档案（不入库）
      5) <skill目录>/references/profile.md           ← 仓内模板（无真值）
    """
    if path:
        return path if os.path.isfile(path) else None
    cands = []
    env = os.environ.get("COURSEWORK_PROFILE")
    if env:
        cands.append(os.path.expanduser(env))
    home = os.path.expanduser("~")
    cands.append(os.path.join(home, ".config", "coursework", "profile.md"))
    cands.append(_PROFILE_LOCAL)
    cands.append(_PROFILE_TEMPLATE)
    for c in cands:
        if os.path.isfile(c):
            return c
    return None


def _clean_val(v):
    """去掉 markdown 装饰与「待填写」类占位；空值一律归一成空串。"""
    v = (v or "").strip()
    v = v.strip("*").strip()
    v = v.strip("`").strip()
    if v in _EMPTY_VALUES:
        return ""
    return v


def parse_profile_text(txt):
    """从档案文件正文解析字段 → {字段: 值}（未填的字段不出现在结果里）。"""
    prof = {}
    # 占位词替换表：| `学号` | `<学号>` |
    for m in re.finditer(r"^\|\s*`([^`]+)`\s*\|\s*`?([^`|]*)`?\s*\|\s*$", txt, re.M):
        k, v = _clean_val(m.group(1)), _clean_val(m.group(2))
        if k in PLACEHOLDER_KEYS and v:
            prof[k] = v
    # 身份档案表：| 姓名 | **某姓名** |
    for m in re.finditer(r"^\|\s*([^|`*][^|]*?)\s*\|\s*\**\s*([^|]*?)\s*\**\s*\|\s*$", txt, re.M):
        k, v = _clean_val(m.group(1)), _clean_val(m.group(2))
        if k in PROFILE_FIELDS and v and k not in prof:
            prof[k] = v
    return prof


def load_profile(path=None):
    """读档案；读不到或没建档 → 空档案（各字段为空串）。"""
    prof = dict(PROFILE_FALLBACK)
    p = find_profile_file(path)
    if not p:
        return prof
    try:
        txt = open(p, encoding="utf-8").read()
    except Exception:
        return prof
    prof.update(parse_profile_text(txt))
    return prof


def is_profiled(profile=None):
    """档案是否已建（至少填了姓名或学号）。"""
    prof = profile if profile is not None else load_profile()
    return bool(prof.get("姓名") or prof.get("学号"))


def resolve_deliver_name(name, ext=None, profile=None):
    """把文件名里的占位词逐词替换成真实值，其余字符原样保留。

    例：'2026秋-...-实验报告(学号-姓名）.doc' -> '2026秋-...-实验报告(<学号>-<姓名>）.docx'
    · 不解析括号；连接符（- _ / 空格）天然保留
    · 文件名里没有占位词 -> 原样返回（调用方负责在汇报里说明）
    · 档案没填的字段 → **跳过替换**（绝不把占位词删成空串）
    """
    prof = profile if profile is not None else load_profile()
    stem, dot, old_ext = name.rpartition(".")
    if not dot:
        stem, old_ext = name, ""
    for k in PLACEHOLDER_KEYS:
        v = prof.get(k) or ""
        if v:
            stem = stem.replace(k, v)
    new_ext = ext if ext else (("." + old_ext) if old_ext else "")
    return stem + new_ext


# --------------------------------------------------------------- docx 统计

def docx_stats(path):
    """从一个 .docx 读出可与 Word 比对的统计量。"""
    d = docx.Document(path)
    xml = d.element.body
    inline = len(xml.findall(".//" + qn("wp:inline")))
    anchor = len(xml.findall(".//" + qn("wp:anchor")))
    page_br = sum(1 for b in xml.iter(qn("w:br")) if b.get(qn("w:type")) == "page")
    txbx = len(list(xml.iter(qn("w:txbxContent"))))
    # body 里非表格的非空段落数（与 Word 的「不在表格内的段落」同口径）
    body_paras = 0
    for p in d.paragraphs:
        if p.text.strip():
            body_paras += 1
    tbl_chars = 0
    tbl_shape = []
    for t in d.tables:
        tbl_shape.append([len(t.rows), len(t.columns)])
        for row in t.rows:
            seen = set()
            for c in row.cells:
                if id(c._tc) in seen:
                    continue
                seen.add(id(c._tc))
                tbl_chars += len(re.sub(r"\s", "", c.text))
    total_chars = 0
    for p in d.paragraphs:
        total_chars += len(re.sub(r"\s", "", p.text))
    total_chars += tbl_chars
    return {
        "tables": len(d.tables),
        "inline_shapes": inline,
        "floating_shapes": anchor,
        "textboxes": txbx // 2,
        "sections": len(list(xml.iter(qn("w:sectPr")))),
        "page_breaks": page_br,
        "body_nonempty_paras": body_paras,
        "table_nonspace_chars": tbl_chars,
        "total_nonspace_chars": total_chars,
        "table_shape": tbl_shape,
    }


# --------------------------------------------------------------- Word 只读统计

_PS1 = r'''
$ErrorActionPreference = "Stop"
$p = $args[0]
$w = New-Object -ComObject Word.Application
$w.Visible = $false
$w.DisplayAlerts = 0
$doc = $w.Documents.Open($p, $false, $true)
# 控制字符类用【单引号】正则：.NET 引擎自己解析 \x07 \x01；
# PowerShell 双引号里 `x07 不是转义，会把字面的 x/0/7 也剥掉（踩过）。
# \x07 = 单元格/行尾标记，\x01 = 内嵌图锚点；空白也要剥（与 python-docx 侧同口径）
$strip = '[\r\a\v\f\n\x07\x01]'
$bodyParas = 0
foreach ($pp in $doc.Paragraphs) {
  if (-not $pp.Range.Information(12)) {
    $tx = (($pp.Range.Text -replace $strip, '') -replace '\s', '')
    if ($tx.Length -gt 0) { $bodyParas++ }
  }
}
$tblChars = 0
foreach ($t in $doc.Tables) {
  $tx = (($t.Range.Text -replace $strip, '') -replace '\s', '')
  $tblChars += $tx.Length
}
$all = (($doc.Content.Text -replace $strip, '') -replace '\s', '')
$rawText = $doc.Content.Text
$out = [ordered]@{
  paragraphs   = $doc.Paragraphs.Count
  tables       = $doc.Tables.Count
  inlineShapes = $doc.InlineShapes.Count
  shapes       = $doc.Shapes.Count
  sections     = $doc.Sections.Count
  pages        = $doc.ComputeStatistics(2)
  words        = $doc.ComputeStatistics(0)
  body_nonempty_paras = $bodyParas
  table_nonspace_chars = $tblChars
  total_nonspace_chars = $all.Length
  text = $rawText.Substring(0, [Math]::Min(8000, $rawText.Length))
}
$doc.Close(0)
$w.Quit()
$out | ConvertTo-Json -Compress
'''


def word_doc_stats(path, timeout=180):
    """用 Word COM **只读**读 .doc 的统计量（本机 SaveAs 会挂死，只读是安全的）。

    没有 Word / COM 不可用时返回 None（调用方降级为「仅比 .docx 侧」）。
    """
    import subprocess
    import tempfile
    tmp = tempfile.mkdtemp(prefix="docstats_")
    ps1 = os.path.join(tmp, "read.ps1")
    with open(ps1, "w", encoding="ascii", errors="replace") as f:
        f.write(_PS1)
    try:
        r = subprocess.run(
            ["powershell", "-NoProfile", "-STA", "-ExecutionPolicy", "Bypass",
             "-File", ps1, path],
            capture_output=True, timeout=timeout)
        out = (r.stdout or b"").decode("utf-8", "ignore").strip()
        if not out:
            return None
        import json
        return json.loads(out[out.index("{"):])
    except Exception:
        return None


# --------------------------------------------------------------- Word 只读：正文几何
#
# ★ 为什么要它（2026-12 修）：
#   `.doc → .docx` 转换会**改坏**封面节的格式（实测三处：空段字号被撑大、
#   表宽被钉死、模板预留的日期空段被吃掉）。光看 XML 很难判断「改坏成什么样」，
#   而**用 Word 只读量一遍原件的真实几何**，就有了可对照的真值。
#   ⇒ 转档后按真值还原，转档前用真值设闸门。
#
# 口径（务必与 python-docx 侧一致）：
#   · 只数**表格外**的段落（Word COM: Information(12)=wdWithInTable 判掉表内段）
#     —— python-docx 的 doc.paragraphs 同样只含表格外段落，两边才能按下标对齐。
#   · 字号取 Range.Font.Size（磅）；混合字号返回 9999999(wdUndefined) ⇒ 记 None。
#   · Information(2)=wdActiveEndSectionNumber、Information(3)=wdActiveEndPageNumber、
#     Information(6)=wdVerticalPositionRelativeToPage。
_PS1_GEOM = r'''
$ErrorActionPreference = "Stop"
$p = $args[0]
$w = New-Object -ComObject Word.Application
$w.Visible = $false
$w.DisplayAlerts = 0
$doc = $w.Documents.Open($p, $false, $true)
$strip = '[\r\a\v\f\n\x07\x01]'
$paras = @()
$i = 0
foreach ($pp in $doc.Paragraphs) {
  $i++
  $rg = $pp.Range
  if ($rg.Information(12)) { continue }
  $tx = ($rg.Text -replace $strip, '')
  $sz = $rg.Font.Size
  if ($sz -eq 9999999) { $sz = $null }
  $draw = $false
  try { $draw = ($rg.InlineShapes.Count -gt 0) } catch { }
  $paras += [ordered]@{
    i = $i; sec = [int]$rg.Information(2); page = [int]$rg.Information(3)
    y = [double]$rg.Information(6); sz = $sz; draw = $draw; txt = $tx
  }
}
$tables = @()
$ti = 0
foreach ($t in $doc.Tables) {
  $ti++
  $cw = @()
  foreach ($c in $t.Columns) { $cw += [double]$c.Width }
  $ry = @()
  foreach ($rw in $t.Rows) { $ry += [double]$rw.Cells.Item(1).Range.Information(6) }
  $nr = $t.Rows.Count
  $tables += [ordered]@{
    i = $ti; rows = [int]$nr; cols = [int]$t.Columns.Count
    pref_type = [int]$t.PreferredWidthType; pref_w = [double]$t.PreferredWidth
    autofit = [bool]$t.AllowAutoFit; col_w = $cw; row_y = $ry
    page_first = [int]$t.Rows.Item(1).Cells.Item(1).Range.Information(3)
    page_last = [int]$t.Rows.Item($nr).Cells.Item(1).Range.Information(3)
  }
}
$out = [ordered]@{ paras = $paras; tables = $tables; pages = [int]$doc.ComputeStatistics(2) }
$doc.Close(0)
$w.Quit()
$out | ConvertTo-Json -Depth 6 -Compress
'''


def word_geometry(path, timeout=300):
    """用 Word COM **只读**量文档几何：表格外段落（文字/字号/页/纵坐标）+ 表格属性。

    读不出来时返回 None（调用方降级）。
    """
    import subprocess
    import tempfile
    tmp = tempfile.mkdtemp(prefix="docgeom_")
    ps1 = os.path.join(tmp, "geom.ps1")
    with open(ps1, "w", encoding="ascii", errors="replace") as f:
        f.write(_PS1_GEOM)
    try:
        r = subprocess.run(
            ["powershell", "-NoProfile", "-STA", "-ExecutionPolicy", "Bypass",
             "-File", ps1, path],
            capture_output=True, timeout=timeout)
        out = (r.stdout or b"").decode("utf-8", "ignore").strip()
        if not out:
            return None
        import json
        data = json.loads(out[out.index("{"):])
        # PowerShell 的单元素数组会被序列化成标量 ⇒ 统一补回列表
        for k in ("paras", "tables"):
            if not isinstance(data.get(k), list):
                data[k] = [] if data.get(k) is None else [data[k]]
        return data
    except Exception:
        return None


# --------------------------------------------------------------- Word 只读：正文 OOXML
#
# ★ 用途：转档还原时，需要把**原件里的段落原样**搬到转档产物里
#   （模板预留的日期空段就是这种段落：它在原件里是一个 22pt 的空段，
#   转档后被吃掉了 ⇒ 只靠几何数据补不回来，得把原件那段的 XML 搬过来）。
_PS1_BODYXML = r'''
$ErrorActionPreference = "Stop"
$p = $args[0]
$out = $args[1]
$w = New-Object -ComObject Word.Application
$w.Visible = $false
$w.DisplayAlerts = 0
$doc = $w.Documents.Open($p, $false, $true)
[IO.File]::WriteAllText($out, $doc.Content.WordOpenXML, [Text.UTF8Encoding]::new($false))
$doc.Close(0)
$w.Quit()
'''


def word_body_xml(path, timeout=300):
    """用 Word COM **只读**导出文档正文的 OOXML（pkg:package 全文）。

    用来取原件的段落 XML（转档还原时按原件搬段落）。
    """
    import subprocess
    import tempfile
    tmp = tempfile.mkdtemp(prefix="docbody_")
    ps1 = os.path.join(tmp, "body.ps1")
    xml_path = os.path.join(tmp, "body.xml")
    with open(ps1, "w", encoding="ascii", errors="replace") as f:
        f.write(_PS1_BODYXML)
    try:
        subprocess.run(
            ["powershell", "-NoProfile", "-STA", "-ExecutionPolicy", "Bypass",
             "-File", ps1, path, xml_path],
            capture_output=True, timeout=timeout)
        if not os.path.exists(xml_path):
            return None
        with open(xml_path, "rb") as f:
            return f.read().decode("utf-8", "ignore")
    except Exception:
        return None


def body_children_from_wordxml(xml_text):
    """从 Word 的 WordOpenXML 里取出 body 的**顶层子元素**（lxml 元素列表）。

    Word 导出的是 pkg:package，文档正文在 /word/document.xml 这个 part 里。
    """
    if not xml_text:
        return []
    from lxml import etree
    try:
        root = etree.fromstring(xml_text.encode("utf-8"))
    except Exception:
        return []
    pkg = "{http://schemas.microsoft.com/office/2006/xmlPackage}"
    doc_el = None
    for part in root.iter(pkg + "part"):
        if part.get(pkg + "name") == "/word/document.xml":
            xd = part.find(pkg + "xmlData")
            if xd is not None:
                if len(xd):
                    doc_el = xd[0]
                elif (xd.text or "").strip():
                    doc_el = etree.fromstring(xd.text.encode("utf-8"))
            break
    if doc_el is None:
        return []
    body = doc_el.find(qn("w:body"))
    return list(body) if body is not None else []


# --------------------------------------------------------------- 转档还原（按原件）
#
# ★ 为什么要它（2026-12 修）：
#   `.doc → .docx`（LibreOffice）会改坏**几何**，而保真闸门原来只比**数量**
#   （表/图/节/段/字符）⇒ 漂移一路溜到交付物。实测三处：
#     ① 空段字号被撑大：原件**无显式字号**（继承 10.5pt）→ 转档写成
#        `<w:sz w:val="120"/>`（60pt）⇒ 其下内容整体下移 63pt；
#     ② 表 tblPr 被改写：原件 `tblW=auto` → 转档 `tblW=6748 dxa` + `jc` + `tblCellMar`
#        ⇒ 首列被钉死，「课程名称：」换行 ⇒ 封面表首行 32.25pt 变 63pt；
#     ③ 紧邻**承载 sectPr 的段之前**的那一段空段被吃掉 ⇒ 模板预留的日期行没了
#        ⇒ 日期只能写进分节符载体 ⇒ 封面被劈成两页、实验一被挤到第 3 页。
#   ⇒ 修法 = **还原**（不是重新设计）：以原件为唯一真值，把转档产物还原回原件几何。
#
# 口径与边界：
#   · 原件几何取自 Word 只读导出的 WordOpenXML（与 python-docx 同为 w 命名空间）
#   · 只动 **空段的显式字号** 与 **表格的 tblPr / 每格 tcW**、**补回被吃掉的空段**
#     ⇒ 不删段、不改正文文字、不改行距/段距/对齐
#   · 补回的空段：pPr 从原件**干净克隆**（去掉 sectPr），并补上转档文档的默认段落样式
#     —— 转档给每个段都写了 `pStyle=Normal`（Normal=10.5pt），原件靠「默认样式」继承；
#     不补就会掉到 docDefaults 的 12pt（实测 docDefaults sz=24 / Normal sz=21）。
_W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"

# ECMA-376 的子元素顺序 —— 插属性时必须按它来，否则 Word 可能判文档损坏
_RPR_ORDER = ("rStyle", "rFonts", "b", "bCs", "i", "iCs", "caps", "smallCaps",
              "strike", "dstrike", "outline", "shadow", "emboss", "imprint",
              "noProof", "snapToGrid", "vanish", "webHidden", "color", "spacing",
              "w", "kern", "position", "sz", "szCs", "highlight", "u", "effect",
              "bdr", "shd", "fitText", "vertAlign", "rtl", "cs", "em", "lang",
              "eastAsianLayout", "specVanish", "oMath", "rPrChange")
_PPR_ORDER = ("pStyle", "keepNext", "keepLines", "pageBreakBefore", "framePr",
              "widowControl", "numPr", "suppressLineNumbers", "pBdr", "shd",
              "tabs", "suppressAutoHyphens", "kinsoku", "wordWrap",
              "overflowPunct", "topLinePunct", "autoSpaceDE", "autoSpaceDN",
              "bidi", "adjustRightInd", "snapToGrid", "spacing", "ind",
              "contextualSpacing", "mirrorIndents", "suppressOverlap", "jc",
              "textDirection", "textAlignment", "textboxTightWrap", "outlineLvl",
              "divId", "cnfStyle", "rPr", "sectPr", "pPrChange")
_TCPR_ORDER = ("cnfStyle", "tcW", "gridSpan", "hMerge", "vMerge", "tcBorders",
               "shd", "noWrap", "tcMar", "textDirection", "tcFitText", "vAlign",
               "hideMark", "headers", "cellIns", "cellDel", "cellMerge",
               "tcPrChange")
_TBLPR_ORDER = ("tblStyle", "tblpPr", "tblOverlap", "bidiVisual",
                "tblStyleRowBandSize", "tblStyleColBandSize", "tblW", "jc",
                "tblCellSpacing", "tblInd", "tblBorders", "shd", "tblLayout",
                "tblCellMar", "tblLook", "tblCaption", "tblDescription",
                "tblPrChange")

# Word 默认的左右单元格内边距（dxa）—— 原件没写 tblCellMar 时就是它
_DEFAULT_CELL_MAR_DXA = 108


def _insert_ordered(parent, el, order):
    """按 schema 顺序把 el 插进 parent（找不到顺序名就追加）。"""
    name = el.tag.split("}")[-1]
    try:
        idx = order.index(name)
    except ValueError:
        parent.append(el)
        return
    for child in parent:
        cname = child.tag.split("}")[-1]
        try:
            cidx = order.index(cname)
        except ValueError:
            continue
        if cidx > idx:
            child.addprevious(el)
            return
    parent.append(el)


def _clean_clone(el):
    """把原件 WordOpenXML 里的元素「干净地」克隆过来。

    原件导出的元素上挂着一大串 xmlns 声明（wpc/cx/cx1/…/pkg），
    直接 deepcopy 会把它们全带进转档产物 ⇒ 只保留 w 命名空间的标签与属性。
    """
    tag = el.tag
    if not isinstance(tag, str) or not tag.startswith(_W):
        return None
    local = tag[len(_W):]
    new = OxmlElement("w:" + local)
    for k, v in el.attrib.items():
        if isinstance(k, str) and k.startswith(_W):
            new.set(qn("w:" + k[len(_W):]), v)
    if local == "t":
        new.text = el.text
        return new
    for ch in el:
        c = _clean_clone(ch)
        if c is not None:
            new.append(c)
    return new


def _el_text(el):
    return "".join(t.text or "" for t in el.iter(qn("w:t")))


def _is_empty_para(el):
    """空段：没有文字、也没有图（表格外的占位空行）。"""
    if el.tag != qn("w:p"):
        return False
    if el.findall(".//" + qn("w:drawing")) or el.findall(".//" + qn("w:pict")):
        return False
    return not _el_text(el).strip()


def _carries_sectpr(el):
    if el.tag != qn("w:p"):
        return False
    pPr = el.find(qn("w:pPr"))
    return pPr is not None and pPr.find(qn("w:sectPr")) is not None


def _rpr_holders(p_el):
    """该段所有可能声明字号的位置：段落标记的 rPr + 每个 run 的 rPr。"""
    out = []
    pPr = p_el.find(qn("w:pPr"))
    if pPr is not None:
        rPr = pPr.find(qn("w:rPr"))
        if rPr is not None:
            out.append(rPr)
    for r in p_el.findall(qn("w:r")):
        rp = r.find(qn("w:rPr"))
        if rp is not None:
            out.append(rp)
    return out


def _declared_sz(p_el):
    """该段**显式声明**的字号（半磅字符串）；没有显式声明返回 None（= 继承）。"""
    for rPr in _rpr_holders(p_el):
        sz = rPr.find(qn("w:sz"))
        if sz is not None:
            return sz.get(qn("w:val"))
    return None


def _apply_sz(p_el, half):
    """把该段所有 rPr 位置的 sz/szCs 统一设成 half；half 为 None ⇒ 全部删掉（回到继承）。"""
    for rPr in _rpr_holders(p_el):
        for tag in ("w:sz", "w:szCs"):
            for old in rPr.findall(qn(tag)):
                rPr.remove(old)
        if half is not None:
            for tag in ("w:sz", "w:szCs"):
                e = OxmlElement(tag)
                e.set(qn("w:val"), str(half))
                _insert_ordered(rPr, e, _RPR_ORDER)


def _align_key(el):
    """对齐用的指纹：段落看文字、载体单独一类、表看表内文字。"""
    tag = el.tag
    if tag == qn("w:p"):
        if _carries_sectpr(el):
            return ("carrier",)
        return ("p", " ".join(_el_text(el).split()))
    if tag == qn("w:tbl"):
        return ("tbl", " ".join(_el_text(el).split())[:80])
    if tag == qn("w:sectPr"):
        return ("sectPr",)
    return (tag.split("}")[-1],)


def _section_index_of(children, idx):
    """children[idx] 属于第几节（0 起）= 它之前有几个承载 sectPr 的段。"""
    n = 0
    for el in children[:idx]:
        if _carries_sectpr(el):
            n += 1
    return n


def _default_para_style(doc, c_children):
    """转档文档里「默认段落样式」的 styleId（补回来的段要靠它继承字号/字体）。"""
    styles_el = doc.styles.element
    for s in styles_el.findall(qn("w:style")):
        if s.get(qn("w:type")) == "paragraph" and \
                s.get(qn("w:default")) in ("1", "true", "on"):
            return s.get(qn("w:styleId"))
    cnt = {}
    for el in c_children:
        if el.tag != qn("w:p"):
            continue
        pPr = el.find(qn("w:pPr"))
        if pPr is None:
            continue
        pst = pPr.find(qn("w:pStyle"))
        if pst is not None and pst.get(qn("w:val")):
            v = pst.get(qn("w:val"))
            cnt[v] = cnt.get(v, 0) + 1
    if not cnt:
        return None
    return max(cnt.items(), key=lambda kv: kv[1])[0]


def _style_ids(doc):
    out = set()
    for s in doc.styles.element.findall(qn("w:style")):
        sid = s.get(qn("w:styleId"))
        if sid:
            out.add(sid)
    return out


def _make_restored_para(src_el, default_pstyle, style_ids):
    """按原件那一段造一个「干净」的段：pPr + run 都克隆，sectPr 不要。"""
    new = OxmlElement("w:p")
    src_pPr = src_el.find(qn("w:pPr"))
    pPr = OxmlElement("w:pPr")
    if src_pPr is not None:
        for ch in src_pPr:
            c = _clean_clone(ch)
            if c is not None and c.tag != qn("w:sectPr"):
                pPr.append(c)
    pst = pPr.find(qn("w:pStyle"))
    if pst is not None and pst.get(qn("w:val")) not in style_ids:
        pPr.remove(pst)          # 原件引用的样式转档文档里没有 ⇒ 不带过来
        pst = None
    if pst is None and default_pstyle:
        e = OxmlElement("w:pStyle")
        e.set(qn("w:val"), default_pstyle)
        pPr.insert(0, e)
    if len(pPr):
        new.append(pPr)
    for r in src_el.findall(qn("w:r")):
        c = _clean_clone(r)
        if c is not None:
            new.append(c)
    return new


def _text_width_pt(text, size_pt):
    """粗估文字宽度（pt）：CJK/全角按 1 em，半角按 0.5 em，空格按 0.25 em。

    只用来判断「会不会挤不下」，不需要精确 —— 估偏小的后果是**不触发**垫片（维持现状）。
    """
    w = 0.0
    for ch in text:
        o = ord(ch)
        if o == 0x20:
            w += size_pt * 0.25
        elif o < 0x2000:
            w += size_pt * 0.5
        else:
            w += size_pt * 1.0
    return w


def _cell_overflow_risk(tbl):
    """表里有没有「文字 + 默认左右内边距 > 列宽」的单元格。

    ★ 为什么查这个（2026-12 实测）：Word 允许**标点溢出右边界**（CJK punctuation
      hanging），LibreOffice 不允许。实测本模板首列 80pt、左右内边距各 5.4pt
      ⇒ 可用 69.2pt，而「课程名称：」@14pt 要 70pt ⇒ Word 压一下就放下（单行），
      LibreOffice 直接换行 ⇒ 表高翻倍 ⇒ **封面在 PDF 里被劈成两页**
      （而 Word 侧完全正常，模板自己的 PDF 也这样：8 页 vs Word 7 页）。
    """
    mar_pt = 2 * _DEFAULT_CELL_MAR_DXA / 20.0
    for tr in tbl.findall(qn("w:tr")):
        for tc in tr.findall(qn("w:tc")):
            tcPr = tc.find(qn("w:tcPr"))
            if tcPr is None or tcPr.find(qn("w:gridSpan")) is not None:
                continue
            tcW = tcPr.find(qn("w:tcW"))
            if tcW is None or tcW.get(qn("w:type")) != "dxa":
                continue
            try:
                col_pt = int(tcW.get(qn("w:w")) or 0) / 20.0
            except (TypeError, ValueError):
                continue
            for p in tc.findall(qn("w:p")):
                txt = "".join(t.text or "" for t in p.iter(qn("w:t")))
                if not txt.strip():
                    continue
                sz = _declared_sz(p)
                try:
                    size_pt = int(sz) / 2.0 if sz else 10.5
                except (TypeError, ValueError):
                    size_pt = 10.5
                if _text_width_pt(txt, size_pt) + mar_pt > col_pt:
                    return True
    return False


def _lo_cellmar_shim(tbl):
    """把表的**右**单元格内边距显式写成 0（**左内边距原样保留**）。

    实测（变体实验 W1）：这样 PDF 回到 7 页、封面完整一页、标签不再换行，
    而 **Word 几何逐项不变**（列宽 80/257.4、各行 y 422/453.5/…、总页数 7）。
    保留左内边距 ⇒ 文字位置不动；只有「右边还能再挤 5.4pt」这一条变了。
    """
    tblPr = tbl.find(qn("w:tblPr"))
    if tblPr is None:
        return False
    mar = tblPr.find(qn("w:tblCellMar"))
    if mar is None:
        mar = OxmlElement("w:tblCellMar")
        for tag, val in (("w:top", 0), ("w:left", _DEFAULT_CELL_MAR_DXA),
                         ("w:bottom", 0), ("w:right", 0)):
            e = OxmlElement(tag)
            e.set(qn("w:w"), str(val))
            e.set(qn("w:type"), "dxa")
            mar.append(e)
        _insert_ordered(tblPr, mar, _TBLPR_ORDER)
        return True
    r = mar.find(qn("w:right"))
    if r is None:
        r = OxmlElement("w:right")
        mar.append(r)
    r.set(qn("w:w"), "0")
    r.set(qn("w:type"), "dxa")
    return True


def _restore_table(o_tbl, c_tbl, style_ids, warns):
    """表格几何按原件还原：tblPr 逐字 + 每格 tcW 逐字。"""
    out = []
    o_pr = o_tbl.find(qn("w:tblPr"))
    c_pr = c_tbl.find(qn("w:tblPr"))
    if o_pr is not None:
        new_pr = OxmlElement("w:tblPr")
        for ch in o_pr:
            c = _clean_clone(ch)
            if c is None:
                continue
            if c.tag == qn("w:tblStyle") and c.get(qn("w:val")) not in style_ids:
                warns.append("原件表引用的样式 %r 在转档文档里不存在，未带过来"
                             % c.get(qn("w:val")))
                continue
            new_pr.append(c)
        if c_pr is not None:
            c_tbl.replace(c_pr, new_pr)
        else:
            c_tbl.insert(0, new_pr)
        out.append("表 tblPr 按原件逐字还原（%s）"
                   % "、".join(e.tag.split("}")[-1] for e in new_pr))
    o_cells = [tc for tr in o_tbl.findall(qn("w:tr")) for tc in tr.findall(qn("w:tc"))]
    c_cells = [tc for tr in c_tbl.findall(qn("w:tr")) for tc in tr.findall(qn("w:tc"))]
    n = 0
    for oc, cc in zip(o_cells, c_cells):
        o_tcPr = oc.find(qn("w:tcPr"))
        o_tcW = o_tcPr.find(qn("w:tcW")) if o_tcPr is not None else None
        if o_tcW is None:
            continue
        c_tcPr = cc.find(qn("w:tcPr"))
        if c_tcPr is None:
            c_tcPr = OxmlElement("w:tcPr")
            cc.insert(0, c_tcPr)
        c_tcW = c_tcPr.find(qn("w:tcW"))
        if c_tcW is None:
            c_tcW = OxmlElement("w:tcW")
            _insert_ordered(c_tcPr, c_tcW, _TCPR_ORDER)
        want = (o_tcW.get(qn("w:w")) or "0", o_tcW.get(qn("w:type")) or "auto")
        have = (c_tcW.get(qn("w:w")) or "0", c_tcW.get(qn("w:type")) or "auto")
        if have != want:
            c_tcW.set(qn("w:w"), want[0])
            c_tcW.set(qn("w:type"), want[1])
            n += 1
    if n:
        out.append("表 %d 个单元格的 tcW 按原件还原" % n)
    # ★★ LibreOffice 兼容垫片：固定布局 + 有单元格「差一点放不下」时，
    #   把右内边距写成 0（见 _cell_overflow_risk / _lo_cellmar_shim 的实测说明）。
    tblPr = c_tbl.find(qn("w:tblPr"))
    layout = tblPr.find(qn("w:tblLayout")) if tblPr is not None else None
    if layout is not None and layout.get(qn("w:type")) == "fixed" \
            and _cell_overflow_risk(c_tbl) and _lo_cellmar_shim(c_tbl):
        out.append("表右内边距设为 0（LibreOffice 兼容：Word 允许标点溢出右边界、"
                   "LibreOffice 不允许 ⇒ 否则标签换行、封面在 PDF 里被劈成两页；"
                   "实测 Word 几何逐项不变）")
    return out


def restore_converted_geometry(orig_path, conv_path, out_path=None, scope="cover"):
    """把转档产物**还原**回原件的几何。

    scope:
      "cover" —— 只在**第 1 节**（封面）补回被吃掉的空段（默认）。
                 其他节被吃的空段只记 WARN —— 补它会改变正文分页。
      "all"   —— 每一节都补。

    返回 {"applied": bool, "skipped": str|None, "fixes": [...], "warnings": [...],
          "inserted": int, "output": str}
    """
    import difflib
    fixes, warns = [], []
    orig_xml = word_body_xml(orig_path)
    if not orig_xml:
        return {"applied": False, "skipped": "Word COM 不可用，取不到原件几何",
                "fixes": [], "warnings": [], "inserted": 0, "output": conv_path}
    o_children = body_children_from_wordxml(orig_xml)
    if not o_children:
        return {"applied": False, "skipped": "原件正文解析失败",
                "fixes": [], "warnings": [], "inserted": 0, "output": conv_path}

    doc = docx.Document(conv_path)
    body = doc.element.body
    c_children = list(body)
    style_ids = _style_ids(doc)
    default_pstyle = _default_para_style(doc, c_children)

    o_keys = [_align_key(e) for e in o_children]
    c_keys = [_align_key(e) for e in c_children]
    sm = difflib.SequenceMatcher(None, o_keys, c_keys, autojunk=False)

    inserted = 0
    for tag, i1, i2, j1, j2 in sm.get_opcodes():
        if tag == "equal" or (tag == "replace" and (i2 - i1) == (j2 - j1)):
            for oi, cj in zip(range(i1, i2), range(j1, j2)):
                o_el, c_el = o_children[oi], c_children[cj]
                if _is_empty_para(o_el) and _is_empty_para(c_el):
                    want, have = _declared_sz(o_el), _declared_sz(c_el)
                    if want != have:
                        _apply_sz(c_el, want)
                        fixes.append("空段字号 %s → %s（原件 body[%d]）"
                                     % (have or "继承", want or "继承", oi))
                elif o_el.tag == qn("w:tbl") and c_el.tag == qn("w:tbl"):
                    fixes.extend(_restore_table(o_el, c_el, style_ids, warns))
        elif tag == "delete":
            for oi in range(i1, i2):
                o_el = o_children[oi]
                sec = _section_index_of(o_children, oi)
                if not _is_empty_para(o_el):
                    warns.append("原件 body[%d]（第%d节）有**非空**内容被转档丢失：%r"
                                 % (oi, sec + 1, _el_text(o_el)[:30]))
                    continue
                if scope != "all" and sec != 0:
                    warns.append("第%d节 body[%d] 的空段被转档吃掉（本次只还原封面节，"
                                 "未补 —— 补它会改变正文分页）" % (sec + 1, oi))
                    continue
                new = _make_restored_para(o_el, default_pstyle, style_ids)
                if j1 < len(c_children):
                    c_children[j1].addprevious(new)
                else:
                    last = c_children[-1] if c_children else None
                    if last is not None and last.tag == qn("w:sectPr"):
                        last.addprevious(new)
                    else:
                        body.append(new)
                inserted += 1
                fixes.append("补回被转档吃掉的空段（第%d节，原件 body[%d]，字号 %s）"
                             % (sec + 1, oi, _declared_sz(o_el) or "继承"))
        elif tag == "replace":
            warns.append("原件 body[%d:%d] 与转档 body[%d:%d] 无法逐项对齐，未动"
                         % (i1, i2, j1, j2))
        elif tag == "insert":
            warns.append("转档多出 %d 个元素（body[%d:%d]），原件没有"
                         % (j2 - j1, j1, j2))

    out = out_path or conv_path
    doc.save(out)
    return {"applied": True, "skipped": None, "fixes": fixes,
            "warnings": warns, "inserted": inserted, "output": out}


def _sec_paras(g):
    """word_geometry 的 paras 按节分组（保序）。"""
    d = {}
    for p in g.get("paras") or []:
        d.setdefault(p.get("sec"), []).append(p)
    return d


def geometry_report(orig_path, conv_path, tol_pt=2.0):
    """按 Word 只读几何比对**原件 vs 转档产物**（保真闸门的几何项）。

    为什么必须比几何：数量全等也可能几何漂移（实测：封面表首行 32.25pt → 63pt，
    段数只少 1 而封面已被劈成两页）。

    判据（封面节 = 第 1 节）：
      · 逐节段落数 —— 第 1 节不同 ⇒ FAIL；其他节不同 ⇒ WARN
      · 段落数相同的节：逐段比空段字号、节首/节末段页码、节末段 y —— 不同 ⇒ FAIL
      · 表的列宽与各行起点 y —— 差 > tol_pt ⇒ FAIL
    返回 {"available": bool, "rows": [{"metric","source","target","ok","level","note"}]}
    """
    ga = word_geometry(orig_path)
    gb = word_geometry(conv_path)
    rows = []
    if ga is None or gb is None:
        rows.append({"metric": "（几何）", "source": "?", "target": "?", "ok": None,
                     "level": "WARN", "note": "Word COM 不可用，几何闸门跳过"})
        return {"available": False, "rows": rows}

    a_sec, b_sec = _sec_paras(ga), _sec_paras(gb)
    pa_pages, pb_pages = ga.get("pages"), gb.get("pages")
    rows.append({"metric": "Word 总页数", "source": pa_pages, "target": pb_pages,
                 "ok": pa_pages == pb_pages, "level": "FAIL",
                 "note": "" if pa_pages == pb_pages else "分页变了（某节被撑开/挤走）"})
    for sec in sorted(set(a_sec) | set(b_sec)):
        pa, pb = a_sec.get(sec, []), b_sec.get(sec, [])
        first = sec == min(a_sec) if a_sec else False
        label = "第%d节" % (sec or 0)
        rows.append({
            "metric": "%s 段落数" % label, "source": len(pa), "target": len(pb),
            "ok": len(pa) == len(pb),
            "level": "FAIL" if first else "WARN",
            "note": "" if len(pa) == len(pb) else
                    ("封面节段数必须与原件相等" if first else "非封面节，差值仅提示")})
        if len(pa) != len(pb):
            # 段数不同 ⇒ 不能逐段配对，但**节末段（分节符载体）两边都在**，
            # 它的页码照样能比 —— 封面被劈成两页正是靠这一条抓出来的。
            if pa and pb:
                rows.append({"metric": "%s 节末段页码" % label,
                             "source": pa[-1].get("page"), "target": pb[-1].get("page"),
                             "ok": pa[-1].get("page") == pb[-1].get("page"),
                             "level": "FAIL" if first else "WARN",
                             "note": "" if pa[-1].get("page") == pb[-1].get("page")
                                     else "节末段被挤到别的页"})
            continue
        # 空段字号
        diff = []
        for i, (x, y) in enumerate(zip(pa, pb)):
            ex = (not (x.get("txt") or "").strip()) and not x.get("draw")
            ey = (not (y.get("txt") or "").strip()) and not y.get("draw")
            if ex and ey and x.get("sz") != y.get("sz"):
                diff.append((i, x.get("sz"), y.get("sz")))
        rows.append({"metric": "%s 空段字号" % label,
                     "source": "%s 段" % sum(1 for x in pa
                                             if not (x.get("txt") or "").strip()),
                     "target": "%d 处不同" % len(diff),
                     "ok": not diff, "level": "FAIL",
                     "note": "" if not diff else "空段字号漂移 %s" % (diff[:5],)})
        # 节首/节末页码 + 节末 y
        for name, ia in (("节首段页码", 0), ("节末段页码", -1)):
            rows.append({"metric": "%s %s" % (label, name),
                         "source": pa[ia].get("page"), "target": pb[ia].get("page"),
                         "ok": pa[ia].get("page") == pb[ia].get("page"),
                         "level": "FAIL",
                         "note": "" if pa[ia].get("page") == pb[ia].get("page")
                                 else "分页漂移（节被挤到别的页）"})
        ya, yb = pa[-1].get("y"), pb[-1].get("y")
        ok = (ya is not None and yb is not None and abs(float(ya) - float(yb)) <= tol_pt)
        rows.append({"metric": "%s 节末段 y" % label, "source": ya, "target": yb,
                     "ok": ok, "level": "FAIL",
                     "note": "" if ok else "节末位置漂移 > %gpt" % tol_pt})

    # 表几何
    ta, tb = ga.get("tables") or [], gb.get("tables") or []
    if len(ta) != len(tb):
        rows.append({"metric": "表数", "source": len(ta), "target": len(tb),
                     "ok": False, "level": "FAIL", "note": "表数变了"})
    else:
        for i, (x, y) in enumerate(zip(ta, tb), 1):
            ca, cb = x.get("col_w") or [], y.get("col_w") or []
            ok = (len(ca) == len(cb) and
                  all(abs(float(u) - float(v)) <= tol_pt for u, v in zip(ca, cb)))
            rows.append({"metric": "表%d 列宽" % i, "source": ca, "target": cb,
                         "ok": ok, "level": "FAIL",
                         "note": "" if ok else "列宽漂移 > %gpt" % tol_pt})
            ra, rb = x.get("row_y") or [], y.get("row_y") or []
            ok = (len(ra) == len(rb) and
                  all(abs(float(u) - float(v)) <= tol_pt for u, v in zip(ra, rb)))
            rows.append({"metric": "表%d 各行 y" % i, "source": ra, "target": rb,
                         "ok": ok, "level": "FAIL",
                         "note": "" if ok else "行高/行位置漂移 > %gpt" % tol_pt})
    return {"available": True, "rows": rows}


# --------------------------------------------------------------- 工作区自探索

class Survey(object):
    def __init__(self):
        self.root = None
        self.template = None
        self.candidates = []      # [{path, score, reasons, filled}]
        self.materials = {"steps": [], "slides": [], "data": [], "done": [], "other": []}
        self.notes = []

    def __repr__(self):
        return ("<Survey root=%s template=%s candidates=%d materials=%s>"
                % (self.root, self.template, len(self.candidates), self.materials))


def _norm(s):
    return re.sub(r"[\s\u3000]+", "", s or "")


def _score_docx(path):
    """给一个 .docx 打分（判据见 coursework SKILL.md §0.6）。"""
    reasons, score = [], 0
    try:
        d = docx.Document(path)
    except Exception as e:
        return -99, ["读取失败: %s" % e], True
    texts = [p.text for p in d.paragraphs]
    whole = "\n".join(texts)
    base = os.path.basename(path)
    if "实验报告" in base or "报告" in base:
        score += 2
        reasons.append("文件名含「实验报告」+2")
    if ("实 验 报 告" in whole or "实  验  报  告" in whole) and "一、实验目的" in whole \
            and "五、实验总结" in whole:
        score += 5
        reasons.append("正文骨架齐全 +5")
    labels = 0
    empty = 0
    total = 0
    for t in d.tables:
        for row in t.rows:
            seen = set()
            for c in row.cells:
                if id(c._tc) in seen:
                    continue
                seen.add(id(c._tc))
                tx = c.text.strip()
                total += 1
                if tx:
                    empty += 0
                else:
                    empty += 1
                for lab in ("姓名", "学号", "班级", "专业"):
                    if lab in _norm(tx) and tx.rstrip("：:").strip() == lab:
                        labels += 1
                        break
    if labels:
        score += 3
        reasons.append("表格含占位标签 +3")
    filled = (total > 0 and empty == 0)
    if total > 0 and empty > 0:
        score += 2
        reasons.append("存在未填占位 +2")
    if filled:
        score -= 5
        reasons.append("已填好（成品）−5")
    return score, reasons, filled


def _score_doc(path, profile=None):
    """给一个 .doc 打分：文件名 + Word COM 只读探测骨架与占位。"""
    reasons, score = [], 0
    base = os.path.basename(path)
    if "实验报告" in base or "报告" in base:
        score += 2
        reasons.append("文件名含「实验报告」+2")
    st = word_doc_stats(path)
    if not st:
        reasons.append("（Word COM 不可用，只按文件名判）")
        return score, reasons, False
    txt = st.get("text", "") or ""
    n = _norm(txt)
    if "实验报告" in n and "一、实验目的" in n and "五、实验总结" in n:
        score += 5
        reasons.append("正文骨架齐全 +5")
    labels = sum(1 for lab in ("姓名", "学号", "班级", "专业") if lab in n)
    if labels:
        score += 3
        reasons.append("表格含占位标签 +3")
    # 成品判定：**用档案里的值**判（不写死任何人的真值）
    prof = profile if profile is not None else load_profile()
    marks = [prof.get("姓名", ""), prof.get("学号", "")] if prof else []
    marks = [m for m in marks if m]
    if marks:
        filled = any(m in txt for m in marks)
    else:
        # 没建档 → 退化判据：正文里还有占位标签就是没填
        filled = not any(lab in n for lab in ("姓　名", "学　号", "姓 名", "学 号"))
    if filled:
        score -= 5
        reasons.append("已填好（成品）−5")
    else:
        score += 2
        reasons.append("存在未填占位 +2")
    return score, reasons, filled


def survey_workspace(root=None, profile=None):
    """扫描工作区，自己认出实验报告模板与实验资料。root 缺省 = 当前工作目录。"""
    root = os.path.abspath(root or os.getcwd())
    prof = profile if profile is not None else load_profile()
    sv = Survey()
    sv.root = root
    skip_dirs = {"__pycache__", "node_modules", ".git", "截图", "out", "assets"}
    for dirpath, dirnames, filenames in os.walk(root):
        dirnames[:] = [d for d in dirnames if d not in skip_dirs and not d.startswith(".")]
        for fn in filenames:
            p = os.path.join(dirpath, fn)
            low = fn.lower()
            if low.endswith(".docx"):
                score, reasons, filled = _score_docx(p)
                sv.candidates.append({"path": p, "score": score,
                                      "reasons": reasons, "filled": filled})
                if filled:
                    sv.materials["done"].append(p)
                elif re.match(r"^实验[一二三四五六七八九十\d]", fn):
                    sv.materials["steps"].append(p)
            elif low.endswith(".doc"):
                score, reasons, filled = _score_doc(p, profile=prof)
                sv.candidates.append({"path": p, "score": score,
                                      "reasons": reasons, "filled": filled})
                if filled:
                    sv.materials["done"].append(p)
            elif low.endswith(".pptx"):
                sv.materials["slides"].append(p)
            elif low.endswith((".json", ".csv", ".txt", ".dat", ".xml")):
                sv.materials["data"].append(p)
            elif low.endswith((".png", ".jpg", ".jpeg")):
                pass
            else:
                sv.materials["other"].append(p)
    if sv.candidates:
        best = max(sv.candidates, key=lambda c: c["score"])
        if best["score"] > 0:
            sv.template = best["path"]
    sv.candidates.sort(key=lambda c: -c["score"])
    return sv


# --------------------------------------------------------------- DocxEditor

class DocxEditor(object):
    """按锚点往模板里补内容的编辑器。"""

    def __init__(self, path):
        self.path = path
        self.doc = docx.Document(path)
        self._models = None

    # ---- 格式模型自动学习 ----
    @property
    def models(self):
        if self._models is None:
            self._models = self._learn_models()
        return self._models

    def _learn_models(self):
        m = {}
        paras = self.doc.paragraphs
        # lang：正文恰好等于某个语言标签
        for i, p in enumerate(paras):
            t = p.text.strip().lower()
            if t in LANG_TAGS:
                m["lang"] = p
                for j in range(i + 1, min(i + 4, len(paras))):
                    if paras[j].text.strip():
                        m["code"] = paras[j]
                        break
                break
        # title：加粗且字号 >= 13
        for p in paras:
            if not p.runs:
                continue
            sz = p.runs[0].font.size
            bold = any(r.font.bold is True for r in p.runs)
            if bold and sz is not None and sz.pt >= 13:
                m["title"] = p
                break
        # body：字号 12 且非加粗，且不是 lang/code
        for i, p in enumerate(paras):
            if not p.runs:
                continue
            sz = p.runs[0].font.size
            bold = any(r.font.bold is True for r in p.runs)
            if sz is not None and abs(sz.pt - 12) < 0.01 and not bold \
                    and p is not m.get("lang") and p is not m.get("code") \
                    and p.text.strip():
                m["body"] = p
                break
        # caption：居中且以「图」开头
        for p in paras:
            if p.alignment == WD_ALIGN_PARAGRAPH.CENTER and p.text.strip().startswith("图"):
                m["caption"] = p
                break
        if "caption" not in m:
            for p in paras:
                if p.alignment == WD_ALIGN_PARAGRAPH.CENTER and 0 < len(p.text.strip()) < 50:
                    m["caption"] = p
                    break
        # image：第一个含 drawing 的段落
        for p in paras:
            if p._p.findall(".//" + qn("w:drawing")):
                m["image"] = p
                break
        return m

    def require(self, key):
        if key not in self.models:
            raise KeyError("模板里找不到「%s」格式基准段（可能是模板结构不同）" % key)
        return self.models[key]

    # ---- 定位 ----
    def find(self, text, start=0, exact=True):
        for i in range(start, len(self.doc.paragraphs)):
            t = self.doc.paragraphs[i].text.strip()
            if (t == text) if exact else (text in t):
                return self.doc.paragraphs[i]
        raise KeyError("找不到段落: %r" % text)

    # ---- 填表 ----
    @staticmethod
    def _set_cell(cell, value):
        """写单元格文字，★ 还原原段落格式。

        ★ 为什么不能只改 run 文字：模板的封面表单元格段落是 SpaceAfter=0（紧排），
          只改 run 会让它回落到 Normal 样式的 after=8pt → 6 行累计 +48pt
          → 封面表变高 →「学院+日期」被顶到下一页 → 封面被拆成两页。
          ⇒ 写完文字后，把 SpaceBefore/SpaceAfter/LineSpacingRule/LineSpacing/
            Alignment **显式还原成写之前的值**。
          ★ 字体/字号实测本来就没被破坏（run 替换保留了 rPr），
            但为稳妥，连字体族/字号也一并快照还原。
        """
        para = cell.paragraphs[0]
        snap = snapshot_para_format(para)
        if para.runs:
            para.runs[0].text = value
            for r in para.runs[1:]:
                r.text = ""
        else:
            para.add_run(value)
        restore_para_format(para, snap)

    def fill_table(self, ti, mapping):
        """mapping: {行号: {列号: 值}}"""
        t = self.doc.tables[ti]
        for r, cols in mapping.items():
            for c, v in cols.items():
                self._set_cell(t.cell(r, c), v)

    def fill_table_by_labels(self, ti, labels):
        """labels: {'姓名': '<姓名>', ...} —— 找到标签所在行，把值写进同一行右侧的单元格。"""
        t = self.doc.tables[ti]
        norm = {k: _norm(k) for k in labels}
        for row in t.rows:
            seen = set()
            cells = []
            for c in row.cells:
                if id(c._tc) in seen:
                    continue
                seen.add(id(c._tc))
                cells.append(c)
            if len(cells) < 2:
                continue
            head = _norm(cells[0].text).rstrip("：:")
            for k, v in labels.items():
                if head == norm[k]:
                    self._set_cell(cells[1], v)
                    break

    # ---- 插段 ----
    def _clone(self, model, text):
        el = copy.deepcopy(model._p)
        runs = el.findall(qn("w:r"))
        if not runs:
            r = OxmlElement("w:r")
            el.append(r)
            runs = [r]
        for extra in runs[1:]:
            el.remove(extra)
        r = runs[0]
        for t in r.findall(qn("w:t")):
            r.remove(t)
        for br in r.findall(qn("w:br")):
            r.remove(br)
        for dr in r.findall(qn("w:drawing")):
            r.remove(dr)
        t = OxmlElement("w:t")
        t.set(qn("xml:space"), "preserve")
        t.text = text
        r.append(t)
        return el

    def _new_pic_para(self, img_path, width_pt=380.0, align_center=True):
        p = self.doc.add_paragraph()      # 先挂到文末
        if align_center:
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.add_run().add_picture(img_path, width=Pt(width_pt))
        return p._p

    def _build(self, items):
        """items DSL -> 段落元素列表。"""
        out = []
        for it in items:
            k = it[0]
            if k == "h":
                out.append(self._clone(self.require("title"), it[1]))
            elif k == "p":
                out.append(self._clone(self.require("body"), it[1]))
            elif k == "lang":
                out.append(self._clone(self.require("lang"), it[1]))
            elif k == "code":
                out.append(self._clone(self.require("code"), it[1]))
            elif k == "cap":
                out.append(self._clone(self.require("caption"), it[1]))
            elif k == "img":
                out.append(self._new_pic_para(it[1]))
                if len(it) > 2 and it[2]:
                    out.append(self._clone(self.require("caption"), it[2]))
            else:
                raise ValueError("未知 item 类型: %r" % (it,))
        return out

    @staticmethod
    def _chain(anchor_el, els):
        cur = anchor_el
        for el in els:
            cur.addnext(el)
            cur = el
        return cur

    def insert_after(self, anchor, items):
        return self._chain(anchor._p, self._build(items))

    def insert_before(self, anchor, items):
        els = self._build(items)
        prev = anchor._p.getprevious()
        if prev is None:
            for el in els:
                anchor._p.addprevious(el)
        else:
            self._chain(prev, els)
        return anchor

    # ---- 改图 / 改字 ----
    def replace_image(self, para, img_path, width_pt=None):
        """把某段里已有的图换成新图（位置不变）。

        ★ width_pt 缺省 = **None**，不再静默用 380：
          不传宽度就调用 derive_content_width(doc) 现算（按模板推导），
          推不出来才报错 —— 免得又拍一个脑袋数字上去。
        """
        if width_pt is None:
            width_pt = derive_content_width(self.doc)
            if width_pt is None:
                raise ValueError(
                    "replace_image 需要显式给 width_pt：无法从模板推导内容图宽度")
        for r in list(para._p.findall(qn("w:r"))):
            para._p.remove(r)
        p = Paragraph(para._p, self.doc._body)
        p.add_run().add_picture(img_path, width=Pt(width_pt))
        return para

    def set_text(self, para, text):
        """改写一个已有段落的文字，★ 还原原段落格式（见 _set_cell 的说明）。"""
        snap = snapshot_para_format(para)
        runs = para._p.findall(qn("w:r"))
        if not runs:
            para.add_run(text)
            restore_para_format(para, snap)
            return
        for extra in runs[1:]:
            para._p.remove(extra)
        r = runs[0]
        for t in r.findall(qn("w:t")):
            r.remove(t)
        t = OxmlElement("w:t")
        t.set(qn("xml:space"), "preserve")
        t.text = text
        r.append(t)
        restore_para_format(para, snap)

    # ---- 常用宽度 ----
    def typical_image_width_pt(self):
        """★ 不再兜底 380 —— 一律从模板推导（见 derive_content_width）。"""
        w = derive_content_width(self.doc)
        if w is None:
            raise ValueError("无法从模板推导内容图宽度，请显式指定")
        return w

    def save(self, path=None):
        self.doc.save(path or self.path)
        return path or self.path


# ===========================================================================
# 模板勘查：定位 / 分层 / 格式推导
#
# ★ 这几块的共同动机：**不许写死、不许抄上一份**。
#   · 同名段落很多（多个实验都有「（1）源代码」「截图1」）→ 一次收齐元素引用，
#     删段落后序号会漂（B1/B2）；doc.paragraphs 每次返回新对象不能按身份比（B3）。
#   · 图宽、题注格式各模板不同 → 从**当前模板**推导，别拿上一次的值套。
# ===========================================================================

import statistics  # noqa: E402

# ===========================================================================
# 段落格式快照 / 还原
#
# ★ 根因修复：改写已有段落时**必须还原原段落格式**。
#   只改 run 文字会让段落回落到 Normal 样式的默认段后距（8pt），
#   模板里精心排好的封面表（SpaceAfter=0 紧排）会被撑高 100pt，
#   「学院 + 日期」被顶到下一页 —— 封面被拆成两页。
# ===========================================================================

# 要快照/还原的段落级属性
_PARA_FORMAT_KEYS = ("space_before", "space_after", "line_spacing",
                     "line_spacing_rule", "alignment")

# 代码段常用等宽字体
CODE_FONTS = ("consolas", "courier new", "courier", "lucida console",
              "source code pro", "menlo", "monaco")


def snapshot_para_format(para):
    """记下段落的排版属性（写完文字后要还原的就是这些）。

    返回的 dict 可直接交给 restore_para_format()。
    """
    pf = para.paragraph_format
    snap = {}
    for k in _PARA_FORMAT_KEYS:
        try:
            snap[k] = getattr(pf, k)
        except Exception:
            snap[k] = None
    return snap


def restore_para_format(para, snap):
    """把段落排版属性还原回去。

    ★ 只还原**有值**的项（None = 原段落本来就没设，别去写 None 把它改坏）。
    """
    pf = para.paragraph_format
    for k, v in snap.items():
        if v is None:
            continue
        try:
            setattr(pf, k, v)
        except Exception:
            pass


# 大标题的多种写法（各模板不同，必须都认）
# ★ 只认**中文数字**开头（"一、" / "五." / "第三大点"）——
#   阿拉伯数字开头的（"1.阅读实验内容和要求。"）是**列表项**，不是大标题。
HEADING_PATTERNS = [
    re.compile(r"^\s*第\s*([一二三四五六七八九十]+)\s*大\s*点"),   # 第一大点
    re.compile(r"^\s*第\s*([一二三四五六七八九十]+)\s*章"),        # 第一章
    re.compile(r"^\s*([一二三四五六七八九十]+)\s*[、\.．]\s*\S"),   # 一、 / 五.
]

# 题目行（老师出的题目，**保留**）
TITLE_LINE_RE = re.compile(r"^\s*(题目\s*\d+|\d+\s*[.．、]\s*题目\s*\d+)")

# 语义角色关键词（按语义归类，**不按序号**）
INFO_KEYWORDS = ("实验目的", "实验内容", "实验设备", "实验环境", "软件环境",
                 "实验操作步骤", "实验步骤", "操作步骤", "实验原理", "实验要求",
                 "预习", "实验器材", "仪器设备")
REPRODUCE_KEYWORDS = ("实验过程", "实验结果", "结果分析", "实验总结", "结果及分析",
                      "过程及结果", "总结", "分析与总结", "实验数据", "数据处理")

# 题注正则：★ 点与横杠**国标并列等价**，两种都认；且**必须有说明**
CAPTION_RE = re.compile(r"^\s*图\s*(\d+)\s*[.．\-–—]\s*(\d+)\s*(\S.*)$")
CAPTION_SIMPLE_RE = re.compile(r"^\s*图\s*(\d+)\s*(\S.*)$")
# 占位符坑（红色待填，不是格式规范）
PLACEHOLDER_RE = re.compile(
    r"^\s*(截图\s*\d+|图\s*\d+\s*$|"
    r"(?:\.{2,}\s*){1,3}"          # ... / ... ... / ......
    r"|…+)\s*$")


def collect_named(doc, text):
    """一次收齐所有文本等于 text 的段落的**元素引用**（按文档顺序）。

    ★ 为什么必须一次收齐：替换操作会**删掉**占位段，
      删完再去找「第 N 个」，序号已经前移 —— 会把实验二的内容插进实验一（B1/B2）。
    ★ 为什么返回元素而不是 Paragraph：doc.paragraphs 每次调用都返回**新对象**，
      按身份比较（list.index）必失败（B3）。
    """
    return [p._p for p in doc.paragraphs if p.text.strip() == text]


def scan_headings(doc):
    """扫出所有大标题，返回 [(段落下标, 标题原文, 序号, 匹配到的模式)]。

    兼容多种写法：`一、` / `五.` / `第一大点` / `第一章`。
    ★ 排除**列表项**（"1.阅读实验内容和要求。"）—— 那是正文里的条目，不是大标题；
      判据：标题不以句末标点收尾。
    """
    out = []
    for i, p in enumerate(doc.paragraphs):
        t = p.text.strip()
        if not t or len(t) > 40:
            continue
        if t.endswith(("。", "；", "，", ",", "：", ":")):
            continue          # 句子/列表项，不是标题
        for pat in HEADING_PATTERNS:
            m = pat.match(t)
            if m:
                out.append((i, t, m.group(1), pat.pattern))
                break
    return out


def scan_title_lines(doc):
    """扫出所有**题目行**（老师出的题目，保留）。返回 [(下标, 原文)]。"""
    out = []
    for i, p in enumerate(doc.paragraphs):
        t = p.text.strip()
        if TITLE_LINE_RE.match(t):
            out.append((i, t))
    return out


def classify_sections(headings):
    """按**语义**把大标题归成 info（信息区）/ reproduce（复现区）。

    返回 {标题文本: (角色, 命中依据)}。
    ★ 归类不出来就不归类（返回 unknown），由调用方走保守策略 ——
      不硬猜、不按序号套。
    """
    out = {}
    for _idx, text, _num, _pat in headings:
        role, why = "unknown", ""
        for kw in INFO_KEYWORDS:
            if kw in text:
                role, why = "info", kw
                break
        if role == "unknown":
            for kw in REPRODUCE_KEYWORDS:
                if kw in text:
                    role, why = "reproduce", kw
                    break
        out[text] = (role, why)
    return out


def _drawing_rid(dr):
    """drawing 元素 → r:embed 的 rid。"""
    blip = dr.find(".//" + qn("a:blip"))
    if blip is None:
        return None
    return blip.get(qn("r:embed"))


def _drawing_media(doc, dr):
    """这个 drawing 指向的 media 文件名（取不到 → None）。"""
    rid = _drawing_rid(dr)
    if not rid:
        return None
    try:
        return str(doc.part.rels[rid].target_ref)
    except Exception:
        return None


def _banner_para_cut(doc):
    """封面横幅的分界点 = **第一张封面表所在的段落下标**。

    封面表**之前**的图 = 封面横幅（校名照片/校徽）⇒ 装饰图：
    它不需要题注，也不参与「内容图宽度统一」。

    ★ 为什么不能只靠「同一 media 复用 ≥3 次且尺寸一致」那一条：
      那条只对「每个实验封面各放一个校徽」的模板成立（实测 Linux 模板）。
      本模板的封面横幅**全文只出现一次** ⇒ 被误判成内容图
      ⇒ 门禁要求它配题注 + 与内容图同宽 ⇒ 连**原始模板自己**都 FAIL。
    """
    try:
        blocks = find_cover_blocks(doc)
    except Exception:
        return None
    if not blocks:
        return None
    return min(b["table_para"] for b in blocks)


def _drawing_entries(doc):
    """按**文档顺序**列出所有图片。

    返回 [{"para": 段落下标, "w": 宽pt, "h": 高pt, "media": media 文件名,
            "decor": bool}]

    ★ 为什么不用 doc.inline_shapes 的下标去配段落：
      inline_shapes 只数 wp:inline（嵌入式），而段落里的 drawing 可能是
      wp:anchor（浮动）—— 两者数量对不上，下标会串位
      （实测：Linux 成品 44 个 drawing，但 inline_shapes 只有 43 个）。
      ⇒ 一律**从段落里的 drawing 元素直接读**，顺序天然一致。
    """
    # media 复用统计（★ 按 media 文件算，不按 rid —— 同一个校徽文件
    #   被引用 4 次时是 4 个不同 rid，但都指向同一个 media）
    used = {}
    sizes = {}
    for p in doc.paragraphs:
        for dr in p._p.findall(".//" + qn("w:drawing")):
            target = _drawing_media(doc, dr)
            if target is None:
                continue
            used[target] = used.get(target, 0) + 1
            ext = dr.find(".//" + qn("wp:extent"))
            if ext is not None:
                cx = int(ext.get("cx") or 0)
                cy = int(ext.get("cy") or 0)
                sizes.setdefault(target, set()).add(
                    (round(cx / 12700.0, 1), round(cy / 12700.0, 1)))

    # ★ 封面横幅（校名照片/校徽）在封面表**上方** —— 它是装饰，不是内容图。
    banner_cut = _banner_para_cut(doc)

    out = []
    for i, p in enumerate(doc.paragraphs):
        for dr in p._p.findall(".//" + qn("w:drawing")):
            ext = dr.find(".//" + qn("wp:extent"))
            w = h = 0.0
            if ext is not None:
                w = int(ext.get("cx") or 0) / 12700.0
                h = int(ext.get("cy") or 0) / 12700.0
            target = _drawing_media(doc, dr)
            decor = bool(target
                         and used.get(target, 0) >= 3
                         and len(sizes.get(target, ())) == 1)
            # ★ 封面横幅也算装饰图 —— 它不需要题注，也不参与「内容图宽度统一」。
            #   为什么单列一条判据：原来只有「同一 media 被引用 ≥3 次且尺寸一致」
            #   （那是「每个实验封面各放一个校徽」的模板才成立的形状）。
            #   本模板的封面横幅**全文只出现一次** ⇒ 被误判成内容图
            #   ⇒ 门禁要求它配题注 + 与内容图同宽 ⇒ 连原始模板自己都 FAIL。
            if not decor and target and banner_cut is not None and i < banner_cut:
                decor = True
            # ★ media 为 None = 不是位图（是形状/文本框那类 drawing），
            #   不是"内容图"，也不该要求题注。
            is_picture = target is not None
            out.append({"para": i, "w": w, "h": h,
                        "media": target, "decor": decor,
                        "picture": is_picture})
    return out


def is_decorative_media(doc):
    """返回「装饰图用的 media 文件名」集合。

    ★ 用 media 文件名而不是下标来标记装饰图 ——
      下标会因为取不到 rid 的 drawing（形状/文本框）而错位，
      判据是「同一个 media 文件被引用 ≥3 次且尺寸完全一致」。

    ★★ 2026-12：改为**直接复用 `_drawing_entries()` 的 decor 标记**。
      原来这里自己实现了一套判据（只有「复用 ≥3 次」那一条），
      而 `_drawing_entries()` 已加判「封面表之前的图 = 封面横幅 = 装饰图」
      ⇒ 同一份文档，两处 API 会给出**不同答案**（实测：本模板下
      本函数返回空集、`_drawing_entries` 认出 image1.jpeg 是装饰图）。
      ⇒ 装饰图判定**只留一处实现**，另一处引用它 —— 不再各写各的。
    """
    return {e["media"] for e in _drawing_entries(doc)
            if e["decor"] and e["media"]}


def find_decorative_images(doc):
    """识别封面装饰图（校徽/院徽/logo）—— 这些**不动**，也不计入内容图宽度统计。

    ★ 判据的关键：复用统计要按 **media 文件**（target）算，**不能按 rid 算** ——
      同一个校徽文件被引用 4 次时，docx 里是 4 个不同的 rid（rId2/rId3/rId4/rId5），
      但它们全都指向 `media/image1.jpeg`。按 rid 统计永远得 1，会一个都认不出来。
    判据：
      · 同一个 **media 文件**被引用 **≥3 次**
      · 这些实例的**宽高完全一致**（同一张图缩放出来的）
      · **封面表之前的图**（封面横幅/校名照片）—— 即使全文只出现一次
    ★ 内容图各是各的 media 文件（复用次数通常 1~2），不会被误判。
    ★ 「位置靠前」只能用在**封面表之前**这个范围里 ——
      不能泛化成「靠前就是装饰」（校徽也可能出现在每个实验的封面，不只第一页）。

    返回：装饰图 media 文件名集合（**不是下标** —— 下标会因取不到 rid 的
    drawing 而错位；要按图判断请用 _drawing_entries() 里的 decor 标记）。
    """
    return is_decorative_media(doc)


def derive_content_width(doc):
    """从**当前模板**推导内容图宽度（pt）。

    规则：
      · 有内容图（排除装饰图）→ 取它们宽度的**中位数**
        （老师自己插的图宽往往不统一 —— Linux 模板是 382/394/372）
      · 没有内容图（只有校徽这类装饰图）→ 用**版心宽** × 0.78 推
        （版心宽 = 页宽 − 左右边距）
    ★ 不写死任何具体数字 —— 换个模板自动跟着变。
    """
    # ★ 只统计**位图**：media 为 None 的是形状/文本框那类 drawing（宽 128.7 等），
    #   它们不是内容图，混进来会把中位数算歪。
    widths = [e["w"] for e in _drawing_entries(doc)
              if not e["decor"] and e.get("picture") and e["w"] > 0]
    if widths:
        return statistics.median(widths)

    sec = doc.sections[0]
    content_w = sec.page_width.pt - sec.left_margin.pt - sec.right_margin.pt
    if content_w <= 0:
        return None
    return content_w * 0.78


def detect_caption_convention(doc):
    """探测模板里的**真题注样例**，得出题注约定。

    返回 dict：
      {"found": bool,          # 有没有找到合规样例
       "separator": "-"|".",   # 分隔符（点/横杠，**国标并列等价**）
       "grouped": bool,        # 是否分章编号（两段数字）
       "style_el": <w:p 元素> # 样例段（用来克隆格式），无则 None}

    ★ 只认「图 + 编号 + 说明」的真题注；
      模板里的 `截图1` / `... ...` 是**红色占位符坑**，**不算样例**（B11）。
    """
    for p in doc.paragraphs:
        t = p.text.strip()
        if not t or PLACEHOLDER_RE.match(t):
            continue
        m = CAPTION_RE.match(t)
        if m:
            sep = "." if m.group(0).strip()[len("图"):].strip()[0] in ".．" else "-"
            return {"found": True, "separator": sep, "grouped": True,
                    "style_el": p._p, "sample": t}
        m2 = CAPTION_SIMPLE_RE.match(t)
        if m2:
            return {"found": True, "separator": "-", "grouped": False,
                    "style_el": p._p, "sample": t}
    return {"found": False, "separator": "-", "grouped": True,
            "style_el": None, "sample": None}


def build_caption(conv, group, seq, title, base_size_pt=12.0):
    """按探测到的约定生成规范题注文字。

    题注规范（CY/T 171—2019）：「图 + 编号 + 说明」，图下居中、字号小于正文。
    ★ 分隔符点/横杠**国标并列等价** —— 这里跟随模板样例；
      没有样例时用横杠（**不设硬偏好**），全文统一即可。
    """
    if conv.get("grouped", True):
        sep = conv.get("separator", "-")
        num = "图%d%s%d" % (group, sep, seq)
    else:
        num = "图%d" % seq
    return "%s %s" % (num, title)


def set_run_color_black(run):
    """把 run 的颜色去掉（继承默认色=黑）。

    ★ 模板里很多待填内容是**红色**（作者的「待填」标记）；
      填完不转黑，交上去还是一片红。
    """
    rPr = run._r.get_or_add_rPr()
    for c in rPr.findall(qn("w:color")):
        rPr.remove(c)


def clear_first_line_indent(p):
    """去掉段落的首行缩进 + 左对齐（代码段用）。

    ★ 模板的代码占位段带 `firstLineChars=200`（首行缩进 2 字符），
      直接填进去会让 Python 缩进层级错乱、长行被折断。
    """
    pPr = p._p.get_or_add_pPr()
    for ind in pPr.findall(qn("w:ind")):
        pPr.remove(ind)
    ind = OxmlElement("w:ind")
    ind.set(qn("w:firstLineChars"), "0")
    ind.set(qn("w:firstLine"), "0")
    ind.set(qn("w:startChars"), "0")
    ind.set(qn("w:start"), "0")
    pPr.append(ind)
    for jc in pPr.findall(qn("w:jc")):
        pPr.remove(jc)
    jc = OxmlElement("w:jc")
    jc.set(qn("w:val"), "left")
    pPr.append(jc)


CODE_FONTS = ("consolas", "courier new", "courier", "lucida console",
              "source code pro", "menlo", "monaco")


def _is_code_paragraph(p):
    """这段是不是**代码段**。

    两种判据（任一命中即可）：
      · 按**等宽字体**识别（我们插入的代码段都带 Consolas）
      · 按**代码语法特征**识别 —— 模板给的代码框架行（如
        `def check_password_security(password):` / `import jieba`）
        在模板里是普通字体，但它们**是代码**，不该被算成"正文残留"。

    ★ 为什么需要第二种：模板里的代码占位行不是等宽的，
      只按字体判会把它们误报成"模板示例文字残留"。
    """
    for r in p.runs:
        name = (r.font.name or "").lower()
        if name and any(f in name for f in CODE_FONTS):
            return True
    return _looks_like_code_line(p.text or "")


# Python 代码行特征（保守：宁可漏判也不误判）
_CODE_LINE_RE = re.compile(
    r"^\s*(?:"
    r"def\s+\w+|class\s+\w+|import\s+\w|from\s+\w+\s+import|"
    r"for\s+\w+\s+in|while\s|if\s|elif\s|else:|try:|except|finally:|"
    r"return\b|print\(|assert\b|with\s+\w+\s+as\b|lambda\b|yield\b|"
    r"\w+\s*=\s*[\w\"'\[\{]|self\.\w+|\w+\(.*\)\s*$|#\s*\w|\.{3}\s*$"
    r")")


def _looks_like_code_line(t):
    """这行文本像不像代码行。"""
    s = t.strip()
    if not s:
        return False
    if s.startswith(("（", "(", "图", "一、", "二、", "三、", "四、", "五")):
        return False
    return bool(_CODE_LINE_RE.match(s))


def _para_mark_run_props(p):
    """读一个段落**段落标记**（w:pPr/w:rPr）上声明的字体/字号。

    返回 (font_name, size_pt) 或 None（段落标记上什么都没声明）。

    ★ 为什么要它（2026-12 修）：
      模板里「空着但显式声明了 14pt」的单元格（典型如封面表的值格），
      字号写在 run **和**段落标记两处。只从有文字的 run 取值 ⇒ 取不到
      ⇒ 该格被记成「模板侧无声明」⇒ 交付前的格式比对整格跳过 ⇒
      交付物字号漂了也查不出（实测漏报）。
      段落标记上的声明就是「这一格填进去的内容**应该**长什么样」。
    """
    pPr = p._p.find(qn("w:pPr"))
    if pPr is None:
        return None
    rPr = pPr.find(qn("w:rPr"))
    if rPr is None:
        return None
    sz = None
    sz_el = rPr.find(qn("w:sz"))
    if sz_el is not None:
        val = sz_el.get(qn("w:val"))
        if val:
            try:
                sz = int(val) / 2.0          # 半磅 → 磅
            except (TypeError, ValueError):
                sz = None
    fname = None
    rf = rPr.find(qn("w:rFonts"))
    if rf is not None:
        fname = rf.get(qn("w:ascii")) or rf.get(qn("w:eastAsia"))
    if sz is None and fname is None:
        return None
    return (fname, sz)


def _style_chain_props(p):
    """沿段落样式链（style → base_style → …）取第一个声明的字体/字号。"""
    name, sz = None, None
    try:
        st = p.style
    except Exception:
        return (None, None)
    while st is not None:
        try:
            if name is None and st.font.name:
                name = st.font.name
            if sz is None and st.font.size:
                sz = st.font.size.pt
        except Exception:
            pass
        st = st.base_style
    return (name, sz)


def _doc_defaults_props(doc):
    """styles.xml 的 docDefaults（默认字号/字体）。"""
    try:
        styles_el = doc.styles.element
    except Exception:
        return (None, None)
    dd = styles_el.find(qn("w:docDefaults"))
    if dd is None:
        return (None, None)
    rd = dd.find(qn("w:rPrDefault"))
    if rd is None:
        return (None, None)
    rp = rd.find(qn("w:rPr"))
    if rp is None:
        return (None, None)
    sz = None
    s = rp.find(qn("w:sz"))
    if s is not None and s.get(qn("w:val")):
        try:
            sz = int(s.get(qn("w:val"))) / 2.0
        except (TypeError, ValueError):
            sz = None
    name = None
    rf = rp.find(qn("w:rFonts"))
    if rf is not None:
        name = rf.get(qn("w:ascii")) or rf.get(qn("w:eastAsia"))
    return (name, sz)


def _explicit_cell_props(p):
    """这一格**显式声明**的字体/字号（只看本段落自己的声明，不看继承）。

    返回 (font_name, size_pt) 或 None（本段落一个字都没显式声明）。

    ★ 与「有效值」的区别（2026-12 修）：
      显式声明 = 写在 run / 段落标记上的 w:sz / w:rFonts
      有效值   = 显式声明优先，否则继承样式链 / docDefaults
      ⇒ 模板侧**完全没显式声明**的格，只能拿有效值去比 —— 那等于把
        「继承来的默认值」当成模板的要求，会对**没声明的格**误报。
    """
    name = None
    sz = None
    # ① 有文字的 run 上的声明（最贴近「这一格长什么样」）
    for r in p.runs:
        if r.text.strip():
            try:
                name = r.font.name
                sz = r.font.size.pt if r.font.size else None
            except Exception:
                pass
            break
    # ② 空段：空 run 上、段落标记上的声明
    if sz is None or name is None:
        for r in p.runs:
            if r.text.strip():
                break
            try:
                if name is None and r.font.name:
                    name = r.font.name
                if sz is None and r.font.size:
                    sz = r.font.size.pt
            except Exception:
                pass
    if sz is None or name is None:
        mark = _para_mark_run_props(p)
        if mark:
            if name is None:
                name = mark[0]
            if sz is None:
                sz = mark[1]
    if sz is None and name is None:
        return None
    return (name, sz)


def _effective_cell_props(doc, p):
    """这一格**实际渲染出来**的字体/字号。

    顺序：
      ① 有文字的 run 上显式声明的值
      ② 空段：空 run 或**段落标记**上显式声明的值
         （模板「留空但声明了 14pt」就是靠这里采到的）
      ③ 段落样式链继承
      ④ docDefaults

    ★ 比「声明值」而不是「有效值」会误判：交付物把值格填了字、
      run 上没写字号 ⇒ 它继承 Normal 的 10.5pt，而模板声明的是 14pt
      ⇒ 两者**渲染结果**不同 ⇒ 必须报出来。
      反过来，若交付物没写字号但继承下来恰好等于模板声明值 ⇒ 渲染一致 ⇒ 不该报。

    返回 (font_name, size_pt)，两者都取不到时返回 None。
    """
    name, sz = None, None
    text_run = None
    empty_run = None
    for r in p.runs:
        if r.text.strip():
            text_run = r
            break
        if empty_run is None:
            empty_run = r
    src = text_run if text_run is not None else empty_run
    if src is not None:
        try:
            name = src.font.name
            sz = src.font.size.pt if src.font.size else None
        except Exception:
            pass
    if sz is None and text_run is None:
        # 空段：段落标记上的声明 = 这一格「填进去时应有的格式」
        mark = _para_mark_run_props(p)
        if mark:
            if name is None:
                name = mark[0]
            if sz is None:
                sz = mark[1]
    if sz is None or name is None:
        cn, cs = _style_chain_props(p)
        if name is None:
            name = cn
        if sz is None:
            sz = cs
    if sz is None or name is None:
        dn, ds = _doc_defaults_props(doc)
        if name is None:
            name = dn
        if sz is None:
            sz = ds
    if sz is None and name is None:
        return None
    return (name, sz)


def _row_format_signature(doc):
    """把文档里所有表格单元格的**格式特征**取成一个可比较的签名。

    返回 {"space_after_sum": float, "line_spacing": [...], "fonts": [...]}

    ★ 用途：交付前校验「格式未被破坏」——
      填表改字若丢了段落级设置（SpaceAfter/行距），
      模板的封面表会被撑高、封面被拆成两页（B12）。
      这个签名让这类破坏**可被机器发现**，不靠肉眼。
    """
    space_after_sum = 0.0
    line_spacing = []
    fonts = []
    for t in doc.tables:
        for row in t.rows:
            seen, cells = set(), []
            for c in row.cells:
                if id(c._tc) in seen:
                    continue
                seen.add(id(c._tc))
                cells.append(c)
            for c in cells:
                for p in c.paragraphs:
                    pf = p.paragraph_format
                    sa = pf.space_after
                    space_after_sum += sa.pt if sa is not None else 0.0
                    ls = pf.line_spacing
                    rule = pf.line_spacing_rule
                    line_spacing.append((str(rule),
                                         round(ls, 2) if isinstance(ls, float) else ls))
                    # ★ 字体/字号采两套值：
                    #   explicit = 这一格**自己**声明了什么（run / 段落标记上的 w:sz/w:rFonts）
                    #             ⇒ 决定「比不比」：模板侧没声明 ⇒ 不拿来卡交付物
                    #   effective = 这一格**实际渲染**成什么样（声明优先，否则继承样式链/docDefaults）
                    #             ⇒ 决定「拿什么比」
                    #
                    # ★ 为什么空段也要采（2026-12 修）：
                    #   模板封面表的值格是**空 run，但显式声明了 14pt**
                    #   （w:sz w:val="28"，写在 run 与段落标记两处）。
                    #   旧实现只从有文字的 run 取值 ⇒ 这些格一律记成 None
                    #   ⇒ 交付前「格式未被破坏」检查把它们整格跳过
                    #   ⇒ 把交付物的值格字号漂成 20pt，门禁仍报「与模板一致」（实测漏报）。
                    #   「模板留空 = 交付物随便填」是错的：
                    #   模板留空时**声明过的字号就是填入内容应有的字号**。
                    expl = _explicit_cell_props(p)
                    eff = _effective_cell_props(doc, p)
                    if expl is None and eff is None:
                        fonts.append(None)
                    else:
                        fonts.append({
                            "explicit": expl,       # (name, sz) 或 None —— 模板侧自己的声明
                            "effective": eff,       # (name, sz) 或 None —— 实际渲染值
                        })
    return {"space_after_sum": round(space_after_sum, 2),
            "line_spacing": line_spacing, "fonts": fonts}


def is_placeholder_text(text):
    """这段是不是「待填的坑」（截图N / ... ... / 空标题）？"""
    t = (text or "").strip()
    if not t:
        return True
    return bool(PLACEHOLDER_RE.match(t))


# ===========================================================================
# ★ 正文替换（代码块 / 截图位）
#
# ★★ 边界安全是这里的第一要务（B14）：
#   模板里「封面 → 正文」之间夹着封面表和它的空段。
#   如果收集"待替换占位段"时越过了封面表边界，就会把**封面的空段一起删掉**
#   —— 实测：模板封面表在 body[15]，填完变成 body[10]，
#   5 个空段被当占位删了，封面结构被破坏。
#   ⇒ 收集 victims 时**必须**先算出封面块边界，越界就停。
# ===========================================================================

# 章节小标题（结构骨架，**保留**，但其下的内容要换）
SECTION_LABEL_RE = re.compile(
    r"^\s*[（(]\s*[0-9一二三四五六七八九十]+\s*[)）]")


def _cover_boundaries(doc):
    """算出每个封面块在 body 里的**元素下标区间**（用于保护封面不被误删）。"""
    bounds = []
    for b in find_cover_blocks(doc):
        bounds.append((b["table_para"], b["date_para"]))
    return bounds


def _protected_ranges(doc):
    """受保护的段落下标集合（封面块内的段落绝不能被当成占位删掉）。"""
    prot = set()
    for b in find_cover_blocks(doc):
        # 封面表之前到日期段之后，都算封面的一部分
        start = b["before_para"] if b["before_para"] >= 0 else b["table_para"]
        for i in range(start, b["date_para"] + 1):
            prot.add(i)
    return prot


def collect_code_blocks(doc, code_label="（1）源代码",
                        stop_labels=("（2）程序运行结果实验截图",
                                     "程序运行结果实验截图"),
                        limit=None):
    """找出所有「代码块」：标题段 + 其后的占位段区间。

    返回 [{"head_idx": 标题段下标, "victims": [占位段下标...]}]

    ★ **边界安全**：
      - 只在**下一个同类标题之前**收集占位段；
      - **绝不越过封面块**（封面里的空段不是代码占位）；
      - 只收**看起来是占位**的段（`... ...` / `截图N` / 空段），
        遇到有实质文字的段落就停（那是内容，不是占位）。

    ★ limit：模板里同一标签会出现**多次**（每个实验都有「（1）源代码」，
      有的实验还出现两次），只取**前 limit 个** —— 后面的属于别的实验。
    """
    paras = doc.paragraphs
    prot = _protected_ranges(doc)
    heads = []
    for i, p in enumerate(paras):
        if p.text.strip() == code_label:
            heads.append(i)
            if limit and len(heads) >= limit:
                break

    out = []
    for hi in heads:
        victims = []
        for j in range(hi + 1, len(paras)):
            if j in prot:            # ★ 撞到封面 ⇒ 停，绝不越界
                break
            t = paras[j].text.strip()
            if t.startswith(stop_labels):
                break
            if t == code_label:      # 下一个代码块标题 ⇒ 停
                break
            if SECTION_LABEL_RE.match(t):
                break                # 章节小标题 ⇒ 停
            if t and not _looks_like_code_line(t) and not is_placeholder_text(t):
                break                # 有实质文字 ⇒ 那不是占位，停
            victims.append(j)
        out.append({"head_idx": hi, "victims": victims})
    return out


def fill_code_blocks(doc, code_files, code_model_el, code_label="（1）源代码"):
    """把第 N 个「（1）源代码」块的内容替换成对应源文件的代码。

    code_files: [文件名, ...]（按文档顺序）
    返回实际替换的块数。

    ★ 每个代码块用**自己的**代码格式基准（从该块的占位段克隆），
      不共用 —— 各模板的代码段格式可能不同。
    """
    blocks = collect_code_blocks(doc, code_label, limit=len(code_files))
    if len(code_files) > len(blocks):
        raise ValueError("代码块数(%d) < 代码文件数(%d)"
                         % (len(blocks), len(code_files)))
    done = 0
    for blk, fname in zip(blocks, code_files):
        victims = blk["victims"]
        if not victims:
            continue
        # 格式基准：第一个占位段（它就是模板给的代码格式）
        model = paras_el(doc, victims[0])
        with open(fname, encoding="utf-8") as f:
            lines = [ln.rstrip("\n").rstrip("\r") for ln in f]
        els = []
        for ln in lines:
            el = clone_para_el(model, ln)
            _apply_code_style(el)
            els.append(el)
        head_el = paras_el(doc, blk["head_idx"])
        cur = head_el
        for el in els:
            cur.addnext(el)
            cur = el
        for j in victims:
            e = paras_el(doc, j)
            if e is not None and e.getparent() is not None:
                e.getparent().remove(e)
        done += 1
    return done


def paras_el(doc, idx):
    """第 idx 个段落的 w:p 元素（越界返回 None）。"""
    ps = doc.paragraphs
    if idx < 0 or idx >= len(ps):
        return None
    return ps[idx]._p


def clone_para_el(model_el, text):
    """克隆一个段落元素并替换文字（**保留 pPr/rPr**）。"""
    el = copy.deepcopy(model_el)
    runs = el.findall(qn("w:r"))
    if not runs:
        r = OxmlElement("w:r")
        el.append(r)
        runs = [r]
    for extra in runs[1:]:
        el.remove(extra)
    r = runs[0]
    for t in r.findall(qn("w:t")):
        r.remove(t)
    for br in r.findall(qn("w:br")):
        r.remove(br)
    for dr in r.findall(qn("w:drawing")):
        r.remove(dr)
    t = OxmlElement("w:t")
    t.set(qn("xml:space"), "preserve")
    t.text = text
    r.append(t)
    return el


def _apply_code_style(el):
    """代码段：等宽字体 + 去首行缩进 + 左对齐（模板的代码占位段带 2 字符首行缩进，
    不去掉会让 Python 缩进层级错乱、长行被折断）。"""
    r = el.find(qn("w:r"))
    if r is not None:
        rPr = r.find(qn("w:rPr"))
        if rPr is None:
            rPr = OxmlElement("w:rPr")
            r.insert(0, rPr)
        for old in rPr.findall(qn("w:rFonts")):
            rPr.remove(old)
        rf = OxmlElement("w:rFonts")
        rf.set(qn("w:ascii"), CODE_FONTS[0])
        rf.set(qn("w:hAnsi"), CODE_FONTS[0])
        rf.set(qn("w:eastAsia"), "宋体")
        rf.set(qn("w:cs"), CODE_FONTS[0])
        rPr.insert(0, rf)
    pPr = el.find(qn("w:pPr"))
    if pPr is None:
        pPr = OxmlElement("w:pPr")
        el.insert(0, pPr)
    for old in pPr.findall(qn("w:ind")):
        pPr.remove(old)
    ind = OxmlElement("w:ind")
    ind.set(qn("w:firstLineChars"), "0")
    ind.set(qn("w:firstLine"), "0")
    ind.set(qn("w:startChars"), "0")
    ind.set(qn("w:start"), "0")
    pPr.append(ind)
    for old in pPr.findall(qn("w:jc")):
        pPr.remove(old)
    jc = OxmlElement("w:jc")
    jc.set(qn("w:val"), "left")
    pPr.append(jc)


# ===========================================================================
# 封面几何 / 封面块识别
#
# ★ 封面个数**由文档决定**，不写死 —— 模板里有几个实验就自动有几个封面。
#   （用户：「本来就已经能做到的东西，你非要再写一句话，还写死四个实验这个数量」）
# ★ 封面独占整页**不需要专门规则**：模板里每个封面本来就是独立一页，
#   分页机制各模板不同（实测：节分隔 / 空段落撑高 / 分页符，都可能），
#   填表时还原原格式即可自动保持。
# ===========================================================================

# 封面块的三要素：封面表 → 「学院/院系」段 → 日期段
# ★ **不写死任何一所学校的名字** —— 学院段按**机构名通用后缀**识别
#   （学院 / 大学 / 学校 / 院系 / 校区 …），并在档案里填了「学院」时优先用档案值。
_COLLEGE_SUFFIXES = ("学院", "大学", "学校", "院系", "校区", "分校", "系部")
_DATE_RE = re.compile(r"^\s*(19|20)\d{2}\s*年\s*\d{1,2}\s*月\s*\d{1,2}\s*日\s*$")


def _looks_like_institution(txt):
    """这一段像不像「学院/学校/院系」名。"""
    t = (txt or "").strip()
    if not t or len(t) > 40:
        return False
    return any(s in t for s in _COLLEGE_SUFFIXES)


def find_cover_blocks(doc, profile=None):
    """自动切分出文档里的所有**封面块**（个数由文档决定，不写死）。

    识别依据（**按内容特征，不按行数** —— 各模板的封面表行数不同：
    Python 模板 6 行（多一行「实验项目」），Linux 模板 5 行）：
      · 一张**首行左格是「课程名称」**的表
      · 其后紧跟**学院/院系**段
      · 再往后是日期段

    返回 [{"table_idx": int, "table_para": int, "college_para": int,
            "date_para": int, "before_para": int}]，按文档顺序。
    """
    prof = profile if profile is not None else load_profile()
    college_key = (prof or {}).get("学院") or ""
    paras = doc.paragraphs
    # 找出所有"封面表"：首行左格是「课程名称」（行数不限）
    cover_tables = []
    for ti, t in enumerate(doc.tables):
        if not t.rows:
            continue
        try:
            head = t.cell(0, 0).text.strip().replace(" ", "").replace("　", "")
        except Exception:
            continue
        if head.startswith("课程名称"):
            cover_tables.append(ti)

    blocks = []
    for ti in cover_tables:
        t = doc.tables[ti]
        # 封面表所在段落的下标
        tbl_para = _body_index_of_table(doc, ti)
        if tbl_para < 0:
            continue
        college_para = -1
        date_para = -1
        for i in range(tbl_para + 1, min(tbl_para + 40, len(paras))):
            txt = paras[i].text.strip()
            if college_para < 0 and (college_key and college_key in txt
                                     or _looks_like_institution(txt)):
                college_para = i
                continue
            if college_para >= 0 and date_para < 0 and _DATE_RE.match(txt):
                date_para = i
                break
        if college_para < 0:
            continue
        # ★ 日期段是**可选的** —— 有的模板封面没有日期（实测 Linux 模板就没有），
        #   这时封面块到「学院」段为止。
        if date_para < 0:
            # ★★ 但**空着的日期槽**要算进去（2026-12 修）：
            #   模板的封面在「学院」下面**预留了一行空的日期位**。
            #   原来只按日期**文本**找日期段 ⇒ 空槽被漏掉：
            #     · 模板侧封面高度被低估一行的量
            #     · 学生把日期填进去后，成品高度多出这一行
            #   ⇒ 相对比较必然超容差 ⇒ 门禁误报「封面会溢出」。
            #
            # ★★ 2026-12 再修：**日期槽 = 承载 sectPr 的段之前的那一段空段**。
            #   模板的封面尾部是「预留日期行 → 空段（承载 sectPr）」两段。
            #   把日期填进**承载 sectPr 的那段**会同时撑高分节符载体
            #   ⇒ 封面被劈成两页、分节符跟着跳页 ⇒ 实验一被挤到第 3 页
            #   （实测：封面日期独占第 2 页）。⇒ 日期槽必须取载体**之前**那段。
            sec_end = -1
            for i in range(college_para + 1, len(paras)):
                pPr = paras[i]._p.find(qn("w:pPr"))
                if pPr is not None and pPr.find(qn("w:sectPr")) is not None:
                    sec_end = i
                    break
            if sec_end > college_para:
                gap = list(range(college_para + 1, sec_end + 1))
                if all(not paras[i].text.strip()
                       and not paras[i]._p.findall(".//" + qn("w:drawing"))
                       for i in gap):
                    # 载体之前那段（若存在）才是日期槽；没有预留行才退到载体
                    slot = sec_end - 1
                    if slot > college_para and not paras[slot].text.strip() \
                            and not paras[slot]._p.findall(".//" + qn("w:drawing")):
                        date_para = slot
                    else:
                        date_para = sec_end
            if date_para < 0:
                date_para = college_para
        # 封面表之前的最后一个非空段落（"实 验 报 告"标题）
        before_para = -1
        for i in range(tbl_para - 1, -1, -1):
            if paras[i].text.strip():
                before_para = i
                break
        # ★ 结构指纹：封面表**前后**的空段数。
        #   用来发现「封面空段被当占位删掉」这类结构破坏（B14）——
        #   只比几何高度看不出来（空段被删会让封面变矮，反而不溢出）。
        gaps_before = 0
        for i in range(before_para + 1, tbl_para):
            if not paras[i].text.strip() and not paras[i]._p.findall(
                    ".//" + qn("w:drawing")):
                gaps_before += 1
        gaps_after = 0
        for i in range(tbl_para + 1, college_para):
            if not paras[i].text.strip():
                gaps_after += 1
        blocks.append({"table_idx": ti, "table_para": tbl_para,
                       "college_para": college_para, "date_para": date_para,
                       "before_para": before_para,
                       "gaps_before": gaps_before, "gaps_after": gaps_after})
    return blocks


def _body_index_of_table(doc, ti):
    """第 ti 张表在 doc.paragraphs 序列里对应的段落下标（用 body 顺序对齐）。"""
    body = doc.element.body
    tbl_no = -1
    for child in body.iterchildren():
        if child.tag.split("}")[-1] == "tbl":
            tbl_no += 1
            if tbl_no == ti:
                # 表格前一个 w:p 就是它的宿主段落下标
                prev = child.getprevious()
                if prev is None:
                    return -1
                # 在 doc.paragraphs 里找这个元素的下标
                for i, p in enumerate(doc.paragraphs):
                    if p._p is prev:
                        return i
                return -1
    return -1


def cover_geometry(doc, baseline_doc=None):
    """估算每个封面的**总高**，判断封面会不会溢出。

    返回 {"content_height": 版心高pt, "covers": [{"index":…, "height":…,
            "fits": bool}], "all_fit": bool}

    ★ **相对判断优先于绝对阈值**：
      纯几何估算（字号×行距）**系统性低估**真实高度（实测模板封面真实占用
      ~645pt，几何只估出 469pt）—— 所以绝对阈值不可靠。
      ⇒ 有 baseline 时用**相对法**：与模板的封面几何对比，
        变高超过容差 ⇒ 溢出。
      ⇒ 没有 baseline 时用**绝对法**（按估算值 × 校准系数），只作粗判。

    实测校准（Word COM 只读复核）：
        模板     → 不溢出 ✅
        被破坏的 → 溢出 ❌（SpaceAfter 被撑大 48pt + 行距变化 ≈ 100pt）
    """
    sec = doc.sections[0]
    content_h = sec.page_height.pt - sec.top_margin.pt - sec.bottom_margin.pt
    paras = doc.paragraphs
    blocks = find_cover_blocks(doc)

    def measure(bl):
        out = []
        for b in bl:
            start = b["before_para"] if b["before_para"] >= 0 else b["table_para"]
            h = 0.0
            for i in range(start, b["table_para"]):
                h += _para_height(paras[i])
            h += _table_height(doc.tables[b["table_idx"]])
            for i in range(b["table_para"] + 1, b["date_para"] + 1):
                h += _para_height(paras[i])
            out.append(h)
        return out

    heights = measure(blocks)

    # 相对法：与模板比
    base_heights = None
    if baseline_doc is not None:
        b_blocks = find_cover_blocks(baseline_doc)
        if b_blocks:
            bparas = baseline_doc.paragraphs
            base_heights = []
            for b in b_blocks:
                start = (b["before_para"] if b["before_para"] >= 0
                         else b["table_para"])
                h = 0.0
                for i in range(start, b["table_para"]):
                    h += _para_height(bparas[i])
                h += _table_height(baseline_doc.tables[b["table_idx"]])
                for i in range(b["table_para"] + 1, b["date_para"] + 1):
                    h += _para_height(bparas[i])
                base_heights.append(h)

    covers = []
    for bi, b in enumerate(blocks, 1):
        h = heights[bi - 1]
        if base_heights and bi <= len(base_heights):
            # 相对：比模板高过容差（模板本身离版心还有余量）
            tol = 12.0
            fits = (h - base_heights[bi - 1]) <= tol
        else:
            # 绝对：估算值 × 校准系数（真实高度 ≈ 估算 × 1.38），
            #       再与版心比
            fits = (h * 1.38) <= content_h
        covers.append({"index": bi, "height": round(h, 1),
                       "base": round(base_heights[bi - 1], 1)
                       if base_heights and bi <= len(base_heights) else None,
                       "fits": fits})
    return {"content_height": round(content_h, 1), "covers": covers,
            "all_fit": all(c["fits"] for c in covers) if covers else True,
            "relative": bool(base_heights)}


def _para_font_size_pt(p):
    """段落**实际**字号（pt）—— 按 Word 的取值顺序取第一个有声明的：

      ① 第一个**显式**声明字号的 run
      ② **段落标记** `w:pPr/w:rPr/w:sz`（★ 空段的高度就是它决定的）
      ③ 段落样式的字号
      ④ 10.5（Normal 默认）

    ★ 2026-12 修：原来只读 `p.runs[0].font.size`，**空段没有 run** ⇒ 回退 10.5pt。
      实测后果：模板封面预留的日期槽标记声明 22pt，估算却按 10.5pt 算成 12.6pt；
      学生把日期填进去后有 run 了，估算变 26.4pt ⇒ 同一行**相对差 13.8pt**
      ⇒ 门禁「封面未跨页」误报溢出（而 Word 只读实测封面完全没变高）。
    """
    for r in p.runs:
        try:
            if r.font.size is not None:
                return r.font.size.pt
        except Exception:
            pass
    pPr = p._p.find(qn("w:pPr"))
    if pPr is not None:
        rPr = pPr.find(qn("w:rPr"))
        if rPr is not None:
            sz = rPr.find(qn("w:sz"))
            if sz is not None and sz.get(qn("w:val")):
                try:
                    return int(sz.get(qn("w:val"))) / 2.0
                except (TypeError, ValueError):
                    pass
    try:
        if p.style is not None and p.style.font.size is not None:
            return p.style.font.size.pt
    except Exception:
        pass
    return 10.5


def _para_height(p):
    """估算段落高度（pt）：字号 × 行数 + 段前 + 段后。

    ★ 含图片的段落按**图片实际高度**算（校徽那类横幅图有 60pt+，
      按空段算会低估几十 pt）。
    """
    # 图片高度（取该段里最大的那一张）
    img_h = 0.0
    for dr in p._p.findall(".//" + qn("w:drawing")):
        ext = dr.find(".//" + qn("wp:extent"))
        if ext is not None:
            try:
                img_h = max(img_h, int(ext.get("cy") or 0) / 12700.0)
            except (TypeError, ValueError):
                pass
    sz = _para_font_size_pt(p)
    pf = p.paragraph_format
    before = pf.space_before.pt if pf.space_before is not None else 0.0
    after = pf.space_after.pt if pf.space_after is not None else 0.0
    ls = pf.line_spacing
    if isinstance(ls, float) and ls > 0:
        line_h = sz * ls
    elif ls is not None:
        # ★ Length（EXACTLY / AT_LEAST 规则下 python-docx 返回 Length，不是 float）
        #   实测：正文里 12 个段落的 line_spacing 是 Length(381000 EMU = 30pt)，
        #   直接当 pt 用 ⇒ 段落高度算成 381000pt ⇒ 封面高度估算彻底失真。
        #   ⇒ 取 .pt（Length 自带换算）。
        line_h = ls.pt
    else:
        line_h = sz * 1.2
    return max(line_h, img_h) + before + after


def _table_height(t):
    """估算表格高度（pt）：每行取 max(声明行高, 内容行高估算)。"""
    h = 0.0
    for row in t.rows:
        trPr = row._tr.find(qn("w:trPr"))
        declared = None
        if trPr is not None:
            th = trPr.find(qn("w:trHeight"))
            if th is not None:
                try:
                    declared = int(th.get(qn("w:val"))) / 20.0
                except (TypeError, ValueError):
                    declared = None
        content = 0.0
        for cell in row.cells:
            for p in cell.paragraphs:
                content = max(content, _para_height(p))
        h += max(declared or 0.0, content)
    return h


# ===========================================================================
# 材料里的格式要求抽取
#
# ★ 格式来源优先级：**材料有要求按材料，没要求按模板**。
#   本函数只负责「找出材料里写了哪些格式要求」，
#   抽到的条目**原样保留**，别自作主张翻译成数字。
# ===========================================================================

# 格式相关关键词（命中即认为这行可能含格式要求）
_FORMAT_KEYWORDS = (
    "字体", "字号", "磅", "行距", "倍行", "段前", "段后", "页边距",
    "宋体", "黑体", "楷体", "仿宋", "微软雅黑", "Times New Roman",
    "Arial", "Calibri", "小四", "四号", "五号", "小五", "三号",
    "页眉", "页脚", "封面", "标题样式", "编号", "图表编号", "题注",
    "统一", "格式要求", "排版", "打印", "提交",
)


def survey_format_requirements(materials):
    """从材料里抽取**格式要求**条目。

    materials: {"slides": [pptx 路径], "steps": [docx 路径], ...}
    返回 [{"source": 文件名, "text": 原文, "kinds": [命中的格式关键词]}]

    ★ 抽不到就返回空列表 ⇒ 走「按模板来」那一支（不是错误）。
    ★ 抽到的**原样记账**，不要自作主张把「小四」翻译成 12pt。
    """
    out = []
    for kind in ("slides", "steps", "other"):
        for path in (materials or {}).get(kind, []) or []:
            try:
                texts = _extract_texts(path)
            except Exception:
                continue
            for line in texts:
                s = line.strip()
                if not s or len(s) > 120:
                    continue
                hits = [k for k in _FORMAT_KEYWORDS if k in s]
                if hits:
                    out.append({"source": os.path.basename(path), "text": s,
                                "kinds": hits})
    return out


def _extract_texts(path):
    """把 pptx/docx/txt 的纯文本抽出来（尽量少依赖，失败就跳过）。"""
    low = str(path).lower()
    if low.endswith(".pptx"):
        from pptx import Presentation
        p = Presentation(path)
        lines = []
        for s in p.slides:
            for sh in s.shapes:
                if sh.has_text_frame:
                    for para in sh.text_frame.paragraphs:
                        t = "".join(r.text for r in para.runs)
                        if t.strip():
                            lines.append(t)
        return lines
    if low.endswith(".docx"):
        import docx as _docx
        d = _docx.Document(path)
        return [p.text for p in d.paragraphs if p.text.strip()]
    if low.endswith((".txt", ".md")):
        with open(path, encoding="utf-8", errors="ignore") as f:
            return f.read().splitlines()
    return []


if __name__ == "__main__":
    if len(sys.argv) > 1 and sys.argv[1] == "survey":
        sv = survey_workspace(sys.argv[2] if len(sys.argv) > 2 else None)
        print("root     :", sv.root)
        print("template :", sv.template)
        for c in sv.candidates:
            print("  %6d  %s" % (c["score"], c["path"]))
            for r in c["reasons"]:
                print("         -", r)
        for k, v in sv.materials.items():
            if v:
                print("%-8s:" % k, v)
    elif len(sys.argv) > 1 and sys.argv[1] == "name":
        for n in sys.argv[2:]:
            print(resolve_deliver_name(n, ext=".docx"))
    else:
        print(__doc__)
