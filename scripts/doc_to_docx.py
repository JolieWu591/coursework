# -*- coding: utf-8 -*-
"""doc_to_docx —— 第 0 步：模板定稿交付（转换 / 改名 / 保真度闸门）。

为什么需要：实验报告模板是老式 Word 97-2003 `.doc`，用户以前要手动新建 docx 再全文复制粘贴，
「有时候会忘记」。这一步由 agent 自动做。

    python doc_to_docx.py <src.doc|.docx> --out-dir <目录>

★ **格式分流由脚本自己做**（不靠 agent 临场判断）：
| 源 | 行为 | 保真度报告 |
|---|---|---|
| `.doc`  | LibreOffice 转换（独立 profile）→ 按占位词改名 | **跨格式比对**（Word COM 只读 vs python-docx） |
| `.docx` | **跳过转换**，直接按占位词改名 | **同格式比对**（同一份文件改名，结构应全等） |

为什么不用 Word COM 转换：本机 `Document.SaveAs()` / `SaveAs2()` **无限挂死**（已复现 3 次）。
LibreOffice headless 是唯一可用路径，**必须带独立 profile**，否则静默无产出、退出码 -1。

★ **转档后按原件还原几何**（2026-12 修）：
  LibreOffice 转档会改坏封面节的格式（空段字号被撑大、表 tblPr 被钉死、
  紧邻分节符载体的空段被吃掉）⇒ 只比**数量**的保真闸门抓不到，漂移一路溜到交付物。
  所以 `.doc` 路线在转档后**以原件为唯一真值还原**（`docx_fill.restore_converted_geometry`），
  并新增**几何闸门**（Word 只读，`docx_fill.geometry_report`）：逐节段数 / 空段字号 /
  表列宽与各行 y / 节首末段页码 / 总页数 —— 漂移即 FAIL。
  `--no-restore` 可关掉还原；`--restore-scope all` 让非封面节也补回被吃掉的空段。

产出：改名后的 `.docx` + 一份保真度比对报告。**源文件不动**。
"""
import argparse
import glob
import json
import os
import shutil
import subprocess
import sys
import tempfile

# ★ 不写 .pyc —— 否则 import docx_fill 会在 skill 目录里生成 __pycache__，
#   而面板的文件清单走磁盘，会把 .pyc 也算进「几个文件」。
sys.dont_write_bytecode = True

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from docx_fill import (docx_stats, resolve_deliver_name, word_doc_stats,  # noqa: E402
                       restore_converted_geometry, geometry_report)

# ★ 交付名里可能残留的占位词（2026-12 补）
#   「课程名称」**不在** PLACEHOLDER_KEYS 里（课程名不进档案，每次作业不同），
#   但模板文件名里往往就写着它（实测本机模板名形如 `学号-姓名-课程名称.doc`）
#   ⇒ 自动改名后仍留着「课程名称」四个字，而脚本**一声不吭**
#      ⇒ 交付物名会把「课程名称」原样带上去，被当成最终名交出去。
#   ⇒ 改名之后必须**回头检查一次**：文件名里还有占位词就明确报出来。
RESIDUAL_PLACEHOLDERS = ("学号", "姓名", "班级", "专业", "课程名称")

LO_CANDIDATES = [
    r"C:\Program Files\LibreOffice\program\soffice.exe",
    r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
    "soffice", "libreoffice",
]

# 保真度容差：0 = 必须完全一致
TOLERANCE = {
    "tables": 0,
    "inline_shapes": 0,
    "floating_shapes": 0,
    "sections": 0,
    "body_nonempty_paras": 2,
    "table_nonspace_chars": 2,
    "total_nonspace_chars": 5,
}

LABEL = {
    "tables": "表格数",
    "inline_shapes": "内嵌图数",
    "floating_shapes": "浮动形状/文本框数",
    "sections": "分节符数",
    "page_breaks": "分页符数",
    "body_nonempty_paras": "表格外非空段落数",
    "table_nonspace_chars": "表格单元格字符数",
    "total_nonspace_chars": "全文有效字符数",
}


def find_soffice():
    for c in LO_CANDIDATES:
        if os.path.isabs(c):
            if os.path.exists(c):
                return c
        else:
            p = shutil.which(c)
            if p:
                return p
    return None


def convert(src, out_dir):
    """LibreOffice headless 转换（独立 profile）。返回转换出的 docx 路径。"""
    soffice = find_soffice()
    if not soffice:
        raise RuntimeError("找不到 LibreOffice（soffice.exe），无法转换 .doc")
    tmp = tempfile.mkdtemp(prefix="doc2docx_")
    profile = os.path.join(tmp, "profile").replace("\\", "/")
    cmd = [soffice, "--headless", "--norestore",
           "-env:UserInstallation=file:///" + profile,
           "--convert-to", "docx", "--outdir", out_dir, src]
    r = subprocess.run(cmd, capture_output=True, timeout=300)
    produced = os.path.join(out_dir, os.path.splitext(os.path.basename(src))[0] + ".docx")
    if not os.path.exists(produced):
        raise RuntimeError("转换失败（rc=%s）：%s" % (
            r.returncode, (r.stderr or b"").decode("utf-8", "ignore")[:300]))
    return produced


def compare(src_doc, dst_docx):
    """保真度比对：源 .doc（Word 只读） vs 目标 .docx（python-docx）。"""
    a = word_doc_stats(src_doc)
    b = docx_stats(dst_docx)
    rows = []
    if a is None:
        return [{"metric": "（整体）", "source": "?", "target": "?", "ok": None,
                 "note": "Word COM 不可用，无法比对源 .doc；只列出了目标 .docx 的统计"}], b
    pairs = [
        ("tables", a.get("tables"), b.get("tables")),
        ("inline_shapes", a.get("inlineShapes"), b.get("inline_shapes")),
        ("floating_shapes", a.get("shapes"), b.get("floating_shapes")),
        ("sections", a.get("sections"), b.get("sections")),
        ("body_nonempty_paras", a.get("body_nonempty_paras"), b.get("body_nonempty_paras")),
        ("table_nonspace_chars", a.get("table_nonspace_chars"), b.get("table_nonspace_chars")),
        ("total_nonspace_chars", a.get("total_nonspace_chars"), b.get("total_nonspace_chars")),
    ]
    for key, sv, tv in pairs:
        tol = TOLERANCE.get(key, 0)
        ok = (sv is not None and tv is not None and abs(int(sv) - int(tv)) <= tol)
        rows.append({"metric": LABEL.get(key, key), "source": sv, "target": tv,
                     "ok": ok, "note": "" if ok else "超出容差 ±%d" % tol})
    return rows, b


def compare_same_format(src_docx, dst_docx):
    """同格式比对：源 .docx vs 改名后的同一份文件（应当**逐项全等**）。"""
    a = docx_stats(src_docx)
    b = docx_stats(dst_docx)
    pairs = [
        ("tables", a.get("tables"), b.get("tables")),
        ("inline_shapes", a.get("inline_shapes"), b.get("inline_shapes")),
        ("floating_shapes", a.get("floating_shapes"), b.get("floating_shapes")),
        ("sections", a.get("sections"), b.get("sections")),
        ("page_breaks", a.get("page_breaks"), b.get("page_breaks")),
        ("body_nonempty_paras", a.get("body_nonempty_paras"), b.get("body_nonempty_paras")),
        ("table_nonspace_chars", a.get("table_nonspace_chars"), b.get("table_nonspace_chars")),
        ("total_nonspace_chars", a.get("total_nonspace_chars"), b.get("total_nonspace_chars")),
    ]
    rows = []
    for key, sv, tv in pairs:
        ok = (sv is not None and tv is not None and int(sv) == int(tv))
        rows.append({"metric": LABEL.get(key, key), "source": sv, "target": tv,
                     "ok": ok, "note": "" if ok else "改名后结构变了"})
    return rows, b


def main():
    ap = argparse.ArgumentParser(description=".doc → .docx（第 0 步）+ 保真度闸门")
    ap.add_argument("src", help="源文件（.doc 或 .docx 都行）")
    ap.add_argument("--out-dir", default=None, help="输出目录（默认与源同目录）")
    ap.add_argument("--ext", default=".docx", help="交付扩展名，默认 .docx")
    ap.add_argument("--no-compare", action="store_true", help="跳过保真度比对")
    ap.add_argument("--no-restore", action="store_true",
                    help="跳过「按原件还原几何」（只转档，不还原）")
    ap.add_argument("--restore-scope", choices=("cover", "all"), default="cover",
                    help="补回被转档吃掉的空段的范围：cover=只补封面节（默认），all=每节都补")
    ap.add_argument("--json", action="store_true", help="输出 JSON")
    args = ap.parse_args()

    src = os.path.abspath(args.src)
    if not os.path.exists(src):
        print("源文件不存在:", src)
        return 2
    out_dir = os.path.abspath(args.out_dir or os.path.dirname(src))
    if not os.path.isdir(out_dir):
        os.makedirs(out_dir, exist_ok=True)

    # ★ 格式分流：**脚本自己判断**，不靠 agent 临场决定
    is_docx = src.lower().endswith(".docx")
    stage = tempfile.mkdtemp(prefix="doc2docx_stage_")
    if is_docx:
        produced = os.path.join(stage, os.path.basename(src))
        shutil.copy2(src, produced)
        route = "docx"
    else:
        produced = convert(src, stage)
        route = "doc"

    final_name = resolve_deliver_name(os.path.basename(src), ext=args.ext)
    final = os.path.join(out_dir, final_name)
    if os.path.exists(final):
        os.remove(final)
    shutil.move(produced, final)

    # ★★ 按原件**还原几何**（2026-12 修）：
    #   转档会改坏封面节的格式（空段字号被撑大、表 tblPr 被钉死、
    #   紧邻分节符载体的空段被吃掉），而闸门原来只比**数量** ⇒ 漂移一路溜到交付物。
    #   只有 .doc 路线才需要（.docx 路线没有转换，格式本来就没被改）。
    restore = None
    if route == "doc" and not args.no_restore:
        restore = restore_converted_geometry(src, final, scope=args.restore_scope)

    # ★ 交付名里还残留占位词？（2026-12 补）
    #   「课程名称」不在 PLACEHOLDER_KEYS 里 ⇒ 自动改名替换不掉它，
    #   而模板文件名往往就写着它 ⇒ 交付名会带着「课程名称」四个字。
    #   ⇒ 改名后**回头查一次**，有残留就明确报出来（不自动改课程名 ——
    #   课程名每次作业不同、不进档案，只提示、不擅自替换）。
    residual = [w for w in RESIDUAL_PLACEHOLDERS if w in final_name]

    result = {"source": src, "output": final, "name": final_name,
              "route": route, "rows": []}
    if restore is not None:
        result["restore"] = restore
    if residual:
        result["residual_placeholders"] = residual
    if not args.no_compare:
        if is_docx:
            rows, dst_stats = compare_same_format(src, final)
        else:
            rows, dst_stats = compare(src, final)
            # ★ 几何闸门（Word 只读）：数量全等也可能几何漂移
            geo = geometry_report(src, final)
            result["geometry_available"] = geo["available"]
            rows = rows + geo["rows"]
        result["rows"] = rows
        result["target_stats"] = dst_stats

    if args.json:
        print(json.dumps(result, ensure_ascii=False, indent=1))
    else:
        print("源  :", src)
        if is_docx:
            print("路线: 已是 .docx → **跳过转换**，只按占位词改名")
        else:
            print("路线: .doc → LibreOffice 转换 → 按原件还原几何 → 按占位词改名")
        print("产出:", final)
        if restore is not None:
            if restore.get("skipped"):
                print("\n★ 还原跳过：%s" % restore["skipped"])
            else:
                print("\n按原件还原几何（scope=%s）：" % args.restore_scope)
                for f in restore["fixes"]:
                    print("  + " + f)
                for w in restore["warnings"]:
                    print("  ! " + w)
                if not restore["fixes"]:
                    print("  （无需还原）")
        if residual:
            print("\n★ 文件名里还有占位词：%s" % "、".join(residual))
            print("  → 交付前要改成实际值（课程名每次作业不同、不进档案，"
                  "所以脚本不自动替换它）")
        if result["rows"]:
            print("\n保真度比对：")
            for r in result["rows"]:
                if r.get("ok") is None:
                    print("  ?   %-22s  %s -> %s   %s" %
                          (r["metric"], r["source"], r["target"], r.get("note", "")))
                else:
                    mark = "OK " if r["ok"] else ("!! " if r.get("level") == "FAIL"
                                                  else "?? ")
                    print("  %s  %-22s  %s -> %s%s" %
                          (mark, r["metric"], r["source"], r["target"],
                           "" if r["ok"] else "   << " + r.get("note", "")))
            bad = [r for r in result["rows"]
                   if r.get("ok") is False and r.get("level") == "FAIL"]
            warn = [r for r in result["rows"]
                    if r.get("ok") is False and r.get("level") != "FAIL"]
            if bad:
                print("\n★ 有 %d 项**不一致（FAIL）** —— 必须在汇报里点名告诉用户" % len(bad))
            if warn:
                print("  另有 %d 项 WARN（非封面节的差值，仅提示）" % len(warn))
            if not bad and not warn:
                print("\n全部一致。")
    return 0


if __name__ == "__main__":
    sys.exit(main())
