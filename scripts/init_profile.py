# -*- coding: utf-8 -*-
"""init_profile —— 建档：写个人档案（身份 + 本机环境）

    python scripts/init_profile.py --probe                     # 只探本机环境（不交互）
    python scripts/init_profile.py --name X --student-id Y ...  # 写身份字段
    python scripts/init_profile.py                             # 交互式（人类自己用）

★ 写到哪：`references/profile.local.md`（**不在 git 仓里**，不会被推上去）
  · 身份字段（姓名/学号/班级/专业/学院/学校）—— **用户填**
  · 本机环境（主机名/用户名/WSL/工具链/终端）—— **Agent 自探**（`--probe`）

★ 为什么分两档：
  身份信息查不到也不该猜，而且要进交付物 ⇒ 问用户；
  本机信息是客观可探测的 ⇒ Agent 自己跑只读命令，比问用户准。

★ 只写不改：未提及的字段原样保留；已填的字段不被覆盖（除非显式传参）。
"""
import argparse
import json
import os
import platform
import re
import shutil
import socket
import subprocess
import sys

# ★ 不写 .pyc —— 免得在 skill 目录里生成 __pycache__
sys.dont_write_bytecode = True

_HERE = os.path.dirname(os.path.abspath(__file__))
_SKILL_DIR = os.path.dirname(_HERE)
PROFILE_LOCAL = os.path.join(_SKILL_DIR, "references", "profile.local.md")

IDENTITY_FIELDS = ("姓名", "学号", "班级", "专业", "学院", "学校")
PLACEHOLDER_KEYS = ("学号", "姓名", "班级", "专业")

# CLI 参数 → 档案字段
ARG_TO_FIELD = {
    "name": "姓名",
    "student-id": "学号",
    "class": "班级",
    "major": "专业",
    "college": "学院",
    "school": "学校",
}

PLACEHOLDER_TEXT = "（待填写）"


# ------------------------------------------------------------------ 本机自探

def _run(cmd, timeout=8):
    """跑一条只读命令；返回 (ok, stdout+stderr)。任何异常都当失败，不抛。"""
    try:
        r = subprocess.run(cmd, capture_output=True, timeout=timeout)
        out = (r.stdout or b"") + (r.stderr or b"")
        try:
            text = out.decode("utf-16-le", errors="ignore")
            if text.count("") > 2:          # 解码不像样 → 换 utf-8
                text = (r.stdout or b"").decode("utf-8", errors="ignore")
        except Exception:
            text = ""
        if not text.strip():
            text = out.decode("utf-8", errors="ignore")
        return r.returncode == 0, text.strip()
    except Exception:
        return False, ""


def detect_host():
    """本机主机名（截图提示符里用）。"""
    h = os.environ.get("COMPUTERNAME") or socket.gethostname()
    return h or "localhost"


def detect_user():
    """当前系统用户名（截图提示符里用）。"""
    for k in ("USERNAME", "USER", "LOGNAME"):
        v = os.environ.get(k)
        if v:
            return v
    try:
        import getpass
        return getpass.getuser()
    except Exception:
        return "user"


def detect_home():
    return os.path.expanduser("~")


def detect_os():
    """操作系统一句话描述。"""
    system = platform.system()
    if system != "Windows":
        return "%s %s" % (system, platform.release())
    build = ""
    ok, txt = _run(["cmd", "/c", "ver"], timeout=5)
    m = re.search(r"(\d{5})\.(\d+)", txt or "")
    if m:
        build = m.group(1)
    if not build:
        build = platform.version().split(".")[-1] if platform.version() else ""
    try:
        build = int(build)
    except Exception:
        build = 0
    # 22000 起是 Windows 11
    name = "Windows 11" if build >= 22000 else "Windows 10"
    return "%s%s（build %s）" % (name, " Pro" if "Professional" in platform.platform() else "", build or "?")


def detect_wsl():
    """探测 WSL：返回 {发行版, 用户名, 主机名}；没装 WSL 则返回空 dict。"""
    out = {"发行版": "", "用户名": "", "主机名": ""}
    if not shutil.which("wsl"):
        return out
    ok, txt = _run(["wsl", "-e", "cat", "/etc/os-release"], timeout=10)
    if ok and txt:
        m = re.search(r"^PRETTY_NAME=[\"']?(.+?)[\"']?\s*$", txt, re.M)
        if m:
            out["发行版"] = m.group(1)
    ok, txt = _run(["wsl", "-e", "whoami"], timeout=8)
    if ok and txt:
        out["用户名"] = txt.splitlines()[0].strip()
    ok, txt = _run(["wsl", "-e", "hostname"], timeout=8)
    if ok and txt:
        out["主机名"] = txt.splitlines()[0].strip()
    return out


def detect_terminal():
    """终端软件（截图里用哪套外壳）。"""
    if shutil.which("wt"):
        try:
            ok, txt = _run(["powershell", "-NoProfile", "-Command",
                            "(Get-AppxPackage Microsoft.WindowsTerminal).Version"],
                           timeout=12)
            if ok and txt:
                return "Windows Terminal %s" % txt.splitlines()[0].strip()
        except Exception:
            pass
        return "Windows Terminal"
    if shutil.which("gnome-terminal"):
        return "GNOME Terminal"
    return os.environ.get("TERM_PROGRAM") or "系统默认终端"


def detect_toolchain():
    """已装工具链 → {工具: 版本或路径}。"""
    tc = {}
    for name, exe in (("Go", "go"), ("Java", "java"), ("Python", "python"),
                      ("Node", "node"), ("npm", "npm"), ("gcc", "gcc"),
                      ("g++", "g++"), ("dotnet", "dotnet"), ("Git", "git"),
                      ("LibreOffice", "soffice")):
        p = shutil.which(exe)
        if p:
            tc[name] = p
    if "Python" not in tc:
        tc["Python"] = "%s %s" % (platform.python_implementation(), platform.python_version())
    return tc


def detect_environment():
    """探一次本机环境 → 供写入档案「本机环境」段的字段字典。"""
    wsl = detect_wsl()
    tc = detect_toolchain()
    return {
        "操作系统": detect_os(),
        "主机名": detect_host(),
        "Windows 用户名": detect_user(),
        "家目录": detect_home(),
        "WSL 发行版": wsl.get("发行版", ""),
        "WSL 用户名": wsl.get("用户名", ""),
        "WSL 主机名": wsl.get("主机名", ""),
        "终端软件": detect_terminal(),
        "工具链": tc,
    }


# ------------------------------------------------------------------ 档案读写

def _table_rows(text):
    """取档案里现有的表格行（按出现顺序）。"""
    return [ln for ln in text.splitlines() if ln.strip().startswith("|")]


def _replace_table(text, anchor, new_rows):
    """把 anchor 标题之后的**第一张表**替换成 new_rows。

    ★ 标题与表格之间可能有说明文字 ⇒ 要**跳过非表格行**往下找，
      但遇到下一个标题（'#' 开头）就停（那是别的章节的表）。
    """
    lines = text.splitlines()
    try:
        i = next(k for k, ln in enumerate(lines) if anchor in ln)
    except StopIteration:
        return text
    j = None
    for k in range(i + 1, len(lines)):
        s = lines[k].strip()
        if s.startswith("#"):
            break                      # 到下一节了 → 本节没有表
        if s.startswith("|"):
            j = k
            break
    if j is None:
        return text
    k = j
    while k < len(lines) and lines[k].strip().startswith("|"):
        k += 1
    return "\n".join(lines[:j] + new_rows + lines[k:]) + "\n"


def _replace_section(text, start_anchor, end_anchor, new_body):
    """把 start_anchor 与 end_anchor 之间的正文替换成 new_body。"""
    lines = text.splitlines()
    try:
        i = next(k for k, ln in enumerate(lines) if start_anchor in ln)
    except StopIteration:
        return text
    j = len(lines)
    for k in range(i + 1, len(lines)):
        if end_anchor in lines[k]:
            j = k
            break
    return "\n".join(lines[:i + 1] + new_body.splitlines() + [""] + lines[j:]) + "\n"


def read_profile(path=None):
    """读现有档案 → {字段: 值}（未填的不出现）。"""
    p = path or PROFILE_LOCAL
    prof = {}
    if not os.path.isfile(p):
        return prof
    txt = open(p, encoding="utf-8").read()
    for m in re.finditer(r"^\|\s*`([^`]+)`\s*\|\s*`?([^`|]*)`?\s*\|\s*$", txt, re.M):
        k, v = m.group(1).strip(), m.group(2).strip().strip("`").strip()
        if k in PLACEHOLDER_KEYS and v and v != PLACEHOLDER_TEXT:
            prof[k] = v
    for m in re.finditer(r"^\|\s*([^|`*][^|]*?)\s*\|\s*\**\s*([^|]*?)\s*\**\s*\|\s*$", txt, re.M):
        k, v = m.group(1).strip(), m.group(2).strip().strip("*").strip()
        if k in IDENTITY_FIELDS and v and v != PLACEHOLDER_TEXT:
            prof.setdefault(k, v)
    return prof


def _write_atomic(path, text):
    tmp = path + ".tmp"
    with open(tmp, "w", encoding="utf-8", newline="\n") as f:
        f.write(text)
    os.replace(tmp, path)


def ensure_profile_file(path=None):
    """档案不存在 → 用仓内模板复制一份（保证结构一致）。"""
    p = path or PROFILE_LOCAL
    if os.path.isfile(p):
        return p
    tpl = os.path.join(_SKILL_DIR, "references", "profile.md")
    if not os.path.isfile(tpl):
        raise SystemExit("找不到档案模板：%s" % tpl)
    os.makedirs(os.path.dirname(p), exist_ok=True)
    _write_atomic(p, open(tpl, encoding="utf-8").read())
    return p


def write_identity(fields, path=None):
    """把身份字段写进档案（不覆盖未提及的字段）。"""
    p = ensure_profile_file(path)
    txt = open(p, encoding="utf-8").read()
    cur = read_profile(p)
    merged = dict(cur)
    merged.update({k: v for k, v in fields.items() if v})
    # 身份档案表
    rows = ["| 项 | 值 |", "|---|---|"]
    for f in IDENTITY_FIELDS:
        rows.append("| %s | %s |" % (f, merged.get(f) or PLACEHOLDER_TEXT))
    txt = _replace_table(txt, "## 一、身份档案", rows)
    # 占位词替换表
    rows = ["| 占位词 | 替换为 |", "|---|---|"]
    for f in PLACEHOLDER_KEYS:
        rows.append("| `%s` | `%s` |" % (f, merged.get(f) or PLACEHOLDER_TEXT))
    txt = _replace_table(txt, "## 二、占位词替换表", rows)
    _write_atomic(p, txt)
    return p, merged


def write_environment(env, path=None):
    """把探到的本机环境写进档案「第一层」段。"""
    p = ensure_profile_file(path)
    txt = open(p, encoding="utf-8").read()
    lines = [
        "",
        "> 由 `init_profile.py --probe` 自动探测（只读命令）。",
        "",
        "| 项 | 值 |",
        "|---|---|",
    ]
    for k, v in env.items():
        if k == "工具链":
            continue
        lines.append("| %s | `%s` |" % (k, v or "（未探测到）"))
    tc = env.get("工具链") or {}
    lines += ["", "**已装工具链（本机）**", "", "| 工具 | 位置 / 版本 |", "|---|---|"]
    for k, v in tc.items():
        lines.append("| %s | `%s` |" % (k, v))
    lines += ["", "**WSL 侧已装**：（用 `wsl -e ls -1 /usr/bin` 自行确认）", ""]
    txt = _replace_section(txt, "### 第一层：本机环境", "### 第二层", "\n".join(lines))
    _write_atomic(p, txt)
    return p


# ------------------------------------------------------------------ 交互

def _ask(prompt):
    try:
        return input(prompt).strip()
    except (EOFError, KeyboardInterrupt):
        print()
        return ""


def interactive(path=None):
    """人类自己用的交互式建档。"""
    print("=== 建档（留空跳过）===")
    fields = {}
    for f in IDENTITY_FIELDS:
        fields[f] = _ask("%s：" % f)
    p, merged = write_identity(fields, path)
    print("\n已写入：%s" % p)
    for f in IDENTITY_FIELDS:
        print("  %s = %s" % (f, merged.get(f) or "（未填）"))
    return 0


def main():
    ap = argparse.ArgumentParser(description="建档：写个人档案（身份 + 本机环境）")
    ap.add_argument("--probe", action="store_true", help="只探本机环境并写入（不交互）")
    ap.add_argument("--json", action="store_true", help="只打印探测结果，不写文件")
    for arg, field in ARG_TO_FIELD.items():
        ap.add_argument("--" + arg, dest=arg.replace("-", "_"), default=None,
                        help=field)
    ap.add_argument("--path", default=None, help="档案路径（默认 references/profile.local.md）")
    args = ap.parse_args()

    if args.json:
        print(json.dumps(detect_environment(), ensure_ascii=False, indent=2))
        return 0

    did = False
    if args.probe:
        env = detect_environment()
        p = write_environment(env, args.path)
        print("本机环境已写入：%s" % p)
        did = True

    fields = {}
    for arg, field in ARG_TO_FIELD.items():
        v = getattr(args, arg.replace("-", "_"), None)
        if v:
            fields[field] = v
    if fields:
        p, merged = write_identity(fields, args.path)
        print("身份信息已写入：%s" % p)
        for k, v in merged.items():
            print("  %s = %s" % (k, v or "（未填）"))
        did = True

    if not did:
        return interactive(args.path)
    return 0


if __name__ == "__main__":
    sys.exit(main())
