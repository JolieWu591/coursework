# -*- coding: utf-8 -*-
"""check_no_pii —— 个人信息与密钥门禁（仓内自带，零外部依赖）

    python tests/check_no_pii.py            # 扫工作树 + git 全历史
    python tests/check_no_pii.py --worktree # 只扫工作树
    python tests/check_no_pii.py --quiet     # 只在失败时输出

★ **命中即非零退出**（红）—— 不是「跳过」，是拦住。
★ 为什么要它：公开仓一旦推上去，git 历史就公开了，里面的东西**撤不回来**。
  所以「推之前扫一遍」是硬闸门；本脚本随仓走，外部贡献者也能跑。

扫什么
------
1. **通用个人信息模式**（写死在脚本里，**不含任何具体某个人的值**）：
   真邮箱 / 学号样式 / Windows 家目录路径 / Windows 默认主机名 / 私网 IP /
   中国大陆手机号 / 身份证号 / 各类密钥与私钥块。
2. **可选的本地私密清单** `tests/banlist.local.txt`（**不在仓里**）：
   维护者可以在里面写自己那套**具体字符串**（某个姓名、某所学校、
   某个主机名、某个目录…），本脚本会自动一并检查。
   ★ 为什么清单不在仓里：**把要禁的私值写进仓里，本身就是泄露**
     （连 base64 都会被密钥扫描器解码出来）。

★ **故意不覆盖**：`references/profile.local.md` —— 它是**每个使用者自己的**档案，
  已在 `.gitignore` 里、不入库；本脚本只扫**会被提交的内容**（git 跟踪的文件 + 历史）。
"""
import os
import re
import subprocess
import sys

REPO_ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
HERE = os.path.dirname(os.path.abspath(__file__))

# 可选的本地私密清单（不入库）
LOCAL_BANLIST = os.path.join(HERE, "banlist.local.txt")

# ---------------------------------------------------------------- 通用模式

# ① 个人信息（通用模式 —— 不含任何具体某个人的值）
PERSONAL_PATTERNS = [
    ("真邮箱", re.compile(r"\b[\w.+-]+@[\w-]+\.[\w.-]{2,}\b")),
    ("10 位学号样式", re.compile(r"(?<!\d)\d{10}(?!\d)")),
    ("Windows 家目录路径", re.compile(r"[A-Za-z]:\\Users\\[A-Za-z0-9_.-]+")),
    ("Linux 家目录路径", re.compile(r"/home/[A-Za-z0-9_.-]+")),
    ("Windows 默认主机名", re.compile(r"\bDESKTOP-[A-Z0-9]{5,10}\b")),
    ("私网 IP", re.compile(
        r"(?:^|[^0-9.])((?:192\.168\.\d{1,3}\.\d{1,3}|10\.\d{1,3}\.\d{1,3}\.\d{1,3}"
        r"|172\.(?:1[6-9]|2\d|3[01])\.\d{1,3}\.\d{1,3}))(?:[^0-9.]|$)")),
    ("中国大陆手机号", re.compile(r"(?:^|[^0-9])(1[3-9]\d{9})(?![0-9])")),
    ("身份证号", re.compile(
        r"(?:^|[^0-9])([1-6]\d{5}(?:19|20)\d{2}(?:0[1-9]|1[0-2])(?:0[1-9]|[12]\d|3[01])"
        r"\d{3}[\dXx])(?![0-9])")),
]

# ② 密钥与私钥
SECRET_PATTERNS = [
    ("GitHub token", re.compile(r"\b(?:ghp|gho|ghu|ghs|ghr)_[A-Za-z0-9]{30,}")),
    ("GitHub PAT", re.compile(r"\bgithub_pat_[A-Za-z0-9_]{40,}")),
    ("OpenAI 风格 key", re.compile(r"\bsk-[A-Za-z0-9]{32,}\b")),
    ("Anthropic key", re.compile(r"\bsk-ant-[A-Za-z0-9\-_]{24,}\b")),
    ("AWS access key", re.compile(r"\b(?:AKIA|ASIA)[0-9A-Z]{16}\b")),
    ("Google API key", re.compile(r"\bAIza[0-9A-Za-z\-_]{35}\b")),
    ("Slack token", re.compile(r"\bxox[abprs]-[A-Za-z0-9-]{16,}\b")),
    ("私钥块", re.compile(r"-----BEGIN (?:RSA |EC |DSA |OPENSSH |PGP )?PRIVATE KEY-----")),
]

# 泛名白名单：这些不算「家目录路径」命中（否则满屏误报）
GENERIC_ALLOW = {
    "public", "default", "user", "users", "example", "sample", "demo",
    "temp", "tmp", "home", "administrator", "runner", "node", "code",
}

# git 对象名（commit SHA / blob SHA）：扫历史前先抹掉
#   —— SHA 的十六进制位里天然会出现连续 10 位纯数字，会把「10 位学号样式」
#      这条正则**随机**点着（实测：某个 commit 的 SHA 中段就含一串连续 10 位数字）。
_GIT_SHA_RE = re.compile(r"\b[0-9a-f]{40}\b")


def _is_generic_home(name):
    return name.lower() in GENERIC_ALLOW


# ---------------------------------------------------------------- 本地私密清单

def load_local_banlist(path=None):
    """读本地私密清单（每行一个字符串；`#` 开头是注释）。没有就返回空表。"""
    p = path or LOCAL_BANLIST
    out = []
    if not os.path.isfile(p):
        return out
    try:
        with open(p, encoding="utf-8") as f:
            for ln in f:
                s = ln.strip()
                if s and not s.startswith("#"):
                    out.append(s)
    except Exception:
        pass
    return out


# ---------------------------------------------------------------- 扫描

def _git(*args):
    try:
        r = subprocess.run(["git", "-C", REPO_ROOT] + list(args),
                           capture_output=True, text=True,
                           encoding="utf-8", errors="replace", timeout=180)
        return r.returncode == 0, r.stdout or ""
    except Exception:
        return False, ""


def _tracked_files():
    """git 跟踪的文件（相对路径）—— 只有这些会被提交。"""
    ok, out = _git("ls-files")
    if not ok:
        return []
    return [ln for ln in out.splitlines() if ln.strip()]


def _read(rel):
    p = os.path.join(REPO_ROOT, rel.replace("/", os.sep))
    try:
        with open(p, "rb") as f:
            data = f.read()
    except Exception:
        return None
    if b"\x00" in data[:8192]:
        return None                    # 二进制文件 → 跳过
    return data.decode("utf-8", errors="replace")


def _scan_text(text, where, hits, literals):
    for lit in literals:
        if lit and lit in text:
            hits.append((where, "本地私密清单", lit))
    for name, pat in PERSONAL_PATTERNS + SECRET_PATTERNS:
        for m in pat.finditer(text):
            val = m.group(0)
            if name in ("Windows 家目录路径", "Linux 家目录路径"):
                tail = val.replace("\\", "/").split("/")[-1]
                if _is_generic_home(tail):
                    continue
            if name == "真邮箱" and "noreply.github.com" in val:
                continue        # GitHub 的公开占位邮箱 —— 不是隐私
            hits.append((where, name, val))


def scan_worktree(hits, literals):
    """扫 git 跟踪的文件（工作树内容）。"""
    for rel in _tracked_files():
        text = _read(rel)
        if text is None:
            continue
        _scan_text(text, rel, hits, literals)


def scan_history(hits, literals):
    r"""扫 git 全历史（`git log --all -p`）。

    ★★ **先把 git 对象名（commit SHA / blob SHA）抹掉再扫**（2026-12 修）：
      `git log -p` 的输出里含大量 40 位十六进制 SHA。SHA 的十六进制位里
      **天然会出现连续 10 位纯数字**（每个字符 10/16 的概率是数字），
      而「10 位学号样式」这条正则 `\d{10}` 必然命中其中一段
      ⇒ 约 **28% 的新提交**会被这条正则**随机假红**（实测：某个 commit
      的 SHA 中段就含一串连续 10 位数字，与任何个人信息无关）。
      ⇒ 扫描前把 SHA 整体替换掉 —— SHA 不是隐私，且长度固定不会藏内容。
    """
    ok, out = _git("log", "--all", "-p", "--no-color")
    if not ok:
        print("！ 读不到 git 历史（不是 git 仓？），跳过历史扫描")
        return
    out = _GIT_SHA_RE.sub("<sha>", out)
    _scan_text(out, "<git 历史>", hits, literals)


def scan_identities(hits, literals):
    """检查 commit 作者身份 —— 不该出现真实姓名或私人邮箱。"""
    ok, out = _git("log", "--all", "--format=%an <%ae>")
    if not ok:
        return
    for line in out.splitlines():
        line = line.strip()
        if not line:
            continue
        if "noreply.github.com" not in line:
            hits.append(("<commit 身份>", "作者身份非 noreply", line))
        for lit in literals:
            if lit and lit in line:
                hits.append(("<commit 身份>", "作者身份含私密清单里的值", line))


# ---------------------------------------------------------------- 主流程

def main(argv):
    quiet = "--quiet" in argv
    worktree_only = "--worktree" in argv

    literals = load_local_banlist()
    hits = []
    scan_worktree(hits, literals)
    if not worktree_only:
        scan_history(hits, literals)
        scan_identities(hits, literals)

    if hits:
        print("★ 个人信息 / 密钥扫描：**%d 处命中**（推之前必须清零）\n" % len(hits))
        seen = set()
        for where, kind, val in hits:
            key = (where, kind, val)
            if key in seen:
                continue
            seen.add(key)
            print("  %-42s [%s] %s" % (where, kind, val))
        print("\n这些内容一旦推上公开仓就撤不回来。")
        return 1

    if not quiet:
        print("个人信息扫描：0 命中 ✔")
        if literals:
            print("（通用模式 + 本地私密清单 %d 条 + git 全历史 + commit 身份）" % len(literals))
        else:
            print("（通用模式 + git 全历史 + commit 身份；"
                  "本地私密清单不存在，可建 tests/banlist.local.txt 加上你的专属值）")
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))
