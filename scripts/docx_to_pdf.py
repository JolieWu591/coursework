# -*- coding: utf-8 -*-
"""docx_to_pdf —— docx → PDF 交付物（LibreOffice headless，本机唯一可用路径）。

    python scripts/docx_to_pdf.py <src.docx> [--out-dir <目录>] [--timeout 120]

为什么不用 Word COM：本机 `ExportAsFixedFormat()`（导 PDF）与 `SaveAs()` 一样
**无限挂死**（已复现 3 次：300 s 不返回、CPU 空转、无弹窗、无异常）。
⇒ docx→pdf 一律走 LibreOffice headless，**必须带独立 profile**
（否则静默无产出、退出码 -1）。

★ 成败只看两件事（**stderr 里的任何文字都不参与判断**）：
    1) soffice 的退出码 = 0
    2) 目标 PDF 确实落盘且大小 > 0
  soffice 恒往 stderr 写 "Could not find platform independent libraries <prefix>"
  （**即使 PYTHONHOME/PYTHONPATH 全空也一样**，与转换成败无关）——
  曾经的坑就是把它当失败，其实 PDF 早就产出了。→ 本脚本不碰环境变量，也不看 stderr。

产出：`<out-dir>/<源文件名>.pdf`，**源文件不动**。
失败：非 0 退出码，并**原样打印 soffice 的 stdout / stderr** 供排查。

超时保护：soffice 挂死时不能无限等 —— 到点强杀整棵进程树
（`soffice.exe` 只是个启动器，真正干活的是 `soffice.bin`，两个都得收）。
"""
import argparse
import json
import os
import shutil
import subprocess
import sys
import tempfile
import time

# ★ 不写 .pyc —— 免得 skill 目录里冒出 __pycache__，面板的文件清单会把它算进去。
sys.dont_write_bytecode = True

LO_CANDIDATES = [
    r"C:\Program Files\LibreOffice\program\soffice.exe",
    r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
    "soffice", "libreoffice",
]

# 退出码
EXIT_OK = 0
EXIT_BAD_ARG = 2
EXIT_NO_SOFFICE = 3
EXIT_NO_PRODUCT = 4
EXIT_EMPTY_PRODUCT = 5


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


def file_uri(path):
    """目录 → file:///C:/... 形式的 URI（给 -env:UserInstallation 用）。"""
    return "file:///" + os.path.abspath(path).replace("\\", "/").lstrip("/").replace(" ", "%20")


def _kill_tree(pid):
    """强杀进程树（含 soffice.bin 子进程）。"""
    try:
        subprocess.run(["taskkill", "/F", "/T", "/PID", str(pid)],
                       capture_output=True, timeout=30)
    except Exception:
        pass


def _kill_stray_soffice(profile_dir):
    """收掉还活着、且命令行里带本次 profile 的 soffice.bin。

    用环境变量传路径，避免路径里的引号 / 空格把 PowerShell 命令行搞炸。
    """
    ps = (
        "Get-CimInstance Win32_Process -Filter \"Name='soffice.bin'\" | "
        "Where-Object { $_.CommandLine -like ('*' + $env:DOCX2PDF_PROFILE + '*') } | "
        "ForEach-Object { Stop-Process -Id $_.ProcessId -Force -ErrorAction SilentlyContinue }"
    )
    env = dict(os.environ)
    env["DOCX2PDF_PROFILE"] = os.path.abspath(profile_dir)
    try:
        subprocess.run(["powershell", "-NoProfile", "-Command", ps],
                       capture_output=True, timeout=30, env=env)
    except Exception:
        pass


def _read(path):
    if not os.path.isfile(path):
        return ""
    with open(path, "rb") as f:
        return f.read().decode("utf-8", "replace")


def convert(src, out_dir, timeout=120):
    """docx → pdf。

    返回 (ok, pdf_path, info)。info 里带 stdout / stderr 原文，失败时直接打印。
    """
    soffice = find_soffice()
    if not soffice:
        raise RuntimeError("找不到 LibreOffice（soffice.exe），无法转 PDF")

    base = os.path.splitext(os.path.basename(src))[0]
    final_pdf = os.path.join(out_dir, base + ".pdf")

    tmp = tempfile.mkdtemp(prefix="docx2pdf_")
    profile_dir = os.path.join(tmp, "profile")
    stage_dir = os.path.join(tmp, "stage")
    os.makedirs(profile_dir, exist_ok=True)
    os.makedirs(stage_dir, exist_ok=True)

    stdout_file = os.path.join(tmp, "soffice.stdout.txt")
    stderr_file = os.path.join(tmp, "soffice.stderr.txt")

    cmd = [soffice, "--headless", "--norestore", "--nolockcheck",
           "--nodefault", "--nofirststartwizard",
           "-env:UserInstallation=" + file_uri(profile_dir),
           "--convert-to", "pdf:writer_pdf_Export",
           "--outdir", stage_dir, src]

    info = {"soffice": soffice, "command": cmd, "stdout": "", "stderr": "",
            "exit_code": None, "timed_out": False}
    proc = None
    try:
        with open(stdout_file, "wb") as so, open(stderr_file, "wb") as se:
            proc = subprocess.Popen(cmd, stdout=so, stderr=se,
                                    stdin=subprocess.DEVNULL)
            deadline = time.time() + timeout
            staged_pdf = os.path.join(stage_dir, base + ".pdf")
            last_size = -1
            stable = 0
            pdf_ok = False

            exited_at = None
            while time.time() < deadline:
                # 产物：存在、非空、连续两次大小不变 → 认为写完了
                if os.path.isfile(staged_pdf):
                    try:
                        size = os.path.getsize(staged_pdf)
                    except OSError:
                        size = 0
                    if size > 0:
                        if size == last_size:
                            stable += 1
                            if stable >= 1:
                                pdf_ok = True
                                break
                        else:
                            stable = 0
                        last_size = size
                # soffice.exe 只是启动器，真正干活的是 soffice.bin ——
                # 启动器退出后仍需给产物一点落盘宽限期，别提前判失败
                if proc.poll() is not None:
                    if exited_at is None:
                        exited_at = time.time()
                    elif time.time() - exited_at > 15:
                        break
                time.sleep(0.3)

            # soffice.exe 只是启动器，可能早于 soffice.bin 退出 —— 所以这里再等一次退出码
            if proc.poll() is None:
                try:
                    proc.wait(timeout=max(1.0, deadline - time.time()))
                except Exception:
                    pass
            if proc.poll() is None:
                info["timed_out"] = True
                _kill_tree(proc.pid)
                time.sleep(0.5)
                _kill_stray_soffice(profile_dir)
            info["exit_code"] = proc.poll()
    finally:
        if proc is not None and proc.poll() is None:
            _kill_tree(proc.pid)
        info["stdout"] = _read(stdout_file)
        info["stderr"] = _read(stderr_file)

    if not pdf_ok:
        # 没产出有效 PDF —— 无论退出码说什么都算失败
        shutil.rmtree(tmp, ignore_errors=True)
        return False, final_pdf, info

    # 搬运到输出目录（同名覆盖旧 PDF；docx 原件不动）
    os.makedirs(out_dir, exist_ok=True)
    shutil.move(staged_pdf, final_pdf)
    size = os.path.getsize(final_pdf) if os.path.isfile(final_pdf) else 0
    shutil.rmtree(tmp, ignore_errors=True)
    if size <= 0:
        return False, final_pdf, info
    info["bytes"] = size
    # 退出码非 0 但产物有效 —— 仍按失败报（判据是「退出码 + 产物」两条都要过）
    if info["exit_code"] not in (0, None):
        return False, final_pdf, info
    return True, final_pdf, info


def main():
    ap = argparse.ArgumentParser(description="docx → PDF（LibreOffice headless + 独立 profile）")
    ap.add_argument("src", help="源文件（.docx / .doc）")
    ap.add_argument("--out-dir", default=None, help="输出目录（默认与源同目录）")
    ap.add_argument("--timeout", type=int, default=120, help="最长等待秒数，默认 120")
    ap.add_argument("--json", action="store_true", help="输出 JSON")
    args = ap.parse_args()

    src = os.path.abspath(args.src)
    if not os.path.isfile(src):
        print("源文件不存在:", src)
        return EXIT_BAD_ARG
    if not src.lower().endswith((".docx", ".doc")):
        print("只支持 .docx / .doc 输入，收到:", src)
        return EXIT_BAD_ARG

    out_dir = os.path.abspath(args.out_dir or os.path.dirname(src))
    if not os.path.isdir(out_dir):
        os.makedirs(out_dir, exist_ok=True)

    try:
        ok, pdf, info = convert(src, out_dir, timeout=args.timeout)
    except RuntimeError as e:
        print("ERROR:", e)
        return EXIT_NO_SOFFICE

    result = {
        "source": src,
        "output": pdf if ok else None,
        "bytes": info.get("bytes", 0),
        "exit_code": info.get("exit_code"),
        "timed_out": info.get("timed_out", False),
        "soffice": info.get("soffice"),
    }

    if ok:
        if args.json:
            print(json.dumps(result, ensure_ascii=False, indent=1))
        else:
            print("OK  :", pdf)
            print("大小: %d 字节" % result["bytes"])
            print("退出码:", result["exit_code"])
        return EXIT_OK

    # ---- 失败：原样打印 soffice 的 stdout / stderr ----
    if args.json:
        result["stdout"] = info.get("stdout", "")
        result["stderr"] = info.get("stderr", "")
        print(json.dumps(result, ensure_ascii=False, indent=1))
    else:
        if info.get("timed_out"):
            print("ERROR: 超时（%d s）未产出有效 PDF，已强杀 soffice" % args.timeout)
        else:
            print("ERROR: 转换失败（soffice 退出码 %s）" % info.get("exit_code"))
        if info.get("stdout"):
            print("--- soffice stdout ---")
            print(info["stdout"])
        if info.get("stderr"):
            print("--- soffice stderr ---")
            print(info["stderr"])
    return EXIT_NO_PRODUCT if not info.get("timed_out") else EXIT_NO_PRODUCT


if __name__ == "__main__":
    sys.exit(main())
