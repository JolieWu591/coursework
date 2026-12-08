# -*- coding: utf-8 -*-
"""cleanup_pending —— 待删清单（★ 装完先留，用户满意后再删）

为什么要这个：
    「装，做完就删」有个致命问题 —— **第一次出的版本用户不满意要重做时，
    环境已经删了，又得重新装一遍**。
    ⇒ 改成：**装完先留 → 做完主动问「这次满意吗？」→ 他说满意才删**。

用法：
    python cleanup_pending.py add <路径> [--why "为什么要删"] [--kind venv] [--workspace <目录>]
    python cleanup_pending.py list [--workspace <目录>]
    python cleanup_pending.py apply [--workspace <目录>]
    python cleanup_pending.py status kept|deleted [--workspace <目录>]

清单文件：<工作区>\\.cleanup_pending.json
删除通道：**可恢复删除**（回收站 / trash 工具），按以下顺序回退：
    1) 环境变量 TRASH_CMD（用户显式指定的删除器）
    2) PATH 上的 trash / trash-put（Linux/macOS）
    3) gio trash（GNOME）
    4) Windows 回收站（Shell.Application，**可恢复**）
★ 绝不用永久删除（Remove-Item / rm）：不可恢复，且常被安全策略拦。
★ 都不可用 → 报错并提示手工处理，**不静默删**。
"""
import argparse
import datetime
import json
import os
import shutil
import subprocess

MANIFEST_NAME = ".cleanup_pending.json"


def manifest_path(workspace=None):
    ws = os.path.abspath(workspace or os.getcwd())
    return os.path.join(ws, MANIFEST_NAME)


def load(workspace=None):
    p = manifest_path(workspace)
    if not os.path.exists(p):
        return {"items": [], "status": "kept", "updated_at": None}
    with open(p, encoding="utf-8") as f:
        try:
            return json.load(f)
        except ValueError:
            # 清单损坏 ⇒ 当作空清单（不抛异常，避免把流程卡死）
            return {"items": [], "status": "kept", "updated_at": None}


def save(data, workspace=None):
    p = manifest_path(workspace)
    data["updated_at"] = datetime.datetime.now().isoformat(timespec="seconds")
    with open(p, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)
    return p


def cmd_add(args):
    data = load(args.workspace)
    target = os.path.abspath(args.path)
    for it in data["items"]:
        if os.path.abspath(it["path"]) == target:
            print("已在清单里：%s" % target)
            return 0
    data["items"].append({
        "path": target,
        "kind": args.kind or "artifact",
        "why": args.why or "",
        "created_at": datetime.datetime.now().isoformat(timespec="seconds"),
    })
    data["status"] = "kept"
    p = save(data, args.workspace)
    print("已登记待删：%s" % target)
    print("清单：%s" % p)
    print("★ **先别删** —— 等用户确认满意后再 --apply")
    return 0


def cmd_list(args):
    data = load(args.workspace)
    items = data.get("items", [])
    if not items:
        print("清单为空（没有待删的东西）")
        return 0
    print("清单状态：%s（%d 项）" % (data.get("status", "kept"), len(items)))
    print("清单文件：%s" % manifest_path(args.workspace))
    for i, it in enumerate(items, 1):
        exists = "" if os.path.exists(it["path"]) else "  [已不存在]"
        print("  %2d. %s%s" % (i, it["path"], exists))
        if it.get("why"):
            print("      理由：%s" % it["why"])
    return 0


def _windows_recycle(paths):
    """把文件/目录送进 Windows 回收站（**可恢复**）。返回 (ok, 输出)。"""
    ps = (
        "$sh = New-Object -ComObject Shell.Application; "
        "$f = $sh.Namespace(0); "
        "$items = @(%s); "
        "foreach ($i in $items) { $null = $f.ParseName($i).InvokeVerb('delete') }; "
        "Write-Output 'sent to recycle bin'"
    ) % ", ".join("'" + p.replace("'", "''") + "'" for p in paths)
    try:
        r = subprocess.run(["powershell", "-NoProfile", "-Command", ps],
                           capture_output=True, text=True, encoding="utf-8",
                           errors="replace", timeout=120)
        return r.returncode == 0, ((r.stdout or "") + (r.stderr or "")).strip()
    except Exception as e:
        return False, str(e)


def _trash_channels():
    """可用的可恢复删除通道 → [(名字, 调用函数)]。"""
    chans = []
    env = os.environ.get("TRASH_CMD")
    if env:
        chans.append(("TRASH_CMD=%s" % env,
                      lambda paths, e=env: (
                          subprocess.run([e, "--"] + paths, capture_output=True,
                                        text=True, encoding="utf-8",
                                        errors="replace"),
                          None)))
    for exe in ("trash", "trash-put"):
        p = shutil.which(exe)
        if p:
            chans.append((exe, lambda paths, pp=p: (
                subprocess.run([pp] + paths, capture_output=True, text=True,
                               encoding="utf-8", errors="replace"), None)))
    gio = shutil.which("gio")
    if gio:
        chans.append(("gio trash", lambda paths, g=gio: (
            subprocess.run([g, "trash"] + paths, capture_output=True, text=True,
                           encoding="utf-8", errors="replace"), None)))
    if os.name == "nt":
        chans.append(("Windows 回收站", _windows_recycle))
    return chans


def cmd_apply(args):
    data = load(args.workspace)
    items = data.get("items", [])
    if not items:
        print("清单为空，没有要删的")
        return 0
    targets = [it["path"] for it in items if os.path.exists(it["path"])]
    missing = [it["path"] for it in items if not os.path.exists(it["path"])]
    if not targets:
        print("要删的都已不存在，清单置为 deleted")
        data["status"] = "deleted"
        save(data, args.workspace)
        return 0
    print("准备删除 %d 项（可恢复删除）：" % len(targets))
    for t in targets:
        print("  - %s" % t)
    chans = _trash_channels()
    if not chans:
        print("★ 找不到任何可恢复删除通道（TRASH_CMD / trash / trash-put / gio trash / Windows 回收站）")
        print("  ⇒ **没有删除任何东西**，清单保持 kept。请手工处理或设置 TRASH_CMD 环境变量。")
        return 1
    last = ""
    for name, fn in chans:
        try:
            r, _ = fn(targets)
        except Exception as e:
            last = "%s: %s" % (name, e)
            continue
        if r is None:
            ok = r.returncode == 0
            out = ((r.stdout or "") + (r.stderr or "")).strip()
        else:
            ok, out = r
        if out:
            print(out)
        if ok:
            print("删除通道：%s" % name)
            for it in data["items"]:
                it["deleted_at"] = datetime.datetime.now().isoformat(timespec="seconds")
            data["status"] = "deleted"
            save(data, args.workspace)
            print("已删除 %d 项%s" % (len(targets),
                                      ("，%d 项本就不存在" % len(missing)) if missing else ""))
            print("清单文件：%s" % manifest_path(args.workspace))
            return 0
        last = "%s 失败（退出码 %s）" % (name, getattr(r, "returncode", "?"))
    print("★ 所有可恢复删除通道都失败：%s" % last)
    print("  ⇒ **没有删除任何东西**，清单保持 kept，可重试。")
    return 1


def cmd_status(args):
    data = load(args.workspace)
    data["status"] = args.state
    p = save(data, args.workspace)
    print("清单状态 → %s" % args.state)
    print("清单文件：%s" % p)
    return 0


def main():
    ap = argparse.ArgumentParser(description="待删清单：装完先留，用户满意后再删")
    ap.add_argument("--workspace", default=None, help="工作区（默认当前目录）")
    sub = ap.add_subparsers(dest="cmd")
    a = sub.add_parser("add", help="登记一项待删")
    a.add_argument("path")
    a.add_argument("--why", default="", help="为什么要删")
    a.add_argument("--kind", default="artifact", help="venv / temp / artifact ...")
    a.add_argument("--workspace", default=argparse.SUPPRESS, help="工作区")
    l = sub.add_parser("list", help="列出待删项")
    l.add_argument("--workspace", default=argparse.SUPPRESS, help="工作区")
    ap_ = sub.add_parser("apply", help="执行删除（可恢复：回收站 / trash）")
    ap_.add_argument("--workspace", default=argparse.SUPPRESS, help="工作区")
    s = sub.add_parser("status", help="设置清单状态")
    s.add_argument("state", choices=["kept", "deleted"])
    s.add_argument("--workspace", default=argparse.SUPPRESS, help="工作区")
    args = ap.parse_args()

    if args.cmd == "add":
        return cmd_add(args)
    if args.cmd == "list":
        return cmd_list(args)
    if args.cmd == "apply":
        return cmd_apply(args)
    if args.cmd == "status":
        return cmd_status(args)
    ap.print_help()
    return 0


if __name__ == "__main__":
    sys_exit = main()
    raise SystemExit(sys_exit)
