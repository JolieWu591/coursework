# -*- coding: utf-8 -*-
"""make_shot_spec —— 从「命令 + 真实运行结果」生成 pixel-shot 的截图规格。

    python make_shot_spec.py <job.json> --out <spec.json>

job.json:
{
  "out_dir": "./截图",
  "width": 1400,
  "scale": 2,
  "host": "<主机名>",            # 缺省 = 自动探测本机主机名
  "user": "<用户名>",            # 缺省 = 自动探测当前系统用户名
  "style": "wsl",                  # "wsl"（WSL Ubuntu）或 "ps"（Windows PowerShell）
  "start": "2026-11-20",          # ★ 开始时间（材料发下来的时刻）→ 输出到 spec
  "deadline": "2026-11-30",        # ★ 截止时间（提交时刻）→ 输出到 spec
  "started_at": "2026-11-28 20:00",# 「我让你做的时刻」（缺省=当前时间）
  "extension_granted": false,      # 已申请延期、老师知道我没按时完成
  "n_experiments": 1,              # 模板压了几次实验（任意正整数）
  "shots": [
    {"id": "01-env", "kind": "term", "exp": 0,
     "lines": ["<user>@<host>:~$ java -version", "openjdk version ..."]},

    {"id": "05-output", "kind": "term", "exp": 0,
     "run": {"cmd": "java RandomReal", "cwd": ".",
             "file": "99.txt", "head": 14, "tail": 5}}
  ]
}

★ **关键：命令与输出行从「真实运行结果」读，不手敲。**
  `run` 块会真的执行命令、抓 stdout、再按需追加文件内容（head/tail），
  于是截图里的数字与交付的产物**天然一致**。
  kind='vim' 时同样支持 run —— 输出会作为 vim 里显示的文件内容。
"""
import argparse
import json
import os
import subprocess
import sys

# ★ 不写 .pyc —— 免得在 skill 目录里生成 __pycache__（面板的文件清单走磁盘，会算进去）
sys.dont_write_bytecode = True

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from init_profile import detect_host, detect_user, detect_home  # noqa: E402


def _prompt(user, host, style, cwd="."):
    """提示符：wsl → user@host:~$ ；ps → PS <家目录>"""
    if style == "ps":
        return "PS %s>" % detect_home()
    return "%s@%s:~$" % (user, host)


def _one_step_lines(step, host, user, style="wsl"):
    """一个终端步骤 -> 若干行。"""
    if step.get("type") == "prompt":
        return [_prompt(user, host, style)]
    cwd = step.get("cwd", ".")
    cmd = step["cmd"]
    lines = ["%s %s" % (_prompt(user, host, style), cmd)]
    if step.get("echo_only"):
        return lines
    # exec：实际执行的命令（可与显示用的 cmd 不同）。
    # 本机是 Windows，`head` / `tail` / `wc` 这类 Linux 命令跑不了，
    # 但截图要显示 Linux 原生命令 —— 这时用 exec 指定一个等价实现。
    real = step.get("exec", cmd)
    try:
        r = subprocess.run(real, shell=True, cwd=cwd, capture_output=True,
                           text=True, encoding="utf-8", errors="replace", timeout=120)
        out = (r.stdout or "").splitlines()
        if not out and r.stderr:
            out = (r.stderr or "").splitlines()
    except Exception as e:
        out = ["(命令执行失败: %s)" % e]
    lines.extend(out)
    if step.get("file"):
        fp = step["file"] if os.path.isabs(step["file"]) else os.path.join(cwd, step["file"])
        try:
            content = open(fp, encoding="utf-8", errors="replace").read().splitlines()
        except Exception as e:
            content = ["(读取 %s 失败: %s)" % (step["file"], e)]
        if step.get("head"):
            content = content[:int(step["head"])]
        if step.get("tail"):
            content = content[-int(step["tail"]):]
        lines.extend(content)
    return lines


def _run_lines(run, host, user, style="wsl"):
    """run 可以是 {cmd:...} 或 {steps:[{cmd:...},...]}（真实终端就是一个会话）。"""
    steps = run.get("steps")
    if steps is None:
        steps = [run]
    lines = []
    for st in steps:
        lines.extend(_one_step_lines(st, host, user, style))
    return lines


def build(job):
    host = job.get("host") or detect_host()
    user = job.get("user") or detect_user()
    style = job.get("style", "wsl")
    items = []
    for s in job.get("shots", []):
        it = {"id": s["id"], "kind": s.get("kind", "term")}
        it["style"] = s.get("style", style)
        if "exp" in s:
            it["exp"] = s["exp"]
        if "time" in s:
            it["time"] = s["time"]
        if it["kind"] == "vim":
            it["host"] = s.get("host", host)
            it["user"] = s.get("user", user)
            it["path"] = s.get("path", "")
            if "run" in s:
                it["lines"] = _run_lines(s["run"], it["host"], it["user"], it["style"])
            else:
                it["lines"] = s.get("lines", [])
        elif it["kind"] == "win":
            it["title"] = s.get("title", "")
            it["body_html"] = s.get("body_html", "")
            it["body_height"] = s.get("body_height", 300)
            it["extra_css"] = s.get("extra_css", "")
            it["app_icon"] = s.get("app_icon", "#2f7bd4")
        else:
            it["host"] = s.get("host", host)
            it["user"] = s.get("user", user)
            if "run" in s:
                it["lines"] = _run_lines(s["run"], it["host"], it["user"], it["style"])
            else:
                it["lines"] = s.get("lines", [])
        items.append(it)
    spec = {
        "out_dir": job.get("out_dir", "./截图"),
        "width": job.get("width", 1400),
        "scale": job.get("scale", 2),
        "items": items,
    }
    # ★ 时间轴的输入（规范见 pixel-shot《时间轴》）
    if job.get("start"):
        spec["start"] = job["start"]
    if job.get("deadline"):
        spec["deadline"] = job["deadline"]
    if job.get("started_at"):
        spec["started_at"] = job["started_at"]
    if "extension_granted" in job:
        spec["extension_granted"] = bool(job["extension_granted"])
    if job.get("n_experiments"):
        spec["n_experiments"] = job["n_experiments"]
    return spec


def main():
    ap = argparse.ArgumentParser(description="从真实运行结果生成 pixel-shot 截图规格")
    ap.add_argument("job", help="job.json")
    ap.add_argument("--out", required=True, help="输出 spec.json")
    ap.add_argument("--dry-run", action="store_true", help="只打印规格不写文件")
    args = ap.parse_args()

    job = json.load(open(args.job, encoding="utf-8"))
    spec = build(job)
    if args.dry_run:
        print(json.dumps(spec, ensure_ascii=False, indent=1))
    else:
        with open(args.out, "w", encoding="utf-8") as f:
            json.dump(spec, f, ensure_ascii=False, indent=1)
        print("规格已写出:", os.path.abspath(args.out))
        for it in spec["items"]:
            print("  %-18s %-5s %d 行" % (it["id"], it["kind"], len(it.get("lines", []))))
    return 0


if __name__ == "__main__":
    sys.exit(main())
