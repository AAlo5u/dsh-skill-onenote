#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""DSH skill helper: read/write the text layer of local OneNote pages via COM.

Usage:
  python onenote_text.py find [--query Q] [--notebook NB] [--section SEC]
  python onenote_text.py show --page-id ID
  python onenote_text.py append  --page-id ID [--title T] --file note.md
  python onenote_text.py replace --page-id ID [--title T] --file note.md
  python onenote_text.py settitle --page-id ID --title T
  python onenote_text.py new --notebook NB --section SEC --title T --file note.md

note.md is markdown-lite:
  # 标题          -> page title
  - 条目          -> bullet
  其他非空行       -> paragraph
"""
import argparse
import json
import os
import subprocess
import sys
import tempfile

try:
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    sys.stderr.reconfigure(encoding="utf-8", errors="replace")
except Exception:
    pass

HERE = os.path.dirname(os.path.abspath(__file__))
PS1 = os.path.join(HERE, "onenote_text.ps1")


def parse_blocks(path):
    title = ""
    blocks = []
    with open(path, "r", encoding="utf-8-sig") as f:
        for raw in f:
            line = raw.rstrip("\r\n").rstrip()
            s = line.strip()
            if not s:
                continue
            if s.startswith("# "):
                if not title:
                    title = s[2:].strip()
                continue
            if s.startswith("- ") or s.startswith("* "):
                blocks.append({"type": "bullet", "text": s[2:].strip()})
            else:
                blocks.append({"type": "p", "text": s})
    return title, blocks


def run_ps(spec):
    fd, path = tempfile.mkstemp(suffix=".json", prefix="onenote_spec_")
    os.close(fd)
    try:
        with open(path, "w", encoding="utf-8") as f:
            json.dump(spec, f, ensure_ascii=False)
        cmd = ["powershell.exe", "-NoProfile", "-ExecutionPolicy", "Bypass",
               "-File", PS1, "-SpecJson", path]
        try:
            timeout = float(os.environ.get("ONENOTE_TIMEOUT", "60"))
        except ValueError:
            timeout = 60.0
        try:
            p = subprocess.run(cmd, capture_output=True, timeout=timeout)
        except subprocess.TimeoutExpired as ex:
            out = (ex.stdout or b"").decode("utf-8", errors="replace")
            err = (ex.stderr or b"").decode("utf-8", errors="replace")
            if out.strip():
                sys.stdout.write(out)
            sys.stderr.write("ERR_TIMEOUT: OneNote COM 调用超过 %gs 未返回。若当前是 workspace-write 受限沙箱，请用 ops_bash 的 sandbox_permissions=\"danger-full-access\" 重跑；否则检查桌面 OneNote 是否被弹窗挡住或无响应（脚本不会自动关闭启动阶段弹窗）。\n" % timeout)
            if err.strip():
                sys.stderr.write(err.rstrip() + "\n")
            sys.exit(124)
        out = p.stdout.decode("utf-8", errors="replace")
        err = p.stderr.decode("utf-8", errors="replace")
        sys.stdout.write(out)
        if err.strip():
            sys.stderr.write(err + "\n")
        if p.returncode != 0:
            sys.exit(p.returncode)
    finally:
        try:
            os.unlink(path)
        except OSError:
            pass


def main():
    ap = argparse.ArgumentParser(description="OneNote local text layer helper")
    sub = ap.add_subparsers(dest="cmd", required=True)

    p = sub.add_parser("find")
    p.add_argument("--query", default="")
    p.add_argument("--notebook", default="")
    p.add_argument("--section", default="")

    p = sub.add_parser("show")
    p.add_argument("--page-id", required=True)

    for name in ("append", "replace", "new"):
        p = sub.add_parser(name)
        if name != "new":
            p.add_argument("--page-id", required=True)
        else:
            p.add_argument("--notebook", default="")
            p.add_argument("--section", default="")
        p.add_argument("--title", default="")
        p.add_argument("--file", required=True)

    p = sub.add_parser("settitle")
    p.add_argument("--page-id", required=True)
    p.add_argument("--title", required=True)

    a = ap.parse_args()
    if a.cmd == "find":
        run_ps({"action": "find", "query": a.query, "notebook": a.notebook, "section": a.section})
    elif a.cmd == "show":
        run_ps({"action": "show", "page_id": a.page_id})
    elif a.cmd == "settitle":
        run_ps({"action": "settitle", "page_id": a.page_id, "title": a.title})
    else:
        title, blocks = parse_blocks(a.file)
        if a.title:
            title = a.title
        spec = {"action": a.cmd, "title": title, "blocks": blocks}
        if a.cmd == "new":
            spec["notebook"] = a.notebook
            spec["section"] = a.section
        else:
            spec["page_id"] = a.page_id
        run_ps(spec)


if __name__ == "__main__":
    main()
