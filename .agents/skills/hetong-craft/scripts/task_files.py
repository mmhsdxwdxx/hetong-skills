#!/usr/bin/env python3
"""Version directories and reviewed, task-local removal of intermediate files."""
from __future__ import annotations

import argparse
import hashlib
import json
import os
from pathlib import Path
import re
import stat
import sys
from typing import Any

INPUT_DIRS = {"原件", "原始文件", "输入", "输入文件"}
PROTECTED = INPUT_DIRS | {".git", ".agents", ".claude", ".pi", ".codex"}
GROUPS = {"合同修改", "合同审核", "合同起草", "合同对比", "其他任务", "维护记录"}


def linked(info: os.stat_result) -> bool:
    return stat.S_ISLNK(info.st_mode) or bool(getattr(info, "st_file_attributes", 0) & 0x400)


def task_root(path: Path) -> Path:
    if ".." in path.parts or linked(path.lstat()):
        raise ValueError("任务目录不得跳转或包含上级路径")
    root = path.resolve(strict=True)
    if (not root.is_dir() or root.parent == root or root == Path.home()
            or root.name in GROUPS | {"产出"} or PROTECTED.intersection(root.parts)
            or (root / ".git").exists() or (root / ".agents").exists()):
        raise ValueError("请指定本次任务的独立目录，不能使用仓库、分类、原件或产出目录")
    if any(re.fullmatch(r"任务[0-9一二三四五六七八九十]+", p.name) and not linked(p.lstat()) and p.is_dir()
           for p in root.iterdir()):
        raise ValueError("目录包含独立任务，请具体到本次任务子目录")
    return root


def new_version(root: Path, label: str) -> dict[str, str]:
    if not re.fullmatch(r"[vV][0-9]+(?:\.[0-9]+)*(?:-[a-zA-Z0-9]+(?:[.-][a-zA-Z0-9]+)*)?", label):
        raise ValueError("版本号示例为 v1、v2.1.3、v2.1.0-dev.6")
    version = "v" + label[1:]
    output = root / "产出"
    output.mkdir(exist_ok=True)
    if linked(output.lstat()) or os.path.ismount(output):
        raise ValueError("产出目录不能跳转到其他位置")
    target = output / (version + "版本")
    if any(p.name.casefold() == target.name.casefold() for p in output.iterdir()):
        raise ValueError("该版本目录已经存在，不能重复创建或覆盖")
    target.mkdir()
    return {"version": version, "directory": str(target)}


def fingerprint(path: Path) -> str:
    h = hashlib.sha256()
    with path.open("rb") as stream:
        for chunk in iter(lambda: stream.read(1024 * 1024), b""):
            h.update(chunk)
    return h.hexdigest()


def inventory(root: Path) -> dict[str, dict[str, Any]]:
    rows = {}

    def visit(folder: Path) -> None:
        for path in sorted(folder.iterdir()):
            rel = path.relative_to(root)
            info = path.lstat()
            protected = any(part in PROTECTED for part in rel.parts)
            item = {"mtime_ns": info.st_mtime_ns, "device": info.st_dev, "inode": info.st_ino}
            rows[rel.as_posix()] = item
            if linked(info) or info.st_dev != root_device:
                item["kind"] = "protected"
            elif stat.S_ISDIR(info.st_mode):
                if path.name in PROTECTED - INPUT_DIRS or os.path.ismount(path):
                    item["kind"] = "protected"
                    continue
                item["kind"] = "directory"
                visit(path)
            elif stat.S_ISREG(info.st_mode):
                item["kind"] = "protected" if protected or info.st_nlink != 1 else "file"
                item["sha256"] = fingerprint(path)
            else:
                item["kind"] = "protected"

    root_device = root.stat().st_dev
    visit(root)
    return rows


def reviewed_plan(root: Path, work: list[str]) -> dict[str, Any]:
    if not isinstance(work, list) or any(not isinstance(p, str) or not p for p in work):
        raise ValueError("中间产物清单应为非空路径字符串组成的数组")
    if len(set(work)) != len(work):
        raise ValueError("中间产物清单有重复项")
    rows = inventory(root)
    selected = set(work)
    for name in selected:
        if ("\\" in name or ":" in name or rows.get(name, {}).get("kind") != "file"):
            raise ValueError(f"只接受本任务内可唯一定位的普通中间文件，路径无效或受保护：{name}")
    files = {k: v for k, v in rows.items() if v["kind"] != "directory"}
    snapshot = {"task": str(root), "entries": rows, "remove": sorted(selected)}
    encoded = json.dumps(snapshot, ensure_ascii=False, sort_keys=True).encode("utf-8")
    return {"task": str(root), "digest": hashlib.sha256(encoded).hexdigest(),
            "remove": sorted(selected), "keep": sorted(files.keys() - selected),
            "files": files}


def finish(root: Path, work: list[str], approval: str | None) -> dict[str, Any]:
    plan = reviewed_plan(root, work)
    if approval is None:
        return {"mode": "preview", **plan}
    if not work or plan["digest"] != approval:
        raise ValueError("没有待清理文件，或任务目录、文件、清单与预演不符。未执行删除")
    removed = []
    parents = set()
    try:
        for name in plan["remove"]:
            path = root / name
            expected = plan["files"][name]
            info = path.lstat()
            if (path.resolve(strict=True) != path or linked(info) or info.st_nlink != 1
                    or (info.st_dev, info.st_ino) != (expected["device"], expected["inode"])
                    or fingerprint(path) != expected["sha256"]):
                raise ValueError(f"执行期间文件发生变化，停止清理：{name}")
            path.unlink()
            removed.append(name)
            parents.update(p for p in path.parents if root in p.parents)
        for folder in sorted(parents, key=lambda p: -len(p.parts)):
            if folder == root / "产出" or folder.resolve(strict=True) != folder:
                continue
            if not any(folder.iterdir()):
                folder.rmdir()
        final = inventory(root)
        final_files = {k: v for k, v in final.items() if v["kind"] != "directory"}
        if final_files != {k: plan["files"][k] for k in plan["keep"]}:
            raise ValueError("清理后保留项或文件指纹与预演不符")
    except (OSError, ValueError) as exc:
        raise ValueError(f"清理中止，已删除 {removed}。{exc}") from exc
    return {"mode": "applied", "task": str(root), "removed": removed,
            "kept": plan["keep"], "verified": True}


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    commands = parser.add_subparsers(dest="command", required=True)
    new = commands.add_parser("new", help="独占创建新版本目录")
    new.add_argument("task", type=Path)
    new.add_argument("version")
    end = commands.add_parser("finish", help="只预演，明确收尾并核对后再传 --apply")
    end.add_argument("task", type=Path)
    end.add_argument("--work", action="append", default=[], help="已确认的单个中间文件，任务内相对路径")
    end.add_argument("--work-list", choices=["-"], help="从标准输入读取相对文件路径 JSON 数组")
    end.add_argument("--apply", metavar="DIGEST", help="按预演摘要复核后执行")
    args = parser.parse_args()
    try:
        root = task_root(args.task)
        if args.command == "new":
            result = new_version(root, args.version)
        else:
            if args.work_list:
                extra = json.load(sys.stdin)
                if not isinstance(extra, list):
                    raise ValueError("标准输入须为 JSON 数组")
                args.work.extend(extra)
            result = finish(root, args.work, args.apply)
    except (OSError, ValueError) as exc:
        print(json.dumps({"error": str(exc)}, ensure_ascii=False), file=sys.stderr)
        return 2
    print(json.dumps(result, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    for stream in (sys.stdin, sys.stdout, sys.stderr):
        if hasattr(stream, "reconfigure"):
            stream.reconfigure(encoding="utf-8")
    raise SystemExit(main())
