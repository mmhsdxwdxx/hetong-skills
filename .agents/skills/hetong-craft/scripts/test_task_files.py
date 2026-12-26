#!/usr/bin/env python3
"""task_files.py 的独立黑盒回归测试。

测试只在 TemporaryDirectory 内构造虚构任务树，并通过子进程调用 CLI；不会读取、修改
或清理仓库内已有的合同任务。
"""

from __future__ import annotations

import json
import os
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path


SCRIPT = Path(__file__).resolve().with_name("task_files.py")


def run_cli(
    cwd: Path,
    *args: str,
    stdin: str | None = None,
    expect: int | None = 0,
) -> subprocess.CompletedProcess[str]:
    """Run one CLI invocation in an isolated temporary working tree."""

    result = subprocess.run(
        [sys.executable, str(SCRIPT), *args],
        cwd=cwd,
        input=stdin,
        capture_output=True,
        text=True,
        encoding="utf-8",
        check=False,
    )
    if expect is not None and result.returncode != expect:
        raise AssertionError(
            f"{args!r}: exit={result.returncode}, expected={expect}\n"
            f"stdout:\n{result.stdout[-4000:]}\n"
            f"stderr:\n{result.stderr[-4000:]}"
        )
    return result


def json_output(result: subprocess.CompletedProcess[str]) -> dict:
    try:
        value = json.loads(result.stdout)
    except json.JSONDecodeError as exc:
        raise AssertionError(f"CLI 输出不是 JSON：{result.stdout[-2000:]}") from exc
    if not isinstance(value, dict):
        raise AssertionError(f"CLI 输出应为 JSON 对象：{value!r}")
    return value


def write(path: Path, content: bytes = b"fixture\n") -> Path:
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_bytes(content)
    return path


class TaskFilesCliTests(unittest.TestCase):
    def setUp(self) -> None:
        self.temporary = tempfile.TemporaryDirectory(prefix="task-files-blackbox-")
        self.root = Path(self.temporary.name)

    def tearDown(self) -> None:
        self.temporary.cleanup()

    def new_task(self, name: str = "TASK", version: str = "v1") -> Path:
        # CLI 约定任务目录已存在；测试仍从空的虚构临时树开始。
        (self.root / name).mkdir(parents=True)
        run_cli(self.root, "new", name, version)
        return self.root / name

    def test_new_normalizes_versions_and_is_exclusive(self) -> None:
        task = self.new_task()
        run_cli(self.root, "new", "TASK", "V2.1.3")

        self.assertTrue((task / "产出" / "v1版本").is_dir())
        self.assertTrue((task / "产出" / "v2.1.3版本").is_dir())
        self.assertEqual(
            sorted(path.name for path in (task / "产出").iterdir()),
            ["v1版本", "v2.1.3版本"],
        )
        run_cli(self.root, "new", "TASK", "v1", expect=2)
        self.assertFalse((self.root / "escape").exists())

        # Version input must be a single safe version token, not a path.
        run_cli(self.root, "new", "TASK", "v3/../../escape", expect=2)
        run_cli(self.root, "new", "TASK", "../outside", expect=2)

        outside = self.root / "outside-target"
        outside.mkdir()
        (self.root / "LINKTASK").mkdir()
        (self.root / "LINKTASK" / "产出").symlink_to(outside, target_is_directory=True)
        run_cli(self.root, "new", "LINKTASK", "v1", expect=2)
        self.assertEqual(list(outside.iterdir()), [])

    def test_finish_preview_and_apply_only_selected_work_files(self) -> None:
        task = self.new_task()
        # Inputs and formal products of several supported formats are never implicit work files.
        formal_pdf = write(task / "产出" / "v1版本" / "正式成品.pdf")
        formal_md = write(task / "产出" / "v2.1.3版本" / "正式说明.md")
        formal_image = write(task / "产出" / "v2.1.3版本" / "正式图片.png")
        fake_temp_docx = write(task / "产出" / "v1版本" / "~$伪临时.docx")
        original_pdf = write(task / "原件" / "输入.pdf")
        other_task_file = write(self.root / "OTHER" / "工作" / "不要动.md")

        selected_pdf = write(task / "工作" / "截图.pdf")
        selected_md = write(task / "工作" / "截图.md")
        selected_nested = write(task / "工作" / "临时" / "说明.md")
        selected_docx = write(task / "工作" / "~$工作伪临时.docx")
        retained = write(task / "工作" / "保留.md")
        selected = [
            "工作/截图.pdf",
            "工作/截图.md",
            "工作/临时/说明.md",
            "工作/~$工作伪临时.docx",
        ]
        result = run_cli(
            self.root,
            "finish",
            "TASK",
            "--work",
            selected[0],
            "--work",
            selected[1],
            "--work",
            selected[3],
            "--work-list",
            "-",
            stdin=json.dumps([selected[2]], ensure_ascii=False),
        )
        preview = json_output(result)
        digest = preview.get("digest")
        self.assertIsInstance(digest, str)
        self.assertTrue(digest)
        for path in (selected_pdf, selected_md, selected_nested, selected_docx, retained):
            self.assertTrue(path.exists(), path)

        run_cli(
            self.root,
            "finish",
            "TASK",
            "--work",
            selected[0],
            "--work",
            selected[1],
            "--work",
            selected[3],
            "--work-list",
            "-",
            "--apply",
            digest,
            stdin=json.dumps([selected[2]], ensure_ascii=False),
        )
        for path in (selected_pdf, selected_md, selected_nested, selected_docx):
            self.assertFalse(path.exists(), path)
        self.assertFalse((task / "工作" / "临时").exists(), "empty work directory should be removed")
        for path in (retained, formal_pdf, formal_md, formal_image, fake_temp_docx, original_pdf, other_task_file):
            self.assertTrue(path.exists(), path)

        # A completed digest and its deleted file list cannot be reused as a second finish.
        run_cli(
            self.root,
            "finish",
            "TASK",
            "--work",
            selected[0],
            "--work",
            selected[1],
            "--work",
            selected[3],
            "--work-list",
            "-",
            "--apply",
            digest,
            stdin=json.dumps([selected[2]], ensure_ascii=False),
            expect=2,
        )

    def test_apply_blocks_changed_file_and_new_file_without_partial_delete(self) -> None:
        task = self.new_task()
        first = write(task / "工作" / "一.md", b"one")
        second = write(task / "工作" / "二.pdf", b"two")
        preview = json_output(run_cli(self.root, "finish", "TASK", "--work", "工作/一.md", "--work", "工作/二.pdf"))
        digest = preview["digest"]

        first.write_bytes(b"changed")
        run_cli(self.root, "finish", "TASK", "--work", "工作/一.md", "--work", "工作/二.pdf", "--apply", digest, expect=2)
        self.assertTrue(first.exists())
        self.assertTrue(second.exists())

        # Replacing a selected path (same name, different inode/content) invalidates the snapshot.
        first.write_bytes(b"one")
        preview = json_output(run_cli(self.root, "finish", "TASK", "--work", "工作/一.md", "--work", "工作/二.pdf"))
        digest = preview["digest"]
        second.unlink()
        write(second, b"replaced")
        run_cli(self.root, "finish", "TASK", "--work", "工作/一.md", "--work", "工作/二.pdf", "--apply", digest, expect=2)
        self.assertTrue(first.exists())
        self.assertTrue(second.exists())

        # A newly added file likewise invalidates the exact preview snapshot.
        preview = json_output(run_cli(self.root, "finish", "TASK", "--work", "工作/一.md", "--work", "工作/二.pdf"))
        digest = preview["digest"]
        added = write(task / "工作" / "新增截图.pdf")
        run_cli(self.root, "finish", "TASK", "--work", "工作/一.md", "--work", "工作/二.pdf", "--apply", digest, expect=2)
        for path in (first, second, added):
            self.assertTrue(path.exists(), path)

    def test_finish_rejects_directories_reserved_paths_links_and_duplicates(self) -> None:
        task = self.new_task()
        valid = write(task / "工作" / "有效.md")
        directory = task / "工作" / "目录"
        directory.mkdir()
        original = write(task / "原件" / "原始.md")
        outside = write(self.root / "outside.md")
        symlink = task / "工作" / "软链接.md"
        symlink.symlink_to(valid)
        hardlink = task / "工作" / "硬链接.md"
        os.link(valid, hardlink)

        invalid_cases = [
            ("--work", "工作/目录"),
            ("--work", str(valid)),
            ("--work", "../outside.md"),
            ("--work", "原件/原始.md"),
            ("--work", "工作/软链接.md"),
            ("--work", "工作/有效.md", "--work", "工作/有效.md"),
            ("--work-list", "-"),
        ]
        for case in invalid_cases[:-1]:
            run_cli(self.root, "finish", "TASK", *case, expect=2)
        run_cli(
            self.root,
            "finish",
            "TASK",
            "--work-list",
            "-",
            stdin=json.dumps(["工作/有效.md", "工作/有效.md"], ensure_ascii=False),
            expect=2,
        )
        run_cli(self.root, "finish", "TASK", "--work", "工作/硬链接.md", expect=2)
        run_cli(self.root, "finish", "TASK", "--work", "原件/原始.md", expect=2)
        self.assertTrue(valid.exists())
        self.assertTrue(original.exists())
        self.assertTrue(outside.exists())

    def test_inventory_alone_never_grants_deletion(self) -> None:
        task = self.new_task()
        untouched = write(task / "工作" / "未列出.md")
        candidate = write(task / "工作" / "截图.png")
        preview = json_output(run_cli(self.root, "finish", "TASK"))
        self.assertEqual(preview["remove"], [])
        digest = preview["digest"]
        run_cli(self.root, "finish", "TASK", "--apply", digest, expect=2)
        run_cli(self.root, "finish", "TASK", "--work", "工作/截图.png", "--apply", digest, expect=2)
        self.assertTrue(untouched.exists())
        self.assertTrue(candidate.exists())

    def test_group_and_input_subfolders_cannot_be_used_as_task_roots(self) -> None:
        task = self.new_task()
        source = write(task / "原件" / "收到的附件" / "草稿.pdf")
        run_cli(self.root, "finish", "TASK/原件/收到的附件", "--work", "草稿.pdf", expect=2)
        for n in (1, 2):
            write(task / f"任务{n}" / "报告.docx")
        run_cli(self.root, "finish", "TASK", "--work", "任务2/报告.docx", expect=2)
        self.assertTrue(source.exists())

    def test_later_change_to_protected_original_blocks_deletion(self) -> None:
        task = self.new_task()
        source = write(task / "原件" / "原始.pdf")
        work = write(task / "产出" / "v1版本" / "中间产物" / "预览.pdf")
        args = ("finish", "TASK", "--work", work.relative_to(task).as_posix())
        preview = json_output(run_cli(self.root, *args))
        source.write_bytes(b"updated input")
        run_cli(self.root, *args, "--apply", preview["digest"], expect=2)
        self.assertTrue(work.exists())
        self.assertEqual(source.read_bytes(), b"updated input")


if __name__ == "__main__":
    unittest.main()
