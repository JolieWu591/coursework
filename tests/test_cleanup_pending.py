# -*- coding: utf-8 -*-
"""Regression tests for scripts/cleanup_pending.py channel contract and cmd_apply."""
import argparse
import os
import subprocess
import sys
import tempfile
import unittest
from unittest import mock

REPO_ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, os.path.join(REPO_ROOT, "scripts"))

import cleanup_pending  # noqa: E402


def _make_workspace_with_target(tmp_dir):
    target = os.path.join(tmp_dir, "temp_artifact.tmp")
    with open(target, "w", encoding="utf-8") as f:
        f.write("demo")
    add_args = argparse.Namespace(
        workspace=tmp_dir, path=target, kind="temp", why="test cleanup"
    )
    assert cleanup_pending.cmd_add(add_args) == 0
    return target


class TestCleanupPendingApply(unittest.TestCase):
    def test_windows_recycle_channel_marks_manifest_deleted(self):
        with tempfile.TemporaryDirectory() as tmp:
            _make_workspace_with_target(tmp)
            fake_proc = subprocess.CompletedProcess(
                args=["powershell"], returncode=0, stdout="sent to recycle bin\n", stderr=""
            )
            with mock.patch.dict(os.environ, {}, clear=False), \
                 mock.patch.object(cleanup_pending.shutil, "which", return_value=None), \
                 mock.patch.object(cleanup_pending.os, "name", "nt"), \
                 mock.patch.object(cleanup_pending.subprocess, "run", return_value=fake_proc):
                os.environ.pop("TRASH_CMD", None)
                rc = cleanup_pending.cmd_apply(argparse.Namespace(workspace=tmp))

            self.assertEqual(rc, 0)
            data = cleanup_pending.load(tmp)
            self.assertEqual(data["status"], "deleted")
            self.assertTrue(data["items"][0].get("deleted_at"))

    def test_cli_trash_cmd_channel_marks_manifest_deleted(self):
        with tempfile.TemporaryDirectory() as tmp:
            _make_workspace_with_target(tmp)
            fake_proc = subprocess.CompletedProcess(
                args=["my-trash"], returncode=0, stdout="trashed\n", stderr=""
            )
            with mock.patch.dict(os.environ, {"TRASH_CMD": "my-trash"}, clear=False), \
                 mock.patch.object(cleanup_pending.shutil, "which", return_value=None), \
                 mock.patch.object(cleanup_pending.os, "name", "posix"), \
                 mock.patch.object(cleanup_pending.subprocess, "run", return_value=fake_proc):
                rc = cleanup_pending.cmd_apply(argparse.Namespace(workspace=tmp))

            self.assertEqual(rc, 0)
            data = cleanup_pending.load(tmp)
            self.assertEqual(data["status"], "deleted")
            self.assertTrue(data["items"][0].get("deleted_at"))

    def test_fallback_to_next_channel_when_first_fails(self):
        with tempfile.TemporaryDirectory() as tmp:
            _make_workspace_with_target(tmp)
            fail_proc = subprocess.CompletedProcess(
                args=["my-trash"], returncode=1, stdout="", stderr="failed"
            )
            ok_proc = subprocess.CompletedProcess(
                args=["powershell"], returncode=0, stdout="sent to recycle bin\n", stderr=""
            )
            with mock.patch.dict(os.environ, {"TRASH_CMD": "my-trash"}, clear=False), \
                 mock.patch.object(cleanup_pending.shutil, "which", return_value=None), \
                 mock.patch.object(cleanup_pending.os, "name", "nt"), \
                 mock.patch.object(cleanup_pending.subprocess, "run", side_effect=[fail_proc, ok_proc]):
                rc = cleanup_pending.cmd_apply(argparse.Namespace(workspace=tmp))

            self.assertEqual(rc, 0)
            data = cleanup_pending.load(tmp)
            self.assertEqual(data["status"], "deleted")

    def test_all_channels_fail_keeps_manifest_kept(self):
        with tempfile.TemporaryDirectory() as tmp:
            _make_workspace_with_target(tmp)
            fail_proc = subprocess.CompletedProcess(
                args=["my-trash"], returncode=2, stdout="", stderr="permission denied"
            )
            with mock.patch.dict(os.environ, {"TRASH_CMD": "my-trash"}, clear=False), \
                 mock.patch.object(cleanup_pending.shutil, "which", return_value=None), \
                 mock.patch.object(cleanup_pending.os, "name", "posix"), \
                 mock.patch.object(cleanup_pending.subprocess, "run", return_value=fail_proc):
                rc = cleanup_pending.cmd_apply(argparse.Namespace(workspace=tmp))

            self.assertEqual(rc, 1)
            data = cleanup_pending.load(tmp)
            self.assertEqual(data["status"], "kept")
            self.assertNotIn("deleted_at", data["items"][0])


if __name__ == "__main__":
    unittest.main()
