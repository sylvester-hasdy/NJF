"""Unit tests for app_version.py."""

from __future__ import annotations

import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

import app_version as av


class TestAppVersion(unittest.TestCase):
    def test_parse_and_compare_semver(self) -> None:
        self.assertEqual(av.parse_semver("1.0.0"), (1, 0, 0))
        self.assertEqual(av.parse_semver("v2.10.3"), (2, 10, 3))
        self.assertIsNone(av.parse_semver("invalid"))

        self.assertEqual(av.compare_semver("1.0.0", "1.0.0"), 0)
        self.assertEqual(av.compare_semver("1.0.0", "1.0.1"), -1)
        self.assertEqual(av.compare_semver("1.2.0", "1.1.9"), 1)

    def test_evaluate_version_status_cases(self) -> None:
        up_to_date = av.evaluate_version_status("1.0.0", "abc1234", "1.0.0", "abc1234", "git-remote")
        self.assertEqual(up_to_date.status, "up_to_date")
        self.assertTrue(up_to_date.to_dict()["is_latest"])

        outdated_ver = av.evaluate_version_status("1.0.0", "abc1234", "1.1.0", "def5678", "git-remote")
        self.assertEqual(outdated_ver.status, "outdated")
        self.assertFalse(outdated_ver.to_dict()["is_latest"])

        outdated_commit = av.evaluate_version_status("1.0.0", "abc1234", "1.0.0", "def5678", "git-remote")
        self.assertEqual(outdated_commit.status, "outdated")

        ahead = av.evaluate_version_status("1.2.0", "def5678", "1.0.0", "abc1234", "git-remote")
        self.assertEqual(ahead.status, "ahead")

        unknown = av.evaluate_version_status("1.0.0", "abc1234", "", "", "offline", error="timeout")
        self.assertEqual(unknown.status, "unknown")

    def test_bump_version(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            vf = Path(tmp) / "VERSION"
            vf.write_text("1.0.0\n", encoding="utf-8")
            self.assertEqual(av.bump_version("patch", vf), "1.0.1")
            self.assertEqual(av.bump_version("minor", vf), "1.1.0")
            self.assertEqual(av.bump_version("major", vf), "2.0.0")

    def test_check_latest_version_falls_back_to_github_api_when_no_git(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            tmp_dir = Path(tmp)
            (tmp_dir / "VERSION").write_text("1.0.0\n", encoding="utf-8")

            with patch.object(
                av, "_fetch_remote_via_github_api", return_value=("1.1.0", "999aaaa", "")
            ), patch.object(av, "_resolve_github_token", return_value="tok"):
                res = av.check_latest_version(repo_dir=tmp_dir)

            self.assertEqual(res.status, "outdated")
            self.assertEqual(res.remote_version, "1.1.0")
            self.assertEqual(res.source, "github-api")


if __name__ == "__main__":
    unittest.main()
