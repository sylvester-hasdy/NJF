"""Unit tests for app_version.py."""

from __future__ import annotations

import io
import json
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


class FakeResponse:
    """Pengganti respons urllib untuk test (context manager)."""

    def __init__(self, body: str, status: int = 200) -> None:
        self._body = body.encode("utf-8")
        self.status = status

    def read(self) -> bytes:
        return self._body

    def __enter__(self) -> "FakeResponse":
        return self

    def __exit__(self, *_exc: object) -> None:
        return None


class TestGithubTokenSecurity(unittest.TestCase):
    def test_token_tidak_diambil_diam_diam_dari_gh_cli(self) -> None:
        with patch.object(av, "_load_env_value", return_value=""), patch.object(
            av, "_run_cmd", side_effect=AssertionError("tidak boleh memanggil gh auth token")
        ), patch.object(av.shutil, "which", return_value="/usr/bin/gh"):
            self.assertEqual(av._resolve_github_token(), "")

    def test_token_hanya_dari_konfigurasi_eksplisit(self) -> None:
        def only_github_token(key: str, _env_path: object = None) -> str:
            return {"GITHUB_TOKEN": "tok-abc"}.get(key, "")

        def only_gh_token(key: str, _env_path: object = None) -> str:
            return {"GH_TOKEN": "tok-xyz"}.get(key, "")

        with patch.object(av, "_load_env_value", side_effect=only_github_token):
            self.assertEqual(av._resolve_github_token(), "tok-abc")
        with patch.object(av, "_load_env_value", side_effect=only_gh_token):
            self.assertEqual(av._resolve_github_token(), "tok-xyz")

    def test_api_github_tidak_menaruh_token_di_argumen_proses(self) -> None:
        captured: list[object] = []

        def fake_urlopen(req: object, timeout: float | None = None) -> FakeResponse:
            captured.append(req)
            if "/commits/" in req.full_url:  # type: ignore[attr-defined]
                return FakeResponse(json.dumps({"sha": "abcdef1234567"}))
            return FakeResponse("1.2.3\n")

        with patch.object(av.subprocess, "run", side_effect=AssertionError("tidak boleh spawn proses")), patch.object(
            av.urllib.request, "urlopen", side_effect=fake_urlopen
        ):
            result = av._fetch_remote_via_github_api(repo="owner/repo", branch="master", token="SECRET-TOKEN")

        self.assertEqual(result, ("1.2.3", "abcdef1", ""))
        self.assertEqual(len(captured), 2)
        for req in captured:
            self.assertEqual(req.get_header("Authorization"), "Bearer SECRET-TOKEN")  # type: ignore[attr-defined]
            # Unredirected: tidak ikut dikirim ke host lain jika terjadi redirect.
            self.assertNotIn("Authorization", req.headers)  # type: ignore[attr-defined]
            self.assertTrue(req.full_url.startswith("https://api.github.com/"))  # type: ignore[attr-defined]

    def test_api_github_tanpa_token_tidak_mengirim_header_authorization(self) -> None:
        captured: list[object] = []

        def fake_urlopen(req: object, timeout: float | None = None) -> FakeResponse:
            captured.append(req)
            return FakeResponse(json.dumps({"sha": "abcdef1234567"}))

        with patch.object(av.urllib.request, "urlopen", side_effect=fake_urlopen):
            av._fetch_remote_via_github_api(repo="owner/repo", branch="master", token="")

        self.assertTrue(captured)
        for req in captured:
            self.assertIsNone(req.get_header("Authorization"))  # type: ignore[attr-defined]

    def test_api_github_http_error_melaporkan_pesan_github(self) -> None:
        err = av.urllib.error.HTTPError(
            "https://api.github.com/x", 404, "Not Found", {}, io.BytesIO(b'{"message": "Not Found"}')  # type: ignore[arg-type]
        )
        self.addCleanup(err.close)
        with patch.object(av.urllib.request, "urlopen", side_effect=err):
            ver, commit, error = av._fetch_remote_via_github_api(repo="owner/repo", branch="master")
        self.assertEqual((ver, commit), ("", ""))
        self.assertEqual(error, "GitHub API: Not Found")

    def test_api_github_gagal_jaringan_tidak_crash(self) -> None:
        boom = av.urllib.error.URLError("koneksi ditolak")
        with patch.object(av.urllib.request, "urlopen", side_effect=boom):
            ver, commit, error = av._fetch_remote_via_github_api(repo="owner/repo", branch="master", token="T")
        self.assertEqual((ver, commit), ("", ""))
        self.assertIn("koneksi ditolak", error)
        self.assertNotIn("T" * 5, error)


class TestRepoBranchValidation(unittest.TestCase):
    def test_slug_repo_valid_dan_tidak_valid(self) -> None:
        for ok in ("sylvester-hasdy/NJF", "a/b", "org_1/repo.name-2"):
            self.assertTrue(av.is_safe_repo_slug(ok), ok)
        for bad in ("", "no-slash", "a/b/c", "../x/y", "a/..", "a b/c", "a/b?x=1", "-x/y"):
            self.assertFalse(av.is_safe_repo_slug(bad), bad)

    def test_nama_branch_valid_dan_tidak_valid(self) -> None:
        for ok in ("master", "feature/skip-angsuran", "release-1.2.3", "worktree-skip-angsuran"):
            self.assertTrue(av.is_safe_branch(ok), ok)
        for bad in ("", "--upload-pack=calc", "-x", "a..b", "a b", "a;b", "a\nb", "/abs"):
            self.assertFalse(av.is_safe_branch(bad), bad)

    def test_check_latest_version_menolak_konfigurasi_tidak_aman_tanpa_menjalankan_git_atau_api(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            tmp_dir = Path(tmp)
            (tmp_dir / "VERSION").write_text("1.0.0\n", encoding="utf-8")
            (tmp_dir / ".git").mkdir()

            def env(key: str, _env_path: object = None) -> str:
                return {"APP_GITHUB_BRANCH": "--upload-pack=calc"}.get(key, "")

            with patch.object(av, "_load_env_value", side_effect=env), patch.object(
                av, "_fetch_remote_via_git", side_effect=AssertionError("git tidak boleh dipanggil")
            ), patch.object(av, "_fetch_remote_via_github_api", side_effect=AssertionError("API tidak boleh dipanggil")):
                res = av.check_latest_version(repo_dir=tmp_dir)

            self.assertEqual(res.status, "unknown")
            self.assertIn("APP_GITHUB_BRANCH", res.message)


if __name__ == "__main__":
    unittest.main()
