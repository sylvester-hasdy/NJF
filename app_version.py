#!/usr/bin/env python3
"""Manajemen versi aplikasi dan pengecekan versi terbaru terhadap repository GitHub."""

from __future__ import annotations

import argparse
import json
import os
import re
import shutil
import subprocess
import sys
import urllib.error
import urllib.parse
import urllib.request
from dataclasses import dataclass
from pathlib import Path
from typing import Any

BASE_DIR = Path(__file__).resolve().parent
VERSION_FILE = BASE_DIR / "VERSION"
DEFAULT_REPO = "sylvester-hasdy/NJF"
DEFAULT_BRANCH = "master"
GITHUB_API_BASE = "https://api.github.com"
SEMVER_RE = re.compile(r"^v?(\d+)\.(\d+)\.(\d+)(?:[-+].*)?$")
_REPO_SLUG_RE = re.compile(r"[A-Za-z0-9_][A-Za-z0-9_.-]*/[A-Za-z0-9_][A-Za-z0-9_.-]*")
_BRANCH_RE = re.compile(r"[A-Za-z0-9_][A-Za-z0-9_./-]*")


def is_safe_repo_slug(value: str) -> bool:
    """True jika `value` berbentuk 'owner/repo' tanpa karakter yang bisa mengubah URL/argumen."""
    return bool(_REPO_SLUG_RE.fullmatch(value))


def is_safe_branch(value: str) -> bool:
    """True jika nama branch aman dipakai sebagai argumen git dan bagian URL (tidak diawali '-', tanpa '..')."""
    return bool(_BRANCH_RE.fullmatch(value)) and ".." not in value


@dataclass(frozen=True)
class VersionStatus:
    """Hasil perbandingan versi lokal terhadap versi terbaru di remote/GitHub."""

    local_version: str
    local_commit: str
    remote_version: str
    remote_commit: str
    status: str  # "up_to_date" | "outdated" | "ahead" | "unknown"
    message: str
    source: str
    dirty: bool = False

    def to_dict(self) -> dict[str, Any]:
        return {
            "local_version": self.local_version,
            "local_commit": self.local_commit,
            "remote_version": self.remote_version,
            "remote_commit": self.remote_commit,
            "status": self.status,
            "is_latest": self.status == "up_to_date",
            "dirty": self.dirty,
            "source": self.source,
            "message": self.message,
        }


def get_local_version(version_file: Path = VERSION_FILE) -> str:
    """Baca versi SemVer dari file VERSION."""
    if version_file.is_file():
        text = version_file.read_text(encoding="utf-8").strip()
        if text:
            return text.lstrip("v")
    return "0.0.0"


def parse_semver(version: str) -> tuple[int, int, int] | None:
    """Konversi string versi 'v1.2.3' menjadi tuple (1, 2, 3)."""
    match = SEMVER_RE.match(version.strip())
    if not match:
        return None
    return int(match.group(1)), int(match.group(2)), int(match.group(3))


def compare_semver(local_ver: str, remote_ver: str) -> int | None:
    """Bandingkan versi lokal vs remote (-1: lokal lebih lama, 0: sama, 1: lokal lebih baru)."""
    a = parse_semver(local_ver)
    b = parse_semver(remote_ver)
    if a is None or b is None:
        return None
    if a < b:
        return -1
    if a > b:
        return 1
    return 0


def _run_cmd(cmd: list[str], cwd: Path = BASE_DIR, timeout: int = 10) -> tuple[int, str, str]:
    """Jalankan subprocess secara aman dengan timeout."""
    try:
        proc = subprocess.run(
            cmd,
            cwd=str(cwd),
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="replace",
            timeout=timeout,
            check=False,
        )
        return proc.returncode, proc.stdout.strip(), proc.stderr.strip()
    except (OSError, subprocess.TimeoutExpired) as exc:
        return 1, "", str(exc)


def get_local_git_info(repo_dir: Path = BASE_DIR) -> tuple[str, bool]:
    """Ambil commit hash pendek lokal dan status dirty working tree."""
    if not shutil.which("git") or not (repo_dir / ".git").exists():
        return "", False
    rc, commit, _ = _run_cmd(["git", "rev-parse", "--short", "HEAD"], cwd=repo_dir, timeout=5)
    local_commit = commit if rc == 0 else ""
    rc_st, st_out, _ = _run_cmd(["git", "status", "--porcelain"], cwd=repo_dir, timeout=5)
    dirty = bool(st_out) if rc_st == 0 else False
    return local_commit, dirty


def _load_env_value(key: str, env_path: Path = BASE_DIR / ".env") -> str:
    """Baca nilai dari environment variable atau file .env lokal."""
    if os.environ.get(key):
        return os.environ[key].strip()
    if env_path.is_file():
        for raw_line in env_path.read_text(encoding="utf-8").splitlines():
            line = raw_line.strip()
            if not line or line.startswith("#") or "=" not in line:
                continue
            k, v = line.split("=", 1)
            if k.strip() == key:
                return v.strip().strip('"').strip("'")
    return ""


def _resolve_github_token() -> str:
    """Ambil GitHub token hanya dari konfigurasi eksplisit (GITHUB_TOKEN / GH_TOKEN di env atau .env).

    Sengaja TIDAK mengambil token dari `gh auth token`: kredensial akun lain tidak boleh terpakai
    diam-diam. Untuk repo publik token tidak diperlukan.
    """
    return _load_env_value("GITHUB_TOKEN") or _load_env_value("GH_TOKEN")


def _fetch_remote_via_git(
    repo_dir: Path = BASE_DIR,
    remote: str = "origin",
    branch: str = DEFAULT_BRANCH,
) -> tuple[str, str, str]:
    """Ambil versi & commit remote menggunakan git ls-remote / git fetch."""
    if not shutil.which("git") or not (repo_dir / ".git").exists():
        return "", "", "git tidak tersedia"

    rc, ls_out, ls_err = _run_cmd(["git", "ls-remote", "--heads", "--tags", remote], cwd=repo_dir, timeout=10)
    if rc != 0:
        return "", "", ls_err or "gagal menghubungi remote git"

    remote_commit = ""
    best_tag_tuple: tuple[int, int, int] | None = None
    best_tag_ver = ""
    target_ref = f"refs/heads/{branch}"

    for line in ls_out.splitlines():
        parts = line.split()
        if len(parts) < 2:
            continue
        sha, ref = parts[0], parts[1]
        if ref == target_ref:
            remote_commit = sha[:7]
        elif ref.startswith("refs/tags/") and not ref.endswith("^{}"):
            tag_name = ref[len("refs/tags/") :]
            parsed = parse_semver(tag_name)
            if parsed and (best_tag_tuple is None or parsed > best_tag_tuple):
                best_tag_tuple = parsed
                best_tag_ver = f"{parsed[0]}.{parsed[1]}.{parsed[2]}"

    # Coba baca isi file VERSION di remote jika fetch cepat berhasil
    remote_version = best_tag_ver
    rc_f, _, _ = _run_cmd(["git", "fetch", remote, branch, "--quiet"], cwd=repo_dir, timeout=10)
    if rc_f == 0:
        rc_v, ver_out, _ = _run_cmd(["git", "show", f"{remote}/{branch}:VERSION"], cwd=repo_dir, timeout=5)
        if rc_v == 0 and parse_semver(ver_out):
            ver_clean = ver_out.strip().lstrip("v")
            cmp_res = compare_semver(ver_clean, remote_version) if remote_version else 1
            if cmp_res is None or cmp_res >= 0:
                remote_version = ver_clean

    return remote_version, remote_commit, ""


def _github_get(path: str, accept: str, token: str = "", timeout: int = 10) -> tuple[int, str, str]:
    """GET ke api.github.com di dalam proses ini (tanpa subprocess), mengembalikan (status, body, error).

    Token hanya ada di memori: tidak pernah menjadi argumen proses (terlihat lewat daftar proses),
    dan dipasang sebagai unredirected header agar tidak ikut diteruskan jika terjadi redirect.
    Status 0 berarti gagal terhubung (pesan ada di `error`).
    """
    request = urllib.request.Request(
        f"{GITHUB_API_BASE}{path}",
        headers={"Accept": accept, "User-Agent": "NJF-Contract-Checker"},
    )
    if token:
        request.add_unredirected_header("Authorization", f"Bearer {token}")
    try:
        with urllib.request.urlopen(request, timeout=timeout) as response:
            return response.status, response.read().decode("utf-8", errors="replace"), ""
    except urllib.error.HTTPError as exc:
        try:
            body = exc.read().decode("utf-8", errors="replace")
        except OSError:
            body = ""
        finally:
            exc.close()
        return exc.code, body, ""
    except (urllib.error.URLError, OSError) as exc:
        return 0, "", str(getattr(exc, "reason", None) or exc)


def _fetch_remote_via_github_api(
    repo: str = DEFAULT_REPO,
    branch: str = DEFAULT_BRANCH,
    token: str = "",
) -> tuple[str, str, str]:
    """Ambil versi file VERSION dan commit terbaru dari GitHub REST API."""
    # 1. Cek commit terbaru di branch
    status, body, err = _github_get(
        f"/repos/{repo}/commits/{urllib.parse.quote(branch, safe='/')}",
        "application/vnd.github+json",
        token,
    )
    if status == 0:
        return "", "", err

    remote_commit = ""
    try:
        data = json.loads(body) if body else None
    except json.JSONDecodeError:
        data = None
    if isinstance(data, dict):
        if isinstance(data.get("sha"), str):
            remote_commit = data["sha"][:7]
        elif "message" in data:
            return "", "", f"GitHub API: {data['message']}"

    # 2. Cek file VERSION di branch
    status_v, body_v, _ = _github_get(
        f"/repos/{repo}/contents/VERSION?ref={urllib.parse.quote(branch, safe='')}",
        "application/vnd.github.raw+json",
        token,
    )
    remote_version = ""
    if status_v == 200 and parse_semver(body_v.strip()):
        remote_version = body_v.strip().lstrip("v")

    if not remote_commit and not remote_version:
        return "", "", "Gagal membaca versi dari GitHub API"
    return remote_version, remote_commit, ""


def evaluate_version_status(
    local_version: str,
    local_commit: str,
    remote_version: str,
    remote_commit: str,
    source: str,
    dirty: bool = False,
    error: str = "",
) -> VersionStatus:
    """Evaluasi apakah aplikasi lokal sudah sama dengan versi terakhir."""
    if error and not remote_version and not remote_commit:
        return VersionStatus(
            local_version=local_version,
            local_commit=local_commit,
            remote_version="",
            remote_commit="",
            status="unknown",
            dirty=dirty,
            source=source,
            message=f"Versi lokal v{local_version} — gagal cek versi terbaru ({error}).",
        )

    semver_cmp = compare_semver(local_version, remote_version) if remote_version else None
    if semver_cmp == -1:
        return VersionStatus(
            local_version=local_version,
            local_commit=local_commit,
            remote_version=remote_version,
            remote_commit=remote_commit,
            status="outdated",
            dirty=dirty,
            source=source,
            message=(
                f"Update tersedia! Lokal: v{local_version} ({local_commit or '-'}) "
                f"-> Terbaru: v{remote_version} ({remote_commit or '-'}). Jalankan 'git pull'."
            ),
        )
    if semver_cmp == 1:
        return VersionStatus(
            local_version=local_version,
            local_commit=local_commit,
            remote_version=remote_version,
            remote_commit=remote_commit,
            status="ahead",
            dirty=dirty,
            source=source,
            message=f"Versi lokal v{local_version} lebih baru dari remote v{remote_version}.",
        )

    # SemVer sama (atau remote tidak punya file VERSION/tag): bandingkan commit SHA bila tersedia
    if local_commit and remote_commit:
        if local_commit == remote_commit:
            dirty_note = " (ada perubahan lokal belum di-commit)" if dirty else ""
            return VersionStatus(
                local_version=local_version,
                local_commit=local_commit,
                remote_version=remote_version or local_version,
                remote_commit=remote_commit,
                status="up_to_date",
                dirty=dirty,
                source=source,
                message=f"Sudah versi terbaru: v{local_version} (commit {local_commit}){dirty_note}.",
            )
        return VersionStatus(
            local_version=local_version,
            local_commit=local_commit,
            remote_version=remote_version or local_version,
            remote_commit=remote_commit,
            status="outdated",
            dirty=dirty,
            source=source,
            message=(
                f"Ada commit baru di GitHub! Lokal: v{local_version} ({local_commit}) "
                f"!= Terbaru: v{remote_version or local_version} ({remote_commit}). Jalankan 'git pull'."
            ),
        )

    if semver_cmp == 0:
        return VersionStatus(
            local_version=local_version,
            local_commit=local_commit,
            remote_version=remote_version,
            remote_commit=remote_commit,
            status="up_to_date",
            dirty=dirty,
            source=source,
            message=f"Sudah versi terbaru: v{local_version}.",
        )

    return VersionStatus(
        local_version=local_version,
        local_commit=local_commit,
        remote_version=remote_version,
        remote_commit=remote_commit,
        status="unknown",
        dirty=dirty,
        source=source,
        message=f"Versi lokal v{local_version}; versi remote belum dapat dipastikan.",
    )


def check_latest_version(
    repo_dir: Path = BASE_DIR,
    repo: str = DEFAULT_REPO,
    branch: str = DEFAULT_BRANCH,
) -> VersionStatus:
    """Periksa versi lokal vs versi terbaru di GitHub (via git remote atau GitHub API)."""
    local_version = get_local_version(repo_dir / "VERSION")
    local_commit, dirty = get_local_git_info(repo_dir)

    repo_slug = _load_env_value("APP_GITHUB_REPO", repo_dir / ".env") or repo
    branch_name = _load_env_value("APP_GITHUB_BRANCH", repo_dir / ".env") or branch

    # Nilai dari .env/env dipakai sebagai argumen git dan bagian URL: tolak yang tidak aman.
    for env_name, env_value, is_safe in (
        ("APP_GITHUB_REPO", repo_slug, is_safe_repo_slug),
        ("APP_GITHUB_BRANCH", branch_name, is_safe_branch),
    ):
        if not is_safe(env_value):
            return evaluate_version_status(
                local_version=local_version,
                local_commit=local_commit,
                remote_version="",
                remote_commit="",
                source="offline",
                dirty=dirty,
                error=f"{env_name} tidak valid: {env_value!r}",
            )

    # Prioritaskan git remote jika folder ini adalah git repo
    if (repo_dir / ".git").exists() and shutil.which("git"):
        r_ver, r_commit, r_err = _fetch_remote_via_git(repo_dir=repo_dir, branch=branch_name)
        if r_ver or r_commit:
            return evaluate_version_status(
                local_version=local_version,
                local_commit=local_commit,
                remote_version=r_ver,
                remote_commit=r_commit,
                source="git-remote",
                dirty=dirty,
            )
    else:
        r_err = "bukan git repository"

    # Fallback ke GitHub REST API (token opsional, hanya dari GITHUB_TOKEN / GH_TOKEN yang dikonfigurasi eksplisit)
    token = _resolve_github_token()
    api_ver, api_commit, api_err = _fetch_remote_via_github_api(repo=repo_slug, branch=branch_name, token=token)
    if api_ver or api_commit:
        return evaluate_version_status(
            local_version=local_version,
            local_commit=local_commit,
            remote_version=api_ver,
            remote_commit=api_commit,
            source="github-api",
            dirty=dirty,
        )

    combined_err = api_err or r_err
    return evaluate_version_status(
        local_version=local_version,
        local_commit=local_commit,
        remote_version="",
        remote_commit="",
        source="offline",
        dirty=dirty,
        error=combined_err,
    )


def bump_version(part: str, version_file: Path = VERSION_FILE) -> str:
    """Naikkan versi di file VERSION (major, minor, atau patch)."""
    current = get_local_version(version_file)
    parsed = parse_semver(current)
    if parsed is None:
        raise ValueError(f"Format VERSION tidak valid: {current!r}")
    major, minor, patch = parsed
    if part == "major":
        major, minor, patch = major + 1, 0, 0
    elif part == "minor":
        minor, patch = minor + 1, 0
    elif part == "patch":
        patch += 1
    else:
        raise ValueError("Bagian bump harus 'major', 'minor', atau 'patch'.")
    new_ver = f"{major}.{minor}.{patch}"
    version_file.write_text(new_ver + "\n", encoding="utf-8")
    return new_ver


APP_VERSION = get_local_version()


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="Cek versi aplikasi lokal terhadap versi terbaru di GitHub.")
    parser.add_argument("--json", action="store_true", help="Output status versi dalam format JSON.")
    parser.add_argument("--local-only", action="store_true", help="Tampilkan versi lokal saja tanpa cek remote.")
    parser.add_argument("--bump", choices=("major", "minor", "patch"), help="Naikkan nomor versi di file VERSION.")
    args = parser.parse_args(argv)

    if args.bump:
        new_ver = bump_version(args.bump)
        print(f"Versi diperbarui menjadi v{new_ver}")
        return 0

    if args.local_only:
        ver = get_local_version()
        commit, dirty = get_local_git_info()
        info = {"local_version": ver, "local_commit": commit, "dirty": dirty}
        print(json.dumps(info, indent=2) if args.json else f"v{ver} ({commit or 'no-git'})")
        return 0

    result = check_latest_version()
    if args.json:
        print(json.dumps(result.to_dict(), indent=2, ensure_ascii=False))
    else:
        print(f"Versi Lokal   : v{result.local_version} ({result.local_commit or '-'})")
        print(f"Versi Terbaru : v{result.remote_version or '-'} ({result.remote_commit or '-'})")
        print(f"Status        : {result.status}")
        print(f"Keterangan    : {result.message}")
    return 0 if result.status in ("up_to_date", "ahead") else 1


if __name__ == "__main__":
    raise SystemExit(main())
