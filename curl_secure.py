"""Pembangun & pelaksana perintah curl yang menjaga rahasia TIDAK masuk argumen proses.

Argumen proses (command line) bisa dibaca proses/pengguna lain di mesin yang sama (Task Manager,
`ps`, `Get-CimInstance Win32_Process`). Karena itu token, cookie, header tambahan, dan body
request (termasuk password login) dikirim ke curl lewat STDIN sebagai file konfigurasi
(`curl -K -`), sesuai anjuran manual curl untuk menyembunyikan opsi dari tabel proses.

Dipakai bersama oleh check_contracts.py dan check_contract_status.py (satu implementasi, tidak
ada salinan ganda yang bisa menyimpang).
"""

from __future__ import annotations

import json
import re
import subprocess
from typing import Any, Iterable

SENSITIVE_BODY_KEYS = frozenset({"password", "passwd", "pass", "secret", "token", "access_token", "authorization"})
MASK = "***"


class CurlCommand(list):  # list[str]
    """Argumen curl (argv) + konfigurasi rahasia yang harus dikirim lewat stdin.

    Berperilaku seperti list argv biasa; jangan dijalankan langsung dengan subprocess tanpa
    `stdin_config` (gunakan `run_curl`), karena header/body rahasia ada di sana.
    """

    def __init__(
        self,
        argv: Iterable[str],
        secret_headers: Iterable[str] = (),
        body: str | None = None,
    ) -> None:
        super().__init__(argv)
        self.secret_headers: tuple[str, ...] = tuple(secret_headers)
        self.body = body
        # Dihitung di sini agar nilai tidak valid (mis. CR/LF) gagal cepat saat dibangun.
        self.stdin_config = build_stdin_config(self.secret_headers, body)


def quote_config_value(value: str) -> str:
    """Bungkus nilai untuk file konfigurasi curl (`-K`).

    Di dalam tanda kutip curl hanya mengenal escape \\\\, \\", \\t, \\n, \\r, \\v dan MEMBUANG backslash
    sebelum huruf lain; maka backslash dan tanda kutip harus di-escape agar nilai (mis. JSON berisi
    \\u00e9) tiba utuh. Karakter kontrol (CR/LF, dll.) ditolak untuk mencegah injeksi header/opsi.
    Pesan error sengaja tidak memuat nilainya (bisa berupa rahasia).
    """
    if any(ord(ch) < 32 or ord(ch) == 127 for ch in value):
        raise ValueError("Nilai mengandung karakter kontrol (mis. CR/LF) dan tidak boleh dikirim ke curl.")
    return '"' + value.replace("\\", "\\\\").replace('"', '\\"') + '"'


def build_stdin_config(headers: Iterable[str], body: str | None) -> str:
    """Susun konfigurasi curl (satu opsi per baris) untuk dikirim lewat stdin."""
    lines: list[str] = []
    for header in headers:
        if header.lstrip().startswith("@"):
            # `-H @file` membuat curl membaca header dari file lokal; bukan perilaku yang diinginkan.
            raise ValueError("Header tidak boleh diawali '@' (curl akan membaca file lokal).")
        lines.append(f"header = {quote_config_value(header)}")
    if body is not None:
        # data-raw: nilai berawalan '@' diperlakukan sebagai teks biasa, bukan nama file.
        lines.append(f"data-raw = {quote_config_value(body)}")
    return "\n".join(lines) + "\n"


def build_curl_command(
    curl_bin: str,
    api_url: str,
    payload: dict[str, Any],
    token: str = "",
    cookie: str = "",
    extra_headers: list[str] | None = None,
    timeout: int = 30,
    insecure: bool = False,
) -> CurlCommand:
    """Bangun perintah curl POST JSON. Rahasia (Authorization, Cookie, header tambahan, body) ke stdin."""
    argv = [
        curl_bin,
        "-sS",
        "-X",
        "POST",
        api_url,
        "--max-time",
        str(timeout),
        "-H",
        "Content-Type: application/json",
        "-H",
        "Accept: application/json",
    ]
    secret_headers: list[str] = []
    if token:
        clean_token = token.strip()
        if not clean_token.lower().startswith("bearer "):
            clean_token = f"Bearer {clean_token}"
        secret_headers.append(f"Authorization: {clean_token}")
    if cookie:
        secret_headers.append(f"Cookie: {cookie.strip()}")
    for header in extra_headers or []:
        if header.strip():
            secret_headers.append(header.strip())
    if insecure:
        argv.append("-k")
    argv.extend(["-K", "-", "-w", "\n__HTTP_CODE__:%{http_code}"])
    return CurlCommand(argv, secret_headers, json.dumps(payload, separators=(",", ":")))


def run_curl(cmd: list[str]) -> subprocess.CompletedProcess[str]:
    """Jalankan perintah curl; konfigurasi rahasia (jika ada) dikirim lewat stdin, bukan argumen."""
    stdin_config = getattr(cmd, "stdin_config", "")
    return subprocess.run(
        cmd,
        input=stdin_config or None,
        capture_output=True,
        text=True,
        encoding="utf-8",
        errors="replace",
        check=False,
    )


def _mask_json(node: Any) -> Any:
    if isinstance(node, dict):
        return {k: (MASK if str(k).lower() in SENSITIVE_BODY_KEYS else _mask_json(v)) for k, v in node.items()}
    if isinstance(node, list):
        return [_mask_json(item) for item in node]
    return node


def _mask_header(header: str) -> str:
    name, sep, _value = header.partition(":")
    return f"{name}: {MASK}" if sep else MASK


def _mask_body(body: str) -> str:
    try:
        return json.dumps(_mask_json(json.loads(body)), separators=(",", ":"))
    except ValueError:
        return MASK  # bukan JSON: jangan tampilkan apa pun


_SHELL_SPECIAL = re.compile(r'[\s"{}]')


def format_curl_preview(cmd: list[str], show_secrets: bool = False) -> str:
    """Format perintah curl agar mudah dibaca. Rahasia di stdin disamarkan kecuali `show_secrets`."""
    parts: list[str] = []
    skip_marker = False
    for part in cmd:
        if skip_marker:
            skip_marker = False
            continue
        if part == "-w":
            skip_marker = True
            continue
        if _SHELL_SPECIAL.search(part):
            parts.append('"' + part.replace('"', '\\"') + '"')
        else:
            parts.append(part)
    lines = [" ".join(parts)]

    secret_headers: tuple[str, ...] = getattr(cmd, "secret_headers", ())
    body: str | None = getattr(cmd, "body", None)
    if secret_headers or body is not None:
        lines.append("# Rahasia dikirim lewat stdin (curl -K -), tidak terlihat di daftar proses:")
        if show_secrets:
            lines.append(getattr(cmd, "stdin_config", "").rstrip("\n"))
        else:
            masked_headers = [_mask_header(h) for h in secret_headers]
            masked_body = _mask_body(body) if body is not None else None
            lines.append(build_stdin_config(masked_headers, masked_body).rstrip("\n"))
    return "\n".join(lines)
