#!/usr/bin/env python3
"""Cek kesesuaian SCHD NO pada Excel terhadap API contract-status/detail menggunakan curl."""

from __future__ import annotations

import argparse
import csv
import json
import os
import shutil
import subprocess
import sys
import time
from concurrent.futures import ThreadPoolExecutor, as_completed
from dataclasses import dataclass
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.styles import Font

from app_version import APP_VERSION, check_latest_version

DEFAULT_API_URL = "https://jointfinance.adira.co.id/api/v1/lms/report/contract-status/detail"
DEFAULT_FUNDING_API_URL = "https://jointfinance.adira.co.id/api/v1/lms/funding/report/contract-status/detail"
STATUS_MATCH = "double"
STATUS_NOT_FOUND = "tidak di temukan"


@dataclass(frozen=True)
class ApiResult:
    """Hasil pemanggilan API untuk satu CONT_NO."""

    cont_no: str
    ok: bool
    http_code: int
    installment_numbers: frozenset[str]
    raw_json: Any = None
    error: str = ""
    is_funding: bool | None = None
    source_url: str = ""


def load_dotenv(env_path: Path) -> dict[str, str]:
    """Muat file .env sederhana tanpa dependensi eksternal."""
    values: dict[str, str] = {}
    if not env_path.is_file():
        return values
    for raw_line in env_path.read_text(encoding="utf-8").splitlines():
        line = raw_line.strip()
        if not line or line.startswith("#") or "=" not in line:
            continue
        key, val = line.split("=", 1)
        key = key.strip()
        val = val.strip().strip('"').strip("'")
        if key:
            values[key] = val
    return values


def normalize_cell_value(value: Any) -> str:
    """Normalisasi nilai sel Excel/CSV menjadi string bersih tanpa .0 berlebih."""
    if value is None:
        return ""
    if isinstance(value, bool):
        return str(value)
    if isinstance(value, int):
        return str(value)
    if isinstance(value, float):
        return str(int(value)) if value.is_integer() else str(value)
    return str(value).strip()


def normalize_schedule_number(value: Any) -> str:
    """Normalisasi nomor angsuran/schedule agar perbandingan konsisten (mis. 7 == '7' == '07')."""
    text = normalize_cell_value(value)
    if not text:
        return ""
    if text.isdigit():
        return str(int(text))
    return text


def build_payload(cont_no: str) -> dict[str, Any]:
    """Bangun payload JSON sesuai spesifikasi API Adira Joint Finance."""
    return {
        "filter": [
            {
                "fieldName": "d.CONT_NO",
                "value": cont_no,
                "dataType": "STRING",
                "operation": "EQUALS",
            }
        ]
    }


def extract_is_funding(node: Any) -> bool | None:
    """Ekstrak nilai boolean isFunding dari JSON response."""
    if isinstance(node, dict):
        for key, val in node.items():
            if key.lower() == "isfunding":
                if isinstance(val, bool):
                    return val
                if isinstance(val, str):
                    low = val.strip().lower()
                    if low == "true":
                        return True
                    if low == "false":
                        return False
                if isinstance(val, (int, float)):
                    return bool(val)
        for val in node.values():
            if isinstance(val, (dict, list)):
                nested = extract_is_funding(val)
                if nested is not None:
                    return nested
    elif isinstance(node, list):
        for item in node:
            nested = extract_is_funding(item)
            if nested is not None:
                return nested
    return None


def extract_installment_numbers(node: Any) -> set[str]:
    """Ekstrak seluruh installmentNumber dari field contractualFlow di dalam JSON response."""
    found: set[str] = set()

    def _collect_from_flow(flow_node: Any) -> None:
        items = flow_node if isinstance(flow_node, list) else [flow_node]
        for item in items:
            if not isinstance(item, dict):
                continue
            for key, val in item.items():
                if key.lower() == "installmentnumber":
                    norm = normalize_schedule_number(val)
                    if norm:
                        found.add(norm)

    def _walk(current: Any) -> None:
        if isinstance(current, dict):
            for key, val in current.items():
                if key.lower() == "contractualflow":
                    _collect_from_flow(val)
                else:
                    _walk(val)
        elif isinstance(current, list):
            for item in current:
                _walk(item)

    _walk(node)
    return found


def resolve_curl_binary() -> str:
    """Cari binary curl (curl.exe di Windows atau curl di OS lain)."""
    for candidate in ("curl.exe", "curl"):
        resolved = shutil.which(candidate)
        if resolved:
            return resolved
    raise FileNotFoundError("Binary 'curl' tidak ditemukan di PATH sistem.")


def build_curl_command(
    curl_bin: str,
    api_url: str,
    payload: dict[str, Any],
    token: str = "",
    cookie: str = "",
    extra_headers: list[str] | None = None,
    timeout: int = 30,
    insecure: bool = False,
) -> list[str]:
    """Bangun argumen command line curl."""
    cmd = [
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
    if token:
        clean_token = token.strip()
        if not clean_token.lower().startswith("bearer "):
            clean_token = f"Bearer {clean_token}"
        cmd.extend(["-H", f"Authorization: {clean_token}"])
    if cookie:
        cmd.extend(["-H", f"Cookie: {cookie.strip()}"])
    for header in extra_headers or []:
        if header.strip():
            cmd.extend(["-H", header.strip()])
    if insecure:
        cmd.append("-k")
    cmd.extend(["-d", json.dumps(payload, separators=(",", ":"))])
    cmd.extend(["-w", "\n__HTTP_CODE__:%{http_code}"])
    return cmd


def format_curl_preview(cmd: list[str], show_secrets: bool = False) -> str:
    """Format command curl agar mudah dibaca / dijalankan manual di terminal."""
    masked: list[str] = []
    skip_marker = False
    for part in cmd:
        if skip_marker:
            skip_marker = False
            continue
        if part == "-w":
            skip_marker = True
            continue
        if not show_secrets and (
            part.lower().startswith("authorization:") or part.lower().startswith("cookie:")
        ):
            header_name = part.split(":", 1)[0]
            masked.append(f'"{header_name}: ***"')
        elif any(ch in part for ch in (' ', '"', '{', '}')):
            escaped = part.replace('"', '\\"')
            masked.append(f'"{escaped}"')
        else:
            masked.append(part)
    return " ".join(masked)


def _run_curl_json(cmd: list[str], retries: int = 2) -> tuple[bool, int, Any, str]:
    """Jalankan perintah curl dan parse JSON + HTTP status code."""
    last_error = ""
    for attempt in range(retries + 1):
        proc = subprocess.run(
            cmd,
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="replace",
            check=False,
        )
        if proc.returncode != 0:
            last_error = proc.stderr.strip() or f"curl exit code {proc.returncode}"
            if attempt < retries:
                time.sleep(0.5 * (attempt + 1))
                continue
            return False, 0, None, last_error

        stdout = proc.stdout
        marker = "\n__HTTP_CODE__:"
        if marker in stdout:
            body_text, code_text = stdout.rsplit(marker, 1)
            try:
                http_code = int(code_text.strip())
            except ValueError:
                http_code = 0
        else:
            body_text = stdout
            http_code = 0

        try:
            parsed = json.loads(body_text) if body_text.strip() else {}
        except json.JSONDecodeError as exc:
            return False, http_code, None, f"Invalid JSON (HTTP {http_code}): {exc}"

        if http_code in (401, 403):
            msg = parsed.get("message", "Unauthorized") if isinstance(parsed, dict) else "Unauthorized"
            return False, http_code, parsed, f"HTTP {http_code} {msg}"

        if http_code >= 500 or http_code == 429:
            msg = parsed.get("message", "") if isinstance(parsed, dict) else ""
            last_error = f"HTTP {http_code} {msg}".strip()
            if attempt < retries:
                time.sleep(0.8 * (attempt + 1))
                continue
            return False, http_code, parsed, last_error

        if http_code >= 400 or http_code == 0:
            msg = parsed.get("message", "") if isinstance(parsed, dict) else ""
            return False, http_code, parsed, f"HTTP {http_code} {msg}".strip()

        return True, http_code, parsed, ""

    return False, 0, None, last_error


def call_api_with_curl(
    cont_no: str,
    curl_bin: str,
    api_url: str,
    token: str = "",
    cookie: str = "",
    extra_headers: list[str] | None = None,
    timeout: int = 30,
    insecure: bool = False,
    retries: int = 2,
    funding_url: str = DEFAULT_FUNDING_API_URL,
) -> ApiResult:
    """Hit API menggunakan curl; jika isFunding=true, hit ulang endpoint funding."""
    payload = build_payload(cont_no)
    cmd = build_curl_command(
        curl_bin=curl_bin,
        api_url=api_url,
        payload=payload,
        token=token,
        cookie=cookie,
        extra_headers=extra_headers,
        timeout=timeout,
        insecure=insecure,
    )
    ok, http_code, parsed, error = _run_curl_json(cmd, retries=retries)
    if not ok:
        return ApiResult(
            cont_no=cont_no,
            ok=False,
            http_code=http_code,
            installment_numbers=frozenset(),
            raw_json=parsed,
            error=error,
            source_url=api_url,
        )

    is_funding = extract_is_funding(parsed)
    active_url = api_url
    active_parsed = parsed
    active_code = http_code

    if is_funding is True and funding_url and funding_url.rstrip("/") != api_url.rstrip("/"):
        funding_cmd = build_curl_command(
            curl_bin=curl_bin,
            api_url=funding_url,
            payload=payload,
            token=token,
            cookie=cookie,
            extra_headers=extra_headers,
            timeout=timeout,
            insecure=insecure,
        )
        ok_f, code_f, parsed_f, error_f = _run_curl_json(funding_cmd, retries=retries)
        if not ok_f:
            return ApiResult(
                cont_no=cont_no,
                ok=False,
                http_code=code_f,
                installment_numbers=frozenset(),
                raw_json=parsed_f,
                error=f"Funding API: {error_f}",
                is_funding=True,
                source_url=funding_url,
            )
        active_url = funding_url
        active_parsed = parsed_f
        active_code = code_f

    installments = extract_installment_numbers(active_parsed)
    return ApiResult(
        cont_no=cont_no,
        ok=True,
        http_code=active_code,
        installment_numbers=frozenset(installments),
        raw_json=active_parsed,
        is_funding=is_funding,
        source_url=active_url,
    )


def determine_status(schd_no: str, api_result: ApiResult) -> str:
    """Tentukan status baris Excel berdasarkan hasil API dan SCHD NO."""
    if not api_result.ok:
        return f"ERROR: {api_result.error}"
    norm_schd = normalize_schedule_number(schd_no)
    if norm_schd and norm_schd in api_result.installment_numbers:
        return STATUS_MATCH
    return STATUS_NOT_FOUND


def find_header_columns(headers: list[str]) -> tuple[int, int, int | None]:
    """Temukan indeks kolom CONT_NO, SCHD NO, dan STATUS (jika sudah ada)."""
    normalized = [h.strip().upper() for h in headers]

    def _find_any(candidates: tuple[str, ...]) -> int | None:
        for cand in candidates:
            if cand in normalized:
                return normalized.index(cand)
        return None

    cont_idx = _find_any(("CONT_NO", "CONT NO", "CONTRACT_NO"))
    schd_idx = _find_any(("SCHD NO", "SCHD_NO", "SCHDNO"))
    status_idx = _find_any(("STATUS",))

    if cont_idx is None:
        raise ValueError(f"Kolom 'CONT_NO' tidak ditemukan di header: {headers}")
    if schd_idx is None:
        raise ValueError(f"Kolom 'SCHD NO' tidak ditemukan di header: {headers}")
    return cont_idx, schd_idx, status_idx


def load_from_mock_dir(cont_no: str, mock_dir: Path) -> ApiResult:
    """Muat JSON response lokal (untuk mode offline / re-evaluasi)."""
    json_file = mock_dir / f"{cont_no}.json"
    if not json_file.is_file():
        return ApiResult(
            cont_no=cont_no,
            ok=False,
            http_code=404,
            installment_numbers=frozenset(),
            error=f"File mock tidak ditemukan: {json_file.name}",
        )
    parsed = json.loads(json_file.read_text(encoding="utf-8"))
    installments = extract_installment_numbers(parsed)
    return ApiResult(
        cont_no=cont_no,
        ok=True,
        http_code=200,
        installment_numbers=frozenset(installments),
        raw_json=parsed,
    )


def fetch_unique_contracts(
    unique_cont_nos: list[str],
    args: argparse.Namespace,
    curl_bin: str,
) -> dict[str, ApiResult]:
    """Ambil data API untuk daftar CONT_NO unik dengan caching dan concurrency."""
    results: dict[str, ApiResult] = {}
    save_dir = Path(args.save_responses_dir) if args.save_responses_dir else None
    if save_dir:
        save_dir.mkdir(parents=True, exist_ok=True)

    mock_dir = Path(args.mock_dir) if args.mock_dir else None

    def _fetch_one(cont_no: str) -> ApiResult:
        if mock_dir:
            res = load_from_mock_dir(cont_no, mock_dir)
        else:
            if args.delay > 0:
                time.sleep(args.delay)
            res = call_api_with_curl(
                cont_no=cont_no,
                curl_bin=curl_bin,
                api_url=args.url,
                token=args.token,
                cookie=args.cookie,
                extra_headers=args.header,
                timeout=args.timeout,
                insecure=args.insecure,
                retries=args.retries,
                funding_url=args.funding_url,
            )
        if save_dir and res.raw_json is not None:
            (save_dir / f"{cont_no}.json").write_text(
                json.dumps(res.raw_json, indent=2, ensure_ascii=False),
                encoding="utf-8",
            )
        return res

    total = len(unique_cont_nos)
    workers = 1 if mock_dir else max(1, args.workers)
    completed = 0

    with ThreadPoolExecutor(max_workers=workers) as executor:
        future_map = {executor.submit(_fetch_one, cont_no): cont_no for cont_no in unique_cont_nos}
        for future in as_completed(future_map):
            res = future.result()
            results[res.cont_no] = res
            completed += 1

            if res.http_code in (401, 403) and not args.continue_on_auth_error:
                for pending in future_map:
                    pending.cancel()
                raise PermissionError(
                    f"Autentikasi gagal ({res.error}) saat cek CONT_NO={res.cont_no}. "
                    "Pastikan API_TOKEN / Cookie valid."
                )

            if args.verbose or completed % 25 == 0 or completed == total:
                state = f"OK ({len(res.installment_numbers)} installment)" if res.ok else res.error
                print(f"[{completed}/{total}] CONT_NO={res.cont_no} -> {state}")

    return results


def evaluate_target_rows(
    target_rows: list[tuple[int, str, str]],
    args: argparse.Namespace,
    curl_bin: str,
) -> tuple[dict[str, ApiResult], dict[str, int]]:
    """Jalankan dry-run atau fetch API untuk daftar baris (row_id, cont_no, schd_no)."""
    if args.dry_run:
        if target_rows:
            sample_cont = target_rows[0][1]
            cmd = build_curl_command(
                curl_bin=curl_bin,
                api_url=args.url,
                payload=build_payload(sample_cont),
                token=args.token,
                cookie=args.cookie,
                extra_headers=args.header,
                timeout=args.timeout,
                insecure=args.insecure,
            )
            print("Dry run - contoh perintah curl untuk baris pertama:")
            print(format_curl_preview(cmd, show_secrets=args.show_secrets))
        return {}, {"total": len(target_rows), "double": 0, "tidak di temukan": 0, "error": 0}

    unique_cont_nos = list(dict.fromkeys(cont_no for _, cont_no, _ in target_rows))
    print(f"Memproses {len(target_rows)} baris ({len(unique_cont_nos)} CONT_NO unik)...")
    api_results = fetch_unique_contracts(unique_cont_nos, args, curl_bin)
    stats = {"total": len(target_rows), "double": 0, "tidak di temukan": 0, "error": 0}
    return api_results, stats


def tally_status(status: str, stats: dict[str, int]) -> None:
    """Tambahkan hitungan status ke ringkasan statistik."""
    if status == STATUS_MATCH:
        stats["double"] += 1
    elif status == STATUS_NOT_FOUND:
        stats["tidak di temukan"] += 1
    else:
        stats["error"] += 1


def process_xlsx(
    input_path: Path,
    output_path: Path,
    args: argparse.Namespace,
    curl_bin: str,
) -> dict[str, int]:
    """Baca Excel .xlsx, hit API, dan tulis kolom STATUS ke file output .xlsx."""
    wb = openpyxl.load_workbook(input_path)
    ws = wb[args.sheet] if args.sheet else wb.active

    headers = [normalize_cell_value(ws.cell(row=1, column=c).value) for c in range(1, ws.max_column + 1)]
    cont_idx, schd_idx, status_idx = find_header_columns(headers)

    if status_idx is None:
        status_col = ws.max_column + 1
        header_cell = ws.cell(row=1, column=status_col, value="STATUS")
        header_cell.font = Font(bold=True)
    else:
        status_col = status_idx + 1

    target_rows: list[tuple[int, str, str]] = []
    for row_num in range(2, ws.max_row + 1):
        cont_no = normalize_cell_value(ws.cell(row=row_num, column=cont_idx + 1).value)
        schd_no = normalize_cell_value(ws.cell(row=row_num, column=schd_idx + 1).value)
        if not cont_no:
            continue
        target_rows.append((row_num, cont_no, schd_no))
        if args.limit and len(target_rows) >= args.limit:
            break

    api_results, stats = evaluate_target_rows(target_rows, args, curl_bin)
    if args.dry_run:
        return stats

    for row_num, cont_no, schd_no in target_rows:
        status = determine_status(schd_no, api_results[cont_no])
        ws.cell(row=row_num, column=status_col, value=status)
        tally_status(status, stats)

    wb.save(output_path)
    return stats


def process_csv(
    input_path: Path,
    output_path: Path,
    args: argparse.Namespace,
    curl_bin: str,
) -> dict[str, int]:
    """Baca CSV, hit API, dan tulis kolom STATUS ke file output .csv."""
    with input_path.open("r", encoding="utf-8-sig", newline="") as f:
        rows = list(csv.reader(f))

    if not rows:
        raise ValueError("File CSV kosong.")

    headers = rows[0]
    cont_idx, schd_idx, status_idx = find_header_columns(headers)
    if status_idx is None:
        headers.append("STATUS")
        status_idx = len(headers) - 1

    target_rows: list[tuple[int, str, str]] = []
    for idx in range(1, len(rows)):
        row = rows[idx]
        while len(row) <= status_idx:
            row.append("")
        cont_no = row[cont_idx].strip() if cont_idx < len(row) else ""
        schd_no = row[schd_idx].strip() if schd_idx < len(row) else ""
        if not cont_no:
            continue
        target_rows.append((idx, cont_no, schd_no))
        if args.limit and len(target_rows) >= args.limit:
            break

    api_results, stats = evaluate_target_rows(target_rows, args, curl_bin)
    if args.dry_run:
        return stats

    for row_idx, cont_no, schd_no in target_rows:
        status = determine_status(schd_no, api_results[cont_no])
        rows[row_idx][status_idx] = status
        tally_status(status, stats)

    with output_path.open("w", encoding="utf-8", newline="") as f:
        writer = csv.writer(f)
        writer.writerows(rows)

    return stats


def parse_args(argv: list[str] | None = None) -> argparse.Namespace:
    """Parse argumen CLI dengan fallback ke .env dan environment variables."""
    env_file_vars = load_dotenv(Path(__file__).resolve().parent / ".env")

    def _env(key: str, default: str = "") -> str:
        return os.environ.get(key) or env_file_vars.get(key) or default

    parser = argparse.ArgumentParser(
        description="Hit API contract-status/detail via curl dan bandingkan installmentNumber dengan SCHD NO di Excel/CSV."
    )
    parser.add_argument(
        "-i",
        "--input",
        default="input_contracts.xlsx",
        help="Path file input .xlsx atau .csv (default: input_contracts.xlsx)",
    )
    parser.add_argument(
        "-o",
        "--output",
        default="",
        help="Path file output (default: <nama_input>_result.<ext>, atau timpa jika --in-place)",
    )
    parser.add_argument("--in-place", action="store_true", help="Update file input secara langsung.")
    parser.add_argument("--sheet", default="", help="Nama sheet Excel (default: sheet aktif).")
    parser.add_argument("--url", default=_env("API_URL", DEFAULT_API_URL), help="URL API endpoint (JF).")
    parser.add_argument(
        "--funding-url",
        default=_env("API_FUNDING_URL", DEFAULT_FUNDING_API_URL),
        help="URL API endpoint jika response isFunding=true.",
    )
    parser.add_argument("--token", default=_env("API_TOKEN", ""), help="Bearer token Authorization.")
    parser.add_argument("--cookie", default=_env("API_COOKIE", ""), help="Header Cookie opsional.")
    parser.add_argument(
        "-H",
        "--header",
        action="append",
        default=[h.strip() for h in _env("EXTRA_HEADERS", "").split(";") if h.strip()],
        help="Header tambahan curl (bisa diulang, mis: -H 'x-api-key: 123').",
    )
    parser.add_argument("--workers", type=int, default=5, help="Jumlah request paralel (default: 5).")
    parser.add_argument("--delay", type=float, default=0.0, help="Jeda detik antar request per worker.")
    parser.add_argument("--timeout", type=int, default=30, help="Timeout curl per request dalam detik.")
    parser.add_argument("--retries", type=int, default=2, help="Jumlah retry untuk network error / HTTP 5xx.")
    parser.add_argument("--limit", type=int, default=0, help="Batasi jumlah baris yang diproses (0 = semua).")
    parser.add_argument("-k", "--insecure", action="store_true", help="Lewati verifikasi SSL curl (-k).")
    parser.add_argument("--save-responses-dir", default="", help="Simpan raw JSON response per CONT_NO ke folder.")
    parser.add_argument("--mock-dir", default="", help="Baca JSON response dari folder lokal tanpa hit API.")
    parser.add_argument("--continue-on-auth-error", action="store_true", help="Lanjut meski HTTP 401/403.")
    parser.add_argument("--dry-run", action="store_true", help="Tampilkan contoh perintah curl tanpa hit API.")
    parser.add_argument("--show-secrets", action="store_true", help="Tampilkan token penuh saat --dry-run.")
    parser.add_argument("-v", "--verbose", action="store_true", help="Tampilkan log setiap CONT_NO.")
    parser.add_argument("--version", action="version", version=f"%(prog)s v{APP_VERSION}")
    parser.add_argument("--check-update", action="store_true", help="Cek apakah versi lokal sama dengan versi terbaru di GitHub.")
    return parser.parse_args(argv)


def main(argv: list[str] | None = None) -> int:
    args = parse_args(argv)
    if args.check_update:
        ver_status = check_latest_version()
        print(ver_status.message)
        return 0 if ver_status.status in ("up_to_date", "ahead") else 1
    input_path = Path(args.input)
    if not input_path.is_file():
        print(f"Error: File input tidak ditemukan: {input_path}", file=sys.stderr)
        return 1

    if args.in_place:
        output_path = input_path
    elif args.output:
        output_path = Path(args.output)
    else:
        output_path = input_path.with_name(f"{input_path.stem}_result{input_path.suffix}")

    curl_bin = "curl" if args.mock_dir else resolve_curl_binary()
    suffix = input_path.suffix.lower()

    try:
        if suffix in (".xlsx", ".xlsm"):
            stats = process_xlsx(input_path, output_path, args, curl_bin)
        elif suffix == ".csv":
            stats = process_csv(input_path, output_path, args, curl_bin)
        else:
            print(f"Error: Format file tidak didukung '{suffix}'. Gunakan .xlsx atau .csv.", file=sys.stderr)
            return 1
    except PermissionError as exc:
        print(f"\n[AUTH ERROR] {exc}", file=sys.stderr)
        return 2
    except Exception as exc:
        print(f"Error: {exc}", file=sys.stderr)
        return 1

    if not args.dry_run:
        print("\n=== Selesai ===")
        print(f"Output file       : {output_path.resolve()}")
        print(f"Total diproses    : {stats['total']}")
        print(f"double            : {stats['double']}")
        print(f"tidak di temukan  : {stats['tidak di temukan']}")
        print(f"error             : {stats['error']}")

    return 0


if __name__ == "__main__":
    raise SystemExit(main())
