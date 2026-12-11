#!/usr/bin/env python3
"""Program ke-3: cek kontrak Skip Angsuran (angsuran lebih awal belum terbayar, angsuran setelahnya sudah).

Alur API sama dengan modul status kontrak: hit endpoint JF; jika response `isFunding = true`
hit ulang endpoint Funding. Hasil (`contractualFlow`) dianalisis oleh `analyze_skip_paid`.
"""

from __future__ import annotations

import argparse
import csv
import json
import os
import sys
import time
from concurrent.futures import ThreadPoolExecutor, as_completed
from dataclasses import dataclass
from pathlib import Path
from typing import Any, Iterable

import openpyxl
from openpyxl.styles import Font

from app_version import APP_VERSION, check_latest_version
from check_contract_status import (
    DEFAULT_API_URL,
    DEFAULT_FUNDING_API_URL,
    DEFAULT_LOGIN_URL,
    STATUS_NOT_FOUND,
    ContractStatusResult,
    build_curl_command,
    build_payload,
    call_status_api_with_curl,
    ensure_auth_token,
    format_curl_preview,
    load_dotenv,
    load_from_mock_dir,
    normalize_cell_value,
    resolve_curl_binary,
)

DEFAULT_INPUT_FILE = "3.check.xlsx"

STATUS_SKIP = "Skip Angsuran"
STATUS_NO_SKIP = "Tidak Skip"
STATUS_NO_PAYMENT = "Belum Ada Pembayaran"
STATUS_PAID = "PAID"

# Urutan kolom output sesuai format 3.check.xlsx (setelah CONT_NO).
SKIP_FIELDS: tuple[str, ...] = (
    "Status",
    "OS Pembiayaan",
    "Angsuran ke Skip",
    "Angsuran Terakhir",
)

CONT_NO_HEADERS: tuple[str, ...] = ("CONT_NO", "CONT NO", "CONTRACT_NO", "NOMOR PK")


@dataclass(frozen=True)
class SkipAnalysis:
    """Hasil analisis skip angsuran dari satu contractualFlow."""

    status: str
    skipped: tuple[int, ...] = ()
    last_paid: int | None = None


def _parse_whole_number(value: Any) -> int | None:
    """Ubah nilai (int/float bulat/string angka) menjadi int; selain itu None."""
    if isinstance(value, bool):
        return None
    if isinstance(value, int):
        return value
    if isinstance(value, float):
        return int(value) if value.is_integer() else None
    if isinstance(value, str):
        text = value.strip()
        if text.isdigit():
            return int(text)
    return None


def analyze_skip_paid(flow: Iterable[Any] | None) -> SkipAnalysis:
    """Tentukan angsuran yang di-skip.

    Skip = angsuran yang belum berstatus PAID padahal nomornya lebih kecil dari angsuran PAID
    tertinggi (angsuran terakhir terbayar). Jika satu nomor muncul beberapa kali, entri dengan
    `version` tertinggi yang dipakai.
    """
    latest: dict[int, tuple[int, str]] = {}
    for item in flow or ():
        if not isinstance(item, dict):
            continue
        number = _parse_whole_number(item.get("installmentNumber"))
        if number is None:
            continue
        version = _parse_whole_number(item.get("version")) or 0
        raw_status = item.get("installmentStatus")
        status = str(raw_status).strip().upper() if raw_status is not None else ""
        current = latest.get(number)
        if current is None or version >= current[0]:
            latest[number] = (version, status)

    if not latest:
        return SkipAnalysis(status=STATUS_NOT_FOUND)

    paid_numbers = [n for n, (_, status) in latest.items() if status == STATUS_PAID]
    if not paid_numbers:
        return SkipAnalysis(status=STATUS_NO_PAYMENT)

    last_paid = max(paid_numbers)
    skipped = tuple(sorted(n for n, (_, status) in latest.items() if status != STATUS_PAID and n < last_paid))
    return SkipAnalysis(
        status=STATUS_SKIP if skipped else STATUS_NO_SKIP,
        skipped=skipped,
        last_paid=last_paid,
    )


def build_skip_row_values(res: ContractStatusResult) -> dict[str, Any]:
    """Petakan hasil API ke nilai 4 kolom output. Sel kosong = None."""
    blank: dict[str, Any] = {field: None for field in SKIP_FIELDS}
    if not res.ok:
        blank["Status"] = f"ERROR: {res.error}"
        return blank

    analysis = analyze_skip_paid(res.contractual_flow)
    skipped_cell: Any = None
    if len(analysis.skipped) == 1:
        skipped_cell = analysis.skipped[0]
    elif analysis.skipped:
        skipped_cell = ", ".join(str(n) for n in analysis.skipped)

    # OS Pembiayaan hanya relevan untuk kontrak Funding (isFunding = true); JF dikosongkan.
    os_pembiayaan = res.fields.get("Sisa Hutang") or None if res.is_funding is True else None

    return {
        "Status": analysis.status,
        "OS Pembiayaan": os_pembiayaan,
        "Angsuran ke Skip": skipped_cell,
        "Angsuran Terakhir": analysis.last_paid,
    }


def summarize_result(res: ContractStatusResult) -> str:
    """Ringkasan satu baris untuk log terminal/GUI."""
    if not res.ok:
        return res.error
    row = build_skip_row_values(res)
    parts = [str(row["Status"])]
    if row["Angsuran ke Skip"] is not None:
        parts.append(f"skip: {row['Angsuran ke Skip']}")
    if row["Angsuran Terakhir"] is not None:
        parts.append(f"terakhir: {row['Angsuran Terakhir']}")
    kind_tag = f"[{res.contract_type}] " if res.contract_type else ""
    return kind_tag + " | ".join(parts)


def to_skip_output_dict(res: ContractStatusResult) -> dict[str, Any]:
    """Format ringkas untuk output JSON."""
    data: dict[str, Any] = {"CONT_NO": res.cont_no}
    for field, value in build_skip_row_values(res).items():
        data[field] = "" if value is None else value
    if res.is_funding is not None:
        data["isFunding"] = res.is_funding
        data["contract_type"] = res.contract_type
    if res.source_url:
        data["source_url"] = res.source_url
    data["http_code"] = res.http_code
    data["ok"] = res.ok
    if res.error:
        data["error"] = res.error
    return data


def write_json_output(
    json_path: Path,
    target_rows: list[tuple[int, str]],
    results: dict[str, ContractStatusResult],
) -> None:
    """Simpan ringkasan hasil per baris ke file JSON."""
    payload = [to_skip_output_dict(results[cont_no]) for _, cont_no in target_rows]
    json_path.write_text(json.dumps(payload, indent=2, ensure_ascii=False), encoding="utf-8")


def find_skip_columns(headers: list[str]) -> tuple[int, dict[str, int | None]]:
    """Temukan indeks (0-based) kolom CONT_NO dan 4 kolom output yang sudah ada di header."""
    normalized = [h.strip().upper() for h in headers]

    cont_idx: int | None = None
    for cand in CONT_NO_HEADERS:
        if cand in normalized:
            cont_idx = normalized.index(cand)
            break
    if cont_idx is None:
        raise ValueError(f"Kolom 'CONT_NO' tidak ditemukan di header: {headers}")

    col_map: dict[str, int | None] = {}
    for field in SKIP_FIELDS:
        upper_field = field.upper()
        idx: int | None = None
        for cand in (upper_field, upper_field.replace(" ", "_")):
            if cand in normalized:
                idx = normalized.index(cand)
                break
        col_map[field] = idx
    return cont_idx, col_map


class SkipBatch:
    """Baca file .xlsx/.csv, tulis hasil ke 4 kolom output, lalu simpan. Dipakai CLI dan GUI."""

    def __init__(self, input_path: Path, sheet: str = "", limit: int = 0) -> None:
        suffix = input_path.suffix.lower()
        if suffix not in (".xlsx", ".xlsm", ".csv"):
            raise ValueError(f"Format file tidak didukung '{suffix}'. Gunakan .xlsx atau .csv.")
        self.input_path = input_path
        self.is_csv = suffix == ".csv"
        self.target_rows: list[tuple[int, str]] = []
        self.target_cols: dict[str, int] = {}  # field -> indeks kolom 0-based
        self._rows: list[list[str]] = []
        self._ws: Any = None
        self._wb: Any = None
        if self.is_csv:
            self._load_csv(limit)
        else:
            self._load_xlsx(sheet, limit)

    @property
    def unique_cont_nos(self) -> list[str]:
        return list(dict.fromkeys(cont_no for _, cont_no in self.target_rows))

    def _load_csv(self, limit: int) -> None:
        with self.input_path.open("r", encoding="utf-8-sig", newline="") as f:
            self._rows = list(csv.reader(f))
        if not self._rows:
            raise ValueError("File CSV kosong.")
        headers = self._rows[0]
        cont_idx, existing = find_skip_columns(headers)
        for field in SKIP_FIELDS:
            idx = existing[field]
            if idx is None:
                headers.append(field)
                idx = len(headers) - 1
            self.target_cols[field] = idx
        max_needed = max(self.target_cols.values())
        for row_idx in range(1, len(self._rows)):
            row = self._rows[row_idx]
            while len(row) <= max_needed:
                row.append("")
            cont_no = row[cont_idx].strip() if cont_idx < len(row) else ""
            if not cont_no:
                continue
            self.target_rows.append((row_idx, cont_no))
            if limit and len(self.target_rows) >= limit:
                break

    def _load_xlsx(self, sheet: str, limit: int) -> None:
        self._wb = openpyxl.load_workbook(self.input_path)
        ws = self._wb[sheet] if sheet else self._wb.active
        self._ws = ws
        headers = [normalize_cell_value(ws.cell(row=1, column=c).value) for c in range(1, ws.max_column + 1)]
        cont_idx, existing = find_skip_columns(headers)
        next_col = ws.max_column + 1
        for field in SKIP_FIELDS:
            idx = existing[field]
            if idx is None:
                ws.cell(row=1, column=next_col, value=field).font = Font(bold=True)
                idx = next_col - 1
                next_col += 1
            self.target_cols[field] = idx
        for row_num in range(2, ws.max_row + 1):
            cont_no = normalize_cell_value(ws.cell(row=row_num, column=cont_idx + 1).value)
            if not cont_no:
                continue
            self.target_rows.append((row_num, cont_no))
            if limit and len(self.target_rows) >= limit:
                break

    def apply(
        self, results: dict[str, ContractStatusResult]
    ) -> tuple[dict[str, int], list[tuple[int, str]]]:
        """Tulis hasil ke baris yang CONT_NO-nya sudah punya hasil (mendukung proses yang dihentikan)."""
        stats = {"total": len(self.target_rows), "processed": 0, "sukses": 0, "error": 0, "skip": 0}
        processed: list[tuple[int, str]] = []
        for row_id, cont_no in self.target_rows:
            res = results.get(cont_no)
            if res is None:
                continue
            values = build_skip_row_values(res)
            for field, col_idx in self.target_cols.items():
                value = values[field]
                if self.is_csv:
                    self._rows[row_id][col_idx] = "" if value is None else str(value)
                else:
                    # Isi .value secara eksplisit: cell(..., value=None) tidak menimpa nilai lama.
                    self._ws.cell(row=row_id, column=col_idx + 1).value = value
            stats["processed"] += 1
            stats["sukses" if res.ok else "error"] += 1
            if values["Status"] == STATUS_SKIP:
                stats["skip"] += 1
            processed.append((row_id, cont_no))
        return stats, processed

    def save(self, output_path: Path) -> None:
        if self.is_csv:
            with output_path.open("w", encoding="utf-8", newline="") as f:
                csv.writer(f).writerows(self._rows)
        else:
            self._wb.save(output_path)


def fetch_results(
    unique_cont_nos: list[str],
    args: argparse.Namespace,
    curl_bin: str,
    token: str,
) -> dict[str, ContractStatusResult]:
    """Ambil detail + contractualFlow tiap CONT_NO unik (paralel, atau dari --mock-dir)."""
    results: dict[str, ContractStatusResult] = {}
    save_dir = Path(args.save_responses_dir) if args.save_responses_dir else None
    if save_dir:
        save_dir.mkdir(parents=True, exist_ok=True)
    mock_dir = Path(args.mock_dir) if args.mock_dir else None

    def _fetch_one(cont_no: str) -> ContractStatusResult:
        if mock_dir:
            res = load_from_mock_dir(cont_no, mock_dir)
        else:
            if args.delay > 0:
                time.sleep(args.delay)
            res = call_status_api_with_curl(
                cont_no=cont_no,
                curl_bin=curl_bin,
                api_url=args.url,
                token=token,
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
    quiet_stdout = args.json or bool(args.cont_no)
    completed = 0

    with ThreadPoolExecutor(max_workers=workers) as executor:
        future_map = {executor.submit(_fetch_one, c): c for c in unique_cont_nos}
        for future in as_completed(future_map):
            res = future.result()
            results[res.cont_no] = res
            completed += 1

            if res.http_code in (401, 403) and not args.continue_on_auth_error:
                for pending in future_map:
                    pending.cancel()
                raise PermissionError(f"Autentikasi gagal ({res.error}) saat cek CONT_NO={res.cont_no}.")

            if not quiet_stdout and (args.verbose or completed % 25 == 0 or completed == total):
                print(f"[{completed}/{total}] CONT_NO={res.cont_no} -> {summarize_result(res)}")

    return results


def parse_args(argv: list[str] | None = None) -> argparse.Namespace:
    """Parse argumen CLI dengan fallback ke .env dan environment variables."""
    env_file_vars = load_dotenv(Path(__file__).resolve().parent / ".env")

    def _env(key: str, default: str = "") -> str:
        return os.environ.get(key) or env_file_vars.get(key) or default

    parser = argparse.ArgumentParser(
        description=(
            "Program ke-3: cek kontrak Skip Angsuran (angsuran awal belum terbayar sementara angsuran "
            "setelahnya sudah terbayar) dari API contract-status/detail via curl. Kontrak isFunding=true "
            "otomatis memakai endpoint Funding."
        )
    )
    parser.add_argument("-c", "--cont-no", action="append", default=[], help="Cek satu atau lebih CONT_NO langsung (output JSON).")
    parser.add_argument("-i", "--input", default=DEFAULT_INPUT_FILE, help=f"File input .xlsx/.csv (default: {DEFAULT_INPUT_FILE}).")
    parser.add_argument("-o", "--output", default="", help="File output batch (default: <nama_input>_skip_result.<ext>).")
    parser.add_argument("--in-place", action="store_true", help="Update file input secara langsung.")
    parser.add_argument("--sheet", default="", help="Nama sheet Excel (default: sheet aktif).")
    parser.add_argument("--json", action="store_true", help="Cetak hasil dalam format JSON ke stdout.")
    parser.add_argument("--json-output", default="", help="Simpan ringkasan hasil JSON ke file.")
    parser.add_argument("--url", default=_env("API_URL", DEFAULT_API_URL), help="URL detail API (JF).")
    parser.add_argument("--funding-url", default=_env("API_FUNDING_URL", DEFAULT_FUNDING_API_URL), help="URL detail API jika isFunding=true.")
    parser.add_argument("--login-url", default=_env("API_LOGIN_URL", DEFAULT_LOGIN_URL), help="URL login API.")
    parser.add_argument("--username", default=_env("API_USERNAME", ""), help="Username login API.")
    parser.add_argument("--password", default=_env("API_PASSWORD", ""), help="Password login API.")
    parser.add_argument("--prompt-login", action="store_true", help="Minta input username/password interaktif.")
    parser.add_argument("--token", default=_env("API_TOKEN", ""), help="Bearer token Authorization.")
    parser.add_argument("--cookie", default=_env("API_COOKIE", ""), help="Header Cookie opsional.")
    parser.add_argument(
        "-H",
        "--header",
        action="append",
        default=[h.strip() for h in _env("EXTRA_HEADERS", "").split(";") if h.strip()],
        help="Header tambahan curl.",
    )
    parser.add_argument("--workers", type=int, default=5, help="Jumlah request paralel (default: 5).")
    parser.add_argument("--delay", type=float, default=0.0, help="Jeda detik antar request per worker.")
    parser.add_argument("--timeout", type=int, default=30, help="Timeout curl per request dalam detik.")
    parser.add_argument("--retries", type=int, default=2, help="Jumlah retry untuk network error / HTTP 5xx.")
    parser.add_argument("--limit", type=int, default=0, help="Batasi jumlah baris batch (0 = semua).")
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


def _print_dry_run(args: argparse.Namespace, curl_bin: str, token: str, cont_no: str) -> None:
    cmd = build_curl_command(
        curl_bin=curl_bin,
        api_url=args.url,
        payload=build_payload(cont_no),
        token=token,
        cookie=args.cookie,
        extra_headers=args.header,
        timeout=args.timeout,
        insecure=args.insecure,
    )
    print("Dry run - contoh perintah curl untuk CONT_NO pertama:")
    print(format_curl_preview(cmd, show_secrets=args.show_secrets))


def main(argv: list[str] | None = None) -> int:
    args = parse_args(argv)
    if args.check_update:
        ver_status = check_latest_version()
        print(ver_status.message)
        return 0 if ver_status.status in ("up_to_date", "ahead") else 1
    curl_bin = "curl" if args.mock_dir else resolve_curl_binary()

    try:
        token = ensure_auth_token(args, curl_bin)

        if args.cont_no:
            unique_conts = list(dict.fromkeys(c.strip() for c in args.cont_no if c.strip()))
            if args.dry_run:
                _print_dry_run(args, curl_bin, token, unique_conts[0])
                return 0
            results = fetch_results(unique_conts, args, curl_bin, token)
            output_list = [to_skip_output_dict(results[c]) for c in unique_conts]
            payload_out: Any = output_list[0] if len(output_list) == 1 else output_list
            if args.json_output:
                Path(args.json_output).write_text(json.dumps(payload_out, indent=2, ensure_ascii=False), encoding="utf-8")
            print(json.dumps(payload_out, indent=2, ensure_ascii=False))
            return 0 if all(results[c].ok for c in unique_conts) else 1

        input_path = Path(args.input)
        if not input_path.is_file():
            print(f"Error: File input tidak ditemukan: {input_path}", file=sys.stderr)
            return 1

        if args.in_place:
            output_path = input_path
        elif args.output:
            output_path = Path(args.output)
        else:
            output_path = input_path.with_name(f"{input_path.stem}_skip_result{input_path.suffix}")

        batch = SkipBatch(input_path, sheet=args.sheet, limit=args.limit)
        if args.dry_run:
            if batch.target_rows:
                _print_dry_run(args, curl_bin, token, batch.target_rows[0][1])
            return 0

        quiet_stdout = args.json
        if not quiet_stdout:
            print(f"Memproses {len(batch.target_rows)} baris ({len(batch.unique_cont_nos)} CONT_NO unik)...")
        results = fetch_results(batch.unique_cont_nos, args, curl_bin, token)
        stats, processed = batch.apply(results)
        batch.save(output_path)
        if args.json_output:
            write_json_output(Path(args.json_output), processed, results)
        if args.json:
            print(json.dumps([to_skip_output_dict(results[c]) for _, c in processed], indent=2, ensure_ascii=False))
    except PermissionError as exc:
        print(f"\n[AUTH ERROR] {exc}", file=sys.stderr)
        return 2
    except Exception as exc:
        print(f"Error: {exc}", file=sys.stderr)
        return 1

    if not args.json:
        print("\n=== Selesai ===")
        print(f"Output file    : {output_path.resolve()}")
        print(f"Total diproses : {stats['total']}")
        print(f"Skip Angsuran  : {stats['skip']}")
        print(f"Sukses         : {stats['sukses']}")
        print(f"Error          : {stats['error']}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
