#!/usr/bin/env python3
"""Modul terpisah untuk cek Status Kontrak, Status Pinjaman, Sisa Hutang, Sisa Tenor, dan Tanggal PPD via curl."""

from __future__ import annotations

import argparse
import csv
import getpass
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
DEFAULT_LOGIN_URL = "https://jointfinance.adira.co.id/api/v1/identity/auth/login"
DEFAULT_INPUT_FILE = "check_status_kontrak.xlsx"
STATUS_NOT_FOUND = "tidak di temukan"

STATUS_DETAIL_FIELDS: tuple[str, ...] = (
    "Status Kontrak",
    "Status Pinjaman",
    "Sisa Hutang",
    "Sisa Tenor",
    "Tanggal PPD",
)

FIELD_ALIASES: dict[str, str] = {
    "status kontrak": "Status Kontrak",
    "status_kontrak": "Status Kontrak",
    "statuskontrak": "Status Kontrak",
    "status pinjaman": "Status Pinjaman",
    "status_pinjaman": "Status Pinjaman",
    "statuspinjaman": "Status Pinjaman",
    "sisa hutang": "Sisa Hutang",
    "sisa_hutang": "Sisa Hutang",
    "sisahutang": "Sisa Hutang",
    "os pembiayaan": "Sisa Hutang",
    "os_pembiayaan": "Sisa Hutang",
    "ospembiayaan": "Sisa Hutang",
    "sisa tenor": "Sisa Tenor",
    "sisa_tenor": "Sisa Tenor",
    "sisatenor": "Sisa Tenor",
    "tanggal ppd": "Tanggal PPD",
    "tanggal_ppd": "Tanggal PPD",
    "tanggalppd": "Tanggal PPD",
}


@dataclass(frozen=True)
class ContractStatusResult:
    """Hasil pengecekan detail kontrak untuk satu CONT_NO."""

    cont_no: str
    ok: bool
    http_code: int
    fields: dict[str, str]
    raw_json: Any = None
    error: str = ""
    is_funding: bool | None = None
    source_url: str = ""
    contractual_flow: tuple[Any, ...] = ()

    @property
    def status_kontrak(self) -> str:
        return self.fields.get("Status Kontrak", "")

    @property
    def status_pinjaman(self) -> str:
        return self.fields.get("Status Pinjaman", "")

    @property
    def contract_type(self) -> str:
        if self.is_funding is True:
            return "Funding"
        if self.is_funding is False:
            return "JF"
        return ""

    def to_output_dict(self, include_flow: bool = True) -> dict[str, Any]:
        """Format ringkas untuk output JSON."""
        data: dict[str, Any] = {"CONT_NO": self.cont_no}
        for field in STATUS_DETAIL_FIELDS:
            data[field] = self.fields.get(field, "")
        if self.is_funding is True:
            data["OS Pembiayaan"] = self.fields.get("Sisa Hutang", "")
        if self.is_funding is not None:
            data["isFunding"] = self.is_funding
            data["contract_type"] = self.contract_type
        if self.source_url:
            data["source_url"] = self.source_url
        if include_flow and (self.contractual_flow or self.is_funding is True):
            data["contractualFlow"] = list(self.contractual_flow)
        data["http_code"] = self.http_code
        data["ok"] = self.ok
        if self.error:
            data["error"] = self.error
        return data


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


def extract_access_token(node: Any) -> str:
    """Ekstrak access_token / token secara rekursif dari response login."""
    if isinstance(node, dict):
        for key, val in node.items():
            if key.lower() in ("access_token", "accesstoken", "token", "jwt") and isinstance(val, str) and val.strip():
                return val.strip()
            nested = extract_access_token(val)
            if nested:
                return nested
    elif isinstance(node, list):
        for item in node:
            nested = extract_access_token(item)
            if nested:
                return nested
    return ""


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


def extract_contractual_flow(node: Any) -> tuple[Any, ...]:
    """Ekstrak array contractualFlow secara rekursif dari JSON response."""
    if isinstance(node, dict):
        for key, val in node.items():
            if key.lower() == "contractualflow":
                if isinstance(val, list):
                    return tuple(val)
                if val is not None:
                    return (val,)
        for val in node.values():
            if isinstance(val, (dict, list)):
                nested = extract_contractual_flow(val)
                if nested:
                    return nested
    elif isinstance(node, list):
        for item in node:
            nested = extract_contractual_flow(item)
            if nested:
                return nested
    return ()


def extract_contract_detail_fields(node: Any) -> dict[str, str]:
    """Ekstrak Status Kontrak, Status Pinjaman, Sisa Hutang, Sisa Tenor, dan Tanggal PPD."""
    extracted: dict[str, str] = {field: "" for field in STATUS_DETAIL_FIELDS}

    def _assign_by_label(label: str, value: Any) -> None:
        canonical = FIELD_ALIASES.get(label.strip().lower())
        if canonical and not extracted[canonical]:
            clean_val = normalize_cell_value(value)
            if clean_val:
                extracted[canonical] = clean_val

    def _walk(current: Any) -> None:
        if isinstance(current, dict):
            if "label" in current and "value" in current and isinstance(current.get("label"), str):
                _assign_by_label(current["label"], current.get("value"))
            for key, val in current.items():
                _assign_by_label(key, val)
                if isinstance(val, (dict, list)):
                    _walk(val)
        elif isinstance(current, list):
            for item in current:
                _walk(item)

    _walk(node)
    return extracted


def _apply_not_found_defaults(extracted: dict[str, str]) -> dict[str, str]:
    return {field: (extracted.get(field) or STATUS_NOT_FOUND) for field in STATUS_DETAIL_FIELDS}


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


def login_with_curl(
    username: str,
    password: str,
    curl_bin: str,
    login_url: str = DEFAULT_LOGIN_URL,
    timeout: int = 30,
    insecure: bool = False,
) -> tuple[bool, str, Any, str]:
    """Login via curl ke endpoint auth/login untuk mendapatkan access_token."""
    cmd = build_curl_command(
        curl_bin=curl_bin,
        api_url=login_url,
        payload={"username": username, "password": password},
        timeout=timeout,
        insecure=insecure,
    )
    ok, http_code, parsed, error = _run_curl_json(cmd, retries=1)
    if not ok:
        return False, "", parsed, error or f"Login gagal (HTTP {http_code})"

    token = extract_access_token(parsed)
    if not token:
        msg = parsed.get("message", "access_token tidak ditemukan di response") if isinstance(parsed, dict) else ""
        return False, "", parsed, f"Login gagal: {msg}".strip()

    return True, token, parsed, ""


def call_status_api_with_curl(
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
) -> ContractStatusResult:
    """Hit API contract-status/detail via curl; jika isFunding=true, hit ulang endpoint funding."""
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
        return ContractStatusResult(
            cont_no=cont_no,
            ok=False,
            http_code=http_code,
            fields={field: "" for field in STATUS_DETAIL_FIELDS},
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
            return ContractStatusResult(
                cont_no=cont_no,
                ok=False,
                http_code=code_f,
                fields={field: "" for field in STATUS_DETAIL_FIELDS},
                raw_json=parsed_f,
                error=f"Funding API: {error_f}",
                is_funding=True,
                source_url=funding_url,
            )
        active_url = funding_url
        active_parsed = parsed_f
        active_code = code_f

    fields = _apply_not_found_defaults(extract_contract_detail_fields(active_parsed))
    contractual_flow = extract_contractual_flow(active_parsed)
    return ContractStatusResult(
        cont_no=cont_no,
        ok=True,
        http_code=active_code,
        fields=fields,
        raw_json=active_parsed,
        is_funding=is_funding,
        source_url=active_url,
        contractual_flow=contractual_flow,
    )


def load_from_mock_dir(cont_no: str, mock_dir: Path) -> ContractStatusResult:
    """Muat JSON response lokal untuk pengujian offline."""
    json_file = mock_dir / f"{cont_no}.json"
    if not json_file.is_file():
        return ContractStatusResult(
            cont_no=cont_no,
            ok=False,
            http_code=404,
            fields={field: "" for field in STATUS_DETAIL_FIELDS},
            error=f"File mock tidak ditemukan: {json_file.name}",
        )
    parsed = json.loads(json_file.read_text(encoding="utf-8"))
    is_funding = extract_is_funding(parsed)
    fields = _apply_not_found_defaults(extract_contract_detail_fields(parsed))
    contractual_flow = extract_contractual_flow(parsed)
    return ContractStatusResult(
        cont_no=cont_no,
        ok=True,
        http_code=200,
        fields=fields,
        raw_json=parsed,
        is_funding=is_funding,
        contractual_flow=contractual_flow,
    )


def format_status_row_values(res: ContractStatusResult) -> dict[str, str]:
    """Konversi ContractStatusResult menjadi dictionary kolom -> nilai sel Excel/CSV."""
    if not res.ok:
        err_val = f"ERROR: {res.error}"
        return {field: err_val for field in STATUS_DETAIL_FIELDS}
    return {field: res.fields.get(field, STATUS_NOT_FOUND) for field in STATUS_DETAIL_FIELDS}


def find_status_columns(headers: list[str]) -> tuple[int, dict[str, int | None]]:
    """Temukan indeks kolom CONT_NO dan kolom-kolom detail status yang sudah ada."""
    normalized = [h.strip().upper() for h in headers]

    cont_idx: int | None = None
    for cand in ("CONT_NO", "CONT NO", "CONTRACT_NO", "NOMOR PK"):
        if cand in normalized:
            cont_idx = normalized.index(cand)
            break
    if cont_idx is None:
        raise ValueError(f"Kolom 'CONT_NO' tidak ditemukan di header: {headers}")

    col_map: dict[str, int | None] = {}
    for field in STATUS_DETAIL_FIELDS:
        upper_field = field.upper()
        underscore_field = upper_field.replace(" ", "_")
        idx: int | None = None
        for cand in (upper_field, underscore_field):
            if cand in normalized:
                idx = normalized.index(cand)
                break
        col_map[field] = idx

    return cont_idx, col_map


def ensure_auth_token(args: argparse.Namespace, curl_bin: str) -> str:
    """Dapatkan token aktif: dari --token/env atau login otomatis via username & password."""
    if args.mock_dir or args.dry_run:
        return args.token

    username = args.username.strip()
    password = args.password
    if args.prompt_login:
        if not username:
            username = input("Username: ").strip()
        if not password:
            password = getpass.getpass("Password: ")

    quiet_stdout = args.json or bool(args.cont_no)
    if username and password:
        if not quiet_stdout:
            print(f"Melakukan login ke {args.login_url} sebagai {username}...")
        ok, token, _parsed, err = login_with_curl(
            username=username,
            password=password,
            curl_bin=curl_bin,
            login_url=args.login_url,
            timeout=args.timeout,
            insecure=args.insecure,
        )
        if not ok:
            raise PermissionError(err)
        if not quiet_stdout:
            print("Login berhasil.")
        return token

    if args.token:
        return args.token

    raise PermissionError(
        "Token/kredensial belum tersedia. Isi API_USERNAME & API_PASSWORD di .env, "
        "atau gunakan --token / --prompt-login."
    )


def fetch_unique_statuses(
    unique_cont_nos: list[str],
    args: argparse.Namespace,
    curl_bin: str,
    token: str,
) -> dict[str, ContractStatusResult]:
    """Ambil detail status kontrak untuk setiap CONT_NO unik."""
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
    completed = 0
    quiet_stdout = args.json or bool(args.cont_no)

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
                    f"Autentikasi gagal ({res.error}) saat cek CONT_NO={res.cont_no}."
                )

            if not quiet_stdout and (args.verbose or completed % 25 == 0 or completed == total):
                kind_tag = f"[{res.contract_type}] " if res.contract_type else ""
                summary = (
                    kind_tag + " | ".join(res.fields[f] for f in STATUS_DETAIL_FIELDS)
                    if res.ok
                    else res.error
                )
                print(f"[{completed}/{total}] CONT_NO={res.cont_no} -> {summary}")

    return results


def evaluate_rows(
    target_rows: list[tuple[int, str]],
    args: argparse.Namespace,
    curl_bin: str,
    token: str,
) -> tuple[dict[str, ContractStatusResult], dict[str, int]]:
    """Dry-run atau ambil status API untuk daftar baris (row_id, cont_no)."""
    if args.dry_run:
        if target_rows:
            cmd = build_curl_command(
                curl_bin=curl_bin,
                api_url=args.url,
                payload=build_payload(target_rows[0][1]),
                token=token,
                cookie=args.cookie,
                extra_headers=args.header,
                timeout=args.timeout,
                insecure=args.insecure,
            )
            print("Dry run - contoh perintah curl untuk baris pertama:")
            print(format_curl_preview(cmd, show_secrets=args.show_secrets))
        return {}, {"total": len(target_rows), "sukses": 0, "error": 0}

    quiet_stdout = args.json or bool(args.cont_no)
    unique_cont_nos = list(dict.fromkeys(cont_no for _, cont_no in target_rows))
    if not quiet_stdout:
        print(f"Memproses {len(target_rows)} baris ({len(unique_cont_nos)} CONT_NO unik)...")
    api_results = fetch_unique_statuses(unique_cont_nos, args, curl_bin, token)
    return api_results, {"total": len(target_rows), "sukses": 0, "error": 0}


def write_json_output(
    json_path: Path,
    target_rows: list[tuple[int, str]],
    api_results: dict[str, ContractStatusResult],
) -> None:
    """Simpan ringkasan hasil pengecekan ke file JSON."""
    payload = [api_results[cont_no].to_output_dict() for _, cont_no in target_rows]
    json_path.write_text(json.dumps(payload, indent=2, ensure_ascii=False), encoding="utf-8")


def process_xlsx(
    input_path: Path,
    output_path: Path,
    args: argparse.Namespace,
    curl_bin: str,
    token: str,
) -> dict[str, int]:
    """Baca Excel .xlsx dan tulis Status Kontrak, Status Pinjaman, Sisa Hutang, Sisa Tenor, Tanggal PPD."""
    wb = openpyxl.load_workbook(input_path)
    ws = wb[args.sheet] if args.sheet else wb.active

    headers = [normalize_cell_value(ws.cell(row=1, column=c).value) for c in range(1, ws.max_column + 1)]
    cont_idx, existing_cols = find_status_columns(headers)

    next_col = ws.max_column + 1
    target_cols: dict[str, int] = {}
    for field in STATUS_DETAIL_FIELDS:
        col_idx = existing_cols[field]
        if col_idx is None:
            target_cols[field] = next_col
            ws.cell(row=1, column=next_col, value=field).font = Font(bold=True)
            next_col += 1
        else:
            target_cols[field] = col_idx + 1

    target_rows: list[tuple[int, str]] = []
    for row_num in range(2, ws.max_row + 1):
        cont_no = normalize_cell_value(ws.cell(row=row_num, column=cont_idx + 1).value)
        if not cont_no:
            continue
        target_rows.append((row_num, cont_no))
        if args.limit and len(target_rows) >= args.limit:
            break

    api_results, stats = evaluate_rows(target_rows, args, curl_bin, token)
    if args.dry_run:
        return stats

    for row_num, cont_no in target_rows:
        res = api_results[cont_no]
        row_values = format_status_row_values(res)
        for field, col_num in target_cols.items():
            ws.cell(row=row_num, column=col_num, value=row_values[field])
        stats["sukses" if res.ok else "error"] += 1

    wb.save(output_path)
    if args.json_output:
        write_json_output(Path(args.json_output), target_rows, api_results)
    if args.json:
        print(json.dumps([api_results[c].to_output_dict() for _, c in target_rows], indent=2, ensure_ascii=False))
    return stats


def process_csv(
    input_path: Path,
    output_path: Path,
    args: argparse.Namespace,
    curl_bin: str,
    token: str,
) -> dict[str, int]:
    """Baca CSV dan tulis Status Kontrak, Status Pinjaman, Sisa Hutang, Sisa Tenor, Tanggal PPD."""
    with input_path.open("r", encoding="utf-8-sig", newline="") as f:
        rows = list(csv.reader(f))
    if not rows:
        raise ValueError("File CSV kosong.")

    headers = rows[0]
    cont_idx, existing_cols = find_status_columns(headers)
    target_cols: dict[str, int] = {}
    for field in STATUS_DETAIL_FIELDS:
        col_idx = existing_cols[field]
        if col_idx is None:
            headers.append(field)
            target_cols[field] = len(headers) - 1
        else:
            target_cols[field] = col_idx

    max_needed = max(target_cols.values())
    target_rows: list[tuple[int, str]] = []
    for idx in range(1, len(rows)):
        row = rows[idx]
        while len(row) <= max_needed:
            row.append("")
        cont_no = row[cont_idx].strip() if cont_idx < len(row) else ""
        if not cont_no:
            continue
        target_rows.append((idx, cont_no))
        if args.limit and len(target_rows) >= args.limit:
            break

    api_results, stats = evaluate_rows(target_rows, args, curl_bin, token)
    if args.dry_run:
        return stats

    for row_idx, cont_no in target_rows:
        res = api_results[cont_no]
        row_values = format_status_row_values(res)
        for field, col_idx in target_cols.items():
            rows[row_idx][col_idx] = row_values[field]
        stats["sukses" if res.ok else "error"] += 1

    with output_path.open("w", encoding="utf-8", newline="") as f:
        csv.writer(f).writerows(rows)
    if args.json_output:
        write_json_output(Path(args.json_output), target_rows, api_results)
    if args.json:
        print(json.dumps([api_results[c].to_output_dict() for _, c in target_rows], indent=2, ensure_ascii=False))
    return stats


def parse_args(argv: list[str] | None = None) -> argparse.Namespace:
    """Parse argumen CLI dengan fallback ke .env dan environment variables."""
    env_file_vars = load_dotenv(Path(__file__).resolve().parent / ".env")

    def _env(key: str, default: str = "") -> str:
        return os.environ.get(key) or env_file_vars.get(key) or default

    parser = argparse.ArgumentParser(
        description=(
            "Modul terpisah: cek Status Kontrak, Status Pinjaman, Sisa Hutang, Sisa Tenor, "
            "dan Tanggal PPD dari API contract-status/detail via curl."
        )
    )
    parser.add_argument(
        "-c",
        "--cont-no",
        action="append",
        default=[],
        help="Cek satu atau lebih CONT_NO langsung (output JSON) tanpa file Excel.",
    )
    parser.add_argument(
        "-i",
        "--input",
        default=DEFAULT_INPUT_FILE,
        help=f"Path file input .xlsx atau .csv untuk mode batch (default: {DEFAULT_INPUT_FILE}).",
    )
    parser.add_argument(
        "-o",
        "--output",
        default="",
        help="Path file output batch (default: <nama_input>_status_result.<ext>).",
    )
    parser.add_argument("--in-place", action="store_true", help="Update file input secara langsung.")
    parser.add_argument("--sheet", default="", help="Nama sheet Excel (default: sheet aktif).")
    parser.add_argument("--json", action="store_true", help="Cetak hasil dalam format JSON ke stdout.")
    parser.add_argument("--json-output", default="", help="Simpan ringkasan hasil JSON ke file.")
    parser.add_argument("--url", default=_env("API_URL", DEFAULT_API_URL), help="URL detail API (JF).")
    parser.add_argument(
        "--funding-url",
        default=_env("API_FUNDING_URL", DEFAULT_FUNDING_API_URL),
        help="URL detail API jika response isFunding=true.",
    )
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
                cmd = build_curl_command(
                    curl_bin=curl_bin,
                    api_url=args.url,
                    payload=build_payload(unique_conts[0]),
                    token=token,
                    cookie=args.cookie,
                    extra_headers=args.header,
                    timeout=args.timeout,
                    insecure=args.insecure,
                )
                print(format_curl_preview(cmd, show_secrets=args.show_secrets))
                return 0

            results = fetch_unique_statuses(unique_conts, args, curl_bin, token)
            output_list = [results[c].to_output_dict() for c in unique_conts]
            payload_out: Any = output_list[0] if len(output_list) == 1 else output_list
            if args.json_output:
                Path(args.json_output).write_text(
                    json.dumps(payload_out, indent=2, ensure_ascii=False),
                    encoding="utf-8",
                )
            print(json.dumps(payload_out, indent=2, ensure_ascii=False))
            return 0 if all(results[c].ok for c in unique_conts) else 1

        input_path = Path(args.input)
        if not input_path.is_file() and args.input == DEFAULT_INPUT_FILE:
            legacy_path = Path("check status kontrak.xlsx")
            if legacy_path.is_file():
                input_path = legacy_path
        if not input_path.is_file():
            print(f"Error: File input tidak ditemukan: {input_path}", file=sys.stderr)
            return 1

        if args.in_place:
            output_path = input_path
        elif args.output:
            output_path = Path(args.output)
        else:
            output_path = input_path.with_name(f"{input_path.stem}_status_result{input_path.suffix}")

        suffix = input_path.suffix.lower()
        if suffix in (".xlsx", ".xlsm"):
            stats = process_xlsx(input_path, output_path, args, curl_bin, token)
        elif suffix == ".csv":
            stats = process_csv(input_path, output_path, args, curl_bin, token)
        else:
            print(f"Error: Format file tidak didukung '{suffix}'. Gunakan .xlsx atau .csv.", file=sys.stderr)
            return 1
    except PermissionError as exc:
        print(f"\n[AUTH ERROR] {exc}", file=sys.stderr)
        return 2
    except Exception as exc:
        print(f"Error: {exc}", file=sys.stderr)
        return 1

    if not args.dry_run and not args.json:
        print("\n=== Selesai ===")
        print(f"Output file    : {output_path.resolve()}")
        print(f"Total diproses : {stats['total']}")
        print(f"Sukses         : {stats['sukses']}")
        print(f"Error          : {stats['error']}")

    return 0


if __name__ == "__main__":
    raise SystemExit(main())
