"""Tests: rahasia curl (token, cookie, header, password login) tidak boleh masuk argumen proses."""

from __future__ import annotations

import http.server
import json
import os
import shutil
import threading
import unittest
from typing import Any
from unittest.mock import patch

import check_contract_status as ccs
import check_contracts as cc
import curl_secure as cs

CURL_BIN = shutil.which("curl.exe") or shutil.which("curl")
API_URL = "https://example.test/api/v1/detail"
PAYLOAD = {"filter": [{"fieldName": "d.CONT_NO", "value": "010425428951", "operation": "EQUALS"}]}
SECRETS = ("SECRET-TOKEN", "SECRET-COOKIE", "SECRET-KEY")


def build_with_secrets(**overrides: Any) -> cs.CurlCommand:
    kwargs: dict[str, Any] = {
        "token": "SECRET-TOKEN",
        "cookie": "sid=SECRET-COOKIE",
        "extra_headers": ["x-api-key: SECRET-KEY"],
    }
    kwargs.update(overrides)
    return cs.build_curl_command("curl", API_URL, PAYLOAD, **kwargs)


class TestQuoteConfigValue(unittest.TestCase):
    def test_backslash_dan_kutip_di_escape(self) -> None:
        self.assertEqual(cs.quote_config_value('a"b\\c'), '"a\\"b\\\\c"')

    def test_urutan_unicode_json_tidak_hilang(self) -> None:
        # curl membuang backslash sebelum huruf lain; jadi \u harus ditulis \\u agar tetap utuh.
        self.assertEqual(cs.quote_config_value('{"p":"\\u00e9"}'), '"{\\"p\\":\\"\\\\u00e9\\"}"')

    def test_karakter_kontrol_ditolak(self) -> None:
        for bad in ("a\nb", "a\rb", "a\tb", "a\x00b", "a\x1bb", "a\x7fb"):
            with self.assertRaises(ValueError, msg=repr(bad)):
                cs.quote_config_value(bad)

    def test_build_stdin_config_satu_opsi_per_baris(self) -> None:
        text = cs.build_stdin_config(["A: 1", "B: x y"], '{"k":"v"}')
        self.assertEqual(text.splitlines(), ['header = "A: 1"', 'header = "B: x y"', 'data-raw = "{\\"k\\":\\"v\\"}"'])
        self.assertTrue(text.endswith("\n"))

    def test_body_memakai_data_raw_agar_awalan_at_bukan_nama_file(self) -> None:
        # `data = "@file"` akan membaca file lokal; `data-raw` memperlakukannya sebagai teks biasa.
        text = cs.build_stdin_config([], "@C:/rahasia.txt")
        self.assertEqual(text, 'data-raw = "@C:/rahasia.txt"\n')

    def test_header_berawalan_at_ditolak_karena_curl_membaca_file(self) -> None:
        for bad in ("@C:/rahasia.txt", "  @headers.txt"):
            with self.assertRaises(ValueError, msg=bad):
                cs.build_stdin_config([bad], None)


class TestBuildCurlCommand(unittest.TestCase):
    def test_rahasia_tidak_ada_di_argumen_proses(self) -> None:
        argv_text = "\n".join(build_with_secrets())
        for secret in SECRETS:
            self.assertNotIn(secret, argv_text)
        self.assertNotIn("Authorization", argv_text)
        self.assertNotIn("Cookie", argv_text)
        self.assertNotIn("010425428951", argv_text)  # body juga lewat stdin

    def test_rahasia_dikirim_lewat_stdin_config(self) -> None:
        config = build_with_secrets().stdin_config
        self.assertIn('header = "Authorization: Bearer SECRET-TOKEN"', config)
        self.assertIn('header = "Cookie: sid=SECRET-COOKIE"', config)
        self.assertIn('header = "x-api-key: SECRET-KEY"', config)
        self.assertIn("data-raw = ", config)
        self.assertIn("010425428951", config)

    def test_argumen_meminta_konfigurasi_dari_stdin(self) -> None:
        cmd = build_with_secrets()
        self.assertEqual(cmd[cmd.index("-K") + 1], "-")

    def test_argumen_lama_yang_dipakai_pemanggil_tetap_ada(self) -> None:
        cmd = build_with_secrets()
        self.assertEqual(cmd[cmd.index("POST") + 1], API_URL)  # dipakai tes lama: cmd[cmd.index("POST") + 1]
        self.assertIn("--max-time", cmd)
        self.assertIn("Content-Type: application/json", cmd)

    def test_prefix_bearer_dinormalisasi(self) -> None:
        for token in ("abc123", "Bearer abc123", "  abc123  "):
            config = cs.build_curl_command("curl", API_URL, PAYLOAD, token=token).stdin_config
            self.assertIn('header = "Authorization: Bearer abc123"', config)

    def test_tanpa_rahasia_tetap_valid(self) -> None:
        cmd = cs.build_curl_command("curl", API_URL, PAYLOAD)
        self.assertNotIn("Authorization", cmd.stdin_config)
        self.assertIn("data-raw = ", cmd.stdin_config)

    def test_insecure_menambah_flag_k_kecil(self) -> None:
        self.assertIn("-k", cs.build_curl_command("curl", API_URL, PAYLOAD, insecure=True))
        self.assertNotIn("-k", cs.build_curl_command("curl", API_URL, PAYLOAD))

    def test_header_dengan_crlf_ditolak_bukan_diinjeksi(self) -> None:
        with self.assertRaises(ValueError):
            cs.build_curl_command("curl", API_URL, PAYLOAD, token="abc\r\nX-Evil: 1")
        with self.assertRaises(ValueError):
            cs.build_curl_command("curl", API_URL, PAYLOAD, extra_headers=["x: 1\nheader = evil"])

    def test_kedua_modul_memakai_implementasi_bersama(self) -> None:
        self.assertIs(ccs.build_curl_command, cs.build_curl_command)
        self.assertIs(cc.build_curl_command, cs.build_curl_command)
        self.assertIs(ccs.format_curl_preview, cs.format_curl_preview)
        self.assertIs(cc.format_curl_preview, cs.format_curl_preview)


class TestPreview(unittest.TestCase):
    def test_preview_menyamarkan_rahasia_secara_default(self) -> None:
        preview = cs.format_curl_preview(build_with_secrets())
        for secret in SECRETS:
            self.assertNotIn(secret, preview)
        self.assertIn("Authorization: ***", preview)
        self.assertIn("Cookie: ***", preview)
        self.assertIn("x-api-key: ***", preview)
        self.assertIn("-K -", preview)
        self.assertIn(API_URL, preview)

    def test_preview_show_secrets_menampilkan_nilai_asli(self) -> None:
        preview = cs.format_curl_preview(build_with_secrets(), show_secrets=True)
        for secret in SECRETS:
            self.assertIn(secret, preview)

    def test_preview_menyamarkan_password_di_body(self) -> None:
        cmd = cs.build_curl_command("curl", API_URL, {"username": "u", "password": "hunter2"})
        self.assertNotIn("hunter2", cs.format_curl_preview(cmd))
        self.assertIn("hunter2", cs.format_curl_preview(cmd, show_secrets=True))


class _Handler(http.server.BaseHTTPRequestHandler):
    def do_POST(self) -> None:  # noqa: N802 (nama API http.server)
        length = int(self.headers.get("Content-Length", "0"))
        body = self.rfile.read(length).decode("utf-8")
        seen = {k.lower(): v for k, v in self.headers.items()}
        self.server.seen.append({"path": self.path, "headers": seen, "body": body})  # type: ignore[attr-defined]
        if self.path == "/login":
            response: dict[str, Any] = {"data": {"access_token": "tok-from-server"}}
        else:
            response = {"data": {"isFunding": False, "contractualFlow": []}}
        raw = json.dumps(response).encode("utf-8")
        self.send_response(200)
        self.send_header("Content-Type", "application/json")
        self.send_header("Content-Length", str(len(raw)))
        self.end_headers()
        self.wfile.write(raw)

    def log_message(self, *_args: object) -> None:
        return None


@unittest.skipUnless(CURL_BIN, "curl tidak tersedia di PATH")
class TestEndToEndLocalServer(unittest.TestCase):
    server: Any
    base: str

    @classmethod
    def setUpClass(cls) -> None:
        cls.env_patch = patch.dict(os.environ, {"NO_PROXY": "127.0.0.1", "no_proxy": "127.0.0.1"})
        cls.env_patch.start()
        cls.server = http.server.ThreadingHTTPServer(("127.0.0.1", 0), _Handler)
        cls.server.seen = []
        threading.Thread(target=cls.server.serve_forever, daemon=True).start()
        cls.base = f"http://127.0.0.1:{cls.server.server_address[1]}"

    @classmethod
    def tearDownClass(cls) -> None:
        cls.server.shutdown()
        cls.server.server_close()
        cls.env_patch.stop()

    def setUp(self) -> None:
        self.server.seen.clear()

    def test_header_dan_body_tiba_utuh_sementara_argumen_bersih(self) -> None:
        for name, module in (("check_contract_status", ccs), ("check_contracts", cc)):
            with self.subTest(modul=name):
                self.server.seen.clear()
                cmd = module.build_curl_command(
                    CURL_BIN,
                    f"{self.base}/detail",
                    PAYLOAD,
                    token="SECRET-TOKEN",
                    cookie="sid=SECRET-COOKIE",
                    extra_headers=["x-api-key: SECRET-KEY"],
                )
                for secret in SECRETS:
                    self.assertNotIn(secret, "\n".join(cmd))

                ok, http_code, parsed, error = module._run_curl_json(cmd, retries=0)

                self.assertTrue(ok, error)
                self.assertEqual(http_code, 200)
                self.assertEqual(parsed["data"]["isFunding"], False)
                self.assertEqual(len(self.server.seen), 1)
                seen = self.server.seen[0]
                self.assertEqual(seen["headers"]["authorization"], "Bearer SECRET-TOKEN")
                self.assertEqual(seen["headers"]["cookie"], "sid=SECRET-COOKIE")
                self.assertEqual(seen["headers"]["x-api-key"], "SECRET-KEY")
                self.assertEqual(seen["headers"]["content-type"], "application/json")
                self.assertEqual(json.loads(seen["body"]), PAYLOAD)

    def test_login_dengan_password_berkarakter_khusus(self) -> None:
        password = 'p@ss"w\\ord $HOME %PATH% {x} é ñ 日本'
        with patch.object(ccs, "_run_curl_json", wraps=ccs._run_curl_json) as spy:
            ok, token, _parsed, error = ccs.login_with_curl(
                "user.test", password, CURL_BIN, login_url=f"{self.base}/login", timeout=10
            )

        self.assertTrue(ok, error)
        self.assertEqual(token, "tok-from-server")
        argv_text = "\n".join(spy.call_args.args[0])
        self.assertNotIn("p@ss", argv_text)
        self.assertNotIn("user.test", argv_text)
        self.assertEqual(len(self.server.seen), 1)
        self.assertEqual(json.loads(self.server.seen[0]["body"]), {"username": "user.test", "password": password})

    def test_call_status_api_with_curl_end_to_end(self) -> None:
        res = ccs.call_status_api_with_curl(
            cont_no="010425428951",
            curl_bin=CURL_BIN,
            api_url=f"{self.base}/detail",
            token="SECRET-TOKEN",
            cookie="sid=SECRET-COOKIE",
            extra_headers=["x-api-key: SECRET-KEY"],
            retries=0,
        )
        self.assertTrue(res.ok, res.error)
        self.assertIs(res.is_funding, False)
        self.assertEqual(self.server.seen[0]["headers"]["authorization"], "Bearer SECRET-TOKEN")
        self.assertEqual(json.loads(self.server.seen[0]["body"]), ccs.build_payload("010425428951"))

    def test_call_api_with_curl_modul_1_end_to_end(self) -> None:
        res = cc.call_api_with_curl(
            cont_no="010425428951",
            curl_bin=CURL_BIN,
            api_url=f"{self.base}/detail",
            token="SECRET-TOKEN",
            retries=0,
        )
        self.assertTrue(res.ok, res.error)
        self.assertEqual(self.server.seen[0]["headers"]["authorization"], "Bearer SECRET-TOKEN")


if __name__ == "__main__":
    unittest.main()
