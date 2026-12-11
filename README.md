# Contract Checker Suite (`curl` + Login + Excel/CSV + GUI)

Kumpulan aplikasi berbasis `curl.exe` + Python + `openpyxl` untuk mengecek data kontrak ke API `https://jointfinance.adira.co.id/api/v1/lms/report/contract-status/detail` (dengan autentikasi login `https://jointfinance.adira.co.id/api/v1/identity/auth/login`). Jika response awal mengembalikan `isFunding = true`, aplikasi otomatis melakukan hit ulang ke `https://jointfinance.adira.co.id/api/v1/lms/funding/report/contract-status/detail`; jika `isFunding = false`, kontrak dianggap **JF** dan langsung memakai response awal.

## Modul & File yang Tersedia

1. **Cek Kesesuaian `CONT_NO` & `SCHD NO`** (`check_contracts.py` / `run.bat`)
   - Membandingkan `contractualFlow -> installmentNumber` terhadap kolom `SCHD NO` di Excel/CSV.
   - Mengisi kolom `STATUS` menjadi **`double`** jika cocok, atau **`tidak di temukan`** jika tidak cocok.
2. **Cek Status Kontrak & Pinjaman** (`check_contract_status.py` / `run_contract_status.bat`)
   - Mengecek satu atau batch `CONT_NO` dengan balikan JSON dan update Excel/CSV untuk kolom:
     - `Status Kontrak`
     - `Status Pinjaman`
     - `Sisa Hutang` (atau `OS Pembiayaan` untuk kontrak Funding)
     - `Sisa Tenor`
     - `Tanggal PPD`
3. **Aplikasi Desktop GUI** (`app_gui.py` / `run_gui.bat`)
   - Menyediakan Form Login, 2 tab modul di atas, serta tombol **Stop** di setiap proses untuk menghentikan pengiriman JSON kapan saja.

## Cara Menggunakan

### A. Modul Cek Status Kontrak & Pinjaman (JSON & Excel/CSV)

- **Cek satu atau beberapa `CONT_NO` langsung (output JSON ke terminal):**
  ```powershell
  python check_contract_status.py -c 041126111927
  python check_contract_status.py -c 041126111927 -c 630123120118 --json-output hasil_status.json
  ```
- **Cek batch dari file Excel/CSV (update kolom Excel + simpan JSON):**
  ```powershell
  python check_contract_status.py -i check_status_kontrak.xlsx -o check_status_kontrak_status_result.xlsx --json-output check_status_kontrak_status_result.json
  ```
  Atau jalankan `run_contract_status.bat` (tanpa argumen untuk batch `check_status_kontrak.xlsx`, atau `run_contract_status.bat 041126111927` untuk cek 1 `CONT_NO`).

### B. Modul Cek `SCHD NO` (`double` / `tidak di temukan`)

```powershell
python check_contracts.py -i input_contracts.xlsx -o input_contracts_result.xlsx --save-responses-dir responses
```
Atau klik dua kali `run.bat` (pastikan `API_TOKEN` atau kredensial di `.env` sudah terisi).

### C. Aplikasi GUI

```powershell
python app_gui.py
```
Atau klik dua kali `run_gui.bat`.

## Versioning & Cek Update

Aplikasi menggunakan file [VERSION](file:///d:/Project/NJF/VERSION) (`1.0.0`) dan modul [app_version.py](file:///d:/Project/NJF/app_version.py) untuk memastikan aplikasi lokal sama dengan versi terbaru di GitHub:

- **Di GUI**: Versi tampil di judul window, halaman Login, dan header utama, serta otomatis dicek saat startup. Klik tombol **Cek Versi** untuk cek manual kapan saja.
- **Di Terminal**:
  ```powershell
  python app_version.py
  python app_version.py --json
  python check_contract_status.py --version
  python check_contract_status.py --check-update
  python check_contracts.py --check-update
  ```

## Konfigurasi `.env`

Salin `.env.example` menjadi `.env` lalu isi `API_USERNAME` & `API_PASSWORD` (untuk login otomatis pada `check_contract_status.py` & `app_gui.py`) atau `API_TOKEN`.
