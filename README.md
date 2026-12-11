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
3. **Cek Skip Angsuran / Skip Paid** (`check_skip_paid.py` / `run_skip_paid.bat`)
   - Mendeteksi kontrak yang ada angsuran **belum terbayar padahal angsuran setelahnya sudah terbayar**, lalu mengisi kolom `Status`, `OS Pembiayaan`, `Angsuran ke Skip`, dan `Angsuran Terakhir` (lihat format di bagian C).
4. **Aplikasi Desktop GUI** (`app_gui.py` / `run_gui.bat`)
   - Menyediakan Form Login, 3 tab modul di atas, serta tombol **Stop** di setiap proses untuk menghentikan pengiriman JSON kapan saja.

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

### C. Modul Cek Skip Angsuran (Skip Paid)

Format Excel/CSV (lihat contoh `3.check.xlsx`) — isi hanya kolom `CONT_NO`; empat kolom lain diisi program (jika belum ada, otomatis ditambahkan di kanan):

| CONT_NO | Status | OS Pembiayaan | Angsuran ke Skip | Angsuran Terakhir |
|---|---|---|---|---|
| 010425428951 | Skip Angsuran | Rp 25.575.672 | 8 | 11 |

**Aturan:** dari `contractualFlow`, *angsuran terakhir* = nomor `installmentNumber` tertinggi dengan `installmentStatus = PAID`. *Skip* = angsuran yang belum `PAID` dengan nomor lebih kecil dari angsuran terakhir tersebut. Angsuran berstatus `UNPAID` setelah angsuran terakhir **bukan** skip (belum jatuh tempo/belum dibayar wajar). Jika satu nomor muncul lebih dari sekali, entri dengan `version` tertinggi dipakai.

| Kondisi | `Status` | `Angsuran ke Skip` | `Angsuran Terakhir` |
|---|---|---|---|
| Ada angsuran di-skip | `Skip Angsuran` | `8`, atau `3, 5` jika lebih dari satu | nomor terakhir terbayar |
| Tidak ada yang di-skip | `Tidak Skip` | kosong | nomor terakhir terbayar |
| Belum ada angsuran terbayar | `Belum Ada Pembayaran` | kosong | kosong |
| `contractualFlow` kosong | `tidak di temukan` | kosong | kosong |
| API gagal | `ERROR: ...` | kosong | kosong |

`OS Pembiayaan` hanya diisi untuk kontrak **Funding** (`isFunding = true`, otomatis memakai endpoint Funding; contoh di atas adalah kontrak Funding); untuk **JF** dibiarkan kosong.

- **Cek satu atau beberapa `CONT_NO` langsung (output JSON):**
  ```powershell
  python check_skip_paid.py -c 010425428951
  ```
- **Cek batch dari file Excel/CSV:**
  ```powershell
  python check_skip_paid.py -i 3.check.xlsx -o 3.check_skip_result.xlsx --json-output 3.check_skip_result.json
  ```
  Atau jalankan `run_skip_paid.bat` (tanpa argumen untuk batch `3.check.xlsx`, atau `run_skip_paid.bat 010425428951` untuk cek 1 `CONT_NO`). Tanpa `-o`, hasil disimpan ke `<nama_input>_skip_result.<ext>`.

### D. Aplikasi GUI

```powershell
python app_gui.py
```
Atau klik dua kali `run_gui.bat`. Tab **3. Cek Skip Angsuran** memakai format dan aturan yang sama dengan modul C.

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
  python check_skip_paid.py --version
  ```

## Konfigurasi `.env`

Salin `.env.example` menjadi `.env` lalu isi `API_USERNAME` & `API_PASSWORD` (untuk login otomatis pada `check_contract_status.py` & `app_gui.py`) atau `API_TOKEN`.

**Keamanan kredensial:** password login, token, cookie, header tambahan (`EXTRA_HEADERS`), dan body request dikirim ke `curl` lewat **stdin** (`curl -K -`, lihat `curl_secure.py`), bukan sebagai argumen proses, sehingga tidak terlihat di Task Manager atau daftar proses. Perintah `--dry-run` menyamarkan nilainya; tambahkan `--show-secrets` hanya jika memang perlu melihat nilai aslinya.
