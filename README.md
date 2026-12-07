# Dupoin DPM Tools

D&W Calculator plus Deal Segregator, PL by Desk and Segregated for the DPM Malaysia team.

GitHub: https://github.com/gorillaworkout/dpm_calculator

## D&W Calculator — auto hitung Handling Fee, Xero Rate, Xero USD, Forex Gain/Loss

Jalan di **macOS maupun Windows**. Yang menghitung adalah `hitung_dw.py`
(Python, lintas-platform). File launcher-nya beda per OS:

| File | OS | Cara pakai |
|---|---|---|
| `Hitung DW.app` | macOS | double-click → pilih file Excel |
| `Hitung DW.bat` | Windows | drag file Excel ke file .bat, atau double-click lalu drag |
| `Hitung DW.command` | macOS (cadangan) | klik kanan → Open With → Terminal |

Paket ini **khusus macOS** — hanya `Hitung DW.app` (+ `Hitung DW.command` sebagai
cadangan). Semua file `.py`-nya sendiri lintas-platform dan tidak bergantung macOS,
jadi untuk dipakai di server atau website cukup panggil `hitung_dw.py` langsung.
| `hitung_dw.py` | dua-duanya | lewat Terminal / Command Prompt |

---

## Setup Windows (sekali saja)

1. Download Python: <https://www.python.org/downloads/windows/>
2. Saat install, **CENTANG "Add python.exe to PATH"** (ini yang paling sering kelupaan).
3. Buka **Command Prompt**, jalankan:
   ```
   py -m pip install openpyxl
   ```
   **Pakai `py -m pip`, jangan `pip` saja.** Kalau `pip install openpyxl` menghasilkan
   `'pip' is not recognized as an internal or external command`, itu bukan berarti Python
   gagal terinstall — folder `Scripts` milik Python saja yang belum masuk PATH.
   `py -m pip` tidak butuh itu karena `py` dipasang langsung ke `C:\Windows`.
   Kalau `py` juga tidak dikenali: tutup semua Command Prompt dan buka yang baru
   (PATH tidak ter-refresh di jendela yang dibuka sebelum install).

   Langkah ini boleh dilewati — `Hitung DW.bat` otomatis memeriksa openpyxl
   dan menawarkan menginstallnya.
4. Copy seluruh folder `dw-calculator` ke Windows, mis. ke `C:\dw-calculator`.
5. Double-click `Hitung DW.bat`.

Kalau muncul `Python belum terpasang / belum masuk PATH`, ulangi langkah 2
(install ulang Python dan centang kotak PATH-nya).

## Setup macOS (sekali saja)
```bash
python3 -m pip install --user openpyxl
```
Lalu double-click `Hitung DW.app`.

## Server (web app)

```bash
python3 -m pip install -r requirements.txt
```

`pdfplumber` reads the FinanceOS PDF for PL by Desk and does not need poppler.
`poppler-utils` (`pdftotext -layout`) is only a fallback, used when pdfplumber
is not installed.

### Version (`VERSION`)

The footer of every page, error/STOP messages, and `GET /version` (login
required) show the running version, for example `DW Calculator v1.39 · 2026-11-05`.
It comes from the `VERSION` file at the repo root, read once when the app starts.
The server has no `.git`, so the version cannot come from git.

**Bump `VERSION` in every PR:** `version=1.<PR number>`, `build=<YYYY-MM-DD>`.
Do not put a commit SHA in it. Copy `VERSION` with the other files on every
deploy and restart the app. A missing file shows `version unknown`.

### Upload disk preflight (v1.40)

Before chunks start, the browser calls `GET /upload/preflight?bytes=&max_part=`
(auth required). The response is **English only** (Malaysia team) with `need` /
`free` / `max_part` / `max_part_fit` / `reason`, using peak disk =
`max(part) + ~20.54% of total + 256 MiB` over the whole lifecycle. Deal
Segregator **interleaves** upload and ingest: as soon as part *i* finishes
uploading, `POST /upload/ingest` parses it into a durable job index and deletes
the part file, then the browser uploads part *i+1*. Peak disk is therefore
truly ~max(part)+index+margin at every moment (including during upload), not
the sum of every part. The final form submit only zips the session.

When space is short the `reason` field distinguishes:
* `busy` — another upload/job is holding disk → *"The server is busy processing
  another upload right now. Please wait a few minutes and start the upload again."*
* `too_big` — the file would not fit even on an idle server → split hint quoting
  `max_part_fit` (typically ~8 GB max part).

There is **no resume**: on failure, cancel, or tab close the partial staging is
discarded and the user starts again from scratch. HTTP 507 is never retried and
never shown as a VPN/internet problem. Idle staging is swept after ~15 minutes
(`DW_UPLOAD_IDLE_SECONDS`) and also discarded promptly on `/upload/discard`.

### Upload log (`/upload/*`)

Every `/upload/*` request writes one line to stderr (the pm2 error log), for
example:

    upload 2026-10-21T11:40:12+07:00 POST /upload/chunk 200 bytes=10486123 ms=812 id=1a2b… file=0 seq=0 ip=203.0.113.9 user=kvb-ops

`ip` is `CF-Connecting-IP` (cloudflared connects from 127.0.0.1). A `note=` is
added for a re-sent chunk that was already stored, an out-of-order chunk, a short
or cut-off body (`408`, the browser retries), and a request that raised. File
contents are never logged. To check an incident: `grep '^upload ' <pm2 error log>`.
If no line exists for a chunk the browser says it sent, the request never reached
gunicorn (network, firewall, antivirus, or Cloudflare).

### Tests (`test_*.py`, v1.39)

Every test is a plain script; run them all from the repo root:

```bash
for t in test_*.py; do python3 "$t" > /dev/null 2>&1 && echo "ok   $t" || echo "FAIL $t"; done
```

(or one at a time, e.g. `python3 test_app.py`). The suite is self-contained and
must be green on a fresh checkout, on the server and on a laptop:

- **Own temp users DB, session key and jobs dir.** Each test calls
  `testkit.hermetic_env()` before `import app`; it *assigns* `DW_AUTH_DB`,
  `DW_JOB_DIR` and `DW_ADMIN_*` to a fresh temp dir (removed at exit), so an
  exported server env never leaks in. `testkit.assert_isolated()` then proves
  the app uses only that temp dir. Tests never read or write the real
  `users.db` or `session.key`.
- **Synthetic fixtures only.** Deals History CSVs, Equity FX, the DPM D&W
  source, `Template D&W.xlsx` (built with `buat_template.py`) and the PL by
  Desk FinanceOS PDF/Excel + Metabase workbook are generated by `testkit.py`.
  No client file is needed or committed.
- Needs the packages in `requirements.txt`; `test_upload_retry.py` also needs
  `node` to check the browser JavaScript. The `MT4 real-file` checks in
  `test_deal_segregator_mt4_*.py` are optional extras that run only when the
  private files are present (`MT4_ACCOUNT_TYPES`, …); the synthetic checks in
  the same files always run.

Deploy note: copy `testkit.py` together with the `test_*.py` files.

---

## Lewat Terminal / Command Prompt

macOS:
```bash
cd ~/Documents/Dupoin/dw-calculator
python3 hitung_dw.py ~/Downloads/"DPM-D&W.xlsx"
```

Windows:
```
cd C:\dw-calculator
py hitung_dw.py "C:\Users\NAMAMU\Downloads\DPM-D&W.xlsx"
```

Nama file wajib di dalam tanda kutip karena ada karakter `&`.
Hasil: `DPM-D&W-hasil.xlsx` di folder yang sama dengan file input. File asli tidak diubah.

---

## Bulan laporan — `--period` / dropdown di web app

Ekspor back office **selalu punya ekor**. File "Juni" yang diunduh dari back office
biasanya berisi **25 Mei s/d 5 Juli**: ekspornya disaring pakai *Apply Date*,
sementara laporan ini dibangun di atas *Paid Date* (deposit) dan *Completed Date*
(withdrawal). Kalau ekor itu ikut, `MTOATD` keluar 42 blok tanggal bukan 30, dan
totalnya memuat uang bulan lain.

Di web app ada dropdown **Report month** yang **wajib** diisi (default: bulan lalu).
Lewat Terminal:

```bash
python3 isi_template.py "sumber.xlsx" --bulan 2026-06 -o kerja.xlsx
python3 hitung_dw.py    "kerja.xlsx"  --period 2026-06
```

Basis tanggalnya sama dengan yang dipakai seluruh laporan — kolom `Date` per baris,
yaitu `Paid Date` untuk sheet `D` dan `Completed Date` untuk sheet `W` — jadi satu
baris masuk bulan yang sama di `D&W Report`, `MTOATD` dan `Payment Channel Balance`.
Yang ikut disaring: sheet **D**, sheet **W**, dan **Fund Transfer Table**
(J Wallet + kolom *Fund transfer* di Payment Channel Balance).

Baris yang dibuang **tetap ada** di sheet D/W, hanya 4 kolom hitungannya dikosongkan
dan diarsir abu-abu — filter `(Blanks)` untuk melihatnya. Rinciannya di sheet
`Missing Data` bagian **0**, aturannya di sheet `Legend` bagian **REPORT MONTH**.

Kalau tidak ada satu pun baris yang cocok, tool **berhenti** dan menyebut bulan apa
saja yang sebenarnya ada di file itu. Sengaja gagal: workbook kosong yang kelihatan
normal lebih berbahaya daripada pesan error.

Tanpa `--period`, semua tanggal dihitung (perilaku lama) dan itu ditulis merah di
sheet `Legend`.

Terbukti pada file uji 38 MB (`June - ..._Test 1.xlsx`, 25 Mei – 5 Jul):

| | tanpa `--period` | `--period 2026-06` |
|---|---|---|
| baris dihitung | 168.732 | 128.210 |
| blok tanggal MTOATD | 42 (25 Mei – 5 Jul) | **30 (Juni saja)** |
| baris dibuang | – | 40.901 (D: 17.805 Mei + 7.177 Jul; W: 11.114 Mei + 4.804 Jul + 1 tanpa tanggal) |

---

## Yang dihitung

4 kolom baru di kanan sheet `D` (dan `W` kalau ada):

| Kolom | Rumus | Format |
|---|---|---|
| Handling Fee | `Transaction × rate` dari sheet `D&W FEE`, dicocokkan Currency + Payment Gateway. Deposit pakai kolom Deposit, withdrawal pakai kolom Withdrawal (dibaca dari kolom `Source Name` tiap baris) | `#,##0.##` → `8,100`, `0.18` |
| Xero Rate | kurs di sheet `XERO` pada `Paid Date` + `Currency`. Kuning = tanggal belum ada di XERO, dipakai kurs tanggal terdekat sebelumnya | `#,##0.######` → `26,317.2`, `61.5507`, `1` |
| Xero USD | `Transaction ÷ Xero Rate` | `#,##0.00` |
| Forex Gain/Loss | deposit: `Xero USD − USD` · withdrawal: `USD − Xero USD` (tanda dibalik karena uang keluar — atur di `FLIP_FOREX_ON_WITHDRAWAL`) | `#,##0.00` |

### Sheet yang dihasilkan

| Sheet | Isi |
|---|---|
| `D` / `W` (dan sheet transaksi lain) | data aslimu + 4 kolom hitungan, ditandai warna. Kalau file sudah punya kolom `Handling Fee` / `Xero Rate` / `Xero USD` / `Forex Gain/-Loss` / `Currency Gain/Loss`, **kolom itu yang diisi** — judulnya tidak diubah, jadi tampilan file tetap sama |
| **`D&W Report`** | **ringkasan Currency × Payment Gateway, layout sama dengan report D&W yang sudah beredar** — bagian Deposit di atas, Withdrawal di bawah, masing-masing dengan Grand Total |
| `D&W Detail` | tabel datar gabungan semua sheet transaksi, satu baris per transaksi + kolom audit |
| `Missing Data` | rincian data yang belum ada: tanggal kurs yang tidak ada di `XERO` (per currency, per tanggal, berapa baris, kurs tanggal berapa yang dipakai, selisih berapa hari), rate fee yang belum ada, masalah data lain |
| `Legend` | penjelasan kolom & arti warna (English) |

Keempat sheet hasil **ditulis ulang tiap run** — jangan diedit manual.
Matikan semuanya dengan `--no-report`.

#### Sheet `D&W Report` — rumusnya

Dikelompokkan per `Currency` → `Payment Gateway`, memakai nilai **apa adanya**
(spasi di ujung nama gateway tidak dibuang, supaya `TRC20` dan `TRC20 ` tetap
terpisah seperti di pivot Excel).

**Bagian Deposit**

| Kolom | Rumus |
|---|---|
| `CRM USD ` | jumlah `USD` |
| `TRANSACTIONS` | jumlah `Transaction` |
| `Xero USD ` | jumlah `Xero USD` |
| `Total FE Gain/-Loss (USD)` | `Xero USD − CRM USD` |
| `CRM Average Rate` | `TRANSACTIONS ÷ CRM USD` |
| `Xero average Rate` | `TRANSACTIONS ÷ Xero USD` |
| `Recorded in Xero` | dikosongkan — diisi manual |
| `Rounding Adjustment` | `−Xero USD` |

**Bagian Withdrawal** (ada satu kolom tambahan, `Handling Charges Income`)

| Kolom | Rumus |
|---|---|
| `CRM USD ` | jumlah `USD` |
| `Handling Charges Income` | jumlah kolom `Charges` dari sheet `W` |
| `Transactions` | jumlah `Transaction` |
| `Xero USD ` | jumlah `Xero USD` |
| `Total FE Gain/-Loss (USD)` | `CRM USD − Xero USD` (tanda berlawanan dengan deposit) |
| `CRM average` | `Transactions ÷ CRM USD` |
| `Xero average` | `Transactions ÷ Xero USD` |
| `Recorded in Xero` | dikosongkan — diisi manual |
| `Rounding Adjustment` | `+Xero USD` |

**KVB: kolom basis Settlement Date (v1.30, `--settlement-columns`)**

Hanya untuk KVB (`KVB_ARG` di `app.py`: `isi_template.py --settlement-rows` +
`hitung_dw.py --settlement-columns`). DPM tidak berubah.

Deposit: `A Currency | B Payment Gateway | C CRM USD (Paid Date) | D CRM USD (Settlement Date) |
E TRANSACTIONS (Paid Date) | F TRANSACTIONS (Settlement Date) | G Xero USD | H Total FE Gain/-Loss (USD) |
I CRM Average Rate (Paid Date) | J CRM Average Rate (Settlement Date) | K Xero average Rate |
L Recorded in Xero | M Rounding Adjustment` — biru-kelabu A–G, hijau H–M.

Withdrawal: `A | B | C CRM USD (Completed Date) | D CRM USD (Settlement Date) |
E Handling Charges Income | F Transactions (Completed Date) | G Transactions (Settlement Date) |
H Xero USD | I Total FE Gain/-Loss (USD) | J CRM average (Completed Date) |
K CRM average (Settlement Date) | L Xero average | M Recorded in Xero | N Rounding Adjustment` —
biru-kelabu A–H, hijau I–N.

| Kolom | Rumus |
|---|---|
| `CRM USD (Settlement Date)` | jumlah `USD`, baris finish/success yang `Settlement Date`-nya di bulan laporan |
| `Transactions (Settlement Date)` | jumlah `Transaction`, basis yang sama |
| `CRM average (Settlement Date)` | `Σ Transactions (Settlement) ÷ Σ CRM USD (Settlement)`, kosong kalau 0 |

- Basis Settlement **ikut memuat** baris yang Paid / Completed Date-nya di bulan
  depan (atau bulan lalu) asal ada di file. `isi_template.py --settlement-rows`
  menyalinnya (tanpa menggeser saldo pembuka); `hitung_dw.py` memakainya **hanya**
  untuk kolom Settlement — records, pivot lama, MTOATD, Channel Balance, J Wallet,
  D&W Detail tetap sama persis (lihat catatan 3 Sep 2026 di `process_sheet`).
  Di sheet D/W baris itu tetap ada, kolom hitungannya kosong/abu-abu.
- `Settlement Date` kosong → hanya di basis lama, dilaporkan di Missing Data 7b.
- Rebate Withdrawal memakai `Settlement Date`-nya sendiri.
- Xero USD, FE, Xero average, Recorded in Xero, Rounding, Handling Charges tetap basis lama.
- Gateway yang hanya ada di basis Settlement dapat baris sendiri (kolom lain 0).
- Missing Data bagian 7: daftar baris khusus Settlement (7a), Settlement kosong (7b),
  Settlement di bulan lain (7c), dan cek deposit Settlement USD vs MTOATD CRM入金
  per currency (7d, informasi; selisih yang tidak terjelaskan = peringatan).
  Date Check menghitungnya sebagai "kept for Settlement Date columns only".

**KVB: Balance (USDT) di Payment Channel Balance (v1.32, `--cny-balance-usdt`)**

Hanya untuk KVB (`KVB_ARG` di `app.py`). DPM tidak berubah: tanpa flag, sheet
Payment Channel Balance tetap 11 kolom.

- Sumber rate: sheet **`CNY RATE`** di file upload KVB yang sama, kolom
  `Date | TD | Rate` (Rate = CNY per 1 USDT, mis. 6.74). Nama sheet dan header
  tidak peka huruf besar/kecil dan spasi (`cny rate`, ` DATE `). TD dicocokkan
  ke gateway lewat `kunci_channel` (`chip pay` = `ChipPay` = `CHIPPAY`). Tanggal
  boleh tanggal Excel atau teks (`2026-07-01`).
- Tiga kolom disisipkan di antara `Balance` dan `Status` pada **setiap baris CNY**
  (saldo pembuka dan harian): `CNY Rate`, `Balance (USDT)` (= Balance ÷ rate,
  disimpan sebagai nilai), `Rate source`. Baris non-CNY dan blok USD(CNY) kosong.
  Header: kolom data `ACB9CA`, kolom hitungan hijau (sama dengan D&W Report).
- Tanggal tanpa rate → rate tanggal sebelumnya yang terdekat, ditandai
  `(carried)`; kalau tidak ada → tanggal sesudahnya yang terdekat, `(carried back)`.
  Baris pembuka memakai rate pertama di periode. Rate 0 / negatif / teks →
  sel dikosongkan (tidak diisi diam-diam). Gateway tanpa rate → kosong + catatan.
  Rate < 1 dipakai apa adanya tapi dicatat (curiga USDT per CNY). Tanggal dobel:
  rate pertama dipakai, yang beda dicatat.
- Sheet tidak ada → run tetap jalan, kolom kosong, peringatan di log dan
  Missing Data (plus petunjuk kalau sheet lain punya header Date | TD | Rate).
- Missing Data bagian 8: gateway tanpa rate & TD yang tidak cocok (8a), tanggal
  yang memakai rate tanggal lain / dikosongkan (8b), baris CNY RATE yang tidak
  dipakai apa adanya (8c). Legend punya bagian "CNY BALANCE IN USDT".
- `siapkan_kvb.py` dan `isi_template.py` membawa sheet `CNY RATE` ke file hasil.

Judul, label, warna header, fill, format akuntansi, dan lebar kolom disamakan
dengan report aslinya. Periode di bawah judul bagian diambil dari bulan yang
paling banyak muncul di data — atur manual dengan `--period 2026-06`.

**Urutan grup** tidak bisa direproduksi dari report lama (urutannya tersimpan di
cache pivot Excel). Atur dengan `REPORT_GROUP_ORDER` di config:
`"value"` (default, CRM USD terbesar dulu), `"appearance"` (urutan kemunculan di
sheet), atau `"alpha"` (A–Z).

### Sheet `Legend` di file hasil
Tiap run, file hasil dapat sheet **`Legend`** berisi penjelasan keempat kolom
dan arti setiap warna, **dalam bahasa Inggris**, lengkap dengan contoh sel berwarna.
Sheet ini ditulis ulang setiap run, jadi jangan diedit manual.
Penjelasan yang sama juga terpasang sebagai komentar di sel header kolomnya
(arahkan kursor ke header `Handling Fee` / `Xero Rate` / dst).

### Arti warna sel
| Warna | Kolom | Arti |
|---|---|---|
| **Merah** `Handling Fee` | rate Currency + Payment Gateway belum ada di tabel fee. Sel sengaja **dikosongkan, bukan 0**, supaya tidak terhitung diam-diam. Tambahkan barisnya di sheet `D&W FEE` lalu hitung ulang |
| **Merah** `Xero Rate` / `Xero USD` / `Forex` | kurs tidak ditemukan sama sekali untuk tanggal + currency itu |
| **Kuning** `Xero Rate` | tanggalnya belum ada di sheet `XERO`, dipakai kurs tanggal terdekat sebelumnya. Lengkapi sheet XERO untuk menghilangkannya |

Keterangan ini juga terpasang sebagai komentar di sel header masing-masing kolom di Excel.

Baris `<CURRENCY>/Other` di tabel fee **hanya** dipakai kalau nama gateway di data
memang literal `Other`. Gateway lain yang tidak ketemu dibiarkan merah — jadi tidak
ada lagi rate yang diam-diam dianggap 0%.

### Kolom tanggal untuk cari kurs
Dicari berurutan sesuai `DATE_COLUMNS`: `Paid Date` → `Completed Date` → `Settlement Date` → `Apply Date`.
Sheet `D` punya `Paid Date` → dipakai. Sheet `W` tidak punya → turun ke **`Completed Date`**.
Kolom yang benar-benar dipakai selalu dicetak di laporan tiap run.

### Tanggal withdrawal kosong / teks / 1970 — fallback per baris (`tanggal_util.py`, v1.28; Rebate v1.29)
Sebelumnya `isi_template.py` dan `hitung_dw.py` hanya melihat **satu** kolom
(`Completed Date`). Baris Rebate Withdrawal yang `Completed Date`-nya kosong, teks
(`success`) atau 1970 — padahal jamnya ada di `Completed Time` — dibuang diam-diam
(Sep 2026: ±101.000 baris), dan sheet *Missing Data* tetap menulis "None".

Sekarang kedua script memakai **satu** fungsi (`tanggal_util.tentukan_tanggal`, juga untuk
jalur KVB karena KVB menjalankan script yang sama). Urutan per baris, sheet `W`:

1. `Completed Date` kalau tanggal sah (1990–2100). **Menang atas kolom lain**, termasuk
   baris backfill yang `Completed Time`-nya jauh lebih lama (dicatat sebagai "disagrees",
   bukan ditimpa). Mau sebaliknya? ganti `UTAMAKAN_WAKTU = True` di `tanggal_util.py`.
2. Kalau kosong / teks / tahun di luar 1990–2100: bagian **tanggal** dari `Completed Time`
   (datetime atau serial Excel > 1000; jam saja tidak dihitung).
3. Lalu `Settlement Date` — **kecuali** `Completed Date` memang 1970 (artinya "belum dibayar"):
   itu hanya boleh diselamatkan lewat `Completed Time`.
4. `Apply Date` **tidak pernah** dipakai (bisa jatuh di bulan yang salah).

#### v1.51 — DPM Deal Segregator: keempat sheet ikut Monthly Summary (out)
Permintaan tim DPM (7 Des 2026): semua hasil mengikuti Monthly-Out. Sekarang `Daily`,
`Daily - In`, `Monthly Summary` dan `Monthly Summary - In` sama-sama punya
**A = KYC Country**, **B = UID** dan kolom terakhir **Total Volume** (Volume ÷ 100 untuk
USC, selain itu Volume), header oranye `FFC000`. Kolom lama hanya bergeser dua ke kanan.
Dengan Client Equity FX, Total Volume ada setelah `Profit (USD)` di keempat sheet.
KVB (`--allow-mt4`) dan run tanpa `--kyc-lookup` tidak berubah.
Test: `test_deal_seg_kyc_all_sheets_v151.py`. Catatan v1.50 di bawah ("Daily tidak
berubah", "Total Volume hanya di out") sudah tidak berlaku.

#### v1.50 — DPM Deal Segregator: KYC Country + UID di Monthly Summary, Total Volume
Permintaan tim DPM Malaysia (Bayu, 26 Nov 2026). **Hanya DPM Deal Segregator**; KVB,
sheet `Daily` / `Daily - In` dan tool lain tidak berubah.

- `Monthly Summary - In`: kolom baru **A = KYC Country**, **B = UID**; kolom lama
  (Login, Month, …) bergeser mulai C, nilainya sama persis.
- `Monthly Summary` (out): A/B yang sama, plus kolom terakhir **Total Volume** =
  `Volume / 100` kalau `Currency = USC`, selain itu `Volume` apa adanya (USD, JPY, …).
  Dengan Client Equity FX: 18 kolom, Total Volume = **R** (setelah Profit (USD)).
- Header kolom baru berwarna `FFC000`; header lama tetap `1F4E78`. Isinya **nilai**,
  bukan rumus XLOOKUP ke file luar.
- Lookup (sama seperti XLOOKUP tim): `Login` → kolom `account` → `user_id` = UID, lalu
  UID → `user_id` → `Country of KYC`. Baris pertama yang cocok dipakai. Login tanpa UID:
  dua kolom kosong; UID tanpa baris KYC: KYC Country kosong. Keduanya didaftar (kuning)
  di Verifikasi, bersama jumlah login yang cocok dan tanggal file lookup.

- **Login tanpa format** (Bayu, 26 Nov 2026): di semua sheet DPM (`Daily`, `Daily - In`,
  `Monthly Summary`, `Monthly Summary - In`) Login yang berupa angka ditulis sebagai
  **angka bulat** dengan number format `General`, bukan teks. Login yang bukan angka (atau
  diawali 0, atau > 15 digit) tetap apa adanya. Pengelompokan, urutan dan lookup tetap
  memakai Login teks di dalam, jadi hasilnya tidak berubah. KVB tetap teks.

**File lookup disimpan di server** (jarang berubah, tidak di-upload tiap kali, tidak
pernah masuk git): folder `dseg_lookup/` di sebelah `users.db` (atau `DW_DSEG_LOOKUP_DIR`),
berisi `account_uid.xlsx` (`user_id`, `account`) dan `uid_kyc_country.xlsx`
(`user_id`, `Country of KYC`); `.csv` juga boleh. Hasil parse (107k + 374k baris, ±5 detik)
di-cache di `.lookup_cache.pkl` per ukuran+mtime file, jadi run berikutnya <1 detik.
**Setiap user DPM** (bukan hanya admin) bisa mengganti file lewat **Update UID / KYC lookup files** di halaman DPM Deal
Segregator (header divalidasi; file lama tetap kalau header salah; tanggal file tampil).
Kalau file belum ada, segregator tetap jalan: kolom KYC Country / UID kosong, dengan
catatan di halaman, di log job dan di Verifikasi.

Teknis: `dseg_lookup.py`; `deal_segregator.py --kyc-lookup DIR` (web app memberi flag ini
hanya untuk DPM; diabaikan bersama `--allow-mt4`; run CLI tanpa flag = layout lama).
Tes: `test_deal_seg_kyc_v150.py`.

#### v1.49 — 手续费 fund transfer dihitung di KEDUA sisi (DPM + KVB)
Sebelumnya hanya `手续费` sisi 汇出 (kolom H, pengirim) yang dibaca. `手续费` sisi 收款
(kolom N, penerima) diabaikan diam-diam, dan buku besar J Wallet tidak memuat fee sama
sekali. Keputusan Bayu (25 Nov 2026):

1. `手续费` sisi 收款 menambah **Fund transfer charges** channel **penerima** di
   Payment Channel Balance, jadi saldo channel itu turun.
2. Mata uangnya = mata uang penerima (`收入币种`).
3. `金额` sisi 收款 itu **gross**: fee dipostkan **di atas** jumlah itu, tidak ada hitung ganda.
4. Cold Wallet tidak diperlakukan khusus (saldonya memang tidak dilacak). **J Wallet**
   ikut dipotong fee: fee pengirim (H) kalau J Wallet yang mengirim, fee penerima (N)
   kalau J Wallet yang menerima. Fee sisi lawan tetap di channel lawan, jadi tidak ada
   yang terhitung dua kali.
5. Fee bertanda: nilai negatif dipakai apa adanya (uang kembali), sama seperti H.
6. Blok `USD(CNY)` (KVB): fee penerima dikonversi dengan kurs sisi penerima sendiri
   (urutan kurs sama: Xero USD, harian, bulanan, median) dan masuk ke Fund transfer
   charges blok USD channel penerima. Dulu nilainya selalu 0.

**Buku besar J Wallet.** Tidak ada kolom yang bergeser. Fee jadi baris tersendiri tepat
di bawah transfernya: kolom `IN/OUT` = `FEE`, nilainya di `Transfer out (USD)` (negatif =
keluar dari dompet; fee negatif muncul di `Transfer in (USD)`), `Balance (USD)` ikut turun,
`Source` menjelaskan sisi mana, dan barisnya berwarna oranye. Sheet `Legend` mendapat
catatan v1.49 (dengan jumlah baris) hanya di run yang memang punya fee semacam itu.

**Sakelar (satu baris).** `TRANSFER_FEE_V149 = {"dpm": True, "kvb": True}` di `app.py`.
Company yang diset `False` menjalankan `hitung_dw.py --legacy-transfer-fee` (perilaku
v1.48 persis). Hanya KVB: `{"dpm": False, "kvb": True}`. Hanya DPM: `{"dpm": True, "kvb": False}`.
Lewat CLI tanpa flag, kedua sisi dihitung (konstanta `TRANSFER_FEE_V149` di `hitung_dw.py`).

- File yang kolom `手续费` sisi 收款-nya kosong dan tidak punya fee di baris J Wallet
  menghasilkan file yang **sama persis** dengan v1.48 (semua sheet, termasuk Legend).
  Snapshot `fixtures/dpm_unchanged_baseline.json` tidak berubah.
- Test: `test_receiver_fee_v149.py` (data sintetis: 3 transfer, J Wallet kirim/terima,
  fee negatif, blok USD, dan regresi N kosong); `test_kvb_channel_usd.py` memeriksa fee
  penerima ada vs tidak ada.

#### v1.48 — Saldo pembuka yang dikosongkan dianggap 0; kolom Excel ekstra tidak menggeser baris
Kalau sel Balance di tempelan Payment Channel Balance dikosongkan, Excel sering
membawa kolom kosong tambahan di belakang (mis. `RM Pay <TAB> JPY <TAB> <TAB>`).
Sebelumnya parser membuang **semua** sel kosong bila barisnya punya lebih dari 3
bagian, jadi baris itu jadi 2 kolom: currency `RM Pay`, saldo `JPY`, dan nama
channel ikut terbawa dari baris sebelumnya (SojuPay) — error `Saldo channel
SojuPay RM Pay bukan angka yang bisa dibaca: 'JPY'`. Baris kosong lain di tempelan
yang sama (OnlinePay USD, NEPay THB, Thunder X Pay KHR, MONETIX TRY) terkena pola
yang sama.

- Posisi kolom tetap. Kolom kosong di belakang dibuang, tapi tidak sampai di
  bawah 3 bagian, jadi saldo kosong tetap di tempatnya dan dianggap **0**.
  `RM Pay <TAB> JPY` tanpa sel ketiga diperlakukan sama.
- Sel channel yang digabung di Excel (kosong, dibawa turun) tetap jalan, termasuk
  dengan kolom kosong di belakang dan dengan saldo yang dikosongkan.
- Perilaku lama untuk kolom kosong *tambahan di depan* atau spasi di tengah
  (lebih dari 3 bagian) tetap: sel kosong itu dibuang.
- Tidak ada kolom laporan atau rumus yang berubah. Snapshot
  `fixtures/dpm_unchanged_baseline.json` tidak berubah.
- Test: `test_blank_saldo_v148.py` (data sintetis; nama channel/currency sama
  seperti tempelan, angkanya dibuat-buat).

#### v1.47 — Rate fee bisa berubah per tanggal (DPM + KVB)
Permintaan Bayu (24 Nov 2026): rate yang berubah di tengah bulan, mis. sel Deposit
BeckPay-VND `1.6%; >2026-11-22 1.2%`. Sebelumnya teks itu ditolak sebagai rate tidak terbaca
(Handling Fee kosong/merah).

- Sel Deposit / Withdrawal sheet fee (`D&W FEE` DPM, `Handling Fee` KVB) boleh berisi periode
  tanggal. Detail sintaks: bagian **Rate per tanggal (v1.47)** di bawah.
- Periode dipilih dengan **tanggal baris di laporan** (`tentukan_tanggal`: Paid Date deposit,
  Completed Date withdrawal / Rebate / Wallet Withdrawal DPM) — sama dengan tanggal di
  D&W Report dan D&W Detail.
- Berlaku untuk deposit, withdrawal dan rebate (semua lewat `lookup_fee` + `process_sheet`), DPM
  dan KVB. Tidak ada kolom laporan atau rumus yang berubah.
- Sel tanpa penanda tanggal dibaca **persis seperti v1.46** (dibandingkan langsung dengan parser
  `6bbc4ad` di `test_dated_fee_v147.py`). File Oktober asli dijalankan v1.46 vs v1.47: semua
  sheet sama, kecuali satu kalimat contoh sintaks di Missing Data 2c.
- Teks panduan diperbarui: komentar header Handling Fee (Legend), Missing Data 2c, halaman
  tool (`app.py`, `templates/tool.html`), Guide `Template D&W` (`buat_template.py`), Guide +
  kotak *How to fill rates* `Template KVB Plus.xlsx` (dibuat ulang dengan
  `buat_template_kvb.py`). `gabung_fee.py` menyalin sel bertanggal sebagai teks.
- Snapshot `fixtures/dpm_unchanged_baseline.json` **tidak** berubah (teks Legend yang berubah
  adalah komentar sel, bukan nilai sel).
- Test: `test_dated_fee_v147.py` (data sintetis); `test_kvb_template.py` menyesuaikan posisi
  catatan kotak rate (I10 → I11).

#### DPM v1.46 — USDT `Other` jadi channel sendiri; data tes selalu dibuang
Keputusan Bayu + tim DPM (24 Nov 2026), dari selisih Oktober 2026.

- **USDT `Other` (opsi a)**: di *Payment Channel Balance*, baris USDT dengan `Payment Gateway`
  = `Other` sekarang punya baris channel sendiri (`Other`/`OTHER`), tidak lagi masuk baris
  `BEP20`. Penyebab lama: `GATEWAY_ALIAS` (USDT-BEP20 / BEP20 → `OTHER`) hanya untuk lookup fee,
  tapi `kunci_channel()` memakainya juga, sehingga BEP20 berkunci `OTHER` dan gateway `Other`
  dari Pay Channel mana pun ikut BEP20 (9 Oct: BEP20 W 59,303.44 → seharusnya 59,198.44).
  Perbaikan: `CHANNEL_ALIAS_CUR[("USDT", "OTHER")] = "OTHERS"` — kunci `OTHERS` = kolom USDT
  `OTHERS` di sheet PCB mereka, jadi saldo pembuka `OTHERS` yang ditempel ikut ke baris ini.
  Kunci internal BEP20 sengaja tetap `OTHER` supaya urutan baris dan angka channel lain tidak
  berubah. Lookup fee tidak berubah (`Other` tetap baris fee USDT/Other). *D&W Report* sudah
  memisahkan `OTHER` sejak dulu. Berlaku untuk DPM dan KVB (kode channel sama).
- **Data tes**: baris `Sales Name` = `Test data` **atau** `Sales Dept` = `Test Department`
  (cocok tepat; huruf besar/kecil dan spasi diabaikan) dibuang otomatis dari Deposit,
  Withdrawal dan Rebate/Wallet Withdrawal — sebelum saringan bulan/status, jadi tidak masuk
  D&W Report, D&W Detail, Payment Channel Balance, MTOATD maupun total. Kolom hitung barisnya di
  D/W dikosongkan (abu-abu). Daftar barisnya (dalam bulan laporan) ada di **Missing Data bagian
  0c** dan di log. 9 Oct: deposit 1,000,000.00 dari Test data dibuang → BEP20 D 23,835.96.
- **KVB juga** membuang baris tes (keputusan Bayu, 24 Nov 2026). File KVB tanpa kolom
  `Sales Name`/`Sales Dept` tidak terpengaruh dan tidak error. `--keep-test-rows` (perilaku lama)
  hanya untuk dijalankan manual; `app.py` tidak memasangnya.
- Test: `test_dpm_usdt_other_test_data_v146.py` (data sintetis).

#### DPM v1.44 — Withdrawal + Rebate/Wallet Withdrawal pakai `Completed Date`; status finish/success/process
Keputusan tim DPM (23 Nov 2026): *"both withdrawal & rebate withdrawal take the data based on
completed Date (status: finish, success, process)"*. Di ekspor Oktober 2026 `Completed Time` baris
Rebate hanya berisi jam (`" 00:33"`) dan `Settlement Date` = `Apply Date`, jadi aturan v1.29 di
bawah menaruh rebate yang selesai lewat tengah malam sehari terlalu awal.

- **DPM** (tanpa flag): `Rebate Withdrawal` **dan `Wallet Withdrawal`** (nama baru mulai file
  November; huruf besar/kecil dan spasi diabaikan, keduanya diperlakukan sama di tanggal,
  MTOATD Wallet出金, Date Check) memakai urutan `Withdrawal` biasa: `Completed Date` sah →
  (kosong / teks) `Completed Time` bertanggal penuh → `Settlement Date`; `Completed Date` 1970
  = belum dibayar, **tidak** diselamatkan `Settlement Date` (dilaporkan di Date Check / Missing Data).
- **Pengaman v1.29**: kalau `Completed Time` bertanggal penuh dan beda > 3 hari dari
  `Completed Date`, `Completed Date` dianggap isian palsu → `Completed Time`, dihitung di Date
  Check (`Rebate/Wallet Withdrawal: implausible Completed Date replaced`).
- **Status withdrawal** yang dihitung: `finish`, `success`, `process` (trim, tanpa beda huruf).
  Deposit tetap `finish`/`success` (`hitung_dw.status_dipakai`).
- **KVB** tidak berubah: `app.py` memasang `--legacy-withdrawal-rules` di `isi_template.py` dan
  `hitung_dw.py` (aturan v1.29 di bawah + status finish/success).

#### Rebate Withdrawal — `Completed Date` diabaikan (v1.29; sejak v1.44 hanya KVB)
Untuk baris yang `Source Name`-nya **`Rebate Withdrawal`** atau **berakhir dengan** itu, mis.
`08-2026 Rebate Withdrawal` (huruf besar/kecil dan spasi diabaikan), `Completed Date` **bukan** tanggal selesai yang asli: hanya 3.593 baris yang
mengisinya (semua Sales UID 100007), 32 tanggal 1 Agu–1 Sep 2026 pada baris yang diajukan
2024–2026 (median 308 hari sesudah `Apply Date`, bahkan sebelum `Apply Date` di 190 baris).
`Completed Time` bisa dipercaya (dalam 1 hari dari `Apply Date` di 104.159 dari 104.815 baris).
Maka untuk Rebate urutannya jadi:

1. **`Completed Time`** (datetime / serial Excel > 1000).
2. **`Settlement Date`**.
3. `Completed Date` **tidak dipakai**; `Apply Date` tetap **tidak pernah** dipakai.

`Withdrawal` biasa dan sumber lain **tidak berubah** (aturan v1.28 di atas, termasuk
`UTAMAKAN_WAKTU`). `Source Name` kosong / tidak berakhir dengan kata utuh `rebate withdrawal`
(mis. `Withdrawal`, `08-2026 Withdrawal`, `Rebate`, `Rebate Withdrawals`, `Unrebate Withdrawal`)
→ aturan v1.28. Untuk KVB, `siapkan_kvb.py` juga menyeragamkan `MM-YYYY Wallet withdrawal` /
`MM-YYYY Rebate Withdrawal` → `Rebate Withdrawal` (supaya rumus MTOATD Wallet出金 ikut cocok). Satu fungsi yang sama dipakai `isi_template.py`,
`hitung_dw.py` (saringan ulang) dan MTOATD, jadi ketiganya selalu sepakat. Baris yang
Completed Time-nya jatuh lewat tengah malam (apply 30 Sep, selesai 00:00:20 1 Okt) masuk
**Oktober** — memang begitu. Sheet **Date Check** menambah baris
`Rebate Withdrawal: Completed Date ignored, date taken from` (per kolom) dan
`Completed Date ignored for Rebate` (jumlah baris yang `Completed Date`-nya beda > 3 hari dari
`Completed Time`; hanya informasi).

Sheet `D` (`Paid Date`) tidak berubah. Baris yang masih tanpa tanggal tidak masuk bulan
mana pun, tetapi **dihitung dan dilaporkan**: sheet **Date Check** dan bagian *0b* di
**Missing Data** memuat baris dibaca / dipakai, dilewati per bulan (di luar bulan laporan),
dilewati karena tanggal kosong / tidak sah / 1970, jumlah yang tanggalnya diambil dari
kolom cadangan, dan konflik `Completed Date` vs `Completed Time`. Kalau > 1% baris sebuah
sheet tidak punya tanggal, muncul baris **WARNING** (workbook + log job web).
Ekspor Rebate yang kolomnya bergeser (kata `success` di `Pay Channel`) ditandai di log
dan Date Check; `Status` tetap dibaca dari kolom `Status` (kalau kosong dan ada kata status di
`Pay Channel`, kata itu yang dipakai).
Tes: `test_tanggal_fallback.py`.

### Nama gateway yang otomatis dikenali
- suffix currency dibuang: `PA-PHP` → `PA`, `BeckPay-VND` → `BeckPay`, `MNTX-UZS` → `MNTX`
- tanda `（Manual）` diabaikan: `PA-PHP（Manual）` → `PA`
- alias manual di `GATEWAY_ALIAS`: `VN77PAY` → `77 Pay`, `BEP20`/`USDT-BEP20` → `Other`, `MNTX-BinancePay` → `Binance Pay`

---

## File lambat? Rapikan dulu — `rapikan_file.py`

```bash
python3 rapikan_file.py ~/Downloads/"DPM-D&W.xlsx" --buang-pivot
```

Dua sumber pemborosan yang dibersihkan, keduanya tidak kelihatan dari Excel:

| Penyebab | Contoh nyata di `DPM-D&W.xlsx` |
|---|---|
| **Baris hantu** — baris kosong yang pernah diformat | sheet `D` tercatat 918.498 baris, isinya 182. `sheet2.xml` = 178 MB |
| **Pivot cache** — salinan data sumber PivotTable | 28,7 MB. Menyumbang **99,8%** waktu buka |

Hasil terukur:

| | Sebelum | Sesudah |
|---|---|---|
| ukuran file | 20,7 MB | **0,2 MB** |
| waktu buka (openpyxl) | 313 detik | **0,2 detik** |
| waktu hitung penuh | 145 detik | **1 detik** |

Merapikannya sendiri hanya **2,3 detik** — dikerjakan langsung di level XML,
jadi nilai angkanya **identik byte-per-byte dengan aslinya** (sudah diuji
sel per sel; justru lebih setia daripada rute openpyxl yang membulatkan
`22.400000000000002` menjadi `22.4`).

File asli tidak diubah; hasilnya `<nama>-rapi.xlsx`.

`--buang-pivot` membuat PivotTable lama tidak bisa di-refresh lagi (angka
terakhirnya tetap ada sebagai angka biasa). Aman kalau report sudah
di-generate tool ini. Tanpa opsi itu file tetap lambat.

## Berapa lama prosesnya

| File | Waktu |
|---|---|
| di bawah 5 MB | beberapa detik |
| 47 MB / 45.000 baris | **2–3 menit** |

Sebagian besar waktu bukan untuk menghitung, tapi untuk I/O Excel:

```
membuka file 47 MB  ~ 75 detik
menghitung          ~ 10 detik
menyimpan           ~ 60 detik
```

Progress dicetak selama proses (`[m:ss]` + persentase per sheet), jadi
kalau masih ada tulisan berjalan berarti belum stuck. `Hitung DW.app`
menjalankannya di jendela Terminal supaya progress ini terlihat —
tanpa itu aplikasinya tampak diam selama ±75 detik pertama.

Opsi `--open` membuka file hasil otomatis setelah selesai.

## Menambahkan rate ke sheet `D&W FEE` lewat script

Kalau tidak mau mengedit Excel manual:
```bash
python3 tambah_rate.py "DPM-D&W.xlsx" VND BeckPay 1.6% 0%
python3 tambah_rate.py "DPM-D&W.xlsx" THB Other 0 0
```
Bikin backup otomatis dulu (`DPM-D&W-backup.xlsx`), lalu menambah baris baru --
atau meng-update kalau kombinasi Currency + Payment Gateway itu sudah ada.
File harus ditutup dari Excel.

## MTOATD — sekali jalan, tanpa input manual

MTOATD adalah rekonsiliasi harian antara **empat sistem** — MT4, Wallet, CRM, dan TD.
Dulu baris MT4/Wallet/CRM dianggap harus diisi manusia dan alurnya dua tahap. **Itu
keliru.** Workbook `22.08 Bayu - D&W-Dupoin Markets-JUN 2026v3.xlsx` menyimpan rumusnya
di sheet `MTOATD (MAY'26)`: semuanya `SUMIFS` ke sheet `Deposits` / `Withdrawals`, yang
isi dan susunan kolomnya **identik** dengan sheet `D` / `W`.

Jadi sekarang satu perintah saja:

```
python3 hitung_dw.py "D&W JUN 2026.xlsx"
   -> D&W Report, D&W Detail, D&W FEE, Channel Balance, J Wallet (calc),
      MTOATD, Missing Data, Legend
```

`hitung_mtoatd.py` sudah dihapus — tidak ada tahap kedua lagi.

### Rumusnya

Semua ada di `mtoatd_spec.py`. Per tanggal `t`, per currency:

```
MT4入金            = Σ USD          [Settlement Date = t]
Wallet入金          = (tidak ada rumusnya -> KOSONG)
CRM入金            = MT4入金 + Wallet入金
TD入金             = Σ USD          [Paid Date = t]
——crm已入,TD未入    = Σ USD          [Settlement = t, Paid > t]
——调上日差异 (入金)   = -Σ USD         [Paid = t, Settlement < t]
MT4出金            = Σ USD          [Settlement = t, Source Name = 'Withdrawal']
Wallet出金          = Σ USD          [Settlement = t, Source Name = 'Rebate Withdrawal' / 'Wallet Withdrawal']
CRM出金            = MT4出金 + Wallet出金
TD出金             = Σ USD          [Completed = t, Status ≠ refuse]
——crm已出,TD未出    = Σ USD          [Settlement = t, Completed > t, Status ≠ refuse]
                    + Σ USD          [Settlement = t, Completed = 1/1/1970]
——调上日差异 (出金)   = -Σ USD         [Completed = t, Settlement < t, Status ≠ refuse]
CRM 入金（原币种）   = Σ Transaction  [Settlement = t]
CRM 出金（原币种）   = Σ OC           [Settlement = t]
实收（原币种）       = Σ Transaction  [Paid = t]
实出（原币种）       = Σ Transaction  [Completed = t]
——未打款            = Σ OC           [Settlement = t, Completed > t, Status ≠ refuse]
                    + Σ OC           [Settlement = t, Completed = 1/1/1970]
——手续费/转账费      = Σ Charges      [Completed = t]     (hanya USDT & USD)
——调上日差异 (原币种) = -Σ Transaction [Completed = t, Settlement < t]
本日 MT4+錢包淨入金  = MT4入金 + Wallet入金 - MT4出金 - Wallet出金
月累计              = akumulasi 本日 sepanjang bulan
合計                = jumlah antar currency
```

`OC` = *original currency*: untuk `USDT` dan `USD` mata uang aslinya memang USD, jadi
rumus mereka memakai kolom **USD**; currency lain memakai kolom **Transaction**.

Basis tanggalnya penting: MT4/CRM pakai **Settlement Date**, TD入金/实收 pakai
**Paid Date**, TD出金/实出 pakai **Completed Date**.

### Baris yang dibiarkan kosong

Baris `——...` yang di workbook sumber **tidak punya rumus** (`——作废单` voided,
`——小数点差异` rounding, `——MYR改USDT出`, `——分拆出金`, dan `Wallet入金`) ditulis
**KOSONG** dan diberi warna abu-abu — bukan nol. Itu memang rincian yang diketik
manusia kalau perlu; tidak ada yang dihitung ulang dari sana.

### Blok 当月累计

Di sebelah kanan kolom `合計` ada blok kedua dengan susunan baris yang sama, berisi
akumulasi sejak awal bulan sampai tanggal itu. Matikan dengan
`MTOATD_BLOK_AKUMULASI = False`.

### Tiga kejanggalan yang ditiru

Di workbook sumber ada tiga baris yang rumusnya diedit **hanya di kolom USDT / USD**:

| Baris | Kejanggalan |
|---|---|
| `实出（原币种）` | hanya kolom USDT yang menyaring `Status ≠ refuse` |
| `——手续费/转账费` | hanya ada di kolom USDT & USD; USDT menyaring refuse, USD tidak |
| `——调上日差异` (原币种) | USDT menyaring `finish` + `≠ refuse`; USD pakai kolom USD; VND menunjuk kolom `AK` yang kosong (jadi tanpa saringan) |

Semuanya ditiru apa adanya supaya angkanya nyambung dengan laporan yang sudah beredar.
Setel `QUIRKS_ASLI = False` di `mtoatd_spec.py` untuk memakai satu aturan seragam.

### Verifikasi

Dibandingkan sel per sel dengan sheet `MTOATD (MAY'26)` tanggal 1 Jun 2026:
**523 dari 523 sel cocok, 0 beda** (19 currency + kolom `合計`, semua baris yang
punya rumus). Baris tanpa rumus di sheet mereka bernilai 0 atau kosong — di sini
memang dikosongkan.

Baris tanpa `Payment Gateway` **tidak** dikeluarkan: rumus asli mereka juga tidak
menyaring gateway, jadi angkanya cocok apa adanya.

## Template — cara paling mudah

`Template D&W.xlsx` adalah file kerja bersih: tempel data, jalankan, selesai.

| Sheet | Isi |
|---|---|
| `Guide` | penjelasan singkat (English) — apa ditempel di mana |
| `D` | header deposit, kosong. Tempel data mulai baris 2 |
| `W` | header withdrawal, kosong. Tempel data mulai baris 2 |
| `Xero` | kurs harian, sudah terisi (759 tanggal) |
| `Fund Transfer Table` | pemindahan dana antar channel — sumber `Channel Balance` & `J Wallet (calc)` |
| `Opening Balance` | saldo penutup hari terakhir bulan sebelumnya, per currency + channel |
| `D&W FEE` | **satu** tabel fee, sudah tergabung dari `D&W TD FEE` + `D&W TD FEE -add.` |

Empat kolom ungu (`Handling Fee`, `Xero Rate`, `Xero USD`, `Forex Gain/Loss`) di sheet
`D` dan `W` dibiarkan kosong — kalkulator yang mengisinya.

Bikin ulang template dari workbook mana pun:
```bash
python3 buat_template.py "workbook-sumber.xlsx" -o "Template D&W.xlsx"
```

Template upload KVB (`Template KVB Plus.xlsx`, diunduh dari `/kvb/template`) dibuat
oleh `buat_template_kvb.py` dengan gaya yang sama (sheet Guide, header berwarna,
komentar kolom wajib, format tanggal, header dibekukan). Sheet: Guide, Transfer,
D, W, Xero, Handling Fee, **CNY RATE** (v1.32; kolom A–C diisi, blok contoh abu-abu
di E–G tidak dibaca). Header D/W tetap nama export KVB Plus — `siapkan_kvb.py`
yang menerjemahkannya. `test_kvb_template.py` mengecek file yang di-commit sama
dengan hasil generator dan bisa diproses end-to-end.
```bash
python3 buat_template_kvb.py            # -> Template KVB Plus.xlsx
```

### Mengisi template dari workbook lain — `isi_template.py`

```bash
python3 isi_template.py "21.08 Bayu - D&W....xlsx" --bulan 2026-06 -o "D&W JUN 2026.xlsx"
```

Menyalin baris dari sheet `D` dan `W` di workbook sumber ke template.
**Kolom dicocokkan berdasarkan nama header**, bukan posisi — jadi urutan kolom di
sumber boleh berbeda, dan kolom hitungan di sumber diabaikan (kalkulator yang
mengisinya). Isi lama template dibersihkan lebih dulu.

Selain `D` dan `W`, dua sheet lagi ikut diisi supaya **sekali jalan langsung lengkap**:

- **`Fund Transfer Table`** — disalin dari sheet dengan nama yang sama di sumber.
  Sheet itu punya **dua sisi bersebelahan dengan nama kolom identik** (`金额`, `手续费`,
  `Xero (USD)` muncul dua kali), jadi kolom dicocokkan **per sisi** dengan batas kolom
  `收款日期`. Kalau dicocokkan pakai nama saja, kunci yang kembar saling menimpa.
- **`Opening Balance`** — saldo penutup hari terakhir sebelum data ini, dibaca dari
  sheet `J Wallet` dan `Payment Channel Balance` di workbook sumber. Tanpa ini saldo di
  `Channel Balance` dan `J Wallet (calc)` mulai dari nol. Basis tanggalnya beda:
  channel pakai tanggal transaksi paling awal (`Paid` / `Completed Date`), J Wallet
  pakai tanggal `Fund Transfer Table` paling awal.

Nama sheet dicoba berkelompok dari yang paling spesifik: `D` → `Deposit` → `Deposits`
(dan `W` → `Withdrawal`/`WD` → `Withdrawals`), jadi sheet mentah menang atas sheet
yang sudah berisi hasil hitungan. Tentukan manual dengan `--sheet-d` / `--sheet-w`.

`--bulan YYYY-MM` menyaring berdasarkan kolom tanggal (`Paid Date` untuk deposit,
`Completed Date` untuk withdrawal).

### Kenapa pakai template, bukan workbook penuh

Terukur di file `21.08 Bayu - D&W-Dupoin Markets-JUN 2026v3(1).xlsx` (20 MB, 21 sheet):

| | Workbook penuh | Template |
|---|---|---|
| ukuran file kerja | 20 MB | **105 KB** |
| waktu satu putaran | **314 detik** | **1,5 detik** |
| PivotTable | **rusak** di file hasil — 4 sheet kehilangan koneksi pivot, dan file hasilnya bahkan tidak bisa dibuka ulang (referensi `pivotCacheRecords1.xml` menggantung) | tidak ada pivot yang bisa rusak |
| angka | acuan | **identik** — 12.000 nilai dibanding, 0 beda, Grand Total sama |

Workbook penuh tetap bisa dipakai kalau perlu, tapi simpan file sumbermu sebagai
master dan jangan pakai file hasilnya untuk apa pun selain dibaca.

## Tabel fee: digabung otomatis dari beberapa sheet

Semua sheet yang namanya dimulai `D&W FEE` / `D&W TD FEE` / `DW FEE` **digabung
otomatis** setiap kali script jalan. Sheet yang mengandung `-add` diterapkan
**terakhir**, jadi nilainya menimpa sheet dasar. Tidak perlu menyalin apa pun.

```
sheet fee 'D&W TD FEE '        : 35 baris -> 35 baru,  0 menimpa
sheet fee 'D&W TD FEE -add.'   : 58 baris -> 33 baru, 25 menimpa
Fee : 69 kombinasi currency+gateway
```

Baris header dan **urutan kolom dideteksi dari nama header**, jadi layout
`Currency | Payment Gateway | Deposit | Withdrawal` (header di baris 3) maupun
`No | Payment Gateway | Currency | Deposit | Withdrawal` (header di baris 2,
gateway di depan currency) dua-duanya kebaca.

Nama gateway dicocokkan setelah semua tanda baca dibuang, sehingga
`77 Pay` = `77Pay`, `1-2-PAY` = `1-2Pay`, `SHUNFA PAY` = `SHUNFAPAY`.
Tanpa ini tabel dasar dan tabel `-add.` tidak akan saling menimpa.

### Bentuk rate yang didukung

| Ditulis di sheet | Artinya |
|---|---|
| `0.027` | 2,7% |
| `1.5%+50` | 1,5% + biaya tetap 50 |
| `3.5%+6` | 3,5% + biaya tetap 6 |
| `+8` | 0% + biaya tetap 8 |
| `0.45%,min 90` | 0,45%, minimum 90 |

Rumusnya: `fee = max(Transaction × persen, minimum) + biaya_tetap`.
Biaya tetap dan minimum yang berasal dari rate **selalu** diterapkan.
Notasi lama `+10000` di kolom tambahan sheet dasar tetap digating
`INCLUDE_FIXED_FEE` (default `False`).

`gabung_fee.py` menghasilkan file tinjauan `D&W FEE gabungan.xlsx` berisi tabel
tergabung + sheet `Konflik` — untuk diperiksa manusia, bukan syarat perhitungan.

## Sheet mana yang dihitung

Nama sheet dicoba berkelompok, dari yang paling spesifik:
`("D","W")` → `("Deposit","Withdrawal","WD")` → `("Deposit Data","Withdrawal Data")`.
**Kelompok pertama yang ketemu dipakai, sisanya diabaikan.** Jadi di workbook yang
punya `D`, `W`, *dan* `Deposits`, `Withdrawals`, `Withdrawal`, `Withdrawal (2)`,
`Rebate Withdrawal`, hanya `D` + `W` yang dihitung — yang dilewati dilaporkan:

```
Lewati : 6 sheet transaksi lain tidak dihitung ('Deposits', 'Withdrawals', ...)
         tambahkan dengan --sheet "NAMA SHEET" kalau perlu
```

Kalau tidak ada nama yang dikenali, baru sheet dideteksi dari header kolomnya.

Sheet kurs dicari bernama `XERO` tanpa peduli huruf besar/kecil (`Xero` juga kebaca).

## Syarat file yang di-upload

Sheet transaksi **tidak perlu bernama `D` / `W`**. Skrip mendeteksi sheet transaksi
dari header-nya: sheet apa pun yang punya kolom `Currency`, `Transaction`,
`Payment Gateway`, `USD` + salah satu kolom tanggal (`Paid Date` / `Completed Date` /
`Settlement Date` / `Apply Date`) akan ikut dihitung.

Deposit vs withdrawal ditentukan **per baris** dari kolom `Source Name`
(`deposit` / `withdrawal` / `WD` / `Penarikan` / dst). Kalau kolom itu kosong,
barulah nama sheet dipakai: sheet bernama `W` / `WD` / `Withdrawal` dianggap
withdrawal, selain itu deposit.

Selain sheet transaksi, file harus punya:

| Sheet | Isi | Kalau tidak ada |
|---|---|---|
| `D&W FEE` | header di baris 3: `Currency \| Payment Gateway \| Deposit \| Withdrawal` | pakai `--fee-from "file-lain.xlsx"` |
| `XERO` | baris 1: `Date` + kode currency; baris berikutnya tanggal + kurs | pakai `--xero-from "file-lain.xlsx"` |

Kalau ada yang tidak sesuai, skrip berhenti dengan pesan yang menyebutkan
header apa yang dicari dan opsi apa yang harus dipakai — bukan traceback.

## Menambah data

Skrip membaca semua baris sampai baris terakhir yang ada isinya — tanpa batas.
Sudah dites 21.000 baris: ±7 detik.

**Cara 1 — tempel ke sheet `D` file yang sama**
1. Paste baris baru di bawah baris terakhir sheet `D` (nama header di baris 1 harus tetap:
   `Currency`, `Transaction`, `Payment Gateway`, `Paid Date`, `USD`, `Source Name`).
2. Kalau masuk bulan baru, tambah baris tanggal baru di sheet `XERO`.
3. Save → **tutup Excel** → jalankan lagi.

Dijalankan ulang di file yang sudah punya 4 kolom hasil: kolom itu **ditimpa**, tidak menumpuk.

**Cara 2 — file export terpisah yang belum punya sheet `D&W FEE` / `XERO`**
```bash
python3 hitung_dw.py export-juli.xlsx --fee-from DPM-D&W.xlsx --xero-from DPM-D&W.xlsx
```

---

## Opsi

| Opsi | Guna |
|---|---|
| `-o nama.xlsx` | tentukan nama file hasil |
| `--in-place` | timpa file input (harus ditutup dari Excel) |
| `--sheet D W` | pilih sheet data manual |
| `--fee-from FILE` | ambil tabel fee dari workbook lain |
| `--xero-from FILE` | ambil kurs dari workbook lain |
| `--period YYYY-MM` | **bulan laporan** — baris di luar bulan itu dibuang |
| `--jwallet-opening ANGKA` | saldo penutup J Wallet bulan sebelumnya (titik mulai saldo); boleh `3.5E+09`, `Rp 3.500.000,50`, `(1,234)` — lihat *Number parsing* |

## Number parsing (`angka.py`, PR #26)

Every number a person types (upload form, CLI arguments) and every number cell
stored as text in an uploaded file is read by one function,
`angka.parse_number()`. Accepted:

| Kind | Examples |
|---|---|
| plain / decimal | `1234`, `1234.5`, `1234,5`, `.5` |
| scientific (Excel shortens long numbers) | `3.5E+09`, `3.5e9`, `3,5E+09` |
| Indonesian thousands | `3.500.000.000`, `3.500.000,50` |
| English thousands | `3,500,000,000`, `3,500,000.50` |
| negative | `-1234`, `(1,234)`, `1234-` |
| spaces / NBSP / currency | ` Rp 3.500.000 `, `IDR 3,5E+09`, `USD 12.50`, `12.50 USDT`, `$1,234` |

Rules for `.` and `,`:

1. Both appear: the **last** one is the decimal point (`1.234,5` and `1,234.5` = 1234.5).
2. One kind repeated: thousands (`3.500.000` = 3500000). Groups must be 3 digits.
3. One separator followed by 1–2 or 4+ digits, or after `0`, or in the mantissa of
   `E` notation: decimal (`377,23`, `0,500`, `1.2345`, `3,5E+09`).
4. One separator followed by **exactly 3 digits** (`1.234`) is ambiguous:
   - balances typed on the upload page and `--jwallet-opening` / the pasted channel
     table: **thousands** (`377.233` = 377233), as before;
   - file cells and rates: `.` is the decimal point and `,` is thousands
     (`1.234` = 1.234, `1,234` = 1234), as before;
   - a value marked `Rp` / `IDR` always uses thousands (`Rp 1.000` = 1000).

Anything else (`12abc`, `1.2.3`, `5%` in an amount field) is refused with the value
and the running version in the message.

## Segregated — monthly roll-up of the daily files (`dpm_segregated.py`, PR #27)

DPM menu **Segregated** (`/tool/segregated`, not on KVB). Upload the whole month
of daily segregated files (one per day, `.csv`/`.xlsx`/`.xlsm`, same layout every
day) plus the month's **Client Equity FX** file (required). Always uploaded in
chunks; 70 files / 12 GiB per run like Deal Segregator.

```
python3 dpm_segregated.py day01.csv ... day30.csv "Client Equity - FX.xlsx" -o Segregated.xlsx
```

Output: one `.xlsx` (download name `Segregated - Sep 2026.xlsx`):

| Sheet | Content |
|---|---|
| `Monthly Summary` | one row per account (+ currency): text columns (latest value), Days, First/Last date, every numeric column summed, `Balance`/`Equity` from the **last day**, `X (USD)` columns, `Check` |
| `Daily` | every daily row stacked with `Date` and the `X (USD)` columns (continues on `Daily 2`, ... past 1,048,575 rows) |
| `Verifikasi` | files, column mapping, checks (yellow = needs a look) |

Columns are matched by header (case / spaces / punctuation ignored):

- account: `Login`, `Account`, `Account ID`, `Account No`, `Login ID`, ... (required);
- currency: `Currency`, `CCY`, `Account Currency` (missing = all USD, flagged);
- day: `Date`, `Report Date`, `Data Date`, `Time`, ... in the rows, else the file
  name (`2026-09-01`, `20260901`, `01-09-2026`, `1 Sep 2026`; year-less `1 Sept`
  takes the FX file's year); neither = STOP;
- a header with `BALANCE` or `EQUITY`: last day's value (with `PREV`/`OPENING`/
  `START`: first day's value), never summed;
- price / rate / leverage / level / `%`: Daily only, not summed;
- volume / lots / deals / trades / count: summed, not converted;
- every other numeric column (any new one too): summed and converted;
- an existing `X (USD)` column next to `X`: recalculated from `X`;
- id and text columns (`Name`, `Group`, `Deal`, `...ID`): kept as text.

A column is numeric when every non-empty cell parses with `angka.parse_number`
(`-` counts as empty). A column with numbers and some non-numbers is not summed
and is flagged.

USD: `amount / rate` with the same lookup as Deal Segregator
(`deal_segregator.pembagi_usd`: exact date + currency, blank USD rate = 1). Each
daily row uses its own day's rate; Balance/Equity use the last day's value at the
last day's rate. A missing rate leaves the USD cell blank and yellow; an account
with any missing day has its monthly USD sums blank.

Flagged on Verifikasi / the `Check` column: missing FX rates (date, currency,
rows), the same date in two files (rows are added together), byte-identical files
(the second one is skipped), days of the month with no file, more than one month,
accounts missing on the last day, Balance/Equity blank or 0 on the last day,
file-name date different from the Date column.

Memory grows with the number of accounts, not rows: rows are aggregated as they
are read and spooled to a temp file next to the output for the Daily sheet.

## Kalau ada gateway atau rate baru

Edit bagian `KONFIGURASI` di atas `hitung_dw.py` (pakai editor teks apa saja):

- `EXTRA_FEES` — rate yang belum ada di sheet `D&W FEE`: `("VND","NOVOLINK"): (deposit, withdrawal)`
- `GATEWAY_ALIAS` — kalau nama gateway di data beda dari tabel fee, mis. `VN77PAY` → `77 PAY`
- `INCLUDE_FIXED_FEE` — `True` untuk ikut menambah fixed fee (mis. 10.000 VND/trx untuk 77 Pay)
- `XERO_RATE_MULTIPLIER` — `True` kalau mau Xero Rate disimpan 1/kurs dan Xero USD = Transaction × Xero Rate
- `MISSING_DATE_MODE` — `"nearest"` (default) atau `"exact"`
- `FMT_FEE` / `FMT_RATE` / `FMT_MONEY` — format tampilan angka di Excel

Tiap run, skrip mencetak tabel rate yang dipakai. Cek kolom `MATCH`:
`exact` / `alias` / `strip-suffix` = aman. `fallback-other` atau blok
`!! GATEWAY TANPA RATE` = gateway itu belum ada rate-nya, perlu ditambah ke `EXTRA_FEES`.

## Fee-sheet guide box (v1.39)

The downloadable KVB template no longer crams the rate guide into header cell F1.
Sheet **Handling Fee** keeps only the five column headers on row 1; a purple
**How to fill rates** box (Write | Meaning) sits to the right from column I,
beyond the legacy `+N` scan window so examples like `+8` are never read as fees.
The Guide sheet still has the full FEE RATES section. Short tip comments remain
on Deposit / Withdrawal.

## Rate bertingkat (tiered fee, v1.38)

Satu sel Deposit / Withdrawal di sheet fee (`D&W FEE` DPM, `Handling Fee` KVB)
boleh berisi rate normal plus tier, dipisah `;`:

| Isi sel | Arti |
|---|---|
| `3.5%; >5000 3.8%` | transaksi **di atas** 5,000 → 3.8% dari **seluruh** jumlah; 5,000 pas → 3.5% |
| `3.5%; >=5000 3.8%` | 5,000 pas sudah kena 3.8% (`>=` / `≥` inklusif) |
| `3.5%; >5k 3.8%; >20k 4%` | banyak tier, urutan bebas; dipakai batas tertinggi yang terlewati |
| `1.5%+50; >5000 1.2%+50` | tiap tier boleh pakai format lama (`%`, `+fixed`, `,min 90`) |

- Batas dibandingkan dengan `Transaction` dalam **mata uang transaksi itu sendiri**
  (bukan USD). `5k`, `5,000`, `5.000` = 5000. Bukan marginal: rate tier dipakai
  untuk seluruh jumlah.
- Kolom extra `Deposit Fixed` / `Deposit Min` berlaku untuk tier yang tidak menulis
  fixed/min sendiri.
- **Kolom Remark tidak dibaca.** Kalau Remark mirip aturan tier (mis. *"for Deposit
  transactions more than 5K, then 3.8%"*), hasil memberi peringatan di sheet fee
  (kolom Note) dan Missing Data **2c. TIERED FEE RATES TO CHECK** — pindahkan
  aturannya ke sel rate.
- Rate yang dipakai per transaksi tampil di `D&W Detail` → **Data Status**, mis.
  `OK; FEE: 3.8% (tier >5,000 applied to the whole amount)`.
- Penulisan salah (mis. `3.5% >5000 3.8%` tanpa `;`) tidak membuat crash dan tidak
  diam-diam memakai 3.5%: Handling Fee transaksi itu dikosongkan (merah), dengan
  catatan di Data Status dan Missing Data 2c.
- Sel tanpa `>` / `≥` dibaca persis seperti v1.37 (dicek `test_tiered_fee.py`).

## Rate per tanggal (v1.47)

Rate yang berubah di tengah bulan ditulis di sel yang sama. Tanggal selalu `YYYY-MM-DD`.

| Isi sel | Arti |
|---|---|
| `1.6%; >2026-11-22 1.2%` | s/d 22 Nov 1.6%; **mulai 23 Nov** 1.2% (`>` = sesudah tanggal itu) |
| `1.6%; >=2026-11-23 1.2%` | sama; `>=`, `≥` atau `from 2026-11-23` = mulai tanggal itu |
| `1.5%+50; >2026-11-10 1%,min 5; >=2026-11-21 +8` | periode sebanyak apa pun; tiap periode boleh pakai format lama |
| `3.5%; >5000 3.8% \| >=2026-11-23 3%; >5000 3.2%` | periode dengan tier sendiri: `\|` memisah periode, `;` memisah tier |

- Rate sebelum tanggal pertama wajib ditulis paling depan. Tier yang ditulis **setelah** sebuah
  tanggal milik periode tanggal itu (`3.5%; >5000 3.8%; >=2026-11-23 3%; >5k 3.2%` sama artinya
  dengan contoh `|` di atas; `|` lebih jelas dibaca).
- Periode dipilih dengan tanggal baris di laporan (Paid Date deposit, Completed Date withdrawal
  / rebate DPM, tanggal fallback `tentukan_tanggal` kalau kolom utama kosong).
- Data Status per baris: `OK; FEE: 1.2% (rate from 2026-11-23)`, atau dengan tier
  `OK; FEE: 3.2% (rate from 2026-11-23; tier >5,000 applied to the whole amount)`.
- Kolom Note sheet fee hasil: `Deposit rate by date: until 2026-11-22: 1.6% | from 2026-11-23:
  1.2% (date = the row's report date)`. Sel rate ditulis ulang sebagai teks aslinya, jadi file
  hasil bisa diupload lagi tanpa kehilangan periode.
- Kolom extra `Deposit Fixed` / `Deposit Min` berlaku juga untuk periode (dan tier-nya) yang
  tidak menulis fixed/min sendiri.
- Salah tulis → Handling Fee kosong (merah), catatan di Data Status, Note dan Missing Data 2c:
  tanggal bukan `YYYY-MM-DD` (`22/11/2026`), tanggal tidak ada (`2026-02-30`), dua periode mulai
  di hari yang sama (`>2026-11-22` dan `>=2026-11-23`), urutan tanggal mundur/tumpang tindih,
  tanggal tanpa rate, atau tanggal tanpa `;`/`|` di depannya.
- Baris tanpa tanggal tidak bisa memilih periode → Handling Fee kosong + catatan (hanya terjadi
  tanpa `--period`; dengan `--period` baris tanpa tanggal sudah dibuang lebih dulu).
- Penanda tanggal hanya dikenali kalau angkanya memakai `-` atau `/`; nominal tier (`>5000`,
  `>5.000`, `>2026`) tetap dibaca sebagai nominal.

## Rate yang sudah masuk lewat EXTRA_FEES

| Currency + Gateway | Deposit | Withdrawal |
|---|---|---|
| `VND + Novolink` | 0.9% | 0% |
| `USD + BuziPay` | 0% | 0% |
| `THB + VPay` | 2.5% | 0.2% |
| `THB + NEPay` | 2.7% | 0.5% |
| `THB + Berry` | 2.4% | 0% |
| `UZS + MNTX` | 5.5% | 3.5% |
| `USD + MNTX-LAK USD` | (dari sheet) | 0% |
| `USD + Pay247-KH USD` | (dari sheet) | 2% |
| `VND + BeckPay` | 1.6% | 0% |

`EXTRA_FEES` sifatnya **menambal**, bukan menimpa: nilai yang sudah ada di sheet
`D&W FEE` selalu menang, dan `None` di `EXTRA_FEES` berarti "jangan sentuh".
Jadi `MNTX-LAK USD` tetap pakai deposit 3% dari sheet, cuma kolom Withdrawal-nya
yang kosong ditambal dari sini. Sudah diuji.

## Yang masih belum dikonfirmasi

| Currency + Gateway | Catatan |
|---|---|
| `PHP + Other` | belum ada baris `PHP/Other` di tabel fee -> Handling Fee kosong + merah (1 baris) |
| `THB + Other` | belum ada baris `THB/Other` di tabel fee -> Handling Fee kosong + merah (2 baris) |

Fixed fee 10.000 VND untuk 77 Pay belum dihitung (`INCLUDE_FIXED_FEE = False`).

## Withdrawal — sudah dites, siap dipakai

Skrip menentukan deposit/withdrawal **per baris** dari kolom `Source Name`
(`deposit` -> pakai rate kolom Deposit, `withdrawal` -> kolom Withdrawal).
Dua cara ini dua-duanya sudah diuji dan hasilnya benar:

1. Baris withdrawal **dicampur di sheet `D`** bersama deposit.
2. **Sheet terpisah bernama `W`** -> otomatis terdeteksi, tidak perlu opsi tambahan.

Kalau nama sheet-nya bukan `D`/`W` (mis. `Withdrawal`), pakai:
```bash
python3 hitung_dw.py file.xlsx --sheet D Withdrawal
```

## Upload queue (PR #25)

- Each staged upload records its owner (`user` in `staging/<id>/manifest.json`).
- A new upload by the same account replaces that account's older staged or abandoned
  upload and its queue slot. The old tab gets "replaced by a newer upload" and stops.
  Other accounts' staged data is never touched.
- Your own running job is never cancelled: a run is a subprocess inside one gunicorn worker
  and has no stored PID, so it cannot be stopped safely. The new upload waits, with a link
  to the job, and starts automatically when the job finishes.
- When another account is busy, the English notice names it (e.g. "processing another user's
  file (bayu: uploading 2.0 GB)"). Legacy uploads without an owner get the generic notice.
- An upload that has sent no chunk for 5 minutes (`DW_UPLOAD_BLOCK_SECONDS`) stops blocking
  others. Staging itself is deleted after 15 minutes idle (`DW_UPLOAD_IDLE_SECONDS`) — there
  is no cross-session resume; the user starts the upload again. Queue tickets expire 30 s
  after the last poll.
- The browser discards its upload when retries run out, when a file cannot be read, on cancel,
  and on tab close (`pagehide` via `sendBeacon`, skipped for pages kept in the back/forward
  cache).

---

## KVB Deal Segregator — MT4 cent accounts and unreadable files (v1.36)

**MT4 account-type file.** Two layouts are accepted (any column order, any header case;
`.xlsx`/`.xlsm`/`.csv`):

| Layout | Columns |
|---|---|
| new | `account`, `GROUP`, `account_type` |
| old (still works, same result as before) | `account`, `account_type` |

Cent rule (`deal_segregator.ATURAN_CENT`): a login is **USC** (Commission, Fee, Swap and
Profit ÷ 100) when `account_type` is `CentAccount` **or** its `GROUP` contains
`cent`/`cents`/`USC` as a word (`real\Plus-10-cents`, `Plus-10-centsFM`,
`real\Pro-06-SL5-cents`). Words like `Percent`, `Accent` or `KBP-KK-CME` are not cent groups.
Every other login, and a login missing from the file, is USD. With a GROUP column the
Verifikasi sheet shows the rule, the counts (both / GROUP only / account_type only /
neither) and, in yellow, the logins that GROUP made USC (account_type alone would say USD)
and any CentAccount login whose GROUP is not a cent group (kept USC). A login listed twice
with the same currency is fine; two different currencies for one login is a STOP.

**Upload robustness.** In the browser each file is read (first and last 64 KB, one retry
after 1 s) as soon as it is picked, and read again right before upload. A file that cannot
be read (`NotReadableError`) or changed since it was picked (fingerprint mismatch)
is named in Indonesian and English with a **Pilih ulang file ini / Re-select this file**
button that replaces only that file; nothing is uploaded until it is fixed. The cause is
almost always that the file changed on disk after it was picked (re-exported or
re-downloaded with the same name, saved in Excel, synced by OneDrive/Google Drive or
online-only). The account-type file is now sent in the chunked upload too, so the
"file N of M" counter includes it. Sizes under 1 MB show in KB (no more "0 MB" for a
300 KB file).

## DPM Invitation (v1.43)

One public RSVP link per event (for example the DPM Gala Dinner). Menu: **DPM → Events → Invitation** (`/invitation`).

- **Every user with the Invitation menu (DPM access)** creates an event (name, link slug, invitation image,
  optional *Closes at* in WIB), edits it, replaces the image, opens/closes registration, sees the responses,
  searches, filters, exports **Excel (.xlsx)** / **CSV** and deletes single responses.
- **Admins only** delete a whole event (type the slug to confirm; this deletes all responses and the image).
- **Public page** `/i/<slug>`: no login, English only. Image left, form right (image on top on a phone).
  Fields: Full name, Email (any domain), Will you attend? Only if Yes: food allergy Yes/No, and if Yes,
  *What are you allergic to?* (required, max 200 characters). If No, nothing else is asked or stored.
  The same email (trimmed, case-insensitive) submitting again updates the earlier answer (`edited ×N`).
  After submit: a Thank you page. No e-mail is sent.
- **Open** = switch is Open **and** the closing time (if any) has not passed. Checked on every request; no cron.
- **Abuse protection:** 60 submissions per IP per 10 minutes, 5 per event + email per hour (counters in SQLite,
  shared by all gunicorn workers; the email is stored only as a SHA-256 in the counter), a hidden honeypot
  field, a per-link CSRF token, a 64 KB body limit, and a strict CSP. Client IP: `CF-Connecting-IP`, then
  `X-Real-IP`, then the first `X-Forwarded-For` (same helper as Partner Approval).
- **Images:** JPG/PNG/WebP up to 8 MB, 600–8000 px. The type is read from the bytes (Pillow), then the image
  is rotated by EXIF, stripped of all metadata (GPS, camera), resized to at most 2400 px and saved as WebP.

**Storage** (next to `users.db`, like Partner Approval, so a deploy that copies the code never touches it):

| What | Default | Override |
|---|---|---|
| Events + responses + rate-limit counters | `invitation.db` | `DW_INVITATION_DB` |
| Uploaded images (`<uuid>.webp`) | `invitation_files/` | `DW_INVITATION_DIR` |

Both are created on first use (`CREATE TABLE IF NOT EXISTS`), are in `.gitignore`, and hold personal data
(emails, allergies): back them up with `approval.db`, never commit them. The public link uses
`DW_PUBLIC_BASE_URL` (default `https://dw-calculator.gorillaworkout.id`). No new pip package (Flask, openpyxl, Pillow).

## Partner Approval (Beta, v1.35)

Test-only, DPM-only. Sales fill the "Sales PartnerRequest" form at `/approval`
(the same fields and conditional rules as the Lark form). The admin approves or
rejects at `/approval/admin`. For **Agreement** and **Special Terms** requests,
approving fills the role's Word template, converts it to PDF, and creates a
one-time signing link (`/sign/<token>`, no login, valid 14 days). The partner
either signs on screen (draws, or types their name in a script font) or uploads a
signed copy. The request then waits as **Signed – Under Review** until the admin
marks it **Completed** or asks for a re-sign, which creates a new link. A
**Dowgrade** or **Remove - Exit** request is approved or rejected only; approving
one marks it Completed.

- The code is self-contained in `partner_approval/`, with two Flask blueprints
  and its own SQLite DB, so it can move to FinanceOS later. `app.py` only calls
  `partner_approval.register(app)`.
- **Who can use it:** only users with DPM access. A KVB-only user is sent to
  `/kvb`. Admin pages and actions are for admins only.
- **Agreement templates:** `partner_approval/agreement_templates/<ROLE>.docx`.
  `CM.docx`, `BM.docx` and `RM.docx` exist (v1.35). MIB, NCIB and RD have no
  file yet, so since v1.37 they **borrow** one (`TEMPLATE_FALLBACK` in
  `partner_approval/docs.py`): MIB → RM, NCIB → RM, RD → CM. The role title in
  the agreement is changed to the real role (Master IB / NCIB / Regional
  Director), so approving makes an agreement and a signing link as usual,
  Special Terms (MIB) included. Admins see "template sementara (dari RM/CM)";
  the partner never does. A real `MIB.docx` / `NCIB.docx` / `RD.docx` is used
  automatically as soon as it is in the folder. If no template at all is
  found, the old "not ready yet" note and **Retry agreement** button remain.
  See `agreement_templates/README.md`.
- **The company signature column is never filled**, not even after the partner
  signs. The partner's signature goes in the "SIGNED by the <role>" cell
  (Country Manager / Business Manager / Relationship Manager).

### Form changes (v1.35)

- **Special MIB is now Special Terms.** Agreement requests offer every role
  (CM, BM, RM, MIB, NCIB, RD); Special Terms is **MIB only** (the form shows only
  MIB, the server refuses any other role). Requests stored as `special_mib`
  are read as Special Terms; the stored row is not rewritten.
- **Team Upline ONLY** takes digits only, in 6-digit UIDs. While typing (or
  pasting, non-digits are dropped) the form inserts " - " after every 6 digits
  when more follow, e.g. `123456 - 123456 - 123456`, never a trailing dash. A
  last UID with fewer than 6 digits is an error on submit, in the browser and on
  the server. The server stores `^\d{6}( - \d{6})*$`.
- **"Do u want to create agreement?" is removed.** Agreement and Special Terms
  requests always create the agreement. Old requests keep the value in their
  data, but it is never shown or required.

### Personal Information Form (PIF, admin only, v1.35)

- Made **only for Agreement requests** (not Special Terms, Dowgrade or Remove -
  Exit) when the admin approves, from `agreement_templates/PIF.docx`, and
  stored as `approval_files/<id>/pif.pdf` (+ `.docx`). A **Create PIF** button
  on the request page makes it on demand (e.g. for a request approved before
  v1.35, or when LibreOffice was missing).
- **Never sent to or shown to the partner:** not in the e-mail, not on the sign
  page, and no `/sign/<token>` route serves it (any other path under a link is
  404). It is served only by `/approval/admin/<id>/file/pif_pdf` (admin login,
  `no-store`, `nosniff`, path checked to stay inside `DW_APPROVAL_DIR`).
- Filled from the request: Full Name, Address, Passport / National ID Number,
  Position (role), Region / Country, Email Address, Dupoin UID, and the
  Declaration "Passport / ID No". **No form field yet** (left blank): Nickname,
  Mobile No, Attachments (photocopy of passport / ID), Declaration Date and
  Signature.
- The admin list has quick links per request: **Agreement** (the latest: the
  signed copy once signed, marked ✓, otherwise the generated PDF) and **PIF**.
  The request page shows the same links in a "Files (admin only)" card.
- **PDF needs LibreOffice on the server:** `sudo apt install libreoffice-writer`.
  If it is missing, approval still records the decision and the admin page
  shows the install hint and a "Retry agreement" button. There is no separate
  pip package for this. `python-docx` and `Pillow` are listed in
  `requirements.txt`.
- **E-mail:** sent only when `DW_SMTP_HOST` and `DW_SMTP_FROM` are set.
  Otherwise the admin page shows the link with a Copy button and the note
  "Email not sent: SMTP not configured".

| Env var | Default | Meaning |
|---|---|---|
| `DW_APPROVAL_DB` | `approval.db` next to `DW_AUTH_DB` | requests, tokens, audit log |
| `DW_APPROVAL_DIR` | `approval_files/` next to `DW_AUTH_DB` | generated and signed files |
| `DW_APPROVAL_TEMPLATES` | `partner_approval/agreement_templates` | `<ROLE>.docx` templates |
| `DW_SIGN_LINK_DAYS` | `14` | days a signing link stays valid |
| `DW_PUBLIC_BASE_URL` | `https://dw-calculator.gorillaworkout.id` | base URL used in signing links |
| `DW_SOFFICE` | `soffice` on PATH | path to LibreOffice |
| `DW_SMTP_HOST`, `DW_SMTP_PORT`, `DW_SMTP_USER`, `DW_SMTP_PASSWORD`, `DW_SMTP_FROM`, `DW_SMTP_TLS` (`starttls`/`ssl`/`none`) | unset | outgoing e-mail |
| `DW_SMTP_FROM_NAME` | `Dupoin Markets` | display name of the sender (ignored when `DW_SMTP_FROM` is already `Name <addr>`) |
| `DW_SMTP_REPLY_TO` | unset | optional Reply-To address shown in the e-mail footer |

`approval.db` and `approval_files/` hold partner data. Keep them out of git and
back them up like `users.db`. Tests: `test_partner_approval.py`,
`test_partner_approval_docs.py` and `test_partner_approval_security.py`. All run
without LibreOffice.

### E-mail and signing page (v1.34)

- The e-mail ("Dupoin Markets – Partnership Agreement for Signature") is a
  branded HTML table layout with inline CSS plus a plain-text part. The logo is
  loaded from `DW_PUBLIC_BASE_URL/sign/static/dupoin-logo.png`. Re-sign e-mails
  use the same template.
- If sending fails, the request **stays approved**. The admin page shows the
  error, a Copy button for the link, and **Resend email**, which re-sends the
  same link (at most once a minute, logged in the activity).
- The signing page shows the agreement as page images (rendered with
  `pypdfium2`, installed with `pdfplumber`) with Open/Download PDF buttons. The
  partner draws (Undo/Clear), types their name, or uploads a signed PDF/JPG/PNG,
  and must tick the consent box.
- **Typed signature styles:** the partner picks one of the fonts in
  `partner_approval/static/signature_fonts/` (each option previews their name).
  The server renders the signature with the chosen font: the id must match a
  file in that folder (letters, digits, `-`, `_`; `.ttf`/`.otf`; no symlinks;
  max 8), anything else is refused. The style is written to the activity log.
  The fonts are Bayu's Darcey Oliver (default), Budaphest and Augustia, then
  Great Vibes, Dancing Script and Allura (SIL OFL, full Vietnamese). A style
  that cannot show a letter of the typed name is greyed out on the page and
  refused by the server (same rule), so no empty "tofu" boxes; the first style
  that can show the name is pre-selected (a Vietnamese name always has the 3
  OFL styles). Add/replace fonts by dropping TTFs in that folder, no restart
  needed. See `signature_fonts/README.md`.

### Admin pages (v1.34)

- All approval pages use the light Dupoin theme (scoped to the approval pages;
  DPM/KVB pages are unchanged). Each request page has a compact header: the
  reference, a status pill and the actions on the right (36px buttons). A strip
  under it says what happens next.
- **Signed – Under Review:** the signed agreement is shown first, as page images
  (`/approval/admin/<id>/signed/page/<n>.png`, admin only, `no-store`) with
  Open/Download, the signing time, method and signer IP. **Mark Completed** is
  the primary action; **Request re-sign** and **Reject** open a dialog. The
  reject reason and re-sign note are typed only in those dialogs.

### Security (v1.34)

- **Links:** 256-bit random tokens. Lookup is by SHA-256 hash with a constant-time
  compare. A link is single-use, expires (`DW_SIGN_LINK_DAYS`), is revoked when
  a new link is made or the request is rejected, and only works while the
  request is Approved/Re-sign. The plain token is also kept so the admin can
  copy the link.
- **Brute force:** 20 unknown links or 30 sign/upload posts per IP in 15 minutes
  return 429 (counted in SQLite, so all gunicorn workers share the count). The
  IP is read from `CF-Connecting-IP`/`X-Real-IP`/`X-Forwarded-For`: bind
  gunicorn to `127.0.0.1` so these cannot be forged.
- **CSRF:** every admin/user POST needs the session token. The public sign and
  upload forms carry an HMAC of the link (`Origin` is useless there because of
  `no-referrer`).
- **Headers on `/sign/*`:** `no-store`, `Referrer-Policy: no-referrer`,
  `X-Robots-Tag: noindex`, `nosniff`, `X-Frame-Options: DENY` and a nonce CSP with
  `frame-ancestors 'none'` (the PDF and page images allow `'self'` so the page
  can embed them).
- **Uploads:** checked by content (PDF header + `%%EOF`, PNG/JPEG verified by
  Pillow, ≤ 60 MP, ≤ `MAX_UPLOAD`), saved as `signed_upload.<ext>` under
  `DW_APPROVAL_DIR` (never under `static/`), and served only to admins with
  `nosniff`, `no-store` and an explicit content type. Signed-file downloads are
  logged.
- **State machine:** status changes are checked on the server inside a
  `BEGIN IMMEDIATE` transaction, so a double click or two admins cannot approve
  twice. A form submission carries a one-time key, so a double submit creates
  one request.
- **E-mail:** addresses must fully match a strict pattern. Headers have CR/LF
  and control characters removed. User text is HTML-escaped in pages and e-mail.
- **Logs:** sign-page errors are logged as `/sign/***`. SMTP errors stored in the
  audit log have the password and link removed. Do not enable gunicorn's
  `--access-logfile` (it would contain the link), or redact `/sign/...` in it.
