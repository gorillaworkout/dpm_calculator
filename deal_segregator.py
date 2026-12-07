#!/usr/bin/env python3
"""Deal Segregator -- segregasi export "Deals History" (MT5) per Login.

Jalankan:
    python3 deal_segregator.py "Juni.csv" "Client Equity - FX.xlsx" -o hasil.zip

Bisa menerima SATU ATAU LEBIH file sumber sekaligus (.csv atau .xlsx/.xlsm) --
mis. upload Juni dan Juli sebagai dua file terpisah, hasilnya DIGABUNG jadi
satu laporan. Cocok untuk laporan yang mencakup beberapa bulan tapi
diekspor per bulan dari MT5.

Tahap 1 (dikonfirmasi user 11 Sep 2026, direvisi 12, 12, 24 Sep & 6 Okt 2026):
  - Baris "out" (yang MENUTUP posisi -> punya Profit realized) dan baris "in"
    (yang MEMBUKA posisi) sama-sama diproses, tapi di SHEET TERPISAH:
    "Daily"/"Monthly Summary" = out saja, "Daily - In"/"Monthly Summary - In" =
    in saja. Layout kolom kedua sheet SAMA. Tidak ada penggabungan antar
    keduanya (keputusan user 6 Okt 2026, opsi 2 + 'Opsi A': tim Malaysia mau
    bisa mengecek bahwa in DAN out sama-sama masuk). Commission/Fee/Swap baris
    "in" tinggal di sheet "in" apa adanya dari MT5, TIDAK ditempel ke baris
    "out" (cara lama 24 Sep, dihapus supaya komisi tidak terhitung dua kali).
  - File .xlsx boleh punya beberapa sheet (mis. sheet IN dan sheet OUT): SEMUA
    sheet yang punya kolom Deals History dibaca, bukan cuma sheet aktif.
  - "Group" dan "Country" diabaikan sepenuhnya (keputusan user 24 Sep 2026).
    Keduanya tidak wajib, tidak ditulis ke output, dan tidak menjadi grouping.
  - "Position" tidak wajib (6 Okt 2026): tidak dipakai untuk menggabungkan in/out.
  - "Time" dipangkas jadi TANGGAL saja (jam/menit/detik dibuang).
  - Kalau ada beberapa file, baris dengan "Deal" ID yang SAMA (dari file
    manapun) hanya dihitung SEKALI -- jaga-jaga kalau dua file yang diupload
    ternyata tumpang tindih tanggalnya.
  - Hasilnya berupa .zip berisi Deals - Daily.xlsx dan
    Deals - Monthly Summary.xlsx; masing-masing punya sheet out, sheet in, dan
    Verifikasi. Baris dengan kunci yang sama pada level masing-masing
    digabung, kolom numerik dijumlah, kolom "Deals" mencatat berapa baris asli
    yang tergabung.

Skalabilitas (tetap dari perbaikan OOM di main, bukan dari salinan 6 Okt):
  - ID Deal yang sudah terpakai disimpan di SQLite di disk, bukan set Python,
    supaya run multi-GB tidak menumpuk ratusan juta ID di RAM.
  - Workbook ditulis write-only dan di-stream ke file sementara sebelum masuk
    zip, lalu file itu dihapus. Indeks SQLite ditutup sebelum workbook ditulis,
    jadi keduanya tidak duduk di disk bersamaan.
  - Satu sheet Excel menampung 1.048.575 baris data. Lebih dari itu dilanjutkan
    ke sheet berikutnya (Daily 2, Daily - In 2, dan seterusnya).

File sumber MT5 "Deals History" biasanya diekspor sebagai UTF-16LE
tab-delimited (bukan CSV koma biasa) -- encoding & pemisah kolom dideteksi
otomatis dari file, jadi export UTF-8/koma biasa dan file .xlsx juga tetap terbaca.

MT4 (KVB saja, flag --allow-mt4): dikenali dari header (Deal, Open Time, Close
Time, ...), bukan dari nama file. Dua bentuk: Raw Report berjudul (titik koma)
dan export yang header-nya di baris pertama (koma, boleh ada kolom mata uang
di ujung). Hanya buy/sell yang sudah ditutup (Close Time) yang masuk, ke sheet
yang sama dengan MT5, dengan kolom Platform. Tanpa file MT4, sheet dan angka
MT5 tidak berubah. File account,account_type WAJIB untuk MT4. Mata uang per
baris hanya dari peta itu (CentAccount atau GROUP berisi cent/cents/USC = USC,
tipe lain dan login yang tidak ada di peta = USD; kolom GROUP opsional; kolom mata uang di file hanya cek silang). USC MT4 dibagi 100
(bukan kurs Client Equity FX). Agent tidak masuk ke total manapun.

Line break di dalam sebuah field (Name, Comment, atau kolom teks lain) disambung
kembali, bukan dibuang. CSV tanpa kutip yang kolomnya kurang digabung dengan
baris fisik berikutnya. .xlsx yang disimpan ulang dari CSV rusak dikenali dari
baris yang punya Deal/Login tapi Time, Type, dan Entry-nya kosong. Kalau tidak
bisa disambung, proses berhenti. Deal atau Login berbentuk teks notasi ilmiah
(1.41E+08) juga menghentikan proses: digitnya sudah hilang.
"""
import argparse
import codecs
import csv
import datetime
import re
import shutil
import sqlite3
import pickle
import tempfile
import sys
import traceback
import zipfile
from collections import Counter, defaultdict
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.cell import WriteOnlyCell
from openpyxl.comments import Comment
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

from angka import DOT_DECIMAL, parse_number, version_label
from upload_limits import MAX_FILES

KOLOM_WAJIB = ["Deal", "Login", "Time", "Type", "Entry",
               "Symbol", "Volume", "Commission", "Fee", "Swap", "Profit", "Currency"]

KOLOM_HASIL = ["Login", "{PERIODE}", "Type", "Symbol", "Deals",
               "Volume", "Commission", "Fee", "Swap", "Profit", "Currency"]
KOLOM_USD = ["Commission (USD)", "Fee (USD)", "Swap (USD)", "Profit (USD)"]

# Ditulis hanya kalau ada file MT4. Upload MT5 saja tetap header lama.
KOLOM_HASIL_PLATFORM = ["Platform", "Login", "{PERIODE}", "Type", "Symbol", "Deals",
                        "Volume", "Commission", "Fee", "Swap", "Profit", "Currency"]

KOLOM_JUMLAH = ["Volume", "Commission", "Fee", "Swap", "Profit"]
KOLOM_TEKS = {"Platform", "Login", "Type", "Symbol", "Currency"}
KOLOM_UANG = ("Commission", "Fee", "Swap", "Profit")

# MT4 Manager "Raw Report". Judul + header, bukan nama file.
_MT4_JUDUL = re.compile(
    r"^Raw Report for ['\"][^'\"]*['\"] from (\d{4}\.\d{2}\.\d{2}) to (\d{4}\.\d{2}\.\d{2})\s*$",
    re.IGNORECASE,
)
# Excel pads every row of a re-saved CSV to the same width, so the title line can
# end in ",,,," / ";;;;" / tabs, or sit quoted in the first cell of that row.
_MT4_PADDING = re.compile(r"[,;\t\s]+$")
_MT4_WAJIB = ["Deal", "Login", "Open Time", "Type", "Symbol", "Volume",
              "Close Time", "Agent", "Commission", "Taxes", "Swap", "Profit"]
_MT4_MATA_UANG = ("USD", "USC")

# Label Inggris untuk ringkasan yang DITAMPILKAN ke user (log job di web app).
# Kunci dict hasil tetap dipakai internal oleh pemanggil lain.
LABEL_RINGKASAN = {
    "file_masuk": "files read",
    "total": "source rows",
    "dipakai": "kept",
    "harian": "Daily rows",
    "bulanan": "Monthly Summary rows",
    "login_unik": "unique logins",
    "harian_in": "Daily 'in' rows",
    "bulanan_in": "Monthly Summary 'in' rows",
    "dipakai_in": "'in' rows kept",
    "kyc_lookup": "UID / KYC lookup (all sheets)",
}

ENTRY_DIPAKAI = ("out", "in")
FX_SHEET = "QUERY RESULT"
_DEAL_COMMIT_EVERY = 10000
# Columns whose text is an id, a date, or a number. U+FFFD here stops the run.
# Name, Comment, and the other free-text fields are kept, with the row counted.
_KOLOM_UTUH = (
    "Deal", "Login", "Time", "Open Time", "Close Time", "Type", "Entry",
    "Symbol", "Volume", "Commission", "Fee", "Taxes", "Swap", "Profit",
    "Currency", "Agent",
)
_PENGGANTI = "\ufffd"
# File and row currently being read, so an unexpected crash can name them.
_lokasi = {"path": None, "row": None}


# --------------------------------------------------------------------- baca file
def _ingat_berkas(path):
    _lokasi["path"] = str(path) if path else None
    _lokasi["row"] = None


def _ingat_baris(nomor):
    _lokasi["row"] = nomor


def _buka_teks(path, encoding):
    """Open uploaded text. Bad UTF-16, UTF-8, and cp1252 bytes become U+FFFD.

    A lone surrogate in an MT5 Name or Comment is not a reason to crash, including
    when it sits on a read-buffer boundary. The incremental decoder replaces it.
    """
    return open(path, encoding=encoding, errors="replace", newline="")


def _ada_pengganti(nilai) -> bool:
    return isinstance(nilai, str) and _PENGGANTI in nilai


def _periksa_pengganti(path, nomor, row, idx, info):
    """Count a row that needed a replacement. Stop if a key or number was damaged."""
    _ingat_baris(nomor)
    if not any(_ada_pengganti(sel) for sel in row):
        return
    info["unreadable"] = info.get("unreadable", 0) + 1
    login = _teks(_nilai(row, idx, "Login")) if idx else ""
    if login:
        info.setdefault("unreadable_logins", set()).add(login)
    if not idx:
        return
    for nama in _KOLOM_UTUH:
        if nama not in idx:
            continue
        teks = _teks(_nilai(row, idx, nama))
        if _PENGGANTI in teks:
            sys.exit(
                f"STOP: unreadable characters in {nama} in '{path.name}', "
                f"row {nomor}: {teks!r}"
            )


def _laporkan_pengecualian(exc):
    """User-facing line first. The traceback follows for the server log."""
    tempat = ""
    if _lokasi.get("path"):
        tempat = f" in '{Path(_lokasi['path']).name}'"
        if _lokasi.get("row"):
            tempat += f", row {_lokasi['row']}"
    print(f"STOP: {type(exc).__name__}{tempat}: {exc}", file=sys.stderr)
    traceback.print_exc(file=sys.stderr)


def _jaga(func):
    def bungkus(*args, **kwargs):
        try:
            return func(*args, **kwargs)
        except SystemExit:
            raise
        except Exception as exc:
            _laporkan_pengecualian(exc)
            sys.exit(1)
    return bungkus


def _deteksi_encoding(path: Path) -> str:
    """Deteksi UTF-16 (LE/BE) dari BOM, kalau tidak ada BOM anggap UTF-8."""
    with open(path, "rb") as f:
        head = f.read(4)
    if head.startswith((b"\xff\xfe", b"\xfe\xff")):
        return "utf-16"
    if head.startswith(b"\xef\xbb\xbf"):
        return "utf-8-sig"
    return "utf-8"


def _deteksi_pemisah(baris_pertama: str) -> str:
    return "\t" if baris_pertama.count("\t") >= baris_pertama.count(",") else ","


def _baca_csv(path: Path, info: dict):
    info.setdefault("repaired", 0)
    info.setdefault("repaired_logins", set())
    enc = _deteksi_encoding(path)
    _ingat_berkas(path)
    with _buka_teks(path, enc) as f:
        awal = f.readline()
        pemisah = _deteksi_pemisah(awal)
    header = next(csv.reader([awal], delimiter=pemisah))
    idx = {name: i for i, name in enumerate(header)}

    def rows():
        _ingat_berkas(path)
        with _buka_teks(path, enc) as f:
            reader = csv.reader(f, delimiter=pemisah)
            next(reader, None)
            yield from _alirkan_csv(reader, len(header), path, idx, info, 1)
    return header, rows(), None


def _baca_xlsx(path: Path):
    """Baca SEMUA sheet yang berisi kolom Deals History (bukan cuma sheet aktif).
    Sheet lain (tanpa kolom wajib) dilewati. Baris tiap sheet disusun ulang
    mengikuti urutan kolom sheet pertama yang cocok, jadi sheet dengan urutan
    kolom berbeda tetap terbaca benar. -> header, rows, close, info"""
    _ingat_berkas(path)
    wb = None
    try:
        wb = load_workbook(path, read_only=True, data_only=True)
        sheets, dilewati, header_pertama = [], [], []
        for ws in wb.worksheets:
            it = ws.iter_rows(values_only=True)
            first = next(it, None)
            header = [_teks(v) for v in first] if first else []
            if header and not header_pertama:
                header_pertama = header
            if all(k in header for k in KOLOM_WAJIB):
                sheets.append((ws.title, header, it))
            else:
                dilewati.append(ws.title)
    except Exception as exc:
        if wb is not None:
            wb.close()
        sys.exit(f"STOP: could not read the header in '{path.name}': {exc}")
    info = {"dibaca": {}, "dilewati": dilewati, "repaired": 0, "repaired_logins": set()}
    if not sheets:
        wb.close()
        if not header_pertama:
            sys.exit(f"STOP: could not read the header in '{path.name}': the file has no header row")
        return header_pertama, iter(()), None, info
    kanon = sheets[0][1]
    idx = {name: i for i, name in enumerate(kanon)}

    def rows():
        try:
            for nama, header, it in sheets:
                posisi = [header.index(k) if k in header else None for k in kanon]

                def sumber(it=it, posisi=posisi):
                    for nomor, row in enumerate(it, start=2):
                        if any(v is not None and _teks(v) != "" for v in row):
                            yield nomor, [row[i] if i is not None and i < len(row) else None
                                          for i in posisi]

                n = 0
                for item in _alirkan_xlsx(sumber(), len(kanon), path, idx, info):
                    n += 1
                    yield item
                info["dibaca"][nama] = n
        finally:
            wb.close()
    return kanon, rows(), wb.close, info


def baca_file(path: Path):
    """Baca satu file export Deals History (.csv atau .xlsx/.xlsm). -> (idx, rows, info).
    info['dibaca'] = {nama_sheet: jumlah_baris} untuk .xlsx; baru terisi setelah
    rows habis dibaca. Kosong untuk .csv."""
    suffix = path.suffix.lower()
    if suffix in (".xlsx", ".xlsm"):
        header, rows, close, info = _baca_xlsx(path)
    else:
        info = {"dibaca": {}, "dilewati": [], "repaired": 0, "repaired_logins": set()}
        header, rows, close = _baca_csv(path, info)
    idx = {name: i for i, name in enumerate(header)}
    hilang = [k for k in KOLOM_WAJIB if k not in idx]
    if hilang:
        if close:
            close()
        sys.exit(
            f"STOP: required columns are missing in '{path.name}': {hilang}\n"
            f"Header that was read ({len(header)} columns): {header}\n"
            "Make sure this file is a 'Deals History' export from MT5, not another file."
            + ("\nHint: this header looks like an FX / rate file (date, currency, rate). "
               "Upload it together with a Deals History file; it is detected automatically."
               if _header_fx(header) else "")
        )
    return idx, rows, info


# ------------------------------------------------------------------- normalisasi
def _teks(v) -> str:
    if v is None:
        return ""
    if isinstance(v, float):
        return str(int(v)) if v.is_integer() else str(v)
    if isinstance(v, str):
        return v.strip()
    return str(v).strip()


# Excel yang menyimpan ulang CSV menulis Deal/Login sebagai teks "1.41E+08".
# Itu bukan angka utuh lagi; dedup berdasarkan Deal ID akan salah.
_NOTASI = re.compile(r"^[+-]?(?:\d+(?:\.\d*)?|\.\d+)[eE][+-]?\d+$")
_WAKTU_FMT = ("%Y.%m.%d %H:%M:%S.%f", "%Y.%m.%d %H:%M:%S")


def _rapikan_baris(row):
    """Ganti line break di dalam sel dengan satu spasi. Baris bersih tidak disalin."""
    baru = None
    for i, v in enumerate(row):
        if isinstance(v, str) and ("\n" in v or "\r" in v):
            if baru is None:
                baru = list(row)
            baru[i] = re.sub(r"[ \t]*[\r\n]+[ \t]*", " ", v).strip()
    return (baru if baru is not None else row), baru is not None


def _nomor_deal(v) -> bool:
    return re.fullmatch(r"\d+", _teks(v)) is not None


def _tolak_notasi(path, nomor, *pasangan):
    for label, value in pasangan:
        teks = _teks(value)
        if teks and _NOTASI.fullmatch(teks):
            sys.exit(
                f"STOP: {label} in '{path.name}', row {nomor} is scientific notation "
                f"{teks!r}. Digits were already lost. Upload the original export, "
                f"not a file re-saved by Excel."
            )


def _nilai(row, idx, nama):
    if nama not in idx:
        return ""
    i = idx[nama]
    if i < 0 or i >= len(row):
        return ""
    return row[i]


def _catat_perbaikan(info, row, idx):
    info["repaired"] = info.get("repaired", 0) + 1
    login = _teks(_nilai(row, idx, "Login"))
    if login:
        info.setdefault("repaired_logins", set()).add(login)


def _stop_putus(path, nomor, row, idx, alasan, lebar=None):
    login = _teks(_nilai(row, idx, "Login")) or "(unknown)"
    lebarnya = ""
    if lebar is not None and len(row) != lebar:
        lebarnya = f" expected {lebar} columns, found {len(row)} columns."
    sys.exit(
        f"STOP: line break inside a field in '{path.name}' could not be repaired "
        f"at row {nomor} (Login {login}). {alasan}.{lebarnya}"
    )


def _sambung(kiri, kanan):
    """Sambung dua pecahan baris. Sel di perbatasan digabung dengan satu spasi."""
    kiri = list(kiri)
    kanan = list(kanan)
    if not kiri:
        return kanan
    if not kanan:
        return kiri
    a = _teks(kiri[-1])
    b = _teks(kanan[0])
    tengah = f"{a} {b}".strip() if a and b else (a or b)
    return kiri[:-1] + [tengah] + kanan[1:]


def _baris_kosong(row) -> bool:
    return not any(_teks(c) for c in row)


def _sel_kosong(v) -> bool:
    return _teks(v) == ""


def _deal_masuk_akal(row, idx) -> bool:
    """Deal utuh, atau baris footer tanpa Deal dan Login.

    Sambungan yang menempelkan sisa komentar ke Deal baris berikutnya
    ("sisa 200734021") ditolak di sini, bukan dipakai diam-diam.
    """
    deal = _teks(_nilai(row, idx, "Deal"))
    login = _teks(_nilai(row, idx, "Login"))
    if re.fullmatch(r"\d+", deal):
        return True
    return deal == "" and login == ""


def _keluarkan(info, nomor, row, idx, lebar, sudah):
    row = list(row)
    if lebar and len(row) < lebar:
        row.extend([None] * (lebar - len(row)))
    row, berubah = _rapikan_baris(row)
    if sudah or berubah:
        _catat_perbaikan(info, row, idx)
    return nomor, row


def _rapikan_lebar_mt4(row, lebar, idx, info):
    """Baris yang lebih lebar dari header karena delimiter sisa / ';' di Comment.

    Raw Report Juli 2026 menutup setiap baris data dengan ';' (header tidak),
    jadi ada satu sel kosong di ujung. Sel kosong di ujung dibuang. Kalau masih
    lebih lebar dan Comment adalah kolom terakhir header, sisa sel disambung
    kembali ke Comment dengan delimiter aslinya: kolom angka berada sebelum
    Comment, jadi posisinya tetap pasti. Selain itu baris dibiarkan (STOP).
    """
    row = list(row)
    while len(row) > lebar and _sel_kosong(row[-1]):
        row.pop()
    if len(row) <= lebar:
        return row
    pemisah = info.get("pemisah")
    if (pemisah and idx.get("Comment") == lebar - 1
            and re.fullmatch(r"\d+", _teks(_nilai(row, idx, "Deal")))
            and re.fullmatch(r"\d+", _teks(_nilai(row, idx, "Login")))):
        komentar = pemisah.join(_teks(c) for c in row[lebar - 1:])
        row = row[:lebar - 1] + [komentar]
        info["comment_rejoined"] = info.get("comment_rejoined", 0) + 1
    return row


def _alirkan_csv(reader, lebar, path, idx, info, nomor_mulai):
    """Satukan baris CSV yang terputus karena line break tanpa kutip.

    Satu baris penuh ditahan supaya sisa komentar (satu sel, bukan Deal)
    masih bisa menempel. Baris yang kolomnya kurang digabung ke depan sampai
    lebarnya sama dengan header.
    """
    nomor = nomor_mulai
    penuh = None
    pendek = None

    def flush():
        nonlocal penuh
        if penuh is None:
            return None
        hasil = _keluarkan(info, penuh["nomor"], penuh["row"], idx, lebar, penuh["sudah"])
        penuh = None
        return hasil

    for row in reader:
        nomor += 1
        _ingat_baris(nomor)
        if _baris_kosong(row):
            if pendek is not None:
                _stop_putus(path, pendek["nomor"], pendek["row"], idx,
                            "a blank line interrupted the row")
            continue
        if pendek is not None:
            gabung = _sambung(pendek["row"], row)
            if len(gabung) > lebar:
                _stop_putus(path, pendek["nomor"], pendek["row"], idx,
                            "the joined row has more columns than the header")
            if len(gabung) == lebar:
                if not _deal_masuk_akal(gabung, idx):
                    _stop_putus(path, pendek["nomor"], pendek["row"], idx,
                                "the joined row does not match the header")
                yield _keluarkan(info, pendek["nomor"], gabung, idx, lebar, True)
                pendek = None
                continue
            pendek = {"nomor": pendek["nomor"], "row": gabung}
            continue
        if (pendek is None and 2 <= len(row) < lebar
                and _sel_kosong(row[0]) and _sel_kosong(row[1])):
            # Footer Raw Report (total, "Profit:", "Deposit:" ...): Deal dan
            # Login kosong, lebih pendek dari header. Bukan potongan baris.
            hasil = flush()
            if hasil is not None:
                yield hasil
            yield nomor, list(row) + [None] * (lebar - len(row))
            continue
        if len(row) < lebar:
            teks0 = _teks(row[0]) if row else ""
            if len(row) == 1 and teks0 and _NOTASI.fullmatch(teks0):
                hasil = flush()
                if hasil is not None:
                    yield hasil
                _tolak_notasi(path, nomor, ("Deal", row[0]))
            if (penuh is not None and len(row) == 1 and not _nomor_deal(row[0])
                    and not (teks0 and _NOTASI.fullmatch(teks0))):
                penuh["row"] = _sambung(penuh["row"], row)
                penuh["sudah"] = True
                continue
            hasil = flush()
            if hasil is not None:
                yield hasil
            pendek = {"nomor": nomor, "row": list(row)}
            continue
        if len(row) > lebar:
            row = _rapikan_lebar_mt4(row, lebar, idx, info)
        if len(row) > lebar:
            hasil = flush()
            if hasil is not None:
                yield hasil
            _stop_putus(path, nomor, row, idx,
                        "the row has more columns than the header")
        hasil = flush()
        if hasil is not None:
            yield hasil
        penuh = {"nomor": nomor, "row": list(row), "sudah": False}
    if pendek is not None:
        _stop_putus(path, pendek["nomor"], pendek["row"], idx,
                    "the file ended before the row was complete", lebar)
    hasil = flush()
    if hasil is not None:
        yield hasil


def _waktu_ok(nilai) -> bool:
    if isinstance(nilai, datetime.datetime) or isinstance(nilai, datetime.date):
        return True
    teks = _teks(nilai)
    if not teks:
        return False
    for fmt in _WAKTU_FMT:
        try:
            datetime.datetime.strptime(teks, fmt)
            return True
        except ValueError:
            pass
    return False


def _terakhir_isi(row) -> int:
    for i in range(len(row) - 1, -1, -1):
        if not _sel_kosong(row[i]):
            return i
    return -1


def _baris_lanjutan(row) -> bool:
    """Baris kedua dari CSV yang dipecah Excel: sel Deal-nya bukan nomor deal."""
    if not row or _sel_kosong(row[0]):
        return False
    if _nomor_deal(row[0]):
        return False
    teks = _teks(row[0])
    if teks and _NOTASI.fullmatch(teks):
        return False
    return True


def _gabung_dua(row1, row2, lebar):
    kiri = list(row1) + [None] * max(0, lebar - len(row1))
    kanan = list(row2)
    while kanan and _sel_kosong(kanan[-1]):
        kanan.pop()
    if not kanan:
        return None
    potong = _terakhir_isi(kiri)
    if potong < 0:
        gabung = kanan
    else:
        a = _teks(kiri[potong])
        b = _teks(kanan[0])
        tengah = f"{a} {b}".strip() if a and b else (a or b)
        gabung = kiri[:potong] + [tengah] + kanan[1:]
    if len(gabung) > lebar:
        return None
    if len(gabung) < lebar:
        gabung.extend([None] * (lebar - len(gabung)))
    return gabung


def _rekonstruksi_valid(row, idx) -> bool:
    if not _nomor_deal(_nilai(row, idx, "Deal")):
        return False
    waktu = [nama for nama in ("Time", "Open Time", "Close Time") if nama in idx]
    if not any(_waktu_ok(_nilai(row, idx, nama)) for nama in waktu):
        return False
    if "Entry" in idx:
        entry = _teks(_nilai(row, idx, "Entry")).lower()
        if entry not in ("", "in", "out"):
            return False
    return True


def _terlihat_putus(row, idx, lebar) -> bool:
    """Deal atau Login terisi, tetapi waktu, tipe, dan entry masih kosong.

    Itu baris pertama dari export yang dipecah Excel. Baris 'Total' tidak
    masuk ke sini: Deal-nya bukan angka dan Login-nya kosong.
    """
    row = list(row) + [None] * max(0, lebar - len(row))
    deal = _teks(_nilai(row, idx, "Deal"))
    login = _teks(_nilai(row, idx, "Login"))
    if not (re.fullmatch(r"\d+", deal) or login):
        return False
    for nama in ("Time", "Open Time", "Close Time", "Type", "Entry"):
        if nama in idx and not _sel_kosong(_nilai(row, idx, nama)):
            return False
    return True


def _alirkan_xlsx(sumber, lebar, path, idx, info):
    """Satu baris di depan. Baris penuh yang diikuti sisa nama disatukan.

    Baris ringkasan 'Total' tidak menghentikan file: baris deal sebelumnya
    tetap utuh, dan ringkasan diproses sendiri.
    """
    pending = None
    for nomor, row in sumber:
        if pending is None:
            pending = (nomor, row)
            continue
        if _baris_lanjutan(row):
            gabung = _gabung_dua(pending[1], row, lebar)
            if gabung is not None and _rekonstruksi_valid(gabung, idx):
                yield _keluarkan(info, pending[0], gabung, idx, lebar, True)
                pending = None
                continue
            if _terlihat_putus(pending[1], idx, lebar):
                _stop_putus(path, pending[0], pending[1], idx,
                            "the next row does not complete the deal")
        elif _terlihat_putus(pending[1], idx, lebar):
            _stop_putus(path, pending[0], pending[1], idx,
                        "the next row does not complete the deal")
        yield _keluarkan(info, pending[0], pending[1], idx, lebar, False)
        pending = (nomor, row)
    if pending is not None:
        if _terlihat_putus(pending[1], idx, lebar):
            _stop_putus(path, pending[0], pending[1], idx,
                        "the file ended before the row was complete")
        yield _keluarkan(info, pending[0], pending[1], idx, lebar, False)


def _tulis_perbaikan(ringkasan, rekaman):
    """Baris Verifikasi hanya kalau ada yang diperbaiki, supaya file bersih tetap sama."""
    n = rekaman.get("repaired") or 0
    if not n:
        return
    ringkasan[f"      {rekaman['nama']}: rows repaired (line break inside a field)"] = (
        f"{n} rows; logins {_daftar_login(rekaman.get('repaired_logins') or ())}"
    )


def _tulis_tidak_terbaca(ringkasan, rekaman):
    """Hanya kalau ada pengganti, supaya file bersih tetap sama."""
    n = rekaman.get("unreadable") or 0
    if not n:
        return
    ringkasan[f"      {rekaman['nama']}: rows with unreadable characters (replaced)"] = (
        f"{n}; sample logins {_daftar_login(rekaman.get('unreadable_logins') or ())}"
    )


def _norm(v) -> str:
    return _teks(v).upper()


FX_KOLOM = ("DATE", "CURRENCY", "RATE")


def _header_fx(header) -> bool:
    """True when a header row has date, currency and rate (case/space-insensitive)."""
    norm = {_norm(v) for v in header}
    return all(k in norm for k in FX_KOLOM)


def _indeks_fx(header) -> dict:
    idx = {}
    for i, v in enumerate(header):
        idx.setdefault(_norm(v), i)
    return idx


def _csv_header(path: Path):
    enc = _deteksi_encoding(path)
    with _buka_teks(path, enc) as f:
        awal = f.readline()
    return enc, next(csv.reader([awal], delimiter=_deteksi_pemisah(awal)), [])


def _sheet_fx(path: Path):
    """Return the sheet name holding the FX header (prefer 'Query result'), or None."""
    wb = load_workbook(path, read_only=True, data_only=True)
    try:
        names = sorted(wb.sheetnames, key=lambda s: _norm(s) != FX_SHEET)
        for s in names:
            first = next(wb[s].iter_rows(max_row=1, values_only=True), None)
            if first and _header_fx(first):
                return s
        return None
    finally:
        wb.close()


def _adalah_file_fx(path: Path) -> bool:
    """Identify Client Equity FX by header (date, currency, rate) only, never by filename.
    Any sheet name works ('Query result' preferred); .csv is accepted too."""
    suffix = path.suffix.lower()
    try:
        if suffix in (".xlsx", ".xlsm"):
            return _sheet_fx(path) is not None
        if suffix == ".csv":
            header = _csv_header(path)[1]
            # Never steal a Deals History CSV.
            if all(k in header for k in KOLOM_WAJIB):
                return False
            return _header_fx(header)
    except Exception:
        return False
    return False


def _baris_fx(path: Path):
    """Yield (header, numbered rows) from the detected FX sheet or CSV."""
    if path.suffix.lower() == ".csv":
        enc = _deteksi_encoding(path)
        with _buka_teks(path, enc) as f:
            awal = f.readline()
            f.seek(0)
            reader = csv.reader(f, delimiter=_deteksi_pemisah(awal))
            header = next(reader, [])
            yield header, None
            for number, row in enumerate(reader, start=2):
                yield number, [v if v != "" else None for v in row]
        return
    sheet = _sheet_fx(path)
    if sheet is None:
        sys.exit(f"STOP: no sheet with columns date, currency, rate in FX file '{path.name}'")
    wb = load_workbook(path, read_only=True, data_only=True)
    try:
        it = wb[sheet].iter_rows(values_only=True)
        yield list(next(it)), None
        for number, row in enumerate(it, start=2):
            yield number, list(row)
    finally:
        wb.close()


_TANPA_KURS = object()


def pembagi_usd(fx, tanggal, mata_uang):
    """Divisor that turns an amount into USD (USD = amount / divisor).

    fx is what baca_fx returns. None means the Client Equity FX file has no
    usable rate for this date and currency (missing, or a blank non-USD rate),
    so the USD cell must stay blank and be flagged. A blank USD rate is 1.
    Shared by Deal Segregator and the DPM Segregated monthly roll-up.
    """
    rate = fx.get((tanggal, _norm(mata_uang)), _TANPA_KURS)
    if rate is _TANPA_KURS or rate == 0:
        return None
    return 1.0 if rate is None else rate


def _tanggal_fx(v, path: Path, nomor: int):
    """FX dates: real date cells, MT5 text, or ISO / dd-mm text from CSV files."""
    if isinstance(v, str):
        teks = v.strip()
        for fmt in ("%Y-%m-%d", "%Y-%m-%d %H:%M:%S", "%Y/%m/%d", "%Y.%m.%d", "%d/%m/%Y", "%d-%m-%Y"):
            try:
                return datetime.datetime.strptime(teks, fmt).date()
            except ValueError:
                pass
    return tanggal_dari_waktu(v, path, nomor, "date")


def baca_fx(path: Path):
    """Read {(date, CURRENCY): rate}; blank rate means already USD (rate 1)."""
    _ingat_berkas(path)
    gen = _baris_fx(path)
    header, _ = next(gen)
    idx = _indeks_fx(header)
    if not all(k in idx for k in FX_KOLOM):
        sys.exit(f"STOP: FX file '{path.name}' needs columns date, currency, rate; "
                 f"header read: {[_teks(v) for v in header]}")
    i_date, i_cur, i_rate = (idx[k] for k in FX_KOLOM)
    result = {}
    for number, row in gen:
        _ingat_baris(number)
        if not any(v is not None and _teks(v) for v in row):
            continue
        cell = lambda i: row[i] if i < len(row) else None
        date = _tanggal_fx(cell(i_date), path, number)
        currency = _norm(cell(i_cur))
        if not currency:
            sys.exit(f"STOP: empty Currency in FX file '{path.name}', row {number}")
        raw = cell(i_rate)
        if raw is None or _teks(raw) == "":
            # Only USD is already denominated in USD. A blank rate for any
            # other currency means conversion data is missing, not rate 1.
            rate = None if currency == "USD" else 0.0
        else:
            rate = _angka(raw, path, number, "rate")
            if rate <= 0:
                sys.exit(f"STOP: FX rate must be positive in '{path.name}', row {number}: {rate!r}")
        key = (date, currency)
        if key in result:
            sys.exit(f"STOP: duplicate FX date/currency in '{path.name}', row {number}: "
                     f"{date} {currency}")
        result[key] = rate
    return result


def _angka(v, path: Path, nomor: int, kolom: str):
    """Angka sel MT5 lewat angka.parse_number (DOT_DECIMAL: '1.5' = 1.5,
    '1,234.50' = 1234.5, '1.234,50' = 1234.5, '3.5E+09', '(12.30)' = -12.3).
    Semua yang dulu dibaca float() hasilnya sama."""
    teks = _teks(v)
    angka = parse_number(teks, ambiguous=DOT_DECIMAL, default=None) if teks else None
    if angka is None:
        sys.exit(f"STOP: invalid {kolom} value in '{path.name}', row {nomor}: {teks!r} "
                 f"({version_label()})")
    return angka


def desk_dari_group(group: str) -> str:
    g = (group or "").strip()
    if g.lower().startswith("real\\"):
        g = g[len("real\\"):]
    return g


def tanggal_dari_waktu(waktu, path=None, nomor=None, kolom="Time"):
    """Terima string MT5 ('2026.07.31 01:10:35.454') ATAU objek datetime/date
    (kalau dibaca dari .xlsx yang selnya sudah bertipe tanggal). -> date.
    Nilai kosong, format asing, dan tanggal mustahil ditolak."""
    if isinstance(waktu, datetime.datetime):
        return waktu.date()
    if isinstance(waktu, datetime.date):
        return waktu
    teks = _teks(waktu)
    for fmt in ("%Y.%m.%d %H:%M:%S.%f", "%Y.%m.%d %H:%M:%S"):
        try:
            return datetime.datetime.strptime(teks, fmt).date()
        except ValueError:
            pass
    lokasi = f" in '{path.name}', row {nomor}" if path is not None else ""
    sys.exit(f"STOP: invalid {kolom} value{lokasi}: {teks!r}")


def _kunci_tanggal(v):
    """Supaya sorted() tidak pernah meledak kalau ada tanggal yang gagal diparse
    (date dan str tidak bisa dibandingkan langsung)."""
    return v if isinstance(v, datetime.date) else datetime.date.min


class _DiskDeals:
    """Deal IDs already kept, stored on disk so multi-GB uploads stay bounded."""

    def __init__(self, path):
        self.db = sqlite3.connect(path)
        # journal_mode=OFF and temp_store=MEMORY: no journal and no temp file
        # beside the index. cache_size stays small so the index lives on disk.
        self.db.executescript("""
            PRAGMA journal_mode=OFF;
            PRAGMA synchronous=OFF;
            PRAGMA temp_store=MEMORY;
            PRAGMA cache_size=-2048;
            CREATE TABLE IF NOT EXISTS deals (deal TEXT PRIMARY KEY) WITHOUT ROWID;
        """)
        self._pending = 0

    def add_deal(self, deal):
        """True when this non-empty Deal ID is seen for the first time."""
        if not deal:
            return True
        inserted = self.db.execute(
            "INSERT OR IGNORE INTO deals(deal) VALUES(?)", (deal,)).rowcount == 1
        self._pending += 1
        if self._pending >= _DEAL_COMMIT_EVERY:
            self.commit()
        return inserted

    def commit(self):
        self.db.commit()
        self._pending = 0

    def close(self):
        self.db.close()


def _kunci_akun(v) -> str:
    """Login / account sebagai teks, tanpa '.0' dari sel Excel."""
    teks = _teks(v).strip()
    if re.fullmatch(r"\d+\.0+", teks):
        return teks.split(".", 1)[0]
    return teks


def _encoding_mt4_penuh(path: Path) -> str:
    """UTF-8 kalau seluruh file valid, kalau tidak cp1252.

    Header Juli 2026 lolos UTF-8; byte 0xD0 baru muncul di kolom Comment.
    Pemindaian ini hanya dipakai setelah file sudah dikenali sebagai MT4,
    jadi export MT5 multi-GB tidak ikut terpindai.
    """
    dasar = _deteksi_encoding(path)
    if dasar != "utf-8":
        return dasar
    dekoder = codecs.getincrementaldecoder("utf-8")()
    with open(path, "rb") as f:
        while True:
            potong = f.read(1 << 20)
            if not potong:
                try:
                    dekoder.decode(b"", final=True)
                except UnicodeDecodeError:
                    return "cp1252"
                return "utf-8"
            try:
                dekoder.decode(potong, final=False)
            except UnicodeDecodeError:
                return "cp1252"


_PEMISAH_MT4 = (";", "\t", ",")


def _buang_padding_mt4(row, pemisah):
    """Buang delimiter LAIN yang menempel di ujung sel terakhir.

    Raw Report ';' yang dibuka Excel dengan locale ',' dipecah hanya pada koma
    (Comment "CRM-S-1333365,261003,Swap"), lalu setiap baris diberi koma sisa
    sampai selebar baris terlebar dan disimpan dengan ','. Hasilnya baris ';'
    asli + ",,,,," di ujung: sel terakhir menjadi ",,,,," (bukan kosong) atau
    "-1899.71,,,,", dan header menjadi "...;Comment,,,,,". Sel yang hanya berisi
    delimiter lain sama dengan sel kosong, jadi aman dibuang. Isi lain tidak
    disentuh: sel tambahan yang berisi data tetap STOP.
    """
    if not row:
        return row
    akhir = row[-1]
    if not isinstance(akhir, str):
        return row
    buang = "".join(c for c in _PEMISAH_MT4 if c != pemisah) + " \r\n"
    bersih = akhir.rstrip(buang)
    if bersih == akhir:
        return row
    return list(row[:-1]) + [bersih]


def _baca_mt4(reader, pemisah):
    for row in reader:
        yield _buang_padding_mt4(row, pemisah)


def _parse_header_mt4(baris: str):
    """(pemisah, header) kalau baris ini header MT4, kalau tidak None."""
    calon = []
    for pemisah in _PEMISAH_MT4:
        if baris.count(pemisah) == 0:
            continue
        sel = _buang_padding_mt4(next(csv.reader([baris], delimiter=pemisah)), pemisah)
        header = [_teks(h) for h in sel]
        if all(k in header for k in _MT4_WAJIB):
            calon.append((baris.count(pemisah), pemisah, header))
    if not calon:
        return None
    calon.sort(reverse=True)
    _, pemisah, header = calon[0]
    return pemisah, header


def _cocok_judul_mt4(teks):
    """re.Match untuk judul `Raw Report for ...`, kalau tidak None.

    Menerima judul polos, judul yang diberi delimiter sisa oleh Excel
    (`Raw Report ...,,,,` atau `;;;;` atau tab), dan judul yang ada di sel pertama
    baris berdelimiter (termasuk yang dikutip Excel). Sel lain harus kosong.
    """
    if teks is None:
        return None
    teks = _teks(teks).strip("\ufeff").strip()
    if not teks:
        return None
    cocok = _MT4_JUDUL.match(teks)
    if cocok:
        return cocok
    cocok = _MT4_JUDUL.match(_MT4_PADDING.sub("", teks))
    if cocok:
        return cocok
    for pemisah in (",", ";", "\t"):
        if pemisah not in teks:
            continue
        try:
            sel = next(csv.reader([teks], delimiter=pemisah))
        except (csv.Error, StopIteration):
            continue
        if sel and all(_sel_kosong(c) for c in sel[1:]):
            cocok = _MT4_JUDUL.match(_teks(sel[0]))
            if cocok:
                return cocok
    return None


def _baris_hanya_pemisah(baris: str) -> bool:
    """Baris kosong yang oleh Excel diisi delimiter saja (`,,,,` / `;;;;`)."""
    return not _MT4_PADDING.sub("", baris.strip("\ufeff"))


def _rapikan_header_mt4(header, contoh=None):
    """(header, indeks mata uang) setelah membuang kolom kosong di ujung header.

    Layout Juli: `...;Comment;;` lalu mata uang tanpa judul di kolom ke-2 setelah
    kolom terakhir yang berjudul. Excel yang menyimpan ulang file menambah kolom
    kosong di ujung semua baris, jadi jumlah sel kosong di ujung header bukan
    bukti adanya kolom mata uang. Dengan dua sel kosong atau lebih, kolom itu
    dipakai hanya kalau baris contoh (`contoh`) memang berisi USD/USC di sana.
    Tanpa contoh, perilaku lama dipertahankan (tepat dua sel kosong = mata uang).
    """
    header = [_teks(h) for h in header]
    if not header:
        return header, None
    for i, h in enumerate(header):
        if h.strip().lower() == "currency":
            return header[:max(i + 1, _terakhir_isi(header) + 1)], i
    terakhir = _terakhir_isi(header)
    kosong = len(header) - 1 - terakhir
    if kosong < 2:
        return header[:terakhir + 1], None
    kolom = terakhir + 2
    if contoh is None:
        if kosong == 2:
            return header, kolom
        return header[:terakhir + 1], None
    for row in contoh:
        if kolom < len(row) and _teks(row[kolom]).upper() in _MT4_MATA_UANG:
            return header[:kolom + 1], kolom
    return header[:terakhir + 1], None


def _indeks_mata_uang_mt4(header):
    """Indeks kolom mata uang dari header saja (lihat _rapikan_header_mt4)."""
    return _rapikan_header_mt4(header)[1]


_KOLOM_PETA = ("account", "account_type")
# Optional third column in the newer export (account, GROUP, account_type).
_KOLOM_GROUP = ("group", "mt4 group", "mt4_group")
# MT4 group names put the deposit currency in the name: real\Plus-10-cents,
# Plus-10-centsFM, real\Pro-06-cents. "cent"/"cents"/"USC" must start a word, so
# names like "Percent" do not count; text after it (FM, -SL5) is allowed.
_GROUP_CENT = re.compile(r"(?<![a-z])(?:cents?|usc)", re.I)
ATURAN_CENT = ("USC (÷100) when account_type is CentAccount OR account_type / GROUP "
               "contains 'cent'/'cents'/'USC' as a word (e.g. real\\Plus-10-cents, "
               "Plus-10-cents, Plus-10-centsFM). Every other login, and a login missing "
               "from the file, is USD.")


def _header_peta_dari_sel(cells):
    nama = [_teks(c).strip().lower() for c in cells]
    if all(k in nama for k in _KOLOM_PETA):
        idx = {k: nama.index(k) for k in _KOLOM_PETA}
        for g in _KOLOM_GROUP:
            if g in nama:
                idx["group"] = nama.index(g)
                break
        return idx
    return None


def _group_cent(group) -> bool:
    """real\\Plus-10-cents, Plus-10-centsFM, USC-STD -> True; Plus-10, Percent -> False."""
    return bool(_GROUP_CENT.search(_teks(group)))


def _adalah_peta_akun(path: Path) -> bool:
    """True kalau file ini peta account / account_type, bukan Deals History."""
    try:
        suffix = path.suffix.lower()
        if suffix in (".xlsx", ".xlsm"):
            wb = load_workbook(path, read_only=True, data_only=True)
            try:
                ws = wb.worksheets[0] if wb.worksheets else None
                if ws is None:
                    return False
                pertama = next(ws.iter_rows(max_row=1, values_only=True), None)
                return bool(pertama and _header_peta_dari_sel(pertama))
            finally:
                wb.close()
        _ingat_berkas(path)
        with _buka_teks(path, _encoding_mt4_penuh(path)) as f:
            baris = f.readline()
        if not baris.strip():
            return False
        parsed = None
        for pemisah in (";", "\t", ","):
            if baris.count(pemisah) == 0:
                continue
            sel = next(csv.reader([baris], delimiter=pemisah))
            if _header_peta_dari_sel(sel):
                parsed = True
                break
        return bool(parsed)
    except Exception:
        return False


def _adalah_cent(tipe) -> bool:
    """CentAccount (any spacing) OR a cent-style label like Plus-10-cents -> True.

    Newer MT4_Cent_Account exports sometimes put the group name in account_type
    (or omit GROUP). Treat those the same as a cent GROUP so USC ÷100 still runs.
    """
    teks = _teks(tipe)
    if re.sub(r"[\s_\-]+", "", teks).lower() == "centaccount":
        return True
    return _group_cent(teks)


def baca_peta_akun(path: Path) -> dict:
    """account -> 'USD' atau 'USC'. Lihat baca_peta_akun_detail."""
    return baca_peta_akun_detail(path)[0]


def _info_peta_kosong(group: bool) -> dict:
    return {"group_column": group, "rows": 0, "type_cent": 0, "group_cent": 0, "both": 0,
            "group_only": 0, "type_only": 0, "blank_type": 0, "blank_group": 0,
            "repeated": 0, "group_only_logins": [], "type_only_logins": [],
            "group_only_by": Counter(), "type_only_by": Counter(), "types": Counter()}


def baca_peta_akun_detail(path: Path):
    """(account -> 'USD'/'USC', info). USC = account_type CentAccount, ATAU nama
    GROUP mengandung cent/cents/USC (kolom GROUP opsional; layout lama
    account,account_type tetap jalan). Lainnya USD.

    info menghitung tipe vs group: both, group_only (tipe bukan CentAccount tapi
    group cent -> USC karena group), type_only, kosong, baris berulang.
    Mata uang berbeda untuk akun yang sama menghentikan run.
    """
    _ingat_berkas(path)
    suffix = path.suffix.lower()
    if suffix in (".xlsx", ".xlsm"):
        wb = load_workbook(path, read_only=True, data_only=True)
        try:
            ws = wb.worksheets[0]
            it = ws.iter_rows(values_only=True)
            header = next(it, None)
            if not header:
                sys.exit(f"STOP: '{path.name}' has no MT4 account-type header.")
            idx = _header_peta_dari_sel(header)
            if not idx:
                sys.exit(f"STOP: '{path.name}' needs columns account and account_type.")
            baris_sumber = ((n, row) for n, row in enumerate(it, start=2))
        except SystemExit:
            wb.close()
            raise
        # workbook stays open until the rows are consumed
        def tutup():
            wb.close()
    else:
        enc = _encoding_mt4_penuh(path)
        _ingat_berkas(path)
        f = _buka_teks(path, enc)
        try:
            sample = f.readline()
            pemisah = ","
            for calon in (";", "\t", ","):
                if sample.count(calon) == 0:
                    continue
                sel = next(csv.reader([sample], delimiter=calon))
                if _header_peta_dari_sel(sel):
                    pemisah = calon
                    header = sel
                    break
            else:
                f.close()
                sys.exit(f"STOP: '{path.name}' needs columns account and account_type.")
            idx = _header_peta_dari_sel(header)
            reader = csv.reader(f, delimiter=pemisah)

            def baris_sumber():
                for n, row in enumerate(reader, start=2):
                    yield n, row

            baris_sumber = baris_sumber()
        except SystemExit:
            f.close()
            raise

        def tutup():
            f.close()
    hasil = {}
    ig = idx.get("group")
    info = _info_peta_kosong(ig is not None)
    try:
        for nomor, row in baris_sumber:
            _ingat_baris(nomor)
            if row is None or idx["account"] >= len(row):
                continue
            for kunci, i in idx.items():
                if i < len(row) and _ada_pengganti(row[i]):
                    sys.exit(
                        f"STOP: unreadable characters in {kunci} in '{path.name}', "
                        f"row {nomor}: {_teks(row[i])!r}"
                    )
            akun = _kunci_akun(row[idx["account"]])
            if not akun:
                continue
            tipe = _teks(row[idx["account_type"]] if idx["account_type"] < len(row) else "").strip()
            group = _teks(row[ig] if ig is not None and ig < len(row) else "").strip()
            t_cent = _adalah_cent(tipe)
            g_cent = _group_cent(group)
            mata = "USC" if (t_cent or g_cent) else "USD"
            lama = hasil.get(akun)
            if lama is not None:
                if lama != mata:
                    sys.exit(f"STOP: account {akun} has conflicting account types in '{path.name}', "
                             f"row {nomor}.")
                info["repeated"] += 1
                continue
            hasil[akun] = mata
            info["rows"] += 1
            info["types"][tipe or "(blank)"] += 1
            info["blank_type"] += not tipe
            info["blank_group"] += ig is not None and not group
            info["type_cent"] += t_cent
            info["group_cent"] += g_cent
            info["both"] += t_cent and g_cent
            if g_cent and not t_cent:
                info["group_only"] += 1
                info["group_only_logins"].append(akun)
                info["group_only_by"][(group, tipe or "(blank)")] += 1
            if t_cent and ig is not None and not g_cent:
                info["type_only"] += 1
                info["type_only_logins"].append(akun)
                info["type_only_by"][(group or "(blank)", tipe)] += 1
    finally:
        tutup()
    return hasil, info


def _teks_kelompok(counter, batas=12) -> str:
    items = sorted(counter.items(), key=lambda kv: (-kv[1], kv[0]))
    if not items:
        return "(none)"
    text = "; ".join(f"{g} / {t}: {n}" for (g, t), n in items[:batas])
    if len(items) > batas:
        text += f"; and {len(items) - batas} more groups"
    return text


def _selesaikan_mata_uang_mt4(login, kolom, akun):
    """(mata uang, sumber, beda). Sumber: mapping atau unknown.

    Sumber mata uang hanya peta account type. Login yang tidak ada di peta = USD.
    Kolom mata uang di file (kalau ada) hanya cek silang: beda diisi kalau
    kolom berisi USD/USC yang tidak sama dengan hasil peta.
    """
    mapped = (akun or {}).get(_kunci_akun(login))
    col = _teks(kolom).strip().upper()
    col_ok = col in _MT4_MATA_UANG
    mata, sumber = (mapped, "mapping") if mapped else ("USD", "unknown")
    beda = (_kunci_akun(login), mata, col) if col_ok and col != mata else None
    return mata, sumber, beda


def _daftar_login(logins) -> str:
    items = sorted(logins, key=lambda s: (not s.isdigit(), int(s) if s.isdigit() else 0, s))
    if not items:
        return "(none)"
    shown = items[:40]
    text = ", ".join(shown)
    if len(items) > len(shown):
        text += f", and {len(items) - len(shown)} more"
    return text


def _teks_beda_mt4(items) -> str:
    unik = []
    lihat = set()
    for login, mapped, col in items:
        kunci = (str(login), mapped, col)
        if kunci in lihat:
            continue
        lihat.add(kunci)
        unik.append(f"login {login} mapping {mapped} column {col}")
    if not unik:
        return "(none)"
    shown = unik[:30]
    text = "; ".join(shown)
    if len(unik) > len(shown):
        text += f"; and {len(unik) - len(shown)} more"
    return text


def _baris_awal_csv(path: Path, enc: str):
    lines = []
    _ingat_berkas(path)
    with _buka_teks(path, enc) as f:
        for line in f:
            if line.strip() and not _baris_hanya_pemisah(line):
                lines.append(line.strip("\ufeff\r\n"))
            if len(lines) == 2:
                break
    return lines


def _dua_baris_awal(path: Path):
    """Dua baris non-kosong pertama. ('csv', [baris, baris]) atau ('xlsx', [tuple, tuple]).

    Deteksi hanya butuh judul/header, yang ASCII. Baris data kedua pada layout
    header-first boleh berisi byte cp1252 (komentar), jadi UTF-8 yang gagal
    diulang sebagai cp1252. File utuh baru dipindai setelah dikenali sebagai MT4.
    """
    suffix = path.suffix.lower()
    if suffix in (".xlsx", ".xlsm"):
        wb = None
        try:
            wb = load_workbook(path, read_only=True, data_only=True)
            ws = wb.worksheets[0] if wb.worksheets else None
            rows = []
            if ws is not None:
                for row in ws.iter_rows(max_row=2, values_only=True):
                    rows.append(tuple(_teks(v) for v in row))
            while len(rows) < 2:
                rows.append(())
            return "xlsx", rows
        except Exception:
            return "csv", []
        finally:
            if wb is not None:
                wb.close()
    enc = _deteksi_encoding(path)
    try:
        lines = _baris_awal_csv(path, enc)
    except UnicodeDecodeError:
        if enc not in ("utf-8", "utf-8-sig"):
            raise
        lines = _baris_awal_csv(path, "cp1252")
    return "csv", lines


def _contoh_baris_mt4(path: Path, kind, pemisah, skip, batas=1000):
    """Sampai `batas` baris data pertama (setelah judul/header) untuk cek kolom mata uang."""
    hasil = []
    if kind == "xlsx":
        wb = load_workbook(path, read_only=True, data_only=True)
        try:
            it = _lewati_awal_mt4(wb.worksheets[0].iter_rows(values_only=True), skip)
            for _, row in it:
                if not _baris_kosong(row):
                    hasil.append(list(row))
                if len(hasil) >= batas:
                    break
        finally:
            wb.close()
        return hasil
    with _buka_teks(path, _deteksi_encoding(path)) as f:
        it = _lewati_awal_mt4(_baca_mt4(csv.reader(f, delimiter=pemisah), pemisah), skip)
        for _, row in it:
            if not _baris_kosong(row):
                hasil.append(row)
            if len(hasil) >= batas:
                break
    return hasil


def _lewati_awal_mt4(reader, skip):
    """Lewati `skip` baris tidak kosong (judul, header). -> iterator (nomor, row).

    Baris kosong atau berisi delimiter saja (`,,,,` dari Excel) sebelum header
    tidak dihitung, sama seperti deteksi di _baris_awal_csv.
    """
    nomor = 0
    dilewati = 0
    it = iter(reader)
    while dilewati < skip:
        row = next(it, None)
        if row is None:
            return
        nomor += 1
        if not _baris_kosong(row):
            dilewati += 1
    for row in it:
        nomor += 1
        yield nomor, row


def _bungkus_info_mt4(kind, header, pemisah, skip, mulai, akhir, path=None):
    contoh = None
    mentah = [_teks(h) for h in header]
    if path is not None and len(mentah) - 1 - _terakhir_isi(mentah) >= 2 and not any(
            h.strip().lower() == "currency" for h in mentah):
        contoh = _contoh_baris_mt4(path, kind, pemisah, skip)
    header, kolom_uang = _rapikan_header_mt4(mentah, contoh)
    return {"awal": mulai, "akhir": akhir, "pemisah": pemisah, "header": header,
            "kind": kind, "skip": skip, "currency_index": kolom_uang}


def _info_mt4(path: Path):
    """None kalau bukan export MT4. sys.exit kalau judulnya cocok tapi headernya rusak.

    Dua bentuk: baris judul `Raw Report for ...` lalu header, atau header di baris
    pertama (koma, titik koma, atau tab).
    """
    kind, awal = _dua_baris_awal(path)
    if not awal or not awal[0]:
        return None
    if kind == "xlsx":
        header = [_teks(c) for c in awal[0]]
        if all(k in header for k in _MT4_WAJIB):
            return _bungkus_info_mt4("xlsx", header, None, 1, None, None, path)
        isi = [c for c in header if c]
        judul = isi[0] if isi else ""
        cocok = _cocok_judul_mt4(judul)
        if not cocok:
            return None
        header = [_teks(c) for c in awal[1]]
        hilang = [k for k in _MT4_WAJIB if k not in header]
        if hilang:
            sys.exit(f"STOP: '{path.name}' looks like an MT4 Raw Report but is missing "
                     f"columns: {hilang}")
        mulai = datetime.datetime.strptime(cocok.group(1), "%Y.%m.%d").date()
        akhir = datetime.datetime.strptime(cocok.group(2), "%Y.%m.%d").date()
        if akhir < mulai:
            sys.exit(f"STOP: MT4 Raw Report period is backwards in '{path.name}': "
                     f"{mulai} to {akhir}")
        return _bungkus_info_mt4("xlsx", header, None, 2, mulai, akhir, path)

    parsed = _parse_header_mt4(awal[0])
    if parsed:
        pemisah, header = parsed
        return _bungkus_info_mt4("csv", header, pemisah, 1, None, None, path)
    cocok = _cocok_judul_mt4(awal[0])
    if not cocok:
        return None
    if len(awal) < 2 or not _parse_header_mt4(awal[1]):
        sys.exit(f"STOP: '{path.name}' looks like an MT4 Raw Report but is missing "
                 f"columns: {[k for k in _MT4_WAJIB]}")
    pemisah, header = _parse_header_mt4(awal[1])
    mulai = datetime.datetime.strptime(cocok.group(1), "%Y.%m.%d").date()
    akhir = datetime.datetime.strptime(cocok.group(2), "%Y.%m.%d").date()
    if akhir < mulai:
        sys.exit(f"STOP: MT4 Raw Report period is backwards in '{path.name}': "
                 f"{mulai} to {akhir}")
    return _bungkus_info_mt4("csv", header, pemisah, 2, mulai, akhir, path)


def _macam_mt4(tipe: str, comment: str) -> str:
    """trade / balance / cancelled / other.

    Balance dan credit (CRM swap, deposit, withdrawal, transfer) ikut aturan
    MT5: Entry selain in/out tidak masuk sheet transaksi. KVB mengkonfirmasi
    aturan ini tetap dipakai.
    """
    t = tipe.strip().lower()
    if t in ("balance", "credit"):
        return "balance"
    if t in ("buy", "sell"):
        return "trade"
    if "limit" in t or "stop" in t or comment.strip().lower() == "cancelled":
        return "cancelled"
    return "other"


def _angka_longgar(v) -> float:
    """Angka pada baris yang dibuang (balance/footer). Kosong atau rusak = 0."""
    teks = _teks(v)
    if not teks:
        return 0.0
    return parse_number(teks, ambiguous=DOT_DECIMAL, default=0.0) or 0.0


def _iter_mt4(path: Path, info: dict):
    """(nomor_baris, row) untuk isi file, tanpa judul dan header."""
    info.setdefault("repaired", 0)
    info.setdefault("repaired_logins", set())
    skip = info.get("skip", 2)
    header = info["header"]
    idx = {name: i for i, name in enumerate(header)}
    lebar = len(header)
    if info["kind"] == "xlsx":
        wb = load_workbook(path, read_only=True, data_only=True)
        try:
            it = _lewati_awal_mt4(wb.worksheets[0].iter_rows(values_only=True), skip)

            def sumber():
                for nomor, row in it:
                    if any(v is not None and _teks(v) != "" for v in row):
                        yield nomor, list(row)

            yield from _alirkan_xlsx(sumber(), lebar, path, idx, info)
        finally:
            wb.close()
        return
    enc = _encoding_mt4_penuh(path)
    _ingat_berkas(path)
    with _buka_teks(path, enc) as f:
        reader = _baca_mt4(csv.reader(f, delimiter=info["pemisah"]), info["pemisah"])
        nomor = 0
        dilewati = 0
        while dilewati < skip:
            row = next(reader, None)
            if row is None:
                return
            nomor += 1
            if not _baris_kosong(row):
                dilewati += 1
        yield from _alirkan_csv(reader, lebar, path, idx, info, nomor)


def _normalisasi_mt4(path: Path, info: dict, deals, pakai_baris, akun=None):
    """Satu export MT4 -> baris out saja, pada Close Time.

    Mata uang tiap baris hanya dari peta account type (CentAccount atau
    GROUP cent = USC, lainnya USD; login tak dikenal = USD). Kolom mata uang hanya cek silang. USC dibagi 100 pada Commission, Fee, Swap, dan Profit sebelum
    diagregasi. Volume tidak dibagi. Agent hanya untuk Verifikasi.
    """
    header = info["header"]
    idx = {name: i for i, name in enumerate(header)}
    kolom_uang = info.get("currency_index")
    total = n_out = n_bal = n_can = n_foot = n_lain = n_dup = 0
    profit_balance = agent_total = 0.0
    raw = {"Profit": 0.0, "Commission": 0.0, "Fee": 0.0, "Swap": 0.0}
    sumber_baris = {"mapping": 0, "unknown": 0}
    sumber_login = {"mapping": set(), "unknown": set()}
    currency = "USD"
    beda = []
    dipakai_peta = False

    def sel(row, nama):
        i = idx.get(nama)
        if i is None or i >= len(row):
            return ""
        return row[i]

    def catat(login, row):
        nonlocal dipakai_peta
        mentah = row[kolom_uang] if kolom_uang is not None and kolom_uang < len(row) else ""
        mata, sumber, salah = _selesaikan_mata_uang_mt4(login, mentah, akun)
        sumber_baris[sumber] += 1
        sumber_login[sumber].add(_kunci_akun(login))
        if salah:
            beda.append(salah)
        if sumber == "mapping":
            dipakai_peta = True
        return mata

    for nomor, row in _iter_mt4(path, info):
        total += 1
        if len(row) < len(header):
            row = list(row) + [""] * (len(header) - len(row))
        _periksa_pengganti(path, nomor, row, idx, info)
        if kolom_uang is not None and kolom_uang < len(row) and _ada_pengganti(row[kolom_uang]):
            sys.exit(
                f"STOP: unreadable characters in Currency in '{path.name}', "
                f"row {nomor}: {_teks(row[kolom_uang])!r}"
            )
        _tolak_notasi(path, nomor, ("Deal", sel(row, "Deal")), ("Login", sel(row, "Login")))
        deal_id = _teks(sel(row, "Deal"))
        login = _teks(sel(row, "Login"))
        if not deal_id and not login:
            n_foot += 1
            continue
        mata = catat(login, row) if login else currency
        tipe = _teks(sel(row, "Type"))
        comment = _teks(sel(row, "Comment"))
        macam = _macam_mt4(tipe, comment)
        if macam == "balance":
            n_bal += 1
            profit_balance += _angka_longgar(sel(row, "Profit"))
            continue
        if macam == "cancelled":
            n_can += 1
            continue
        if macam != "trade":
            n_lain += 1
            continue
        if deal_id and not deals.add_deal(deal_id):
            n_dup += 1
            continue
        if not login:
            sys.exit(f"STOP: blank Login in '{path.name}', row {nomor}")
        tutup = tanggal_dari_waktu(sel(row, "Close Time"), path, nomor, "Close Time")
        volume = _angka(sel(row, "Volume"), path, nomor, "Volume")
        commission = _angka(sel(row, "Commission"), path, nomor, "Commission")
        fee = _angka(sel(row, "Taxes"), path, nomor, "Taxes")
        swap = _angka(sel(row, "Swap"), path, nomor, "Swap")
        profit = _angka(sel(row, "Profit"), path, nomor, "Profit")
        agent = _angka(sel(row, "Agent"), path, nomor, "Agent")
        raw["Profit"] += profit
        raw["Commission"] += commission
        raw["Fee"] += fee
        raw["Swap"] += swap
        baris = {
            "Entry": "out",
            "Login": login,
            "Date": tutup,
            "Type": tipe.strip().lower(),
            "Symbol": _teks(sel(row, "Symbol")).upper(),
            "Volume": volume,
            "Commission": commission,
            "Fee": fee,
            "Swap": swap,
            "Profit": profit,
            "Currency": mata,
        }
        if mata == "USC":
            for kolom in ("Commission", "Fee", "Swap", "Profit"):
                baris[kolom] = baris[kolom] / 100.0
            baris["_mt4_usc"] = True
        n_out += 1
        agent_total += agent
        pakai_baris(baris, "mt4")
    deals.commit()
    return {"nama": path.name, "platform": "mt4", "total": total,
            "out": n_out, "balance": n_bal, "cancelled": n_can,
            "footer": n_foot, "lain": n_lain, "duplikat": n_dup,
            "balance_profit": profit_balance, "agent": agent_total,
            "currency": currency, "currency_column": kolom_uang is not None,
            "used_mapping": dipakai_peta, "sources": sumber_baris,
            "source_logins": sumber_login, "disagree": beda, "raw": raw,
            "sheets": {}, "sheets_dilewati": [],
            "repaired": info.get("repaired", 0),
            "repaired_logins": info.get("repaired_logins") or set(),
            "unreadable": info.get("unreadable", 0),
            "unreadable_logins": info.get("unreadable_logins") or set()}


def _normalisasi_satu_file(path: Path, deals, pakai_baris):
    """Baca satu file; tiap baris Entry 'out' atau 'in' dikirim ke pakai_baris
    (dengan b['Entry'] = 'out'/'in'). Baris dengan Entry lain/kosong dibuang.
    Deal ID yang sudah pernah muncul (file manapun, jenis baris manapun) dibuang.
    Login kosong ditolak: itu kunci grouping, dan akun tak dikenal akan
    tertumpuk jadi satu baris kalau dibiarkan."""
    idx, rows, info = baca_file(path)
    total = n_out = n_in = lain = dup_out = dup_in = 0
    for nomor, row in rows:
        total += 1
        _ingat_baris(nomor)
        if len(row) != len(idx):
            sys.exit(f"STOP: invalid column count in '{path.name}', row {nomor}: "
                     f"expected {len(idx)} columns, found {len(row)} columns")
        _periksa_pengganti(path, nomor, row, idx, info)
        _tolak_notasi(path, nomor, ("Deal", row[idx["Deal"]]), ("Login", row[idx["Login"]]))
        entry = _teks(row[idx["Entry"]]).lower()
        if entry not in ENTRY_DIPAKAI:
            lain += 1
            continue
        if entry == "in":
            n_in += 1
        else:
            n_out += 1
        deal_id = _teks(row[idx["Deal"]])
        if deal_id and not deals.add_deal(deal_id):
            if entry == "in":
                dup_in += 1
            else:
                dup_out += 1
            continue
        login = _teks(row[idx["Login"]])
        tanggal = tanggal_dari_waktu(row[idx["Time"]], path, nomor)
        # Volume before the money columns, matching the source-file order, so a
        # bad Volume is reported before a bad Fee on the same row.
        volume = _angka(row[idx["Volume"]], path, nomor, "Volume")
        commission = _angka(row[idx["Commission"]], path, nomor, "Commission")
        fee = _angka(row[idx["Fee"]], path, nomor, "Fee")
        swap = _angka(row[idx["Swap"]], path, nomor, "Swap")
        profit = _angka(row[idx["Profit"]], path, nomor, "Profit")
        if not login and entry == "in" and any((commission, fee, swap)):
            sys.exit(f"STOP: blank Login on Entry = 'in' with financial charges "
                     f"in '{path.name}', row {nomor}")
        if not login:
            sys.exit(f"STOP: blank Login in '{path.name}', row {nomor}")
        pakai_baris({
            "Entry": entry,
            "Login": login,
            "Date": tanggal,
            "Type": _teks(row[idx["Type"]]),
            "Symbol": _teks(row[idx["Symbol"]]),
            "Volume": volume,
            "Commission": commission,
            "Fee": fee,
            "Swap": swap,
            "Profit": profit,
            "Currency": _teks(row[idx["Currency"]]),
        })
    deals.commit()
    return {"nama": path.name, "total": total, "out": n_out, "in": n_in,
            "lain": lain, "dup_out": dup_out, "dup_in": dup_in,
            "duplikat": dup_out + dup_in, "sheets": info["dibaca"],
            "sheets_dilewati": info["dilewati"],
            "repaired": info.get("repaired", 0),
            "repaired_logins": info.get("repaired_logins") or set(),
            "unreadable": info.get("unreadable", 0),
            "unreadable_logins": info.get("unreadable_logins") or set()}


def _tambah_agregat(kelompok, b, level, pakai_fx=False):
    """Tambahkan satu baris ke agregat harian atau bulanan.

    Platform ikut kunci hanya kalau barisnya membawanya (ada file MT4). Upload
    MT5 saja tetap Login+periode+Type+Symbol+Currency.
    """
    tgl = b["Date"]
    periode = tgl.replace(day=1) if level == "bulan" else tgl
    platform = b.get("Platform")
    kunci = (b["Login"], periode, b["Type"], b["Symbol"], b["Currency"])
    if platform:
        kunci = (platform,) + kunci
    if kunci not in kelompok:
        kelompok[kunci] = {"Login": b["Login"], "Periode": periode,
                           "Type": b["Type"], "Symbol": b["Symbol"],
                           "Deals": 0, "Volume": 0.0, "Commission": 0.0, "Fee": 0.0,
                           "Swap": 0.0, "Profit": 0.0, "Currency": b["Currency"],
                           "_kurs_kurang": 0, "_ada_usd_valid": False}
        if platform:
            kelompok[kunci]["Platform"] = platform
        if pakai_fx:
            kelompok[kunci].update({name: 0.0 for name in KOLOM_USD})
    d = kelompok[kunci]
    d["Deals"] += 1
    for kol in KOLOM_JUMLAH:
        d[kol] += b[kol]
    if pakai_fx:
        if b.get("_kurs_kurang"):
            d["_kurs_kurang"] += 1
        else:
            d["_ada_usd_valid"] = True
            for kol in KOLOM_USD:
                d[kol] += b[kol]


def _hasil_agregat(kelompok):

    def kunci_urut(d):
        try:
            login_num = int(d["Login"])
        except ValueError:
            login_num = 0
        platform_rank = {"MT5": 0, "MT4": 1}.get(d.get("Platform"), 0)
        return (platform_rank, login_num, _kunci_tanggal(d["Periode"]),
                d["Type"], d["Symbol"])

    hasil = list(kelompok.values())
    hasil.sort(key=kunci_urut)
    return hasil



# ------------------------------------------------------------------ ingest session
# Persistent across HTTP requests for interleaved upload→parse→delete.
# Peak disk while uploading parts is ~max(part) + growing index, not sum(parts).


_SESSION_STATE = "session.pkl"
_SESSION_DEALS = "deals.sqlite"
_SESSION_DEALS_MT4 = "deals-mt4.sqlite"


class IngestSession:
    """Parse Deal Segregator inputs one file at a time into a durable index."""

    def __init__(self, state_dir, allow_mt4=False):
        self.state_dir = Path(state_dir)
        self.state_dir.mkdir(parents=True, exist_ok=True)
        self.allow_mt4 = bool(allow_mt4)
        # v1.50: folder with the UID / KYC lookup files ("" = default folder),
        # None = do not add KYC Country / UID / Total Volume. Not saved in the state.
        self.kyc_lookup = None
        self.fx = {}
        self.fx_names = []
        self.akun = {}
        self.info_peta = None
        self.peta_name = None
        self.harian = {"out": {}, "in": {}}
        self.bulanan = {"out": {}, "in": {}}
        self.login_unik = set()
        self.login_mt4 = set()
        self.dipakai = {"out": 0, "in": 0}
        self.dipakai_mt4 = {"out": 0, "in": 0}
        self.jumlah = {"out": defaultdict(float), "in": defaultdict(float)}
        self.jumlah_mt4 = {"out": defaultdict(float), "in": defaultdict(float)}
        self.kurs_kurang = defaultdict(int)
        self.per_file = []
        self.input_names = []
        self.deleted_names = []
        self.gabung = False
        self._deals = None
        self._deals_mt4 = None

    # -- persistence --------------------------------------------------------
    def _open_deals(self):
        if self._deals is None:
            self._deals = _DiskDeals(self.state_dir / _SESSION_DEALS)
        return self._deals

    def _open_deals_mt4(self):
        if self._deals_mt4 is None:
            self._deals_mt4 = _DiskDeals(self.state_dir / _SESSION_DEALS_MT4)
        return self._deals_mt4

    def close(self):
        if self._deals is not None:
            self._deals.commit()
            self._deals.close()
            self._deals = None
        if self._deals_mt4 is not None:
            self._deals_mt4.commit()
            self._deals_mt4.close()
            self._deals_mt4 = None

    def save(self):
        self.close()
        payload = {
            "allow_mt4": self.allow_mt4,
            "fx": self.fx,
            "fx_names": self.fx_names,
            "akun": self.akun,
            "info_peta": self.info_peta,
            "peta_name": self.peta_name,
            "harian": self.harian,
            "bulanan": self.bulanan,
            "login_unik": self.login_unik,
            "login_mt4": self.login_mt4,
            "dipakai": self.dipakai,
            "dipakai_mt4": self.dipakai_mt4,
            "jumlah": {k: dict(v) for k, v in self.jumlah.items()},
            "jumlah_mt4": {k: dict(v) for k, v in self.jumlah_mt4.items()},
            "kurs_kurang": dict(self.kurs_kurang),
            "per_file": self.per_file,
            "input_names": self.input_names,
            "deleted_names": self.deleted_names,
            "gabung": self.gabung,
        }
        tmp = self.state_dir / (_SESSION_STATE + ".tmp")
        tmp.write_bytes(pickle.dumps(payload, protocol=4))
        tmp.replace(self.state_dir / _SESSION_STATE)

    @classmethod
    def load(cls, state_dir, allow_mt4=None):
        state_dir = Path(state_dir)
        pkl = state_dir / _SESSION_STATE
        if not pkl.is_file():
            sess = cls(state_dir, allow_mt4=bool(allow_mt4))
            return sess
        payload = pickle.loads(pkl.read_bytes())
        sess = cls(state_dir, allow_mt4=payload.get("allow_mt4", bool(allow_mt4)))
        if allow_mt4 is not None:
            sess.allow_mt4 = bool(allow_mt4)
        sess.fx = payload["fx"]
        sess.fx_names = payload["fx_names"]
        sess.akun = payload["akun"]
        sess.info_peta = payload["info_peta"]
        sess.peta_name = payload["peta_name"]
        sess.harian = payload["harian"]
        sess.bulanan = payload["bulanan"]
        sess.login_unik = payload["login_unik"]
        sess.login_mt4 = payload["login_mt4"]
        sess.dipakai = payload["dipakai"]
        sess.dipakai_mt4 = payload["dipakai_mt4"]
        sess.jumlah = {"out": defaultdict(float, payload["jumlah"]["out"]),
                       "in": defaultdict(float, payload["jumlah"]["in"])}
        sess.jumlah_mt4 = {"out": defaultdict(float, payload["jumlah_mt4"]["out"]),
                           "in": defaultdict(float, payload["jumlah_mt4"]["in"])}
        sess.kurs_kurang = defaultdict(int, payload["kurs_kurang"])
        sess.per_file = payload["per_file"]
        sess.input_names = payload["input_names"]
        sess.deleted_names = payload["deleted_names"]
        sess.gabung = payload["gabung"]
        return sess

    def _pakai_baris(self, b, platform="mt5"):
        pakai_fx = bool(self.fx)
        if self.gabung:
            b["Platform"] = "MT4" if platform == "mt4" else "MT5"
        if platform == "mt4":
            dipakai_t, jumlah_t, login_t = self.dipakai_mt4, self.jumlah_mt4, self.login_mt4
        else:
            dipakai_t, jumlah_t, login_t = self.dipakai, self.jumlah, self.login_unik
        e = b["Entry"]
        dipakai_t[e] += 1
        login_t.add(b["Login"])
        for kol in KOLOM_JUMLAH:
            jumlah_t[e][kol] += b[kol]
        if b.get("_mt4_usc"):
            # MT4 cent: money columns already ÷100 at ingest; USD cols copy them.
            # Client Equity FX is never applied to MT4 USC.
            if pakai_fx:
                b["_kurs_kurang"] = False
                for source, target in zip(("Commission", "Fee", "Swap", "Profit"), KOLOM_USD):
                    b[target] = b[source]
        elif pakai_fx:
            # USC (MT5 layout or any non-MT4-cent path): flat ÷100 into *(USD).
            # An FX rate of 1 for USC used to leave Profit (USD) == Profit.
            if _norm(b["Currency"]) == "USC":
                b["_kurs_kurang"] = False
                for source, target in zip(("Commission", "Fee", "Swap", "Profit"), KOLOM_USD):
                    b[target] = b[source] / 100.0
            else:
                key = (b["Date"], _norm(b["Currency"]))
                pembagi = pembagi_usd(self.fx, b["Date"], b["Currency"])
                if pembagi is None:
                    b["_kurs_kurang"] = True
                    self.kurs_kurang[key] += 1
                    for name in KOLOM_USD:
                        b[name] = None
                else:
                    b["_kurs_kurang"] = False
                    for source, target in zip(("Commission", "Fee", "Swap", "Profit"), KOLOM_USD):
                        b[target] = b[source] / pembagi
        _tambah_agregat(self.harian[e], b, "hari", pakai_fx)
        _tambah_agregat(self.bulanan[e], b, "bulan", pakai_fx)

    def _promote_gabung(self):
        """Flip to combined MT4+MT5 layout; backfill Platform on earlier MT5 rows.

        Interleaved uploads may parse MT5 before MT4. Aggregates built without
        Platform must be re-keyed so finalize can write KOLOM_HASIL_PLATFORM.
        """
        if self.gabung:
            return
        self.gabung = True
        for store in (self.harian, self.bulanan):
            for entry in ("out", "in"):
                lama = store[entry]
                if not lama:
                    continue
                baru = {}
                for kunci, d in lama.items():
                    if d.get("Platform"):
                        baru[kunci] = d
                        continue
                    d = dict(d)
                    d["Platform"] = "MT5"
                    if isinstance(kunci, tuple) and kunci and kunci[0] not in ("MT4", "MT5"):
                        kunci = ("MT5",) + kunci
                    elif not (isinstance(kunci, tuple) and kunci and kunci[0] in ("MT4", "MT5")):
                        kunci = ("MT5",) + (kunci if isinstance(kunci, tuple) else (kunci,))
                    baru[kunci] = d
                store[entry] = baru

    def ingest(self, path, hapus=True, original_name=None, part_total=None):
        """Parse one input into the session. Optionally delete it afterwards."""
        path = Path(path)
        name = original_name or path.name
        if name not in self.input_names:
            self.input_names.append(name)

        def _part_label():
            n = len(self.per_file) + 1
            if part_total:
                return f"part {n} of {part_total} ({name})"
            return f"part {n} ({name})"

        if _adalah_file_fx(path):
            if self.fx_names:
                sys.exit("STOP: upload only one Client Equity FX workbook per run.")
            self.fx.update(baca_fx(path))
            self.fx_names.append(name)
            rec = {"kind": "fx", "nama": name, "rates": len(self.fx)}
            if hapus:
                try:
                    path.unlink()
                    self.deleted_names.append(name)
                except OSError:
                    pass
            self.save()
            return rec

        if _adalah_peta_akun(path):
            if not self.allow_mt4:
                sys.exit("STOP: MT4 account types are only used on the KVB Deal Segregator (--allow-mt4).")
            if self.peta_name:
                sys.exit(f"STOP: upload only one MT4 account-type file. Found: {self.peta_name}, {name}.")
            self.akun, self.info_peta = baca_peta_akun_detail(path)
            self.peta_name = name
            rec = {"kind": "accounts", "nama": name, "accounts": len(self.akun)}
            if hapus:
                try:
                    path.unlink()
                    self.deleted_names.append(name)
                except OSError:
                    pass
            self.save()
            return rec

        info = _info_mt4(path)
        if info:
            if not self.allow_mt4:
                sys.exit(
                    "STOP: DPM Deal Segregator accepts MT5 Deals History only. "
                    f"MT4 Raw Report is not used on this page: {name}. "
                    "Upload MT4 on the KVB Deal Segregator."
                )
            if self.peta_name is None:
                sys.exit(
                    "STOP: the MT4 account-type file is required for MT4 Raw Report(s): "
                    f"{name}. Upload the account-type file first (columns account, "
                    "account_type, optional GROUP), then the MT4 file."
                )
            self._promote_gabung()
            try:
                rec = _normalisasi_mt4(path, info, self._open_deals_mt4(),
                                       self._pakai_baris, self.akun)
            except SystemExit as exc:
                pesan = str(exc)
                if pesan.startswith("STOP:") and "failed while reading part" not in pesan:
                    sys.exit(
                        f"STOP: failed while reading {_part_label()}:\n{pesan}"
                    )
                raise
            except Exception as exc:
                sys.exit(
                    f"STOP: failed while reading {_part_label()}: {exc}"
                )
        else:
            try:
                rec = _normalisasi_satu_file(path, self._open_deals(), self._pakai_baris)
            except SystemExit as exc:
                pesan = str(exc)
                if pesan.startswith("STOP:") and "failed while reading part" not in pesan:
                    sys.exit(
                        f"STOP: failed while reading {_part_label()}:\n{pesan}"
                    )
                raise
            except Exception as exc:
                sys.exit(
                    f"STOP: failed while reading {_part_label()}: {exc}"
                )
        # Sets in rec are fine for pickle.
        self.per_file.append(rec)
        if hapus:
            try:
                path.unlink()
                self.deleted_names.append(name)
            except OSError:
                pass
        self.save()
        return {"kind": "deals", "nama": name, "platform": rec.get("platform", "mt5"),
                "total": rec.get("total", 0)}

    def _apply_fx_late(self):
        """If FX arrived after some deals, fill USD on daily rows and rebuild monthly."""
        if not self.fx:
            return
        # Detect missing USD on any daily aggregate.
        need = False
        for e in ("out", "in"):
            for d in self.harian[e].values():
                if KOLOM_USD[0] not in d:
                    need = True
                    break
            if need:
                break
        if not need:
            return
        for e in ("out", "in"):
            for d in self.harian[e].values():
                if KOLOM_USD[0] in d:
                    continue
                for name in KOLOM_USD:
                    d[name] = 0.0
                d["_kurs_kurang"] = 0
                d["_ada_usd_valid"] = False
                # One Date per daily row (Periode is the date).
                tgl = d["Periode"]
                cur = d["Currency"]
                # Re-apply per "virtual row" using deal count — approximate; better
                # path is client uploads FX first. Use average: convert totals.
                # USC is always a flat ÷100 (cent), never the Client Equity FX rate.
                # MT4 cent rows already divided money columns at ingest: just copy.
                if _norm(cur) == "USC":
                    d["_ada_usd_valid"] = True
                    if d.get("Platform") == "MT4":
                        for source, target in zip(
                                ("Commission", "Fee", "Swap", "Profit"), KOLOM_USD):
                            d[target] = d[source]
                    else:
                        for source, target in zip(
                                ("Commission", "Fee", "Swap", "Profit"), KOLOM_USD):
                            d[target] = d[source] / 100.0
                else:
                    pembagi = pembagi_usd(self.fx, tgl, cur)
                    if pembagi is None:
                        d["_kurs_kurang"] = d["Deals"]
                        self.kurs_kurang[(tgl, _norm(cur))] += d["Deals"]
                        for name in KOLOM_USD:
                            d[name] = None
                    else:
                        d["_ada_usd_valid"] = True
                        for source, target in zip(
                                ("Commission", "Fee", "Swap", "Profit"), KOLOM_USD):
                            d[target] = d[source] / pembagi
        # Rebuild monthly from daily (with USD).
        self.bulanan = {"out": {}, "in": {}}
        for e in ("out", "in"):
            for d in self.harian[e].values():
                b = {
                    "Login": d["Login"], "Date": d["Periode"], "Type": d["Type"],
                    "Symbol": d["Symbol"], "Currency": d["Currency"],
                    "Volume": d["Volume"], "Commission": d["Commission"],
                    "Fee": d["Fee"], "Swap": d["Swap"], "Profit": d["Profit"],
                    "_kurs_kurang": bool(d.get("_kurs_kurang")),
                }
                if d.get("Platform"):
                    b["Platform"] = d["Platform"]
                for name in KOLOM_USD:
                    if name in d and d[name] is not None:
                        b[name] = d[name]
                # Expand to Deals rows for counting — use one synthetic add per deal
                # weight by repeating _tambah_agregat Deals times via loop of 1 with amounts/Deals
                # Simpler: add once with full amounts and Deals count manually.
                kunci_bulan = (
                    (b.get("Platform"),) if b.get("Platform") else ()) + (
                    b["Login"], b["Date"].replace(day=1), b["Type"], b["Symbol"], b["Currency"])
                # Use _tambah_agregat once then fix Deals count
                deals_n = d["Deals"]
                b_one = dict(b)
                # Scale: add as single row with full sums; set Deals after
                _tambah_agregat(self.bulanan[e], b_one, "bulan", True)
                # Find the key and set Deals
                periode = b["Date"].replace(day=1)
                platform = b.get("Platform")
                kunci = (b["Login"], periode, b["Type"], b["Symbol"], b["Currency"])
                if platform:
                    kunci = (platform,) + kunci
                self.bulanan[e][kunci]["Deals"] = (
                    self.bulanan[e][kunci]["Deals"] - 1 + deals_n)

    def finalize(self, path_out, hapus_remaining=None):
        """Write the zip/xlsx from the accumulated index. Returns the proses result dict."""
        path_out = Path(path_out)
        self.close()
        # Re-open deals only if needed? Not needed for writing.
        if not self.per_file and not self.fx_names:
            sys.exit(
                "STOP: no Deals History file was uploaded; only Client Equity FX / rate file(s) "
                f"were found: {', '.join(self.fx_names) or '(none)'}. "
                "Upload the MT5 Deals History export together with the FX file."
            )

        self._apply_fx_late()
        pakai_fx = bool(self.fx)
        berkas_mt5 = [r for r in self.per_file if r.get("platform") != "mt4"]
        berkas_mt4 = [r for r in self.per_file if r.get("platform") == "mt4"]
        ada_mt5, ada_mt4 = bool(berkas_mt5), bool(berkas_mt4)
        total = sum(r["total"] for r in berkas_mt5)
        entry_lain = sum(r["lain"] for r in berkas_mt5)
        dup_out = sum(r["dup_out"] for r in berkas_mt5)
        dup_in = sum(r["dup_in"] for r in berkas_mt5)
        duplikat = dup_out + dup_in
        dipakai, dipakai_mt4 = self.dipakai, self.dipakai_mt4
        jumlah, jumlah_mt4 = self.jumlah, self.jumlah_mt4
        login_unik, login_mt4 = self.login_unik, self.login_mt4
        kurs_kurang = self.kurs_kurang

        if not (dipakai["out"] or dipakai["in"] or dipakai_mt4["out"] or dipakai_mt4["in"]):
            if not ada_mt4:
                sys.exit(
                    "STOP: no row with Entry = 'out' or 'in' was found.\n"
                    f"Across {len(berkas_mt5)} Deals History file(s), {total} rows in total, "
                    f"all {entry_lain} with another/empty Entry.\n"
                    "Check that these files are the correct Deals History exports."
                )

        h_out = _hasil_agregat(self.harian["out"])
        h_in = _hasil_agregat(self.harian["in"])
        b_out = _hasil_agregat(self.bulanan["out"])
        b_in = _hasil_agregat(self.bulanan["in"])

        # Build ringkasan the same way proses does (shared helper below).
        ringkasan, yellow_labels = _ringkasan_dari_session(
            self, berkas_mt5, berkas_mt4, ada_mt5, ada_mt4,
            total, entry_lain, dup_out, dup_in, duplikat,
            h_out, h_in, b_out, b_in, pakai_fx)

        if hapus_remaining is not None or self.deleted_names:
            ringkasan["Uploaded files on the server"] = (
                "Deleted from the server during / after this run "
                "(each deals part is removed right after it is parsed; "
                "remaining inputs are removed once this result is ready). "
                "The files on your computer are not changed."
            )

        # v1.50: DPM only (never with --allow-mt4 / KVB), and only when the caller
        # asked for it (the web app passes --kyc-lookup on the DPM page).
        kyc = self.kyc_lookup is not None and not self.allow_mt4
        # v1.50 (Bayu): DPM Login is a number with General format ("no format"), not
        # text. KVB (--allow-mt4) keeps text Logins.
        login_angka = not self.allow_mt4
        if kyc:
            import dseg_lookup
            # v1.51: Daily sheets get the same columns as Monthly Summary.
            tambahan, kuning = dseg_lookup.enrich(list(b_out) + list(h_out),
                                                  list(b_in) + list(h_in),
                                                  self.kyc_lookup or None)
            ringkasan.update(tambahan)
            yellow_labels = set(yellow_labels) | set(kuning)
            if "Logins matched to a UID" in tambahan:
                kyc_log = f"Logins matched to a UID: {tambahan['Logins matched to a UID']}"
            else:
                kyc_log = next(iter(tambahan.values()))

        path_out.parent.mkdir(parents=True, exist_ok=True)
        if path_out.suffix.lower() == ".zip":
            _tulis_zip(h_out, b_out, h_in, b_in, path_out, ringkasan, pakai_fx, yellow_labels,
                       pakai_platform=ada_mt4, kyc=kyc, login_angka=login_angka)
        elif pakai_fx:
            sys.exit("STOP: Client Equity FX output must use a .zip filename.")
        else:
            _tulis_workbook(h_out, b_out, h_in, b_in, path_out, ringkasan,
                            pakai_platform=ada_mt4, kyc=kyc, login_angka=login_angka)

        if hapus_remaining:
            for path in hapus_remaining:
                try:
                    Path(path).unlink()
                except OSError:
                    pass

        result = {"file_masuk": len(self.input_names), "total": total,
                  "dipakai": dipakai["out"], "dipakai_in": dipakai["in"],
                  "harian": len(h_out), "bulanan": len(b_out),
                  "harian_in": len(h_in), "bulanan_in": len(b_in),
                  "login_unik": len(login_unik)}
        if pakai_fx:
            result.update(pakai_fx=True, kurs_kurang=sum(kurs_kurang.values()))
        if ada_mt4:
            result.update(mt4_dipakai=dipakai_mt4["out"])
        if kyc:
            result.update(kyc_lookup=kyc_log)
        return result


def _ringkasan_dari_session(sess, berkas_mt5, berkas_mt4, ada_mt5, ada_mt4,
                            total, entry_lain, dup_out, dup_in, duplikat,
                            h_out, h_in, b_out, b_in, pakai_fx):
    """Verifikasi summary — kept in sync with the inline block that used to live in proses."""
    dipakai, dipakai_mt4 = sess.dipakai, sess.dipakai_mt4
    jumlah, jumlah_mt4 = sess.jumlah, sess.jumlah_mt4
    login_unik, login_mt4 = sess.login_unik, sess.login_mt4
    kurs_kurang = sess.kurs_kurang
    per_file = sess.per_file
    fx = sess.fx
    akun = sess.akun
    info_peta = sess.info_peta
    peta_name = sess.peta_name

    ringkasan = {"Uploaded files": len(sess.input_names)}
    yellow_labels = set()
    for r in per_file:
        if r.get("platform") == "mt4":
            how = ("per row from the account-type file (CentAccount or a cent GROUP = USC, "
                   "other types and unknown logins = USD)")
            ringkasan[f"  - {r['nama']} (MT4 Raw Report)"] = (
                f"{r['total']} rows, {r['out']} closed buy/sell, "
                f"currency {how}, "
                f"{r['balance']} balance/credit dropped, {r['cancelled']} cancelled pending dropped, "
                f"{r['footer']} footer/summary dropped")
            _tulis_perbaikan(ringkasan, r)
            _tulis_tidak_terbaca(ringkasan, r)
            continue
        ringkasan[f"  - {r['nama']}"] = (
            f"{r['total']} rows, {r['out']} 'out' + {r['in']} 'in' kept"
            + (f", {r['duplikat']} duplicates dropped" if r["duplikat"] else ""))
        for nama, n in r["sheets"].items():
            ringkasan[f"      sheet '{nama}'"] = f"{n} rows read"
        if r["sheets_dilewati"]:
            ringkasan[f"      sheets skipped in {r['nama']} (no Deals History columns)"] = \
                ", ".join(r["sheets_dilewati"])
        if not (r["out"] or r["in"]):
            ringkasan[f"  - {r['nama']}"] = f"{r['total']} rows, 0 'out' + 0 'in' (no usable rows)"
            yellow_labels.add(f"  - {r['nama']}")
        _tulis_perbaikan(ringkasan, r)
        _tulis_tidak_terbaca(ringkasan, r)
    if peta_name:
        n_cent = sum(1 for mata in akun.values() if mata == "USC")
        ip = info_peta
        if ip and ip["group_column"]:
            ringkasan[f"  - {peta_name} (MT4 account types)"] = (
                f"{len(akun)} accounts (columns account, GROUP, account_type), "
                f"{n_cent} USC, {len(akun) - n_cent} USD")
            ringkasan["MT4 cent rule"] = ATURAN_CENT
            ringkasan["MT4 cent counts (account_type vs GROUP)"] = (
                f"both CentAccount and cent group: {ip['both']}; "
                f"cent group only (type not CentAccount, USC by group): {ip['group_only']}; "
                f"CentAccount only (group not cent, USC by type): {ip['type_only']}; "
                f"neither (USD): {len(akun) - n_cent}"
                + (f"; blank GROUP: {ip['blank_group']}" if ip["blank_group"] else "")
                + (f"; blank account_type: {ip['blank_type']}" if ip["blank_type"] else ""))
            if ip["group_only"]:
                lbl = ("MT4 logins changed to USC by GROUP (account_type alone would be USD)")
                dipetakan = set()
                for r in berkas_mt4:
                    dipetakan |= r["source_logins"]["mapping"]
                dipakai_run = [a for a in ip["group_only_logins"] if a in dipetakan]
                ringkasan[lbl] = (
                    f"{ip['group_only']} logins in the file, {len(dipakai_run)} of them "
                    f"in this run's MT4 rows. By group / type: "
                    f"{_teks_kelompok(ip['group_only_by'])}. "
                    f"Logins in this run: {_daftar_login(dipakai_run)}. "
                    f"All logins: {_daftar_login(ip['group_only_logins'])}")
                yellow_labels.add(lbl)
            if ip["type_only"]:
                lbl = "MT4 CentAccount logins whose GROUP is not a cent group (kept USC)"
                ringkasan[lbl] = (
                    f"{ip['type_only']} logins. By group / type: "
                    f"{_teks_kelompok(ip['type_only_by'])}. "
                    f"Logins: {_daftar_login(ip['type_only_logins'])}")
                yellow_labels.add(lbl)
        else:
            ringkasan[f"  - {peta_name} (MT4 account types)"] = (
                f"{len(akun)} accounts, {n_cent} CentAccount (USC), "
                f"{len(akun) - n_cent} other types (USD)")
    for name in sess.fx_names:
        ringkasan[f"  - {name} (Client Equity FX)"] = f"FX table, {len(fx):,} date/currency rates"
    ringkasan["USD conversion (Commission/Fee/Swap/Profit)"] = (
        f"applied using {len(fx):,} date/currency rates" if pakai_fx
        else "not applied — no Client Equity FX file uploaded")
    if kurs_kurang:
        label = "Missing FX rates (date+currency; USD cells highlighted yellow)"
        ordered = sorted(kurs_kurang, key=lambda item: (_kunci_tanggal(item[0]), item[1]))
        ringkasan[label] = "; ".join(
            f"{date} {currency} ({kurs_kurang[(date, currency)]} rows)"
            for date, currency in ordered[:15])
        yellow_labels.add(label)
    if ada_mt5 and not ada_mt4:
        ringkasan.update({
            "Total source rows (all files)": total,
            "Entry = out (before deduplication)": dipakai["out"] + dup_out,
            "Entry = in (before deduplication)": dipakai["in"] + dup_in,
            "Entry empty/other (dropped)": entry_lain,
            "Duplicate non-empty Deal IDs (dropped)": duplikat,
            "Unique 'out' rows kept": dipakai["out"],
            "Unique 'in' rows kept": dipakai["in"],
            "Daily 'out' rows (Login+Date+Type+Symbol+Currency)": len(h_out),
            "Daily 'in' rows (same grouping, sheet 'Daily - In')": len(h_in),
            "Monthly Summary 'out' rows (Login+Month+Type+Symbol+Currency)": len(b_out),
            "Monthly Summary 'in' rows (same grouping, sheet 'Monthly Summary - In')": len(b_in),
            "Unique logins": len(login_unik),
            "Total Profit ('out' rows)": round(jumlah["out"]["Profit"], 2),
            "Total Profit ('in' rows)": round(jumlah["in"]["Profit"], 2),
            "Total Commission ('out' rows)": round(jumlah["out"]["Commission"], 2),
            "Total Commission ('in' rows)": round(jumlah["in"]["Commission"], 2),
            "Total Volume ('out' rows)": jumlah["out"]["Volume"],
            "Total Volume ('in' rows) - same trades as 'out'; do not add the two": jumlah["in"]["Volume"],
        })
    elif ada_mt5:
        ringkasan.update({
            "MT5 source rows": total,
            "Entry = out (before deduplication)": dipakai["out"] + dup_out,
            "Entry = in (before deduplication)": dipakai["in"] + dup_in,
            "Entry empty/other (dropped)": entry_lain,
            "Duplicate non-empty Deal IDs (dropped)": duplikat,
            "Unique 'out' rows kept": dipakai["out"],
            "Unique 'in' rows kept": dipakai["in"],
            "Unique logins": len(login_unik),
            "Total Profit ('out' rows)": round(jumlah["out"]["Profit"], 2),
            "Total Profit ('in' rows)": round(jumlah["in"]["Profit"], 2),
            "Total Commission ('out' rows)": round(jumlah["out"]["Commission"], 2),
            "Total Commission ('in' rows)": round(jumlah["in"]["Commission"], 2),
            "Total Volume ('out' rows)": jumlah["out"]["Volume"],
            "Total Volume ('in' rows) - same trades as 'out'; do not add the two": jumlah["in"]["Volume"],
        })
    if ada_mt4:
        ringkasan.update({
            "MT4 source rows": sum(r["total"] for r in berkas_mt4),
            "MT4 closed buy/sell kept": dipakai_mt4["out"],
            "MT4 balance/credit rows dropped (same rule as MT5 non-trade Entry)":
                sum(r["balance"] for r in berkas_mt4),
            "MT4 cancelled pending orders dropped": sum(r["cancelled"] for r in berkas_mt4),
            "MT4 footer/summary lines dropped": sum(r["footer"] for r in berkas_mt4),
            "MT4 duplicate Deal IDs dropped": sum(r["duplikat"] for r in berkas_mt4),
            "MT4 other rows dropped": sum(r["lain"] for r in berkas_mt4),
            "MT4 balance/credit Profit excluded": round(sum(r["balance_profit"] for r in berkas_mt4), 2),
            "Daily 'out' rows (Platform+Login+Date+Type+Symbol+Currency)": len(h_out),
            "Daily 'in' rows (Platform+Login+Date+Type+Symbol+Currency, sheet 'Daily - In')": len(h_in),
            "Monthly Summary 'out' rows (Platform+Login+Month+Type+Symbol+Currency)": len(b_out),
            "Monthly Summary 'in' rows (Platform+Login+Month+Type+Symbol+Currency, sheet 'Monthly Summary - In')": len(b_in),
            "Unique MT4 logins": len(login_mt4),
            "MT4 Total Profit (closed buy/sell)": round(jumlah_mt4["out"]["Profit"], 2),
            "MT4 Total Commission (closed buy/sell)": round(jumlah_mt4["out"]["Commission"], 2),
            "MT4 Total Fee (Taxes, closed buy/sell)": round(jumlah_mt4["out"]["Fee"], 2),
            "MT4 Total Swap (closed buy/sell)": round(jumlah_mt4["out"]["Swap"], 2),
            "MT4 Total Volume (closed buy/sell)": jumlah_mt4["out"]["Volume"],
            "MT4 Total Profit raw (before USC ÷100)": round(sum(r["raw"]["Profit"] for r in berkas_mt4), 2),
            "MT4 Total Commission raw (before USC ÷100)":
                round(sum(r["raw"]["Commission"] for r in berkas_mt4), 2),
            "MT4 Total Fee raw (before USC ÷100)": round(sum(r["raw"]["Fee"] for r in berkas_mt4), 2),
            "MT4 Total Swap raw (before USC ÷100)": round(sum(r["raw"]["Swap"] for r in berkas_mt4), 2),
            "MT4 currency from account-type mapping (rows)":
                sum(r["sources"]["mapping"] for r in berkas_mt4),
            "MT4 currency from account-type mapping (logins)":
                len(set().union(*(r["source_logins"]["mapping"] for r in berkas_mt4))),
            "MT4 logins not in the account-type file, treated as USD (rows)":
                sum(r["sources"]["unknown"] for r in berkas_mt4),
            "MT4 logins not in the account-type file, treated as USD (logins)":
                len(set().union(*(r["source_logins"]["unknown"] for r in berkas_mt4))),
            "MT4 logins not in the account-type file (sample)": _daftar_login(
                set().union(*(r["source_logins"]["unknown"] for r in berkas_mt4))),
            "MT4 account type and currency column disagree (cross-check only)": _teks_beda_mt4(
                [item for r in berkas_mt4 for item in r["disagree"]]),
            "USC ÷100":
                "Commission, Fee, Swap and Profit (USD) on USC rows use a flat divide by 100. "
                "Volume is not divided. Client Equity FX is not applied to USC "
                "(including when the FX file lists USC with rate 1).",
            "MT4 Agent column (sum of kept rows; not included in Profit, Commission, or Fee)":
                round(sum(r["agent"] for r in berkas_mt4), 2),
            "Combined Total Profit (MT5 + MT4 out rows)":
                round(jumlah["out"]["Profit"] + jumlah_mt4["out"]["Profit"], 2),
            "Combined Total Commission (MT5 + MT4 out rows)":
                round(jumlah["out"]["Commission"] + jumlah_mt4["out"]["Commission"], 2),
            "Combined Total Fee (MT5 + MT4 out rows)":
                round(jumlah["out"]["Fee"] + jumlah_mt4["out"]["Fee"], 2),
            "Combined Total Swap (MT5 + MT4 out rows)":
                round(jumlah["out"]["Swap"] + jumlah_mt4["out"]["Swap"], 2),
            "Combined Total Volume (MT5 + MT4 out rows)":
                jumlah["out"]["Volume"] + jumlah_mt4["out"]["Volume"],
            "MT4 currency rule":
                "The account-type file is required. Each row's Login is matched to "
                "account: CentAccount is USC, every other type is USD, and a login "
                "missing from the file is USD (listed above). When the file has a GROUP "
                "column, a login whose GROUP name contains cent/cents/USC (for example "
                "real\\Plus-10-cents) is also USC, whatever its account_type. A currency column in the "
                "file is only a cross-check, never the source. Symbol suffix, the report title, login number and "
                "profit size cannot separate USD from USC. MT4 USC amounts on the sheet are "
                "divided by 100. Balance and credit rows stay excluded, the same rule as MT5.",
        })
        label_beda = "MT4 account type and currency column disagree (cross-check only)"
        if ringkasan.get(label_beda) not in ("(none)", "", None):
            yellow_labels.add(label_beda)
    return ringkasan, yellow_labels



@_jaga
def proses(paths_in, path_out: Path, allow_mt4=False,
           mt4_accounts=None, hapus_sumber=False, kyc_lookup=None) -> dict:
    """Process Deals History plus optional Client Equity FX into two XLSX files in ZIP.

    Uses IngestSession so multi-part runs (and the web interleaved upload path)
    share one peak-disk model: parse each part into the index, then delete it.
    """
    paths_in = [Path(p) for p in paths_in]
    path_out = Path(path_out)
    # Validate / classify the same way as before, then ingest in order.
    fx_paths = [p for p in paths_in if _adalah_file_fx(p)]
    rest = [p for p in paths_in if p not in fx_paths]
    if mt4_accounts and not allow_mt4:
        sys.exit("STOP: MT4 account types are only used on the KVB Deal Segregator (--allow-mt4).")
    peta_paths = []
    if mt4_accounts:
        peta = Path(mt4_accounts)
        if not peta.is_file():
            sys.exit(f"STOP: MT4 account-type file not found: {peta}")
        peta_paths.append(peta)
    if allow_mt4:
        sudah = {p.resolve() for p in peta_paths}
        for path in rest:
            if path.resolve() in sudah:
                continue
            if _adalah_peta_akun(path):
                peta_paths.append(path)
                sudah.add(path.resolve())
    if len(peta_paths) > 1:
        names = ", ".join(p.name for p in peta_paths)
        sys.exit(f"STOP: upload only one MT4 account-type file. Found: {names}.")
    if len(fx_paths) > 1:
        sys.exit("STOP: upload only one Client Equity FX workbook per run.")
    peta_resolved = {p.resolve() for p in peta_paths}
    deal_paths = [p for p in rest if p.resolve() not in peta_resolved]
    if not deal_paths:
        names = ", ".join(p.name for p in fx_paths) or "(none)"
        sys.exit("STOP: no Deals History file was uploaded; only Client Equity FX / rate file(s) "
                 f"were found: {names}. Upload the MT5 Deals History export together with the FX file.")
    klasifikasi = [(path, _info_mt4(path)) for path in deal_paths]
    mt4_paths = [path for path, info in klasifikasi if info]
    if mt4_paths and not allow_mt4:
        names = ", ".join(path.name for path in mt4_paths)
        sys.exit(
            "STOP: DPM Deal Segregator accepts MT5 Deals History only. "
            f"MT4 Raw Report is not used on this page: {names}. "
            "Upload MT4 on the KVB Deal Segregator."
        )
    if mt4_paths and not peta_paths:
        names = ", ".join(path.name for path in mt4_paths)
        sys.exit(
            "STOP: the MT4 account-type file is required for MT4 Raw Report(s): "
            f"{names}. Upload the account-type file (columns account, account_type, "
            "optional GROUP) together with the MT4 file. CentAccount or a cent GROUP "
            "(e.g. real\\Plus-10-cents) is USC (÷100); everything else is USD."
        )

    path_out.parent.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory(dir=path_out.parent) as state_dir:
        sess = IngestSession(state_dir, allow_mt4=allow_mt4)
        sess.kyc_lookup = kyc_lookup
        # Known MT4 in this batch → Platform column from the first MT5 row.
        if mt4_paths:
            sess.gabung = True
        # Helpers first so deals see FX / accounts while parsing.
        for p in peta_paths:
            # Keep mt4_accounts path if it was passed separately and hapus_sumber
            # will clean it in finalize via hapus_remaining.
            hapus = hapus_sumber and (mt4_accounts is None or Path(p).resolve() != Path(mt4_accounts).resolve())
            # Always ingest accounts into session; delete with other sources if requested.
            sess.ingest(p, hapus=False, original_name=p.name)
        for p in fx_paths:
            sess.ingest(p, hapus=False, original_name=p.name)
        n_deals = len(klasifikasi)
        for urutan, (path, _info) in enumerate(klasifikasi, start=1):
            try:
                sess.ingest(path, hapus=hapus_sumber, original_name=path.name,
                            part_total=n_deals)
            except SystemExit:
                raise
        remaining = []
        if hapus_sumber:
            remaining = list(fx_paths) + list(peta_paths)
            if mt4_accounts:
                remaining.append(Path(mt4_accounts))
        return sess.finalize(path_out, hapus_remaining=remaining if hapus_sumber else None)



# ------------------------------------------------------------------------ tulis
KUNING = PatternFill("solid", fgColor="FFFF00")
# v1.50 (DPM only): KYC Country + UID in front and Total Volume last. v1.51: on all
# four sheets (Daily, Daily - In, Monthly Summary, Monthly Summary - In).
KOLOM_KYC_DEPAN = ("KYC Country", "UID")
KOLOM_TOTAL_VOLUME = ("Total Volume",)
KOLOM_TEKS_KYC = {"KYC Country", "UID"}
WARNA_KOLOM_BARU = "FFC000"


def _tulis_sheet(ws, hasil, kolom_periode, fmt_periode, pakai_fx=False,
                 kolom_hasil=None, kolom_usd=None, kolom_depan=(), kolom_akhir=(),
                 login_angka=False):
    """Stream rows into a write-only sheet so memory does not scale with row count.

    kolom_depan / kolom_akhir (v1.50, DPM Monthly Summary only): extra columns before
    and after the usual layout, e.g. KYC Country + UID in front and Total Volume last.
    Their headers are FFC000 so they stand out from the 1F4E78 ones.

    login_angka (v1.50, DPM only): a numeric Login is written as an integer with the
    General ("no format") number format instead of text. Rows are grouped and
    sorted on the text Login before this, so order and lookups do not change.
    """
    if kolom_hasil is None:
        kolom_hasil = KOLOM_HASIL
    if kolom_usd is None:
        kolom_usd = KOLOM_USD
    kolom = [kolom_periode if k == "{PERIODE}" else k
             for k in list(kolom_depan) + kolom_hasil + (kolom_usd if pakai_fx else [])
             + list(kolom_akhir)]
    usd_indexes = {kolom.index(k) + 1 for k in kolom_usd} if pakai_fx else set()
    baru = set(kolom_depan) | set(kolom_akhir)
    header_fill = PatternFill("solid", fgColor="1F4E78")
    header_font = Font(color="FFFFFF", bold=True)
    header_fill_baru = PatternFill("solid", fgColor=WARNA_KOLOM_BARU)
    header_font_baru = Font(color="000000", bold=True)
    for j, name in enumerate(kolom, start=1):
        ws.column_dimensions[get_column_letter(j)].width = max(10, len(name) + 2) + 4
    ws.freeze_panes = "A2"
    header = []
    for j, name in enumerate(kolom, start=1):
        c = WriteOnlyCell(ws, value=name)
        c.fill = header_fill_baru if name in baru else header_fill
        c.font = header_font_baru if name in baru else header_font
        if j in usd_indexes:
            c.comment = Comment("Yellow means this row has no matching date/currency rate in the Client Equity FX file.",
                                "Deal Segregator")
        header.append(c)
    ws.append(header)

    for d in hasil:
        linha = []
        for j, name in enumerate(kolom, start=1):
            key = "Periode" if name == kolom_periode else name
            nilai = d.get(key) if key in baru else d[key]
            missing_fx = j in usd_indexes and d.get("_kurs_kurang")
            if missing_fx:
                nilai = None
            teks_tidak_aman = False
            if key in KOLOM_UANG or key in kolom_usd:
                if isinstance(nilai, float):
                    nilai = round(nilai, 2)
            elif (key in KOLOM_TEKS or key in KOLOM_TEKS_KYC) and isinstance(nilai, str) and nilai.startswith(("=", "+", "-", "@")):
                # quotePrefix marks the cell literal in Excel. data_type "s" is
                # required as well: quotePrefix alone still serializes '=...' as <f>.
                teks_tidak_aman = True
            login_jadi_angka = False
            if login_angka and key == "Login":
                nilai_angka = login_sebagai_angka(nilai)
                if nilai_angka is not nilai:
                    nilai, login_jadi_angka = nilai_angka, True
            sel = WriteOnlyCell(ws, value=nilai)
            if login_jadi_angka:
                sel.number_format = "General"
            if teks_tidak_aman:
                sel.data_type = "s"
                sel.quotePrefix = True
            if missing_fx:
                sel.fill = KUNING
            if name == kolom_periode and isinstance(d["Periode"], datetime.date):
                sel.number_format = fmt_periode
            linha.append(sel)
        ws.append(linha)


def _tulis_verifikasi(ws, ringkasan: dict, yellow_labels=frozenset()):
    ws.column_dimensions["A"].width = 78
    ws.column_dimensions["B"].width = 22
    title = WriteOnlyCell(ws, value="Summary - Deal Segregator")
    title.font = Font(bold=True, size=13)
    ws.append([title])
    ws.append([])
    for label, val in ringkasan.items():
        first, second = WriteOnlyCell(ws, value=label), WriteOnlyCell(ws, value=val)
        if label in yellow_labels:
            first.fill = second.fill = KUNING
        ws.append([first, second])


# Excel allows 1,048,576 rows on a sheet. One of those is the header.
EXCEL_BARIS_MAKS = 1_048_576
EXCEL_DATA_MAKS = EXCEL_BARIS_MAKS - 1


def _potongan_excel(baris):
    """Split a table so each sheet stays within the Excel row limit.

    A table that fits is one piece, so existing workbooks keep a single Daily
    sheet and a single Daily - In sheet.
    """
    baris = list(baris)
    if len(baris) <= EXCEL_DATA_MAKS:
        return [baris]
    return [baris[i:i + EXCEL_DATA_MAKS] for i in range(0, len(baris), EXCEL_DATA_MAKS)]


def _nama_lembar(judul, indeks, jumlah):
    """First sheet keeps the original name. Later sheets are 'Daily 2', ..."""
    if jumlah <= 1 or indeks == 0:
        nama = judul
    else:
        nama = f"{judul} {indeks + 1}"
    return nama[:31]


def _catat_batas_excel(ringkasan, pasangan):
    pecah = [(judul, len(baris)) for judul, baris in pasangan if len(baris) > EXCEL_DATA_MAKS]
    if not pecah or "Excel row limit" in ringkasan:
        return
    detail = ", ".join(f"{judul} ({jumlah:,} rows)" for judul, jumlah in pecah)
    ringkasan["Excel row limit"] = (
        f"Each sheet holds at most {EXCEL_DATA_MAKS:,} data rows (one row is the header). "
        f"These tables continue on the next sheet: {detail}."
    )


def _tambah_tabel(wb, judul, baris, periode, fmt, pakai_fx, kolom, depan=(), akhir=(),
                  login_angka=False):
    potongan = _potongan_excel(baris)
    jumlah = len(potongan)
    for indeks, bagian in enumerate(potongan):
        ws = wb.create_sheet(_nama_lembar(judul, indeks, jumlah))
        _tulis_sheet(ws, bagian, periode, fmt, pakai_fx, kolom,
                     kolom_depan=depan, kolom_akhir=akhir, login_angka=login_angka)


def login_sebagai_angka(v):
    """'503617' -> 503617. Anything else (letters, a leading 0, > 15 digits) unchanged."""
    if isinstance(v, str):
        t = v.strip()
        if t.isdigit() and t.isascii() and len(t) <= 15 and (t == "0" or not t.startswith("0")):
            return int(t)
    return v


def _kolom_kyc(judul, kyc):
    """(front, last) extra columns for one table.

    v1.51 (DPM team): every sheet follows Monthly Summary (out), so Daily, Daily - In,
    Monthly Summary and Monthly Summary - In all get KYC Country + UID in front and
    Total Volume last.
    """
    if not kyc:
        return (), ()
    return KOLOM_KYC_DEPAN, KOLOM_TOTAL_VOLUME


def _tulis_workbook(harian, bulanan, harian_in, bulanan_in, path_out: Path, ringkasan: dict,
                    pakai_platform=False, kyc=False, login_angka=False):
    """Legacy one-workbook writer kept for direct callers."""
    kolom = KOLOM_HASIL_PLATFORM if pakai_platform else None
    _catat_batas_excel(ringkasan, (
        ("Daily", harian), ("Daily - In", harian_in),
        ("Monthly Summary", bulanan), ("Monthly Summary - In", bulanan_in),
    ))
    wb = Workbook(write_only=True)
    la = {"login_angka": login_angka}
    _tambah_tabel(wb, "Daily", harian, "Date", "dd mmm yyyy", False, kolom, **la)
    _tambah_tabel(wb, "Daily - In", harian_in, "Date", "dd mmm yyyy", False, kolom, **la)
    _tambah_tabel(wb, "Monthly Summary", bulanan, "Month", "mmm yyyy", False, kolom,
                  *_kolom_kyc("Monthly Summary", kyc), **la)
    _tambah_tabel(wb, "Monthly Summary - In", bulanan_in, "Month", "mmm yyyy", False, kolom,
                  *_kolom_kyc("Monthly Summary - In", kyc), **la)
    _tulis_verifikasi(wb.create_sheet("Verifikasi"), ringkasan)
    path_out.parent.mkdir(parents=True, exist_ok=True)
    try:
        wb.save(path_out)
    finally:
        wb.close()


def _write_split_workbook(path, title, rows, rows_in, period_name, period_format, summary,
                          pakai_fx, yellow_labels, pakai_platform=False, kyc=False,
                          login_angka=False):
    kolom = KOLOM_HASIL_PLATFORM if pakai_platform else None
    _catat_batas_excel(summary, ((title, rows), (f"{title} - In", rows_in)))
    wb = Workbook(write_only=True)
    _tambah_tabel(wb, title, rows, period_name, period_format, pakai_fx, kolom,
                  *_kolom_kyc(title, kyc), login_angka=login_angka)
    _tambah_tabel(wb, f"{title} - In", rows_in, period_name, period_format, pakai_fx, kolom,
                  *_kolom_kyc(f"{title} - In", kyc), login_angka=login_angka)
    _tulis_verifikasi(wb.create_sheet("Verifikasi"), summary, yellow_labels)
    try:
        wb.save(path)
    finally:
        wb.close()


def _tulis_zip(harian, bulanan, harian_in, bulanan_in, path_out, summary, pakai_fx, yellow_labels,
               pakai_platform=False, kyc=False, login_angka=False):
    """One workbook at a time. Each temp file is removed as soon as it is in the zip."""
    _catat_batas_excel(summary, (
        ("Daily", harian), ("Daily - In", harian_in),
        ("Monthly Summary", bulanan), ("Monthly Summary - In", bulanan_in),
    ))
    path_out.parent.mkdir(parents=True, exist_ok=True)
    folder = Path(tempfile.mkdtemp(dir=path_out.parent))
    try:
        with zipfile.ZipFile(path_out, "w", zipfile.ZIP_DEFLATED) as archive:
            for nama, judul, baris, baris_in, periode, fmt in (
                ("Deals - Daily.xlsx", "Daily", harian, harian_in, "Date", "dd mmm yyyy"),
                ("Deals - Monthly Summary.xlsx", "Monthly Summary", bulanan, bulanan_in,
                 "Month", "mmm yyyy"),
            ):
                jalur = folder / nama
                _write_split_workbook(jalur, judul, baris, baris_in, periode, fmt,
                                      summary, pakai_fx, yellow_labels, pakai_platform, kyc,
                                      login_angka)
                archive.write(jalur, nama)
                jalur.unlink()
    finally:
        shutil.rmtree(folder, ignore_errors=True)


@_jaga
def main():
    ap = argparse.ArgumentParser(description="Deal Segregator -- segregate Deals History per Login")
    ap.add_argument("input", nargs="*", help="one or more Deals History files (.csv, .xlsx or .xlsm)")
    ap.add_argument("-o", "--output", help="result .zip file (default: <input>-hasil.zip)")
    ap.add_argument("--allow-mt4", action="store_true",
                    help="accept an MT4 Manager Raw Report as well (KVB). DPM must leave this off.")
    ap.add_argument("--mt4-accounts",
                    help="account,account_type file (optional GROUP column); REQUIRED when any "
                         "MT4 Raw Report is given. CentAccount or a GROUP containing cent/cents/USC "
                         "is USC (÷100); everything else and unknown logins are USD. "
                         "Used only with --allow-mt4.")
    ap.add_argument("--kyc-lookup", nargs="?", const="", default=None, metavar="DIR",
                    help="DPM only (v1.50/v1.51): add KYC Country + UID in front and Total Volume "
                         "last on all four sheets (Daily and Monthly Summary, out and in), from the stored "
                         "account / KYC files in DIR (no DIR = the server default folder). "
                         "Ignored with --allow-mt4.")
    ap.add_argument("--delete-input", action="store_true",
                    help="After the result is written, delete the input files. "
                         "The web app passes this. Omit it to leave the files in place.")
    ap.add_argument("--from-session",
                    help="Finalize an IngestSession directory created by interleaved "
                         "/upload/ingest (no input files). Writes the zip/output only.")
    args = ap.parse_args()

    if args.from_session:
        if args.input:
            sys.exit("STOP: --from-session does not take input files.")
        state = Path(args.from_session)
        if not state.is_dir():
            sys.exit(f"STOP: session directory not found: {state}")
        path_out = Path(args.output) if args.output else state / "hasil.zip"
        sess = IngestSession.load(state, allow_mt4=args.allow_mt4)
        sess.kyc_lookup = args.kyc_lookup
        ringkasan = sess.finalize(path_out)
        print("=== STAGE 1 DONE ===")
        for k, v in ringkasan.items():
            print(f"  {LABEL_RINGKASAN.get(k, k)}: {v}")
        print(f"Output: {path_out.resolve()}")
        return

    if not args.input:
        sys.exit("STOP: no input files given.")
    paths_in = [Path(p) for p in args.input]
    n_files = len(paths_in) + (1 if args.mt4_accounts else 0)
    if n_files > MAX_FILES:
        sys.exit(f"STOP: {n_files} files given; select no more than {MAX_FILES} files per run "
                 "(Deals files, the FX workbook and --mt4-accounts all count).")
    for p in paths_in:
        if not p.is_file():
            sys.exit(f"STOP: file not found: {p}")
    path_out = Path(args.output) if args.output else paths_in[0].with_name(f"{paths_in[0].stem}-hasil.zip")

    ringkasan = proses(paths_in, path_out, allow_mt4=args.allow_mt4,
                       mt4_accounts=args.mt4_accounts,
                       hapus_sumber=args.delete_input,
                       kyc_lookup=args.kyc_lookup)
    print("=== STAGE 1 DONE ===")
    for k, v in ringkasan.items():
        print(f"  {LABEL_RINGKASAN.get(k, k)}: {v}")
    print(f"Output: {path_out.resolve()}")


if __name__ == "__main__":
    main()
