#!/usr/bin/env python3
"""DPM Deal Segregator v1.51: every sheet follows Monthly Summary (out).

Request (DPM team, 7 Dec 2026): KYC Country, UID and Total Volume, as on Monthly-Out,
also on Monthly-In, Daily-In and Daily-Out.

Synthetic data only: made-up logins (9001..9003), user_ids (70001..) and countries.

1. all four sheets: KYC Country, UID first, Total Volume last, FFC000 headers.
2. old values only shifted; Daily values match the Monthly lookup per Login.
3. Total Volume = Volume / 100 for USC, otherwise Volume, on in and out rows.
4. with Client Equity FX: Total Volume after the USD columns on all four sheets.
5. KVB (--allow-mt4) and a run without --kyc-lookup keep the old layout.
"""
import csv
import io
import tempfile
import zipfile
from pathlib import Path

import testkit

TMP = testkit.hermetic_env(admin_user="boss", admin_pass="boss-password-1")

from openpyxl import Workbook, load_workbook  # noqa: E402

import deal_segregator as ds  # noqa: E402

HEADER = ["Deal", "Position", "Login", "Group", "Country", "Time", "Type", "Entry",
          "Symbol", "Volume", "Commission", "Fee", "Swap", "Profit", "Currency"]
LOGINS = {9001: ("USD", "0.5"), 9002: ("USC", "50"), 9003: ("JPY", "2")}
DD, MS = "Deals - Daily.xlsx", "Deals - Monthly Summary.xlsx"
SHEETS = ((DD, "Daily"), (DD, "Daily - In"), (MS, "Monthly Summary"), (MS, "Monthly Summary - In"))


def write_deals(path):
    with Path(path).open("w", encoding="utf-8", newline="") as f:
        w = csv.writer(f)
        w.writerow(HEADER)
        n = 0
        for day in (1, 2):
            for login, (cur, vol) in LOGINS.items():
                for k, entry in enumerate(("in", "out")):
                    n += 1
                    w.writerow([n, f"P{n}", login, r"real\X", "", f"2026.10.{day:02d} 0{k+1}:00:00",
                                "buy", entry, "EURUSD", vol, "-1", "0", "0",
                                "10" if entry == "out" else "0", cur])
    return Path(path)


def write_xlsx(path, header, rows):
    wb = Workbook()
    ws = wb.active
    ws.append(header)
    for r in rows:
        ws.append(list(r))
    wb.save(path)
    wb.close()


def write_lookups(folder):
    folder.mkdir(parents=True, exist_ok=True)
    write_xlsx(folder / "account_uid.xlsx", ["user_id", "account"],
               [(70001, 9001), (70002, 9002)])                       # 9003: no UID
    write_xlsx(folder / "uid_kyc_country.xlsx", ["user_id", "Country of KYC"],
               [(70001, "zz")])                                      # 70002: no KYC row


def books(zpath):
    out, wbs = {}, {}
    with zipfile.ZipFile(zpath) as z:
        for name in z.namelist():
            wb = load_workbook(io.BytesIO(z.read(name)))
            out[name] = {s: [list(r) for r in wb[s].iter_rows(values_only=True)]
                         for s in wb.sheetnames}
            wbs[name] = wb
    return out, wbs


work = Path(tempfile.mkdtemp(dir=TMP))
deals = write_deals(work / "deals.csv")
lk = work / "lk"
write_lookups(lk)

ds.proses([deals], work / "base.zip")
ds.proses([deals], work / "kyc.zip", kyc_lookup=str(lk))
base, _ = books(work / "base.zip")
kyc, kwb = books(work / "kyc.zip")

expect = {9001: ("zz", 70001), 9002: (None, 70002), 9003: (None, None)}
for book, sheet in SHEETS:
    old, new = base[book][sheet], kyc[book][sheet]
    hdr = new[0]
    assert hdr == ["KYC Country", "UID"] + old[0] + ["Total Volume"], (sheet, hdr)
    fills = {c.value: c.fill.fgColor.rgb[-6:] for c in kwb[book][sheet][1]}
    assert fills["KYC Country"] == fills["UID"] == fills["Total Volume"] == "FFC000", (sheet, fills)
    assert fills["Login"] == "1F4E78", (sheet, fills)
    assert [r[2:-1] for r in new] == old, sheet                      # values only shifted
    assert len(new) == len(old) and len(new) > 1, sheet
    for r in new[1:]:
        d = dict(zip(hdr, r))
        assert (d["KYC Country"], d["UID"]) == expect[d["Login"]], (sheet, d)
        want = d["Volume"] / 100 if d["Currency"] == "USC" else d["Volume"]
        assert d["Total Volume"] == want, (sheet, d)
# a USC daily row: 50 lots -> 0.5
usc = [dict(zip(kyc[DD]["Daily - In"][0], r)) for r in kyc[DD]["Daily - In"][1:]]
assert any(d["Login"] == 9002 and d["Volume"] == 50 and d["Total Volume"] == 0.5 for d in usc), usc
print("OK all four sheets: KYC Country, UID, Total Volume (USC / 100), shift-only")

# with Client Equity FX: 15 + 4 USD + 3 = 18 columns on Monthly, Total Volume last everywhere
fx = work / "fx.xlsx"
write_xlsx(fx, ["date", "Currency", "rate"],
           [(f"2026-10-0{d}", c, r) for d in (1, 2) for c, r in (("USD", 1), ("JPY", 150))])
ds.proses([deals, fx], work / "fxkyc.zip", kyc_lookup=str(lk))
fk, _ = books(work / "fxkyc.zip")
for book, sheet in SHEETS:
    h = fk[book][sheet][0]
    assert h[-1] == "Total Volume" and h[-2] == "Profit (USD)" and h[:2] == ["KYC Country", "UID"], (sheet, h)
print("OK FX: Total Volume after Profit (USD) on all four sheets")

# KVB (--allow-mt4) is not changed even when a lookup folder is given
ds.proses([deals], work / "kvb0.zip", allow_mt4=True)
ds.proses([deals], work / "kvb1.zip", allow_mt4=True, kyc_lookup=str(lk))
k0, _ = books(work / "kvb0.zip")
k1, _ = books(work / "kvb1.zip")
for book, sheet in SHEETS:
    assert k1[book][sheet] == k0[book][sheet], sheet
    assert "KYC Country" not in k1[book][sheet][0] and "Total Volume" not in k1[book][sheet][0]
# no --kyc-lookup: old layout
for book, sheet in SHEETS:
    assert "Total Volume" not in base[book][sheet][0], sheet
print("OK KVB and runs without the lookup flag unchanged")
print("test_deal_seg_kyc_all_sheets_v151: ok")
