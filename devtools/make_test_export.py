#!/usr/bin/env python3
"""Write fictional i-STAT monthly exports for testing (every hospital, analyser and person
in them is made up; the names start TEST).

    python devtools/make_test_export.py OUT_DIR

writes "TEST iSTAT export 2026-07.xlsx" and "TEST iSTAT export 2026-08.xlsx": the four sheets
the i-STAT app reads (cartridge usage, simulator runs, operator events and the per-user
summary), two months running so the trend, error-type history and consecutive-month
follow-up sections have something to show.
"""
import os
import random
import sys

import openpyxl

HOSPITALS = [   # (Hospital Name, Location per analyser); the second splits per device
    ("TESTHHS_Northgate Test", {"900101": "Northgate Test ED", "900102": "Northgate Test ICU"}),
    ("TESTHHS_Townsville Test", {"900201": "TN ED", "900202": "TN O/T", "900203": "TN MAT"}),
    ("TESTHHS_Eastbrook Test", {"900301": "Eastbrook Test Ward"}),
]
STAFF = [("TESTSMITH", "Alex"), ("TESTJONES", "Sam"), ("TESTNGUYEN", "Jo"), ("TESTBROWN", "Lee"),
         ("TESTWILSON", "Kim"), ("TESTTAYLOR", "Pat"), ("TESTMARTIN", "Robin"), ("TESTLEE", "Chris")]
CODES = [("P6", "Code 24"), ("P4", "Code 23"), ("P3", "Code 22"), ("P8", "Code 2"),
         ("Q1", "Code 128"), ("P7", "Code 25")]
TYPES = ["CHEM8", "CG4", "CG8", "G", "CREA"]


def export(path, year, month, seed):
    rnd = random.Random(seed)
    wb = openpyxl.Workbook()
    cart = wb.active
    cart.title = "iSTAT cart usage"
    cart.append(["TEST i-STAT cartridge usage", None, None])
    cart.append([])
    hdr = (["Hospital Name", "HHS", "Department", "Location", "Device Name", "DeviceID", "Year", "Month",
            "Total Carts", "Total Res"] + [f"Pat {t}" for t in TYPES] + [f"QC {t}" for t in TYPES[:2]] + ["FAILED"])
    cart.append(hdr)
    sim = wb.create_sheet("iSTAT sim")
    sim.append(["Hospital Name", "Device Name", "DeviceID", "Date", "Result"])
    ev = wb.create_sheet("iSTAT userevents")
    ev.append(["Hospital Name", "HHS", "Location", "Device Name", "DeviceID", "Year", "Month",
               "Surname", "First Name", "User ID", "Error Code", "Sub Code", "TEXT"])
    pu = wb.create_sheet("istat errorpermonthperuser")
    pu.append(["Hospital Name", "Surname", "First Name", "User ID", "PATS", "QC"])
    for h, devices in HOSPITALS:
        hhs, site = h.split("_", 1)
        people = rnd.sample(STAFF, 5)
        per_user = {p: 0 for p in people}
        for did, loc in devices.items():
            pats = [rnd.randint(0, 60) for _ in TYPES]
            qcs = [rnd.randint(0, 6) for _ in TYPES[:2]]
            res = sum(pats) + sum(qcs)
            failed = rnd.randint(0, 9)
            cart.append([h, hhs, site, loc, f"i-STAT 1;{did}", did, year, month, res + failed, res]
                        + pats + qcs + [failed])
            for d in range(rnd.randint(8, 30)):
                sim.append([h, f"i-STAT 1;{did}", did, f"{year}-{month:02d}-{d % 28 + 1:02d}", "80"])
            for d in range(rnd.choice([1, 3, 3, 4])):
                sim.append([h, f"i-STAT 1;{did}", did, f"{year}-{month:02d}-{d * 7 + 2:02d}", "FAIL"])
            for _ in range(failed):
                sn, fn = people[0] if rnd.random() < 0.45 else rnd.choice(people)
                cat, sub = rnd.choice(CODES)
                uid = f"{STAFF.index((sn, fn)) + 41:06d}"
                ev.append([h, hhs, loc, f"i-STAT 1;{did}", did, year, month, sn, fn, uid, cat, sub,
                           f"TEST event {sub}"])
            for p in people:
                per_user[p] += res // len(people)
        for (sn, fn), n in per_user.items():
            pu.append([h, sn, fn, f"{STAFF.index((sn, fn)) + 41:06d}", n, rnd.randint(0, 4)])
    cart.append(["Report Version TEST", None, None])
    wb.save(path)


if __name__ == "__main__":
    out = sys.argv[1] if len(sys.argv) > 1 else "."
    os.makedirs(out, exist_ok=True)
    for i, (y, m) in enumerate([(2026, 7), (2026, 8)]):
        p = os.path.join(out, f"TEST iSTAT export {y}-{m:02d}.xlsx")
        export(p, y, m, seed=20260700 + i)
        print(p)
