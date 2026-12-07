"""Comal County delinquent tax roll -> ranked dead-owner land leads (Excel).

Reads the tax office's fixed-width files (MM = one row per account, MR = one row
per account/year/tax unit), straight from the .zip the county emails, and writes a
spreadsheet with a score, acres, ROAM search fields and one-click property links.

    python -m landscout.taxroll "data/raw/Delinquent Tax Roll 12.07.26.zip"
    python -m landscout.taxroll data/raw/taxroll_folder --out output/leads.xlsx

The county sent no file layout, so field positions were worked out by reading the
records (Dec 2026). If a future file looks wrong, check FIELD positions below.
Owner data stays local: data/raw and output/ are git-ignored. Never commit them.
"""
import argparse
import collections
import io
import re
import zipfile
from datetime import date
from pathlib import Path

import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill

# ---- fixed-width positions (0-based, end-exclusive) -------------------------
MM = dict(account=(0, 30), legal=(36, 160), acres=(160, 173), geo=(173, 203),
          street=(203, 228), number=(228, 238), name1=(334, 384), name2=(384, 434),
          addr1=(434, 484), addr2=(484, 534), city=(534, 584), state=(584, 604),
          zip=(604, 622), deed_ref=(642, 654), deed_date=(654, 664))
MR = dict(account=(0, 30), year=(30, 34), amounts=(30, 110), flag=(190, 191))

# Property page on the appraisal district site, by property ID (the digits of the tax account).
PROPERTY_URL = "https://esearch.comalad.org/Property/View/{pid}"

DEAD = re.compile(r"\b(ESTATE OF|EST OF|EST|HEIRS?|HEIR AT LAW|UNKNOWN HEIRS?|UNKNOWN OWNERS?|DECD|DECEASED|"
                  r"TESTAMENTARY|EXECUTORS?|EXECUTRIX|ADMINISTRATOR|ADMINISTRATRIX|DEVISEES?)\b")
ETAL = re.compile(r"\b(ET AL|ETAL|ET UX|ET VIR)\b")
BIZ = re.compile(r"\b(LLC|INC|LTD|LP|CORP|CO|COMPANY|BANK|CITY OF|COUNTY|ISD|CHURCH|ASSOCIATION|ASSN|HOA|"
                 r"PROPERTIES|HOLDINGS|PARTNERS|REAL ESTATE|SCHOOL DISTRICT|UTILITIES|COUNTY OF|STATE OF|CITY OF)\b")
ACRE = [re.compile(r"(\d+\.\d+|\d+)\s*(?:AC|ACS|ACRES?)\b"), re.compile(r"\bACRES?\s*(\d+\.\d+|\d+)")]
SKIP_LEGAL = ("BUSINESS PERSONAL PROPERTY", "IMPROVEMENT ONLY")


def _read_files(src: Path) -> dict[str, list[str]]:
    """Return {'MM': [...], 'MR': [...]} from a .zip or a folder."""
    out = {}
    if src.suffix.lower() == ".zip":
        with zipfile.ZipFile(src) as z:
            for n in z.namelist():
                key = Path(n).name[:2].upper()
                if key in ("MM", "MR"):
                    out[key] = io.TextIOWrapper(z.open(n), encoding="latin-1").read()
    else:
        for p in src.iterdir():
            key = p.name[:2].upper()
            if key in ("MM", "MR"):
                out[key] = p.read_text(encoding="latin-1")
    missing = {"MM", "MR"} - out.keys()
    if missing:
        raise SystemExit(f"Couldn't find the {', '.join(sorted(missing))} file(s) in {src}")
    return {k: [r.rstrip("\r") for r in v.split("\n") if r.strip()] for k, v in out.items()}


def _f(r, key, table=MM):
    a, b = table[key]
    return " ".join(r[a:b].split())


def _receivables(lines):
    acct = collections.defaultdict(lambda: {"years": set(), "due": 0.0, "flagY": False})
    for r in lines:
        d = acct[r[0:30].strip()]
        try:
            d["years"].add(int(r[30:34]))
        except ValueError:
            pass
        amts = re.findall(r"\d{6}\.\d{2}", r[30:110])
        if len(amts) >= 2:
            d["due"] += float(amts[1])
        if r[190:191] == "Y":
            d["flagY"] = True
    return acct


def _roam(owner, legal, ref, deed_yr):
    o = re.split(r"\s(?:C/O|%)\s|\s&\s", owner)[0]
    o = re.sub(r"\b(ESTATE OF|EST OF|EST|HEIRS?|HEIR AT LAW|UNKNOWN|OWNERS?|DECD|DECEASED|ET AL|ETAL|ET UX|"
               r"ET VIR|JR|SR|II|III|IND EX(?:ECUTOR)?|TESTAMENTARY|TRST|TR|L/E)\b", " ", o)
    toks = o.split()
    sub = re.split(r"\b(?:BLOCK|BLK|LOT|LOTS|UNIT|TRACT|ABS|ABST)\b|,", legal)[0].strip(" ,#")
    if re.match(r"A-\d", legal) or "ACRES" in sub:
        sub = ""
    lot = (re.search(r"\bLOTS?\s+([\w-]+)", legal) or [None, ""])[1]
    blk = (re.search(r"\b(?:BLOCK|BLK)\s+([\w-]+)", legal) or [None, ""])[1]
    book = page = ""
    if ref.strip("0 ") and deed_yr and deed_yr < 1998 and ref.isdigit():  # older deeds: volume + page
        book, page = str(int(ref[:6])), str(int(ref[6:]))
    abstract = (re.match(r"(A-\d+)", legal) or [None, ""])[1]
    return dict(last=toks[0] if toks else "", name=" ".join(toks[:2]), sub=sub, lot=lot, blk=blk,
                book=book, page=page, abstract=abstract)


def build(src: Path, this_year: int | None = None) -> pd.DataFrame:
    files = _read_files(src)
    acct = _receivables(files["MR"])
    this_year = this_year or date.today().year
    rows = []
    for r in files["MM"]:
        legal = _f(r, "legal")
        if any(s in legal for s in SKIP_LEGAL) or legal.startswith("MOBILE HOME"):
            continue
        a = r[0:30].strip()
        d = acct.get(a, {"years": set(), "due": 0.0, "flagY": False})
        try:
            acres = float(r[160:173])
        except ValueError:
            acres = 0.0
        acres_src = "tax roll" if acres else ""
        if not acres:
            for rx in ACRE:
                m = rx.search(legal)
                if m:
                    acres, acres_src = float(m.group(1)), "legal desc"
                    break
        owner = f"{_f(r, 'name1')} {_f(r, 'name2')}".strip()
        deed = r[654:664]
        deed_yr = int(deed[-4:]) if re.fullmatch(r"\d\d/\d\d/\d{4}", deed) and deed[-4:] != "9999" else None
        years = sorted(d["years"])
        n = len(years)
        state, addr = _f(r, "state"), _f(r, "addr1")
        dead, etal = bool(DEAD.search(owner)), bool(ETAL.search(owner))
        biz = bool(BIZ.search(owner)) and not dead
        held = this_year - deed_yr if deed_yr else None

        score, why = 0, []
        if dead: score += 50; why.append("estate/heir wording in owner name")
        if etal and not biz: score += 15; why.append("multiple owners (et al)")
        if n >= 10: score += 25; why.append(f"{n} years delinquent")
        elif n >= 5: score += 15; why.append(f"{n} years delinquent")
        elif n >= 3: score += 5; why.append(f"{n} years delinquent")
        if held and held >= 30: score += 15; why.append(f"same deed {held}+ yrs")
        elif held and held >= 20: score += 8; why.append(f"same deed {held}+ yrs")
        mailable = bool(addr) and "UNKNOWN" not in addr
        if not mailable: why.append("no mailing address on file (can't mail; find heirs another way)")
        if state and state != "TX": score += 5; why.append(f"owner mails to {state}")
        if d["flagY"]: why.append("tax office Y flag (ask what it means)")
        if biz: score -= 20

        num = r[228:238].strip().lstrip("0")
        pid = re.match(r"\d+", a)
        rf = _roam(owner, legal, r[642:654], deed_yr)
        rows.append({
            "Score": score, "Why": "; ".join(why),
            "Acres": round(acres, 3) if acres else None, "Acres source": acres_src,
            "Years delinquent": n, "Oldest year owed": years[0] if years else None,
            "Amount due ($)": round(d["due"], 2),
            "Owner": owner, "Estate/heir wording": "Y" if dead else "",
            "Mailable": "Y" if mailable else "N", "Mailing address": " ".join(x for x in [addr, _f(r, "addr2")] if x),
            "City": _f(r, "city"), "State": state, "ZIP": _f(r, "zip")[:5],
            "Property (situs)": (f"{num} " if num else "") + _f(r, "street"),
            "Legal description": legal, "Geo ID": _f(r, "geo"), "Tax account": a,
            "Property page": PROPERTY_URL.format(pid=pid.group(0)) if pid else "",
            "Deed date": deed if deed_yr else "", "Tax office Y flag": "Y" if d["flagY"] else "",
            "ROAM: last name": rf["last"], "ROAM: name (LAST FIRST)": rf["name"],
            "ROAM: subdivision": rf["sub"], "ROAM: lot": rf["lot"], "ROAM: block": rf["blk"],
            "ROAM: book (vol)": rf["book"], "ROAM: page": rf["page"], "ROAM: abstract (Freeform)": rf["abstract"],
            "Visited?": "", "Decision": "", "Notes": "",
        })
    return pd.DataFrame(rows).sort_values(["Score", "Acres", "Years delinquent"], ascending=[False, False, False])


HOW_TO = [
    ("Dead owner leads", "Owner name has estate/heir wording, or score 40+. Start here."),
    ("1+ acre tracts", "Every delinquent tract of 1+ acre we could detect, best score first."),
    ("All real property", "Every real-property account. Business property and mobile homes removed."),
    ("", ""),
    ("Score", "+50 estate/heir wording · +15 et al · +5/15/25 for 3/5/10+ yrs delinquent · +8/15 same deed 20/30+ yrs · "
              "+5 out-of-state owner · −20 companies"),
    ("Mailable", "Y = there's a mailing address to send a letter to. N = no address on file; track heirs through probate or obituaries instead."),
    ("Acres", "From the tax roll, or pulled from the legal description. Blank = unknown: click Property page."),
    ("Property page", "Click it to open the appraisal district record: owner, acres, values, deed history."),
    ("Tax office Y flag", "A Y/N flag we can't decode yet. Ask the tax office (possibly a suit filed or a deferral)."),
    ("", ""),
    ("ROAM columns (orange)", "The tax account number (like 29288GAD) is NOT a ROAM instrument number. Search ROAM with these:"),
    ("  1. Book + Page", "If filled (older deeds), type into ROAM's Book and Page boxes, Name empty. Exact hit."),
    ("  2. Subdivision + Lot + Block", "Type into ROAM's Subdivision, Lot and Block boxes. Leave Name empty."),
    ("  3. Last name", "Last name only in ROAM's Name box, then Phonetic Search to catch misspellings."),
    ("  4. Abstract", "Rural tracts: put the abstract (like A-147) in ROAM's Freeform box."),
    ("  5. Deed history", "Still nothing? Click Property page; its deed history lists the instrument or book/page."),
    ("", ""),
    ("Visited? / Decision / Notes", "Your columns. Fill them in as you drive by and research. Nothing gets mailed until you decide."),
    ("Privacy", "Owner data stays private. Never post it publicly or commit it to GitHub."),
]


def write(df: pd.DataFrame, out: Path, title: str) -> None:
    leads = df[(df["Estate/heir wording"] == "Y") | (df["Score"] >= 40)]
    land = df[df["Acres"].fillna(0) >= 1].sort_values(["Score", "Acres"], ascending=False)
    out.parent.mkdir(parents=True, exist_ok=True)
    with pd.ExcelWriter(out) as w:
        pd.DataFrame(HOW_TO, columns=[title, ""]).to_excel(w, "How to use", index=False)
        leads.to_excel(w, "Dead owner leads", index=False)
        land.to_excel(w, "1+ acre tracts", index=False)
        df.to_excel(w, "All real property", index=False)
    wb = load_workbook(out)
    widths = {"Why": 46, "Owner": 42, "Mailing address": 32, "Legal description": 48, "Property (situs)": 26,
              "Notes": 34, "Decision": 14, "ROAM: subdivision": 24, "ROAM: name (LAST FIRST)": 22, "Property page": 16}
    for ws in wb.worksheets:
        if ws.title == "How to use":
            ws.column_dimensions["A"].width, ws.column_dimensions["B"].width = 30, 120
            ws["A1"].font = Font(bold=True, size=13)
            continue
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions
        head = {c.value: c.column for c in ws[1]}
        for c in ws[1]:
            orange = str(c.value).startswith("ROAM") or c.value in ("Visited?", "Decision", "Notes")
            c.font = Font(bold=True, color="FFFFFF")
            c.fill = PatternFill("solid", fgColor="FF6A13" if orange else "1F3B2D")
            ws.column_dimensions[c.column_letter].width = widths.get(c.value, max(12, len(str(c.value)) + 2))
        link_col, due_col = head.get("Property page"), head.get("Amount due ($)")
        for row in ws.iter_rows(min_row=2):
            if due_col:
                row[due_col - 1].number_format = "$#,##0.00"
            if link_col:
                cell = row[link_col - 1]
                if cell.value:
                    cell.hyperlink, cell.value, cell.style = cell.value, "Open", "Hyperlink"
    wb.save(out)
    print(f"{len(df):,} accounts | {len(leads)} dead-owner leads | {len(land)} tracts 1+ ac -> {out}")


def main() -> None:
    ap = argparse.ArgumentParser(description="Rank dead-owner land leads from a Comal delinquent tax roll.")
    ap.add_argument("source", help="The county's .zip, or a folder holding the MM*.DAT and MR*.DAT files")
    ap.add_argument("--out", default="output/dead_owner_leads.xlsx")
    args = ap.parse_args()
    src = Path(args.source)
    df = build(src)
    write(df, Path(args.out), f"Delinquent tax roll lead sort: {src.name}")


if __name__ == "__main__":
    main()
