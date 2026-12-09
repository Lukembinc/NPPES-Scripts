"""
NPPES Dental Pipeline
=====================

Builds state-level files of dental providers from the monthly CMS NPPES download.

Monthly inputs (download from https://download.cms.gov/nppes/NPI_Files.html):
  1. "Monthly NPPES Downloadable File"  -> unzip it into BASE_DIR, giving a folder like
                                           NPPES_Data_Dissemination_November_2026_V2/
  2. "Monthly NPI Deactivation File"     -> save into BASE_DIR, e.g.
                                           NPPES Deactivated NPI Report 20261109.xlsx
  3. NUCC taxonomy file (only when NUCC releases a new version), e.g. nucc_taxonomy_250.xlsx,
     in BASE_DIR or BASE_DIR/NPPES-Scripts/
  4. "US State County City Zip MSA workbook.xlsx" (ZIP -> county), in BASE_DIR/NPPES-Scripts/
     or BASE_DIR

The script auto-detects the latest of each from the dates/versions in the names.

Steps:
  1. Map the deactivation date from the NPPES Deactivated NPI Report onto each NPI.
  2. Keep only the columns needed (renamed to the final layout) and look up each
     taxonomy code's NUCC Grouping / Classification / Display Name.
  3. Keep providers whose Specialty Code 1-5 includes at least one NUCC
     "Dental Providers" code (one row per NPI).
  4. Split by practice-location state (50 states + DC) and write
     "Dentists by State/NPPES_{ST}_Dental_filtered.csv".

Usage:
  python "NPPES Dental Pipeline.py"                    # all states, default folder
  python "NPPES Dental Pipeline.py" --states FL GA     # only some states (quick test)
  python "NPPES Dental Pipeline.py" --base-dir "/path/to/NPPES"

Requirements:  pip install pandas openpyxl
  (NPPES has no county field: Practice Address County is looked up from the 5-digit
   practice ZIP in the ZIP/county workbook. ZIPs not in the workbook get a blank county.)
"""

from __future__ import annotations

import argparse
import re
import sys
import time
from datetime import datetime
from pathlib import Path

import pandas as pd

# ----------------------------------------------------------------------------
# Settings
# ----------------------------------------------------------------------------
DEFAULT_BASE_DIR = Path.home() / "Downloads" / "NPPES"
OUTPUT_FOLDER_NAME = "Dentists by State"
OUTPUT_NAME_TEMPLATE = "NPPES_{state}_Dental_filtered.csv"
ZIP_COUNTY_WORKBOOK = "US State County City Zip MSA workbook.xlsx"

DENTAL_GROUPING = "Dental Providers"   # NUCC "Grouping" value to keep
N_SLOTS = 5                            # taxonomy/license slots kept in the output (NPPES has 15)
CHUNK_SIZE = 500_000                   # rows per chunk when streaming the 11 GB CSV

STATES = [
    "AL", "AK", "AZ", "AR", "CA", "CO", "CT", "DE", "DC", "FL", "GA", "HI", "ID", "IL",
    "IN", "IA", "KS", "KY", "LA", "ME", "MD", "MA", "MI", "MN", "MS", "MO", "MT", "NE",
    "NV", "NH", "NJ", "NM", "NY", "NC", "ND", "OH", "OK", "OR", "PA", "RI", "SC", "SD",
    "TN", "TX", "UT", "VT", "VA", "WA", "WV", "WI", "WY",
]

# Raw NPPES column -> output column (single-valued fields)
BASE_COLUMNS = {
    "NPI": "NPI",
    "Provider Name Prefix Text": "Provider Name Prefix Text",
    "Provider First Name": "Provider First Name",
    "Provider Middle Name": "Provider Middle Name",
    "Provider Last Name (Legal Name)": "Provider Last Name (Legal Name)",
    "Provider Name Suffix Text": "Provider Name Suffix Text",
    "Provider Credential Text": "Provider Credential Text",
    "Provider Sex Code": "Provider Sex Code",
    "Provider Enumeration Date": "Enumeration Date",
    "Last Update Date": "Last Update Date",
    "Certification Date": "Certification Date",
    "Provider First Line Business Practice Location Address": "Practice Address",
    "Provider Second Line Business Practice Location Address": "Practice Address2",
    "Provider Business Practice Location Address City Name": "Practice Address City",
    "Provider Business Practice Location Address State Name": "Practice Address State",
    "Provider Business Practice Location Address Postal Code": "Practice Address ZipCode",
    "Provider Business Practice Location Address Telephone Number": "Practice Address Telephone",
    "Provider Business Practice Location Address Fax Number": "Practice Address Fax",
    "Employer Identification Number (EIN)": "Employer Identification Number (EIN)",
    "Provider Organization Name (Legal Business Name)": "Provider Organization Name (Legal Business Name)",
    "Authorized Official First Name": "Authorized Official First Name",
    "Authorized Official Middle Name": "Authorized Official Middle Name",
    "Authorized Official Last Name": "Authorized Official Last Name",
    "Authorized Official Title or Position": "Authorized Official Title or Position",
    "Authorized Official Telephone Number": "Authorized Official Telephone Number",
    "Is Sole Proprietor": "Is Sole Proprietor",
    "Is Organization Subpart": "Is Organization Subpart",
    "Parent Organization LBN": "Parent Organization LBN",
    "Parent Organization TIN": "Parent Organization TIN",
    "Provider First Line Business Mailing Address": "Business Address",
    "Provider Second Line Business Mailing Address": "Business Address2",
    "Provider Business Mailing Address City Name": "Business Address City",
    "Provider Business Mailing Address State Name": "Business Address State",
    "Provider Business Mailing Address Postal Code": "Business Address ZipCode",
    "Provider Business Mailing Address Telephone Number": "Business Address Telephone",
    "Provider Business Mailing Address Fax Number": "Business Address Fax",
}
TAXONOMY_RAW = "Healthcare Provider Taxonomy Code_{i}"
LICENSE_RAW = "Provider License Number_{i}"
LICENSE_STATE_RAW = "Provider License Number State Code_{i}"

# Final column order (matches NPPES_FL_Dental_filtered.csv)
OUTPUT_COLUMNS = (
    ["NPI", "Provider Name Prefix Text", "Provider First Name", "Provider Middle Name",
     "Provider Last Name (Legal Name)", "Provider Name Suffix Text", "Provider Credential Text",
     "Provider Sex Code", "Enumeration Date", "Last Update Date", "Certification Date",
     "Deactivation Date", "Practice Address", "Practice Address2", "Practice Address City",
     "Practice Address State", "Practice Address ZipCode", "Practice Address County",
     "Practice Address Telephone", "Practice Address Fax"]
    + [c for i in range(1, N_SLOTS + 1)
       for c in (f"Specialty Code {i}", f"Specialty Grouping {i}", f"Specialty Class {i}", f"Specialty {i}")]
    + [c for i in range(1, N_SLOTS + 1) for c in (f"License Number {i}", f"License State {i}")]
    + ["Employer Identification Number (EIN)", "Provider Organization Name (Legal Business Name)",
       "Authorized Official First Name", "Authorized Official Middle Name",
       "Authorized Official Last Name", "Authorized Official Title or Position",
       "Authorized Official Telephone Number", "Is Sole Proprietor", "Is Organization Subpart",
       "Parent Organization LBN", "Parent Organization TIN", "Business Address",
       "Business Address2", "Business Address City", "Business Address State",
       "Business Address ZipCode", "Business Address Telephone", "Business Address Fax"]
)


def log(msg: str) -> None:
    print(f"[{datetime.now():%H:%M:%S}] {msg}", flush=True)


# ----------------------------------------------------------------------------
# Locate the latest input files
# ----------------------------------------------------------------------------
MONTHS = {m: i for i, m in enumerate(
    ["january", "february", "march", "april", "may", "june", "july", "august",
     "september", "october", "november", "december"], start=1)}


def find_latest_dissemination_folder(base: Path) -> Path:
    """NPPES_Data_Dissemination_<Month>_<YYYY>[_V2] -> newest by (year, month, version)."""
    pattern = re.compile(r"^NPPES_Data_Dissemination_([A-Za-z]+)_(\d{4})(?:_V(\d+))?$", re.I)
    found = []
    for p in base.iterdir():
        m = pattern.match(p.name)
        if p.is_dir() and m and m.group(1).lower() in MONTHS:
            found.append(((int(m.group(2)), MONTHS[m.group(1).lower()], int(m.group(3) or 1)), p))
    if not found:
        sys.exit(f"No unzipped NPPES_Data_Dissemination_<Month>_<Year> folder found in {base}")
    return max(found)[1]


def find_npidata_csv(folder: Path) -> Path:
    """npidata_pfile_YYYYMMDD-YYYYMMDD.csv (not the _fileheader one) -> newest end date."""
    pattern = re.compile(r"^npidata_pfile_(\d{8})-(\d{8})\.csv$", re.I)
    found = [(m.group(2), p) for p in folder.iterdir() if (m := pattern.match(p.name))]
    if not found:
        sys.exit(f"No npidata_pfile_*.csv found in {folder}")
    return max(found)[1]


def find_latest_deactivation_report(base: Path) -> Path:
    """NPPES Deactivated NPI Report YYYYMMDD.xlsx -> newest date."""
    pattern = re.compile(r"^NPPES Deactivated NPI Report (\d{8})\.xlsx$", re.I)
    found = [(m.group(1), p) for p in base.iterdir() if (m := pattern.match(p.name))]
    if not found:
        sys.exit(f"No 'NPPES Deactivated NPI Report YYYYMMDD.xlsx' found in {base}")
    return max(found)[1]


def find_latest_taxonomy_file(base: Path) -> Path:
    """nucc_taxonomy_<version>.xlsx/.csv in the base folder, NPPES-Scripts, or this script's folder."""
    pattern = re.compile(r"^nucc_taxonomy_(\d+)\.(xlsx|csv)$", re.I)
    search_dirs = {base, base / "NPPES-Scripts", Path(__file__).resolve().parent}
    found = []
    for d in search_dirs:
        if d.is_dir():
            found += [(int(m.group(1)), p) for p in d.iterdir() if (m := pattern.match(p.name))]
    if not found:
        sys.exit(f"No nucc_taxonomy_<version>.xlsx found in: {', '.join(map(str, search_dirs))}")
    return max(found)[1]


def find_zip_county_workbook(base: Path) -> Path:
    for d in (base / "NPPES-Scripts", base, Path(__file__).resolve().parent):
        if (d / ZIP_COUNTY_WORKBOOK).is_file():
            return d / ZIP_COUNTY_WORKBOOK
    sys.exit(f"'{ZIP_COUNTY_WORKBOOK}' not found in {base / 'NPPES-Scripts'} or {base}")


# ----------------------------------------------------------------------------
# Reference data
# ----------------------------------------------------------------------------
def load_taxonomy(path: Path) -> pd.DataFrame:
    df = (pd.read_excel(path, dtype=str) if path.suffix.lower() == ".xlsx"
          else pd.read_csv(path, dtype=str, encoding_errors="replace"))
    df.columns = df.columns.str.strip()
    df["Code"] = df["Code"].str.strip()
    return df.drop_duplicates("Code").set_index("Code")


def load_deactivations(path: Path) -> pd.Series:
    """Return a Series NPI -> deactivation date (MM/DD/YYYY). Finds the header row itself
    (the CMS file has a title line above the header)."""
    raw = pd.read_excel(path, header=None, dtype=object)
    header_row = next(i for i in range(min(20, len(raw)))
                      if str(raw.iat[i, 0]).strip().upper() == "NPI")
    df = raw.iloc[header_row + 1:, :2]
    df.columns = ["NPI", "Deactivation Date"]
    df = df.dropna(subset=["NPI"])
    df["NPI"] = df["NPI"].astype(str).str.strip().str.replace(r"\.0$", "", regex=True)
    dates = pd.to_datetime(df["Deactivation Date"], errors="coerce", format="mixed")
    df["Deactivation Date"] = dates.dt.strftime("%m/%d/%Y")
    # If an NPI is listed more than once, keep its most recent deactivation
    df = df.assign(_d=dates).sort_values("_d").drop_duplicates("NPI", keep="last")
    return df.set_index("NPI")["Deactivation Date"]


def load_zip_county(path: Path) -> pd.Series:
    """5-digit ZIP -> County Name from the ZIP/county workbook. The workbook stores ZIP as a
    number, so ZIPs that start with 0 lose it there (e.g. 2134); pad them back to 5 digits."""
    df = pd.read_excel(path, dtype=str, usecols=["Zip", "County Name"])
    df["Zip"] = df["Zip"].str.strip().str.replace(r"\.0$", "", regex=True).str.zfill(5)
    df["County Name"] = df["County Name"].str.strip().str.upper()
    return df.dropna(subset=["Zip"]).drop_duplicates("Zip").set_index("Zip")["County Name"]


# ----------------------------------------------------------------------------
# Main pipeline
# ----------------------------------------------------------------------------
def run(base: Path, states: list[str]) -> None:
    start = time.time()
    folder = find_latest_dissemination_folder(base)
    npidata = find_npidata_csv(folder)
    deact_path = find_latest_deactivation_report(base)
    tax_path = find_latest_taxonomy_file(base)
    county_path = find_zip_county_workbook(base)
    out_dir = base / OUTPUT_FOLDER_NAME
    out_dir.mkdir(exist_ok=True)

    log(f"NPPES file:         {npidata.relative_to(base)}  ({npidata.stat().st_size / 1e9:.1f} GB)")
    log(f"Deactivation file:  {deact_path.name}")
    log(f"Taxonomy file:      {tax_path}")
    log(f"ZIP/county file:    {county_path}")
    log(f"Output folder:      {out_dir}")

    taxonomy = load_taxonomy(tax_path)
    dental_codes = set(taxonomy.index[taxonomy["Grouping"].str.strip() == DENTAL_GROUPING])
    log(f"{len(dental_codes)} NUCC codes with Grouping = '{DENTAL_GROUPING}'")

    log("Reading deactivation report...")
    deactivations = load_deactivations(deact_path)
    log(f"{len(deactivations):,} deactivated NPIs loaded")
    zip_county = load_zip_county(county_path)
    log(f"{len(zip_county):,} ZIP codes loaded from the ZIP/county workbook")

    # Check the raw header so a CMS layout change fails loudly instead of silently
    header = pd.read_csv(npidata, nrows=0).columns.tolist()
    tax_cols = [TAXONOMY_RAW.format(i=i) for i in range(1, N_SLOTS + 1)]
    lic_cols = [c for i in range(1, N_SLOTS + 1)
                for c in (LICENSE_RAW.format(i=i), LICENSE_STATE_RAW.format(i=i))]
    usecols = list(BASE_COLUMNS) + tax_cols + lic_cols
    missing = [c for c in usecols if c not in header]
    if missing:
        sys.exit(f"These expected columns are missing from {npidata.name}: {missing}")

    # Stream the big CSV; keep only dental rows practicing in the requested states
    wanted_states = set(states)
    kept, rows_read, other_location = [], 0, 0
    log(f"Streaming {npidata.name} in chunks of {CHUNK_SIZE:,} rows...")
    reader = pd.read_csv(npidata, usecols=usecols, dtype=str, chunksize=CHUNK_SIZE,
                         keep_default_na=False, na_values=[""], encoding="utf-8",
                         encoding_errors="replace")
    for chunk in reader:
        rows_read += len(chunk)
        is_dental = chunk[tax_cols].isin(dental_codes).any(axis=1)
        chunk = chunk[is_dental]
        state = chunk["Provider Business Practice Location Address State Name"].str.strip().str.upper()
        in_states = state.isin(wanted_states)
        other_location += int((~state.isin(STATES)).sum())
        chunk = chunk[in_states].copy()
        chunk["Provider Business Practice Location Address State Name"] = state[in_states]
        kept.append(chunk)
        log(f"  {rows_read:>11,} rows read | {sum(map(len, kept)):>9,} dental rows kept "
            f"| {time.time() - start:,.0f}s")

    df = pd.concat(kept, ignore_index=True).rename(columns=BASE_COLUMNS)
    log(f"Done reading. {len(df):,} dental providers in selected states "
        f"({other_location:,} dental rows with a territory/foreign/blank practice state were skipped)")

    # Step 1: deactivation date
    df["Deactivation Date"] = df["NPI"].map(deactivations)

    # Step 2: tidy fields + taxonomy descriptions
    for col in ("Practice Address ZipCode", "Business Address ZipCode"):
        df[col] = df[col].str.strip().str[:5]          # ZIP+4 -> 5-digit ZIP, keeps leading zeros
    df["Practice Address County"] = df["Practice Address ZipCode"].map(zip_county)
    log(f"County found for {df['Practice Address County'].notna().mean():.1%} of providers")

    for i in range(1, N_SLOTS + 1):
        code = df.pop(TAXONOMY_RAW.format(i=i)).str.strip()
        df[f"Specialty Code {i}"] = code
        df[f"Specialty Grouping {i}"] = code.map(taxonomy["Grouping"])
        df[f"Specialty Class {i}"] = code.map(taxonomy["Classification"])
        df[f"Specialty {i}"] = code.map(taxonomy["Display Name"])
        df[f"License Number {i}"] = df.pop(LICENSE_RAW.format(i=i))
        df[f"License State {i}"] = df.pop(LICENSE_STATE_RAW.format(i=i))
    df = df[OUTPUT_COLUMNS]

    # Steps 3-4: one file per state
    log("Writing state files...")
    summary = []
    for st in states:
        part = df[df["Practice Address State"] == st]
        part.to_csv(out_dir / OUTPUT_NAME_TEMPLATE.format(state=st), index=False)
        summary.append((st, len(part)))
    log("Rows per state: " + ", ".join(f"{s} {n:,}" for s, n in summary))
    log(f"Finished: {len(summary)} files, {len(df):,} providers, "
        f"{df['Deactivation Date'].notna().sum():,} with a deactivation date, "
        f"in {(time.time() - start) / 60:.1f} min")


def main() -> None:
    parser = argparse.ArgumentParser(description="Build state-level NPPES dental provider files.")
    parser.add_argument("--base-dir", type=Path, default=DEFAULT_BASE_DIR,
                        help=f"Folder holding the monthly downloads (default: {DEFAULT_BASE_DIR})")
    parser.add_argument("--states", nargs="+", metavar="ST",
                        help="Only these state codes, e.g. --states FL GA (default: 50 states + DC)")
    args = parser.parse_args()

    states = STATES
    if args.states:
        states = [s.upper() for s in args.states]
        bad = [s for s in states if s not in STATES]
        if bad:
            sys.exit(f"Unknown state code(s): {bad}")
    if not args.base_dir.is_dir():
        sys.exit(f"Base folder not found: {args.base_dir}")
    run(args.base_dir, states)


if __name__ == "__main__":
    main()
