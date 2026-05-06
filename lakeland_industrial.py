"""
Lakeland Industrial Property Export
===================================

Pulls every industrial parcel (vacant and active) inside Lakeland, FL from the
Polk County Property Appraiser's public NAL (Name-Address-Legal) data file and
writes the results to an Excel spreadsheet.

WHAT YOU GET (one row per parcel):
    Parcel ID, Owner Name, Owner Type (LLC/Person/Other),
    Mailing Address, Site Address, City, ZIP,
    DOR Code, DOR Description, Vacant (Y/N),
    Acres, Just Value, Assessed Value, Sale Date, Sale Price,
    Phone (left blank - public records do not contain phone numbers; fill
           via a paid skip-tracing service)

HOW TO RUN
----------
1. Install Python 3.10+ if you don't already have it.
       Windows:  https://www.python.org/downloads/  (check "Add to PATH")
       Mac:      already installed, or `brew install python`

2. Open a terminal (Windows: PowerShell, Mac: Terminal) and install the
   three libraries this script needs:
       pip install pandas openpyxl requests

3. Download the latest Polk County NAL file:
       Go to https://www.polkpa.org/downloads/datafiles.aspx
       Download the "NAL" / "Real Property Roll" file (a .zip or .txt).
       Save it in the same folder as this script.

4. Run the script, pointing it at the file you downloaded:
       python lakeland_industrial.py NAL.zip
   (Replace NAL.zip with the actual filename.)

5. The script writes lakeland_industrial.xlsx into the current folder.
   On Windows you can move it to your Desktop with:
       move lakeland_industrial.xlsx %USERPROFILE%\\Desktop\\

WHY THERE'S NO PHONE COLUMN
---------------------------
Phone numbers are NOT in public property records anywhere in Florida. Real
estate investors get them via paid skip-tracing services (BatchSkipTracing,
PropStream, REISkip, BeenVerified). The script leaves a "Phone" column blank
so you can run skip-trace on the export and paste numbers in.

DOR USE CODES THIS SCRIPT KEEPS
-------------------------------
    40 - Vacant Industrial
    41 - Light Manufacturing
    42 - Heavy Industrial
    43 - Lumber Yards / Sawmills
    44 - Packing Plants
    45 - Canneries / Bottlers / Distilleries
    46 - Other Food Processing
    47 - Mineral Processing
    48 - Warehousing / Distribution
    49 - Open Storage / Other Industrial
"""

import argparse
import io
import re
import sys
import zipfile
from pathlib import Path

import pandas as pd

# ---- Constants ---------------------------------------------------------------

DOR_DESCRIPTIONS = {
    40: "Vacant Industrial",
    41: "Light Manufacturing",
    42: "Heavy Industrial",
    43: "Lumber Yards / Sawmills",
    44: "Packing Plants",
    45: "Canneries / Bottlers / Distilleries",
    46: "Other Food Processing",
    47: "Mineral Processing",
    48: "Warehousing / Distribution",
    49: "Open Storage / Other Industrial",
}

# ZIP codes whose footprint is largely inside Lakeland city limits. Used as a
# fallback when the SITUS_CITY field is missing or inconsistent.
LAKELAND_ZIPS = {
    "33801", "33803", "33805", "33809", "33810",
    "33811", "33812", "33813", "33815",
}

# Standard Florida DOR NAL field names (per the FL DOR User's Guide). Different
# counties sometimes rename or reorder them, so we look these up by name and
# fall back to common aliases.
COLUMN_ALIASES = {
    "parcel_id":       ["PARCEL_ID", "PARCELID", "PIN", "STRAP"],
    "owner_name":      ["OWN_NAME", "OWNER_NAME", "OWNER1"],
    "owner_addr1":     ["OWN_ADDR1", "OWNER_ADDR1", "MAIL_ADDR1"],
    "owner_addr2":     ["OWN_ADDR2", "OWNER_ADDR2", "MAIL_ADDR2"],
    "owner_city":      ["OWN_CITY", "OWNER_CITY", "MAIL_CITY"],
    "owner_state":     ["OWN_STATE", "OWNER_STATE", "MAIL_STATE"],
    "owner_zip":       ["OWN_ZIPCD", "OWN_ZIP", "OWNER_ZIP", "MAIL_ZIP"],
    "site_addr":       ["PHY_ADDR1", "SITE_ADDR", "SITUS_ADDR", "PROP_ADDR"],
    "site_city":       ["PHY_CITY", "SITE_CITY", "SITUS_CITY", "PROP_CITY"],
    "site_zip":        ["PHY_ZIPCD", "SITE_ZIP", "SITUS_ZIP", "PROP_ZIP"],
    "dor_code":        ["DOR_UC", "DOR_CD", "DORCODE", "USE_CODE"],
    "acres":           ["TOT_LVG_AR", "LND_SQFOOT", "ACRES", "TOT_ACRES"],
    "just_value":      ["JV", "JUST_VALUE", "JUSTVAL"],
    "assessed_value":  ["AV_NSD", "ASSD_VAL", "ASSESSED"],
    "sale_date":       ["SALE_YR", "SALE_DATE", "SALE_DT1"],
    "sale_price":      ["SALE_PRC1", "SALE_PRICE", "SALE_PRC"],
}

LLC_HINTS = re.compile(
    r"\b(LLC|L\.L\.C\.|LLP|LP|INC|INCORPORATED|CORP|CORPORATION|CO|"
    r"COMPANY|TRUST|TR|LTD|HOLDINGS|PARTNERS|PROPERTIES|REAL ESTATE|"
    r"INVESTMENTS|GROUP|ENTERPRISES)\b",
    re.IGNORECASE,
)


# ---- Helpers -----------------------------------------------------------------

def load_nal(path: Path) -> pd.DataFrame:
    """Load a NAL file (csv/txt, optionally inside a zip) into a DataFrame."""
    if path.suffix.lower() == ".zip":
        with zipfile.ZipFile(path) as zf:
            candidates = [n for n in zf.namelist()
                          if n.lower().endswith((".csv", ".txt"))]
            if not candidates:
                raise SystemExit(
                    f"No .csv or .txt file found inside {path.name}. "
                    f"Contents: {zf.namelist()}"
                )
            # Prefer one with NAL in the name if present.
            candidates.sort(key=lambda n: ("nal" not in n.lower(), len(n)))
            inner = candidates[0]
            print(f"Reading {inner} from {path.name} ...")
            with zf.open(inner) as fh:
                raw = fh.read()
    else:
        print(f"Reading {path.name} ...")
        raw = path.read_bytes()

    # NAL files are usually comma- or pipe-delimited, sometimes with quoted
    # fields. Let pandas sniff the separator.
    text = raw.decode("latin-1", errors="replace")
    df = pd.read_csv(
        io.StringIO(text),
        sep=None,           # autodetect
        engine="python",
        dtype=str,
        on_bad_lines="skip",
    )
    df.columns = [c.strip().upper() for c in df.columns]
    print(f"  {len(df):,} parcels loaded, {len(df.columns)} columns.")
    return df


def pick(df: pd.DataFrame, key: str) -> pd.Series:
    """Return the first column matching the alias list, or an empty series."""
    for name in COLUMN_ALIASES[key]:
        if name in df.columns:
            return df[name].fillna("").astype(str).str.strip()
    return pd.Series([""] * len(df), index=df.index)


def parse_dor(series: pd.Series) -> pd.Series:
    """Convert DOR codes to integers. Handles '40', '0040', '4000', '40.0'."""
    def to_int(v: str) -> int | None:
        s = re.sub(r"[^0-9]", "", v or "")
        if not s:
            return None
        n = int(s)
        # Counties that store as 4-digit (e.g. 4000) -> collapse to 2-digit.
        if n >= 1000:
            n //= 100
        return n
    return series.map(to_int)


def is_lakeland(city: pd.Series, zip_: pd.Series) -> pd.Series:
    city_match = city.str.upper().str.contains("LAKELAND", na=False)
    zip5 = zip_.str.extract(r"(\d{5})", expand=False).fillna("")
    zip_match = zip5.isin(LAKELAND_ZIPS)
    return city_match | zip_match


def classify_owner(name: str) -> str:
    if not name:
        return "Unknown"
    if LLC_HINTS.search(name):
        return "LLC/Entity"
    return "Person"


# ---- Main --------------------------------------------------------------------

def main() -> int:
    p = argparse.ArgumentParser(description=__doc__,
                                formatter_class=argparse.RawDescriptionHelpFormatter)
    p.add_argument("nal_file", type=Path,
                   help="Path to the Polk County NAL file (.zip, .csv, or .txt)")
    p.add_argument("-o", "--output", type=Path,
                   default=Path("lakeland_industrial.xlsx"),
                   help="Output .xlsx path (default: lakeland_industrial.xlsx)")
    args = p.parse_args()

    if not args.nal_file.exists():
        print(f"ERROR: File not found: {args.nal_file}", file=sys.stderr)
        print("\nDownload the latest NAL file from:", file=sys.stderr)
        print("    https://www.polkpa.org/downloads/datafiles.aspx", file=sys.stderr)
        return 1

    df = load_nal(args.nal_file)

    dor = parse_dor(pick(df, "dor_code"))
    site_city = pick(df, "site_city")
    site_zip = pick(df, "site_zip")

    industrial = dor.between(40, 49)
    lakeland = is_lakeland(site_city, site_zip)
    keep = industrial & lakeland

    print(f"\n  Industrial parcels (DOR 40-49): {industrial.sum():,}")
    print(f"  Lakeland parcels:               {lakeland.sum():,}")
    print(f"  Industrial AND in Lakeland:     {keep.sum():,}")

    if keep.sum() == 0:
        print("\nNo matching parcels. Double-check the NAL file is the Polk "
              "County roll and that it contains a city or ZIP column.",
              file=sys.stderr)
        return 2

    f = df[keep].copy()
    owner_name = pick(f, "owner_name")

    out = pd.DataFrame({
        "Parcel ID":        pick(f, "parcel_id"),
        "Owner Name":       owner_name,
        "Owner Type":       owner_name.map(classify_owner),
        "Mailing Address":  (pick(f, "owner_addr1") + " "
                             + pick(f, "owner_addr2")).str.strip(),
        "Mailing City":     pick(f, "owner_city"),
        "Mailing State":    pick(f, "owner_state"),
        "Mailing ZIP":      pick(f, "owner_zip"),
        "Site Address":     pick(f, "site_addr"),
        "Site City":        pick(f, "site_city"),
        "Site ZIP":         pick(f, "site_zip"),
        "DOR Code":         dor[keep].astype("Int64"),
        "DOR Description":  dor[keep].map(DOR_DESCRIPTIONS).fillna("Industrial (other)"),
        "Vacant (Y/N)":     dor[keep].map(lambda c: "Y" if c == 40 else "N"),
        "Acres":            pd.to_numeric(pick(f, "acres"), errors="coerce"),
        "Just Value":       pd.to_numeric(pick(f, "just_value"), errors="coerce"),
        "Assessed Value":   pd.to_numeric(pick(f, "assessed_value"), errors="coerce"),
        "Last Sale Date":   pick(f, "sale_date"),
        "Last Sale Price":  pd.to_numeric(pick(f, "sale_price"), errors="coerce"),
        "Phone":            "",  # populate via skip-trace
    })

    # Sort: vacant first (those are usually the targets), then by value.
    out = out.sort_values(
        by=["Vacant (Y/N)", "Just Value"],
        ascending=[False, False],
        na_position="last",
    ).reset_index(drop=True)

    with pd.ExcelWriter(args.output, engine="openpyxl") as xl:
        out.to_excel(xl, index=False, sheet_name="Lakeland Industrial")
        ws = xl.sheets["Lakeland Industrial"]
        for col_idx, col in enumerate(out.columns, start=1):
            width = max(len(col), out[col].astype(str).str.len().max() or 0)
            ws.column_dimensions[ws.cell(row=1, column=col_idx).column_letter].width = min(width + 2, 50)

    print(f"\nWrote {len(out):,} rows to {args.output.resolve()}")
    print(f"  Vacant industrial: {(out['Vacant (Y/N)'] == 'Y').sum():,}")
    print(f"  LLC/entity owners: {(out['Owner Type'] == 'LLC/Entity').sum():,}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
