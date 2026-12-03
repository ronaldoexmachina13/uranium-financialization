"""Download the FRED series used in the thesis into data/raw/fred/ and log each one.

Run from the repo root:  python scripts/fetch_fred.py            (all series)
                         python scripts/fetch_fred.py M2SL DGS10 (only the series named)
Uses only the standard library. Raw files are never overwritten (D-005; changed 3 Dec 2026):
if data/raw/fred/<id>.csv exists, the new download is saved beside it as <id>_fetched_YYYYMMDD.csv;
if that file exists too, the series is skipped. The bytes are saved exactly as FRED sent them.
Log lines are appended to DATA_LOG.md with the SHA-256 of each new file.
"""
import datetime as dt
import hashlib
import sys
import urllib.request
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
OUT = ROOT / "data" / "raw" / "fred"
LOG = ROOT / "DATA_LOG.md"
URL = "https://fred.stlouisfed.org/graph/fredgraph.csv?id={id}&cosd=1990-01-01"

# id: (description, frequency / timing)
SERIES = {
    "PURANUSDM": ("Global price of uranium, USD per lb (IMF)", "monthly, period average"),
    "PCOALAUUSDM": ("Coal, Australia, USD per tonne (IMF)", "monthly, period average"),
    "PCOPPUSDM": ("Copper, USD per tonne (IMF)", "monthly, period average"),
    "PNGASUSUSDM": ("Natural gas, Henry Hub, USD per MMBtu (IMF)", "monthly, period average"),
    "DCOILWTICO": ("WTI crude oil, USD per barrel (EIA)", "daily"),
    "DCOILBRENTEU": ("Brent crude oil, USD per barrel (EIA)", "daily"),
    "VIXCLS": ("CBOE VIX", "daily close"),
    "DTWEXBGS": ("Broad US dollar index, nominal", "daily"),
    "DFF": ("Effective federal funds rate", "daily"),
    "DGS10": ("10-year Treasury yield", "daily"),
    "DFII10": ("10-year real Treasury yield (TIPS)", "daily"),
    "T10Y3M": ("10-year minus 3-month Treasury spread", "daily"),
    "BAA10Y": ("Moody's Baa corporate yield minus 10-year Treasury", "daily"),
    "T10YIE": ("10-year breakeven inflation", "daily"),
    "DEXCAUS": ("CAD per USD exchange rate", "daily"),
    "SP500": ("S&P 500 index (FRED keeps about 10 years only)", "daily close"),
    # added 8 Nov 2026 from the Source Map and variables list
    "DGS3MO": ("3-month Treasury yield", "daily"),
    "FEDFUNDS": ("Effective federal funds rate, monthly", "monthly"),
    "CPIAUCSL": ("Consumer price index, all urban consumers, seasonally adjusted", "monthly"),
    "BAA": ("Moody's Baa corporate bond yield", "monthly"),
    "AAA": ("Moody's Aaa corporate bond yield", "monthly"),
    "BAMLC0A0CM": ("ICE BofA US corporate option-adjusted spread (FRED now serves only about 3 years of this series)", "daily"),
    "RTWEXBGS": ("Broad US dollar index, real", "monthly"),
    "DEXUSUK": ("USD per GBP exchange rate", "daily"),
    "INDPRO": ("US industrial production index", "monthly"),
    "USEPUINDXD": ("Economic Policy Uncertainty index, US, daily", "daily"),
    "USEPUINDXM": ("Economic Policy Uncertainty index, US, monthly", "monthly"),
    "GEPUCURRENT": ("Global Economic Policy Uncertainty index, current-price GDP weights", "monthly"),
    "DHHNGSP": ("Henry Hub natural gas spot price, USD per MMBtu (EIA)", "daily"),
    "M2SL": ("US M2 money stock, billions of dollars, seasonally adjusted (D-070, added 3 Dec 2026)", "monthly"),
}


def main():
    OUT.mkdir(parents=True, exist_ok=True)
    today = dt.date.today().isoformat()
    stamp = dt.date.today().strftime("%Y%m%d")
    wanted = sys.argv[1:] or list(SERIES)
    unknown = [w for w in wanted if w not in SERIES]
    if unknown:
        raise SystemExit(f"Not in the SERIES list: {unknown}. Add them to SERIES first.")
    lines = []
    for sid, (desc, timing) in SERIES.items():
        if sid not in wanted:
            continue
        path = OUT / f"{sid}.csv"
        if path.exists():
            path = OUT / f"{sid}_fetched_{stamp}.csv"
        if path.exists():
            print(f"{sid}: {path.name} already exists, skipped (raw files are never overwritten)")
            continue
        req = urllib.request.Request(URL.format(id=sid), headers={"User-Agent": "uranium-thesis-fetch/1.0"})
        try:
            with urllib.request.urlopen(req, timeout=60) as r:
                data = r.read()
            text = data.decode("utf-8")
            if not text.startswith("observation_date"):
                raise RuntimeError("unexpected response")
        except Exception as e:  # keep going so one bad id does not stop the rest
            print(f"{sid}: FAILED ({e})")
            continue
        path.write_bytes(data)  # exact bytes, no line-ending change on Windows
        n = len(text.strip().splitlines()) - 1
        sha = hashlib.sha256(data).hexdigest()
        lines.append(f"| {today} | {sid}: {desc} | FRED | {timing}, {n} rows | data/raw/fred/{path.name} | sha256 {sha} |\n")
        print(f"{sid}: {n} rows -> data/raw/fred/{path.name}  sha256 {sha}")
    with LOG.open("a", encoding="utf-8") as f:
        f.writelines(lines)


if __name__ == "__main__":
    main()
