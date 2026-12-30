"""Extract the public price series and verify their sources for independent estimates."""

import csv
import hashlib
import re
import subprocess
from collections import defaultdict
from datetime import date
from pathlib import Path
import unicodedata


ROOT = Path(__file__).resolve().parent
SOURCES = ROOT / "sources"
OUTPUT = ROOT / "pilot_output"
INDEX_DATES = re.compile(r"\b20\d{2}-\d{2}-\d{2}\b")
PRICE = re.compile(r"\d{2,3},\d+")
MISSING = {"n/d", "n.d.", "n/a", "-", "—"}
BASE_URL = "https://www.regie-energie.qc.ca/storage/app/media/consommateurs/informations-pratiques/prix-petrole/Tableaux/municipalite-ou-mrc/"
FILES = {
    "gas_weekly_2015": "ordinaire/prix-moyen/ordinaire_moyen_villes_hebdo2015.pdf",
    "premium_weekly_2015": "super/prix-moyen/super_moyen_villes_hebdo2015.pdf",
    "diesel_weekly_2015": "carburant-diesel/prix-moyen/diesel_moyen_villes_hebdo2015.pdf",
    "pme_weekly_2015": "ordinaire/iqca-vendredi/ordinaire_pme_villes2015.pdf",
    "gas_weekly_2016": "ordinaire/prix-moyen/ordinaire_moyen_villes_hebdo2016.pdf",
    "diesel_weekly_2016": "carburant-diesel/prix-moyen/diesel_moyen_villes_hebdo2016.pdf",
    "gas_daily_2014": "ordinaire/prix-moyen-quotidien/ordinaire_moyenquotidien2014.pdf",
    "gas_daily_2015": "ordinaire/prix-moyen-quotidien/ordinaire_moyenquotidien2015.pdf",
    "iqca_daily_2015": "ordinaire/iqca/ordinaire_iqca_villes2015.pdf",
}


def normalize_region(label):
    label = unicodedata.normalize("NFC", label).replace("’", "'")
    label = re.sub(r"^\d+(?:\.\s*|\s+)", "", label.strip())
    return label.replace(" et ", " & ")


def parse_pdf(path):
    raw = subprocess.check_output(
        ["pdftotext", "-layout", "-enc", "UTF-8", str(path), "-"]
    ).decode("utf-8")
    series = defaultdict(dict)
    for page in raw.split("\f"):
        dates = []
        for line in page.splitlines():
            headers = INDEX_DATES.findall(line)
            if len(headers) >= 4:
                dates = [date.fromisoformat(header) for header in headers]
                continue
            if not dates:
                continue
            match = re.match(r"^\s*(\S.*?)[ ]{2,}(\d{2,3},\d+|n/d|n\.d\.).*$", line, re.I)
            if not match:
                continue
            split_point = match.start(2)
            label = normalize_region(line[:split_point].strip())
            cells = line[split_point:].split()
            if len(cells) != len(dates):
                continue
            if not all(PRICE.fullmatch(cell) or cell.lower() in MISSING for cell in cells):
                continue
            for day, cell in zip(dates, cells):
                if PRICE.fullmatch(cell):
                    value = float(cell.replace(",", "."))
                    previous = series[label].get(day)
                    if previous is not None and previous != value:
                        raise ValueError((path.name, label, day, previous, value))
                    series[label][day] = value
    return dict(series)


def write_csv(name, rows):
    with (OUTPUT / name).open("w", encoding="utf-8-sig", newline="") as stream:
        writer = csv.DictWriter(stream, fieldnames=rows[0])
        writer.writeheader()
        writer.writerows(rows)


def main():
    OUTPUT.mkdir(exist_ok=True)
    frames = {key: parse_pdf(SOURCES / f"{key}.pdf") for key in FILES}
    for key, frame in frames.items():
        if not frame:
            raise ValueError(f"No data extracted from {key}")
    raw = [
        {"source": key, "region": region, "date": str(day), "cents_per_litre": value}
        for key, frame in frames.items()
        for region, prices in sorted(frame.items())
        for day, value in sorted(prices.items())
    ]
    write_csv("extracted_prices.csv", raw)
    manifest = [
        {
            "file": f"sources/{key}.pdf",
            "url": BASE_URL + source,
            "sha256": hashlib.sha256((SOURCES / f"{key}.pdf").read_bytes()).hexdigest(),
            "regions": len(frames[key]),
            "price_rows": sum(map(len, frames[key].values())),
        }
        for key, source in FILES.items()
    ]
    write_csv("source_manifest.csv", manifest)
    print(f"Extracted {len(raw)} prices from {len(manifest)} source files.")


if __name__ == "__main__":
    main()
