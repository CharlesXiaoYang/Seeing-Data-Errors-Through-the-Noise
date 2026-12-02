"""Download the datasets into data/raw/ (run once).

* Tax: dirty and clean CSVs of the BART-generated tax benchmark, as distributed with Raha (BigDaMa/raha on GitHub).
* NYC 311: per (incident_zip, borough) record counts for service requests created in 2023 and in 2024, from the NYC
  Open Data Socrata API. Only the aggregates are downloaded, which is all the count-level simulation needs. The 2023
  counts build the reference table (each ZIP's majority borough); the 2024 counts are the users' data.
"""
import json
import os
import urllib.parse
import urllib.request

HERE = os.path.dirname(os.path.abspath(__file__))
RAW = os.path.normpath(os.path.join(HERE, "..", "..", "data", "raw"))

TAX = "https://raw.githubusercontent.com/BigDaMa/raha/master/datasets/tax/{}.csv"


def nyc_url(year):
    return "https://data.cityofnewyork.us/resource/erm2-nwe9.json?" + urllib.parse.urlencode({
        "$select": "incident_zip, borough, count(*) as n",
        "$where": f"created_date between '{year}-01-01T00:00:00' and '{year}-12-31T23:59:59'",
        "$group": "incident_zip, borough",
        "$limit": "50000",
    })


def fetch(url, path):
    if os.path.exists(path):
        print("exists", path)
        return
    os.makedirs(os.path.dirname(path), exist_ok=True)
    req = urllib.request.Request(url, headers={"User-Agent": "cas764-course-project"})
    with urllib.request.urlopen(req, timeout=300) as r, open(path, "wb") as fh:
        fh.write(r.read())
    print("saved", path, os.path.getsize(path), "bytes")


def main():
    for name in ("clean", "dirty"):
        fetch(TAX.format(name), os.path.join(RAW, "tax", f"{name}.csv"))
    for year in (2023, 2024):
        path = os.path.join(RAW, "nyc311", f"zip_borough_{year}.json")
        fetch(nyc_url(year), path)
        rows = json.load(open(path))
        print(f"NYC 311 {year} groups:", len(rows), "records:", sum(int(r["n"]) for r in rows))
    with open(os.path.join(RAW, "SOURCES.md"), "w") as fh:
        fh.write("# Data sources\n\n"
                 f"- Tax (clean/dirty): {TAX.format('clean')} and {TAX.format('dirty')}\n"
                 f"- NYC 311 2023 aggregate (reference table): {nyc_url(2023)}\n"
                 f"- NYC 311 2024 aggregate (users' data): {nyc_url(2024)}\n")


if __name__ == "__main__":
    main()
