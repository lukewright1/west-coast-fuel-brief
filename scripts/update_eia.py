"""Pull the EIA series the report uses and save them to data/eia.json.

Runs in GitHub Actions with the EIA_API_KEY secret. Each query is saved under
the name the page expects; a failed query is saved as {"error": "..."} so one
bad table never blocks the rest.
"""
import datetime, json, os, sys, urllib.error, urllib.parse, urllib.request

KEY = os.environ.get("EIA_API_KEY", "").strip()
KEEP = ("period", "series", "series-description", "duoarea", "product", "process", "units", "value")
QUERIES = {
    "spot":   ("petroleum/pri/spt",  "daily",   135, {}),
    "stocks": ("petroleum/stoc/wstk", "weekly", 420, {"duoarea": ["R50"], "product": ["EPM0", "EPD0", "EPJK", "EPC0"]}),
    "util":   ("petroleum/pnp/wiup", "weekly",  420, {"duoarea": ["R50"]}),
    "retail": ("petroleum/pri/gnd",  "weekly",  420, {"duoarea": ["Y05LA", "Y05SF", "Y48SE", "SCA", "R50", "NUS"], "product": ["EPMR", "EPD2D"]}),
    "fp1":    ("petroleum/pri/dfp1", "monthly", 800, {}),
    "fp2":    ("petroleum/pri/dfp2", "monthly", 800, {}),
    "rac":    ("petroleum/pri/rac2", "monthly", 800, {}),
    "sptm":   ("petroleum/pri/spt",  "monthly", 800, {"series": ["RWTC", "RBRTE"]}),
    "prod":   ("petroleum/crd/crpdn", "monthly", 800, {"duoarea": ["SCA"]}),
    "imp":    ("petroleum/move/wkly", "weekly", 420, {"duoarea": ["R50-Z00"], "product": ["EPC0"]}),
    # six years of commercial crude stocks, U.S. and West Coast, for the five-year-range chart
    "crude5": ("petroleum/stoc/wstk", "weekly", 2250, {"duoarea": ["NUS", "R50"], "product": ["EPC0"], "process": ["SAX"]}),
}


def fetch(route, freq, days, facets):
    start = (datetime.date.today() - datetime.timedelta(days=days)).isoformat()
    q = [("api_key", KEY), ("frequency", freq), ("data[0]", "value"),
         ("sort[0][column]", "period"), ("sort[0][direction]", "desc"),
         ("start", start[:7] if freq == "monthly" else start), ("length", "5000")]
    for name, values in facets.items():
        q += [("facets[%s][]" % name, v) for v in values]
    url = "https://api.eia.gov/v2/%s/data/?%s" % (route, urllib.parse.urlencode(q))
    try:
        with urllib.request.urlopen(url, timeout=60) as r:
            body = json.load(r)
    except urllib.error.HTTPError as e:
        detail = e.read().decode("utf-8", "replace")[:300]
        raise RuntimeError("HTTP %s: %s" % (e.code, detail.replace(KEY, "***")))
    if "response" not in body or "data" not in body["response"]:
        raise RuntimeError(str(body.get("error", "no data returned"))[:300])
    # EIA sends null where a figure is withheld; drop those rows
    return [{k: row[k] for k in KEEP if k in row} for row in body["response"]["data"] if row.get("value") not in (None, "")]


def main():
    if not KEY:
        sys.exit("EIA_API_KEY secret is not set")
    out, failed = {}, 0
    for name, args in QUERIES.items():
        try:
            out[name] = fetch(*args)
            print("%-7s %5d rows  %s" % (name, len(out[name]), args[0]))
        except Exception as e:  # keep going: one bad table must not block the rest
            failed += 1
            out[name] = {"error": str(e)}
            print("%-7s FAILED    %s -> %s" % (name, args[0], e))
    if isinstance(out.get("spot"), dict):
        sys.exit("Spot prices failed, leaving the existing data file untouched")
    path = os.path.join(os.path.dirname(__file__), "..", "data", "eia.json")
    with open(path, "w") as f:
        json.dump({"updated": datetime.datetime.utcnow().isoformat(timespec="minutes") + "Z", "data": out}, f, separators=(",", ":"))
    print("wrote data/eia.json, %d of %d queries failed" % (failed, len(QUERIES)))


if __name__ == "__main__":
    main()
