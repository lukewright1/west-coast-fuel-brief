"""Fill in Brent and WTI daily closes from a free quote site, marked unverified.

Days already confirmed from CME's own settlement pages (source "cme") are never
overwritten. Each run also prints how the quote site compares with those
confirmed days, so drift is visible in the job log.
"""
import datetime, json, os, sys, urllib.request

PATH = os.path.join(os.path.dirname(__file__), "..", "data", "settlements.json")
UA = {"User-Agent": "west-coast-fuel-brief (github.com/lukewright1/west-coast-fuel-brief)", "Accept": "application/json"}
SYMBOLS = {"brent": "BZ=F", "wti": "CL=F"}  # NYMEX Brent Last Day Financial and NYMEX WTI, front month


def closes(symbol):
    url = "https://query1.finance.yahoo.com/v8/finance/chart/%s?range=1mo&interval=1d" % urllib.parse.quote(symbol)
    with urllib.request.urlopen(urllib.request.Request(url, headers=UA), timeout=40) as r:
        res = json.load(r)["chart"]["result"][0]
    off = res["meta"].get("gmtoffset", 0)
    out = {}
    for t, c in zip(res["timestamp"], res["indicators"]["quote"][0]["close"]):
        if c is not None:
            out[datetime.datetime.utcfromtimestamp(t + off).date().isoformat()] = round(c, 2)
    return out


def main():
    import urllib.parse  # noqa: F401  (used in closes)
    doc = json.load(open(PATH))
    rows = {r["date"]: r for r in doc["settlements"]}
    for r in rows.values():
        r.setdefault("source", "cme")  # everything on file before this job existed came from CME's pages
    try:
        got = {k: closes(s) for k, s in SYMBOLS.items()}
    except Exception as e:
        sys.exit("Quote site did not answer: %s" % e)

    # only take a day once New York has passed 5 p.m., so a half-finished session is never saved
    ny = datetime.datetime.utcnow() - datetime.timedelta(hours=5)
    last_ok = ny.date() if ny.hour >= 17 else ny.date() - datetime.timedelta(days=1)

    print("Comparison with days confirmed from CME:")
    for d in sorted(rows):
        if rows[d]["source"] == "cme" and d in got["brent"] and d in got["wti"]:
            print("  %s  Brent %.2f vs CME %.2f (%+.2f)   WTI %.2f vs CME %.2f (%+.2f)" % (
                d, got["brent"][d], rows[d]["brent"], got["brent"][d] - rows[d]["brent"],
                got["wti"][d], rows[d]["wti"], got["wti"][d] - rows[d]["wti"]))

    added = 0
    for d in sorted(set(got["brent"]) & set(got["wti"])):
        if d > last_ok.isoformat() or d < min(rows):
            continue
        if d in rows and rows[d]["source"] == "cme":
            continue
        new = {"date": d, "brent": got["brent"][d], "wti": got["wti"][d], "source": "unverified"}
        if rows.get(d) != new:
            rows[d] = new
            added += 1
            print("  saved %s as unverified: Brent %.2f, WTI %.2f" % (d, new["brent"], new["wti"]))
    doc["settlements"] = [rows[d] for d in sorted(rows)]
    doc["updated"] = max(rows)
    doc["source"] = "CME Group settlement pages where marked cme; free quote-site closes where marked unverified"
    json.dump(doc, open(PATH, "w"), indent=1)
    print("%d day(s) added or changed" % added)


if __name__ == "__main__":
    import urllib.parse
    main()
