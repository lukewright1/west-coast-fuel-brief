# West Coast Fuel Market Brief

A single-page West Coast fuel and crude market report built from public data. It is not an industry price benchmark.

- `index.html` is the report. GitHub Pages serves it.
- `data/settlements.json` holds the daily Brent and WTI futures settlements the page shows.
- `data/eia.json` holds EIA prices, inventories and retail data. The scheduled job in `.github/workflows/update-data.yml` refreshes it using the `EIA_API_KEY` repository secret.
- Without `data/eia.json`, the page falls back to asking for an EIA API key in the browser.
