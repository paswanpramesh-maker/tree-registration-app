# Private Tree Registration App – Nepal

A phone app (runs in the browser, installable, works offline) for registering trees on private land, with a monitoring dashboard. No KoboToolbox or other paid service is needed.

- **Field app:** https://paswanpramesh-maker.github.io/tree-registration-app/
- **Dashboard:** https://paswanpramesh-maker.github.io/tree-registration-app/dashboard.html

## What the app does

1. Login with mobile number, choice of English or Nepali.
2. Owner and land details (province → district list, municipality, ward, citizenship no., kitta no., area in ropani/aana/bigha/kattha/dhur/m²/ha/acre).
3. Photos or PDFs of citizenship and lalpurja.
4. Parcel boundary, corner by corner. Each point can come from:
   - **GPS** – the app takes several readings and averages the best ones, showing accuracy;
   - **the map** – tap the corner on satellite imagery (or street map), or move the map so the + sits on the corner;
   - **typed coordinates** – latitude/longitude or **UTM (WGS84, zone 44N/45N)**.
   Points can be dragged on the map to correct them. Every point shows lat/long, UTM and a Google Maps link.
5. Trees: location (same three ways), species from 67 Nepali species or "other", girth/diameter in cm/inch, height in m/ft, optional photo. DBH and stem volume are calculated on the spot. Trees outside the boundary are flagged.
6. Generate dataset → table plus CSV and GeoJSON downloads (Tree ID, species, size, height, volume, lat/long, UTM, location source, boundary points).
7. Consent (English/Nepali), e-mail choice, submit.

Without internet the submission is kept on the phone and sent automatically when the phone is back online. Map tiles already viewed stay available offline.

## Where the data goes

```
Field app (phone) ──POST──► Google Apps Script web app (account cm.redd2026@gmail.com)
                              ├─ final Tree IDs: district + municipality letters + number per municipality (MB-0001)
                              ├─ Drive folder per parcel, master Google Sheet (parcels, trees, log)
                              ├─ CSV + GeoJSON + PDF report, citizenship/lalpurja as PDF
                              ├─ e-mail to the address chosen in the app
                              └─ dashboard data / GeoJSON for QGIS (key protected, no personal data)
```

## Set up the registry (once, in cm.redd2026@gmail.com)

1. script.google.com → New project. Paste `apps_script/Code.gs`, add script file `Reference` (paste `Reference.gs`), add HTML file `Dashboard` (paste `Dashboard.html`), show and replace `appsscript.json`.
2. Run `setup` and allow the permissions. The log shows `WEBFORM_KEY` and `DASHBOARD_KEY`.
3. Run `installTriggers`.
4. Deploy → New deployment → Web app → Execute as: Me, Who has access: Anyone → copy the `/exec` URL.
5. Edit `web/config.js` in this repository: `backendUrl` = the `/exec` URL, `webFormKey` = WEBFORM_KEY. The site updates in about a minute.
6. Dashboard with live data: `…/dashboard.html?key=DASHBOARD_KEY` (or the Apps Script URL with `?key=DASHBOARD_KEY`).

Until step 5 is done the app works in test mode: everything runs, but submissions stay in the phone's browser.

## Files

| Path | Contents |
|---|---|
| `web/` | Field app: `index.html`, `geo.js` (UTM conversion, area, point-in-polygon), `sw.js` (offline), `manifest.webmanifest`, `icon.svg`, `config.js` (registry address) |
| `apps_script/` | Backend: `Code.gs`, `Reference.gs`, `Dashboard.html`, `appsscript.json` |
| `build/` | `data.py` (provinces, 77 districts, 67 species EN/NE/scientific), `consent.py`, `build_site.py` (builds the published site), `build_ref.py` (builds `Reference.gs`) |
| `test/` | Backend test with mocked Google services, browser end-to-end test |

## Run the checks

```bash
pip install playwright && python -m playwright install chromium
node test/run.js
python build/build_site.py && python test/e2e.py /tmp/p.json && node test/web_payload.js /tmp/p.json
```

## Notes

- Phone login identifies the user; it is not verified by SMS.
- Coordinates are WGS84. Nepal's cadastral maps use MUTM on the Everest datum; points copied from those maps need conversion first.
- Volume is a screening estimate: 0.5 × basal area × height. Replace with species equations for carbon reporting.
- The consent text needs review by the ministry's legal section before field use.
