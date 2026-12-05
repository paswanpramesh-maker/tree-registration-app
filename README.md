# Private Tree Registration App – Nepal

A phone app (runs in the browser, installable, works offline) for registering trees on private land, with a monitoring dashboard. No KoboToolbox or other paid service is needed.

- **Field app:** https://paswanpramesh-maker.github.io/tree-registration-app/
- **Dashboard (login required):** https://paswanpramesh-maker.github.io/tree-registration-app/dashboard.html
- **Privacy policy:** https://paswanpramesh-maker.github.io/tree-registration-app/privacy.html

## What the app does

1. Login with mobile number and name, choice of English or Nepali.
2. Owner and land details (province → district list, municipality, ward, citizenship no., kitta no., area in ropani/aana/bigha/kattha/dhur/m²/ha/acre).
3. Photos or PDFs of citizenship and lalpurja.
4. Parcel boundary, corner by corner. Each point can come from:
   - **GPS** – the app takes several readings and averages the best ones, showing accuracy;
   - **the map** – tap the corner on satellite imagery (or street map), or move the map so the + sits on the corner;
   - **typed coordinates** – latitude/longitude or **UTM (WGS84, zone 44N/45N)**.
   Points can be dragged on the map to correct them. Every point shows lat/long, UTM and a Google Maps link.
5. Trees: location (same three ways), species from a dropdown of 67 Nepali species or "Other" with a typed name, girth/diameter in cm/inch, height in m/ft, optional photo. The user marks each tree inside or outside the boundary; the map only suggests, because GPS can be several metres off in the hills. DBH and stem volume are calculated on the spot.
6. Generate dataset → table plus CSV and GeoJSON downloads (Tree ID, species, size, height, volume, lat/long, UTM, location source, boundary points).
7. Short consent (English/Nepali), optional e-mail for the report (empty = registry office only), submit.

Without internet the submission is kept on the phone and sent automatically when the phone is back online. Map tiles already viewed stay available offline.

## Where the data goes

```
Field app (phone) ──POST──► Google Apps Script web app (account paswanpramesh1@gmail.com)
                              ├─ final Tree IDs: district + municipality letters + number per municipality (MB-0001)
                              ├─ Drive folder per parcel, master Google Sheet (parcels, trees, log)
                              ├─ CSV + GeoJSON + PDF report, citizenship/lalpurja as PDF
                              ├─ e-mail to the address chosen in the app
                              └─ dashboard data (sign-in required, no personal data)
```

## Set up the registry (once)

The live registry runs as the Apps Script project **Tree Registry Backend** in paswanpramesh1@gmail.com.
To set it up again in another account:

1. script.google.com → New project. Paste `apps_script/Code.gs`, add script files `Auth` and `Reference`, add HTML file `Dashboard`, show and replace `appsscript.json`.
2. Run `setup` and allow the permissions. The log shows `WEBFORM_KEY` and the dashboard **master** password.
3. Run `installTriggers`.
4. Deploy → New deployment → Web app → Execute as: Me, Who has access: Anyone → copy the `/exec` URL.
5. Put the `/exec` URL and `WEBFORM_KEY` in `web/config.js` on both branches (`main` and `gh-pages`).

Without step 5 the app runs in test mode: submissions stay in the phone's browser.

## Dashboard accounts

- `master` sees everything, edits tree records (species, DBH, height, inside/outside boundary), opens the master sheet, and adds or removes **view-only** users.
- View-only users see the map, charts and tables and can download CSV/GeoJSON. They cannot edit.
- Everyone can change their own password. Lost master password: run `resetMasterPassword` in the editor and read the log.

## Android app

The Play Store app is a Trusted Web Activity built from the live site, so updates to the site reach the app without a new release. The package ID is `io.github.paswanpramesh_maker.treeregistry`.

## Files

| Path | Contents |
|---|---|
| `web/` | Field app: `index.html`, `geo.js` (UTM conversion, area, point-in-polygon), `sw.js` (offline), `manifest.webmanifest`, `icon.svg`, `privacy.html`, `config.js` (registry address) |
| `apps_script/` | Backend: `Code.gs`, `Auth.gs` (dashboard sign-in), `Reference.gs`, `Dashboard.html`, `appsscript.json` |
| `build/` | `data.py` (provinces, 77 districts, 67 species EN/NE/scientific), `consent.py`, `build_site.py` (builds the published site), `build_ref.py` (builds `Reference.gs`) |
| `test/` | Backend test with mocked Google services, browser end-to-end test |

## Run the checks

```bash
pip install playwright && python -m playwright install chromium
node test/run.js
python build/build_site.py && python test/e2e.py /tmp/p.json && python test/dash_e2e.py
```

## Notes

- Phone login identifies the user; it is not verified by SMS.
- Coordinates are WGS84. Nepal's cadastral maps use MUTM on the Everest datum; points copied from those maps need conversion first.
- Volume is a screening estimate: 0.5 × basal area × height. Replace with species equations for carbon reporting.
- The consent text cites the Privacy Act 2075, Forests Act 2076 and Electronic Transactions Act 2063 by name; have the legal section confirm it before wide use.
