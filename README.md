# Private Tree Registration App – Nepal

Field app and monitoring dashboard for registering trees on private land: owner and parcel details, GPS boundary, every tree with an ID, species, size, height and location, consent, and automatic storage in the registry's Google Drive with a PDF report e-mailed to the registrant.

Built from the *Tree Registration APP Guideline* (Department of Forests and Soil Conservation / CMRFC).

## Try it

| What | Link |
|---|---|
| Web field app (test version, works on a phone with GPS) | https://paswanpramesh-maker.github.io/tree-registration-app/ |
| Dashboard (demo data, or your own test entries from the same browser) | https://paswanpramesh-maker.github.io/tree-registration-app/dashboard.html |
| Kobo form built by CI (upload to KoboToolbox) | https://paswanpramesh-maker.github.io/tree-registration-app/Tree_Registration_XLSForm.xlsx |

On the test site nothing leaves your device until `web/config.js` holds the registry address.

## Parts

| Folder | Contents |
|---|---|
| `build/` | `data.py` (provinces, 77 districts, 67 species in English/Nepali/scientific), `consent.py` (consent text EN/NE), `build_form.py` (makes the KoboToolbox XLSForm), `build_ref.py` (makes `apps_script/Reference.gs`), `build_site.py` (makes the GitHub Pages site) |
| `apps_script/` | Backend for the Google account `cm.redd2026@gmail.com`: `Code.gs`, `Reference.gs`, `Dashboard.html`, `appsscript.json` |
| `web/` | Web field app (`index.html`) and its registry settings (`config.js`) |
| `test/` | Backend tests with mocked Google services, browser end-to-end test of the web app |
| `.github/workflows/` | CI: builds the form, validates it with ODK Validate, runs all tests, publishes the site |

## How data flows

```
KoboCollect / Enketo form ──REST service──┐
                                          ├─► Apps Script doPost ─► Queue (Drive) ─► processQueue (every 5 min)
Web field app (this site) ──POST──────────┘        │                                   │
                                                    │      Tree IDs (district + municipality letters, numbered per municipality)
                                                    │      Drive folder per parcel · master Google Sheet
                                                    │      CSV + GeoJSON dataset · PDF report · e-mail with PDFs
                                                    └─► doGet: dashboard · JSON · GeoJSON for QGIS (key protected, no personal data)
```

## Deploy

1. **Kobo form**: download the XLSForm above (or build it: `python build/build_form.py form.xlsx`), upload it to KoboToolbox under the registry account and deploy.
2. **Backend**: in the registry Google account, create an Apps Script project, paste the four files from `apps_script/`, run `setup()`, fill the Script properties (KOBO_SERVER, KOBO_TOKEN, KOBO_ASSET_UID, ADMIN_EMAIL), run `installTriggers()`, deploy as Web app (execute as me, access: anyone).
3. **Connect Kobo**: Kobo project → Settings → REST Services → endpoint `<web app URL>?key=<WEBHOOK_KEY>`, type JSON.
4. **Optional – connect this web app**: put the web app URL and `WEBFORM_KEY` in `web/config.js` and push; CI republishes the site.
5. **Dashboard**: `<web app URL>?key=<DASHBOARD_KEY>`, or `https://paswanpramesh-maker.github.io/tree-registration-app/dashboard.html?key=<DASHBOARD_KEY>` once `config.js` is filled.

The full step-by-step guide with monitoring routine is the Google Doc *Tree Registration App – Deployment and Monitoring Guide* in the project Drive folder.

## Run the checks locally

```bash
pip install openpyxl pyxform playwright && python -m playwright install chromium
python build/build_form.py form.xlsx && xls2xform --odk_validate form.xlsx form.xml
node test/run.js
python build/build_site.py && python test/e2e.py /tmp/p.json && node test/web_payload.js /tmp/p.json
```

## Known limits

- Phone login identifies the user; it is not verified by SMS (KoboToolbox has no OTP).
- Municipality is typed in English; the official list of 753 local levels should replace it as a dropdown.
- Volume is a screening estimate: 0.5 × basal area × height. Replace with the agency's species equations for carbon reporting.
- The consent text needs review by the ministry's legal section before field use.
