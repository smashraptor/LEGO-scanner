# Free LEGO Inventory Scanner (Android + iPhone → Google Sheets)

Everything is free: GitHub Pages (hosting), Google Sheets + Apps Script + Google sign-in, Rebrickable API, BrickLink API, UPCitemdb trial.

## Setup (~15 min, once)
1. **Sheet**: create a Google Sheet → Extensions > Apps Script → paste `Code.gs` → save → reload sheet → menu **LEGO > Set up**.
2. **API keys** (BrickLink is optional and can be skipped; type prices into the **My value** field, or paste values from a valuation site) (Apps Script > Project Settings > Script properties):
   - `REBRICKABLE_KEY` – rebrickable.com → account → Settings → API (free).
   - BrickLink (for 6-month sold avg price): register at bricklink.com/v2/api/register_consumer.page (free; needs a BrickLink account), then add `BL_CONSUMER_KEY`, `BL_CONSUMER_SECRET`, `BL_TOKEN`, `BL_TOKEN_SECRET`. Skip = price columns stay blank.
3. **Host the app**: put `index.html`, `manifest.json`, `sw.js` in a GitHub repo → Settings > Pages (https is required for the camera).
4. **Google sign-in**: console.cloud.google.com → new project → APIs & Services → enable *Google Sheets API* → OAuth consent screen (External, add yourself/family as Test users) → Credentials → OAuth client ID (Web) → Authorized JavaScript origin = `https://<you>.github.io`. Copy the Client ID.
5. On each phone open the page, paste Client ID + Sheet ID, sign in, then "Add to Home Screen". (Tip: share `https://…/#cid=XXX&sid=YYY` to pre-fill.)

## Use
Open the page → sign in → allow the camera → point at the box barcode. A popup appears with **Qty stepper, Status buttons, toggles** pre-set to your last choices → **Add** (or **Retry** to scan again). Scans queue on the phone; press **Sync** when done: they go to the Sheet, Name/Year/Pieces/Minifigs/6-mo avg sold prices fill in, and the **Collection** tab refreshes (search, status filter, click headers to sort, Export CSV).

## Customize fields
Edit the **Config** tab: Field | Type (text/number/select/date) | Options | Default. New fields appear in the app on next load, and as new columns in Inventory automatically.

## Limits
- Box barcodes are EAN/UPC, not set numbers; no free database maps them reliably. UPCitemdb (≈100/day) is tried; unmatched rows say so and you type the set # (printed on the box) in column B.
- Google "testing" OAuth mode asks you to re-sign-in about weekly.
- Export to CSV: File > Download > CSV.

## Quick scan page (scan.html) -> Sheet
1. Apps Script: paste the latest `Code.gs`. Project Settings > Script properties > add `SCAN_TOKEN` = any password.
2. Deploy > New deployment > type **Web app** > Execute as **Me** > Who has access **Anyone** > Deploy (approve permissions). Copy the URL ending in `/exec`.
3. In scan.html tap **Sync to Sheet**, paste the URL and token once. Rows land in a **Scans** tab (ID, Scanned, Barcode, Qty, Status). Re-syncing never duplicates.
After editing Code.gs later: Deploy > Manage deployments > edit > New version.
