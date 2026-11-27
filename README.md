# Weight Tracker

A private iPhone home-screen app for RENPHO weigh-ins. This repository holds only the static app and the Apps Script source. It contains no weigh-in data, no secret key, and no spreadsheet ID.

**Live app:** https://mikegardineremail-alt.github.io/weight-tracker/

The Google Sheet stays private. A small Apps Script bound to that sheet serves history and a summary behind a long secret key. The phone app stores the web app URL and key only in the device’s localStorage.

Goal weight is read from the sheet’s “Goal weight” cell and falls back to 85 kg if that cell is missing. Per-measure goals come from the sheet’s Goals tab. Times and calendar days use Australia/Perth.

## On the iPhone

1. Open the live app in Safari.
2. Share → Add to Home Screen.
3. Paste the Apps Script web app URL (`…/exec`) and the secret key, then Save. They stay on this phone.

## Apps Script source

The files in `apps-script/` are meant to be pasted into a script bound to the private sheet (Extensions → Apps Script), then deployed as a web app:

- Execute as: Me
- Who has access: Anyone (the key is the gate)

Raw files for pasting:

- https://raw.githubusercontent.com/mikegardineremail-alt/weight-tracker/main/apps-script/Code.gs
- https://raw.githubusercontent.com/mikegardineremail-alt/weight-tracker/main/apps-script/Import.gs
- https://raw.githubusercontent.com/mikegardineremail-alt/weight-tracker/main/apps-script/appsscript.json

`doGet` reads the Goal weight cell and the Goals tab, and computes the summary from the Data tab. `Import.gs` installs a daily 7:30 am Perth trigger that imports the newest `RENPHO Health*.csv` from Drive, keeping the earliest reading per day. New dates are appended; for a date already on the sheet, only blank cells are filled and non-blank cells are never overwritten.

The phone app has an **Import now** button that calls `doGet?action=import` with the key already stored on the phone. An iPhone Shortcut can push weight, BMI, body fat % and lean mass to `doGet?action=push` (a later full export fills any remaining blank cells on that day). Import-only and push-only keys live in Script Properties and are never committed here.

## What the app shows

- **Headline:** 7-day average, latest weigh-in, change versus last week, 28-day pace, kilograms still to the sheet’s goal weight, projected date if losing.
- **Chart:** daily dots, 7-day average line, dashed goal line, range pills (1M / 3M / 6M / All), finger scrub. Tapping a Body goals row charts that measure.
- **Body goals:** one row per measure from the Goals tab, with a left-to-right progress bar and a label that shows direction (down arrow + “to lose”, or up arrow + “to gain”).
- **Stale flag:** amber when the last weigh-in is more than two days old.

The service worker caches the app shell only, never API responses (and never a URL that contains `key=`).
