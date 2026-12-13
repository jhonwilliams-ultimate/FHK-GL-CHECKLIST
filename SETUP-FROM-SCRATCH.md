# FHK GL Trip Checklist — set up from scratch

Use this to rebuild the whole system on a new Google account and any web host.

## What is in this package

| File | What it is |
|---|---|
| `index.html` | GL checklist site (what GLs open on their phone) |
| `admin.html` | Admin panel (PIN protected) |
| `schedule.js` | Starting GL list and tour schedule (used once to fill an empty sheet, and as an offline fallback) |
| `assets/fhk-logo.svg`, `assets/fhk-icon.svg` | Logo and app icon |
| `apps-script/Code.gs` | The office script: receives ticks, writes the Google Sheet, logins, leaderboard |
| `SETUP.md` | Day-to-day guide: verifying, managing GLs, schedule, PINs, group names |
| `data/FHK GL Trip Records backup <date>.xlsx` | Backup of all records from the Google Sheet (in the full package only) |

The two HTML pages are static files: they work on any web host (GitHub Pages, Netlify, Cloudflare Pages, Vercel, your own server). Everything they save goes to the Google Sheet through the Apps Script web app.

## 1. Create the Google Sheet

1. Sign in to the Google account that will own the records. Go to **sheets.new** and name the sheet **FHK GL Trip Records**.
2. Copy the sheet's ID from its address: `https://docs.google.com/spreadsheets/d/`**`THIS-PART`**`/edit`.

## 2. Create the Apps Script

1. Go to **script.google.com → New project**. Name it **FHK GL Checklist Receiver**.
2. Delete everything in `Code.gs`, paste the contents of `apps-script/Code.gs`, and save.
3. Near the top, replace the value of `SHEET_ID` with the ID from step 1.2.
4. **Project Settings → Script properties → Add property**:
   - `DASH_PIN` = the Admin panel PIN you want management to use (digits).
   - Leave `GL_AUTH`, `AUTH_SECRET` and `CHECKLIST` alone: the script creates them itself.
5. In the function list choose **setup** and click **Run**. Approve the permissions (Advanced → Go to project → Allow). This creates the tabs: Leaderboard, Trips, Activity log, Trip reports, GL list, Schedule.
6. **Deploy → New deployment → Web app**:
   - Execute as: **Me**
   - Who has access: **Anyone**
   - Deploy, then copy the **Web app URL** (ends in `/exec`).

## 3. Connect the pages to the script

Paste the Web app URL into both pages:

- `index.html`: the line `const ENDPOINT="…";`
- `admin.html`: the line `const API="…";`

## 4. Put the pages online

Upload all the files and folders (`index.html`, `admin.html`, `dashboard.html`, `schedule.js`, `sw.js`, `manifest.webmanifest`, `admin.webmanifest`, `assets/`), keeping the same folder layout, to any static host. Examples:
- **GitHub Pages:** push to a repo, then Settings → Pages → Deploy from branch `main`, folder `/ (root)`.
- **Netlify / Cloudflare Pages:** drag and drop the folder.

The site must be served over **https**.

## 5. First run

1. Open `admin.html` (the Admin panel), enter the `DASH_PIN`. On first load it fills the empty GL list and schedule from `schedule.js`.
2. **Manage GLs:** check the names, then **Set PIN** for every active GL and share each PIN privately.
3. Open `index.html` on a phone, log in as a GL and tick one item. It should show "Connected to FHK Office sheet", and the GL's own trip tab appears in the sheet.

## Restoring your data from a backup

The backup file `FHK GL Trip Records backup <date>.xlsx` holds every tab: Leaderboard, Trips, Activity log, Trip reports, GL list, Schedule and one tab per GL trip with the GL's ticks and the Admin "Verified by Admin" ticks.

1. In Google Drive: **New → File upload**, pick the .xlsx, then open it and **File → Save as Google Sheets**. Use that new sheet's ID as `SHEET_ID` in step 2.3 (skip creating an empty sheet in step 1).
2. After pasting `Code.gs` and adding `DASH_PIN`, run **restoreAfterImport** once (instead of `setup`). Excel cuts tab names to 31 characters; this gives each GL trip tab its full name back and rebuilds the verified-points and leaderboard formulas.
3. Continue with step 2.6 (deploy) onwards.

Not inside the backup (set again on the new setup): the Admin panel PIN and each GL's PIN. GLs keep their ticks; they only need to log in again with the new PIN.

## Updating the script later

After any change to `Code.gs`: save, then **Deploy → Manage deployments → Edit (pencil) → Version: New version → Deploy**. This keeps the same Web app URL, so the pages need no change.

## Keep private

- The Admin PIN (`DASH_PIN`) and the Script properties `GL_AUTH` and `AUTH_SECRET`.
- Share only the GL checklist page with GLs; the Admin panel link and PIN with management only.
