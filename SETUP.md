# FHK GL Trip Checklist — Setup

Live site: https://jhonwilliams-ultimate.github.io/FHK-GL-CHECKLIST/

## Status
- Google Sheet: **FHK GL Trip Records** (owner: shokathuzefa@gmail.com) — https://docs.google.com/spreadsheets/d/1uqy8CWvUoRrSlyoAHrmiGuePV303bvZPeyQOA3VSJ8M/edit
- Apps Script project: **FHK GL Checklist Receiver** (standalone, linked by SHEET_ID)
- Web app deployed and connected in `index.html` (ENDPOINT). Sections 2–3 below are already done.

## Admin verification & leaderboard
- Each GL tab: column A **Done by GL** (filled by the site), column B **Verified by Admin** (Admin ticks in the sheet — never overwritten by the site).
- Row colours: green = ticked by GL and verified · orange = ticked by GL, waiting for Admin · grey = not done.
- 1 point per checkpoint only when both are ticked (max 83 per trip). Shown live in the **Leaderboard** tab, the Trips tab (Verified points / Pending verification / Verified %), and the dashboard Leaderboard.

## Managing Group Leaders
- Dashboard → GL performance → **Manage GLs**: add, edit (rename), remove, restore. Needs the dashboard PIN.
- The list lives in the sheet's **GL list** tab and feeds the GL checklist dropdown (schedule.js is only the offline fallback / first seed).
- Rename updates the dropdown, schedule display, dashboard, leaderboard, and the GL's rows in Trips, Activity log, Trip reports and their tab names. Phones still using the old name are moved to the new name automatically.
- Remove hides the GL from the dropdown; past trips and scores stay. Restore brings them back.

## Editing the tour schedule
- Dashboard → Schedule check → **Add tour**, or **Edit** on any row: travel date, tour days, Hijri date, bus, Tour (name), GL and an optional alternate GL ("A or B"). Delete is on the edit form.
- Stored in the sheet's **Schedule** tab. The GL checklist site and the dashboard read it live (schedule.js is only the first seed / offline fallback).
- Renaming a GL in Manage GLs also updates their name in the Schedule tab.

## Group name (GL site)
GLs no longer type a tour name. After logging in, the **Group name** dropdown lists only the tours assigned to them in the schedule (from 14 days ago onward), named **TOUR · DD MON YYYY · BUS · nD** (e.g. `KUN · 24 DEC 2026 · B-2 · 5D`). Picking one fills the travel date and tour days. When management edits that tour in the dashboard (tour, date, bus, days), the GL's trip updates within a minute and the new name is sent to the sheet. If the tour is moved to another GL or deleted, the GL sees a warning under the dropdown.

## Changing the checklist
- Edit the items in `index.html`. Item texts must stay unique (ticks are matched by item text).
- The script keeps the newest checklist it has seen (Script properties → `CHECKLIST`). When a GL phone with the new site sends its first update, every existing GL tab gets the new rows automatically, keeping all GL and Admin ticks. Phones still on an old cached page are mapped onto the new list, so tabs never lose rows.

## Management dashboard
- Address: https://jhonwilliams-ultimate.github.io/FHK-GL-CHECKLIST/dashboard.html
- Protected by a PIN. The PIN is stored only in the Apps Script project (Project Settings → Script properties → `DASH_PIN`), never in this repo. Change it there to change the PIN.
- GL names and the schedule are shared by both pages in `schedule.js`.

## 1. Turn on GitHub Pages (once)
Repo → **Settings → Pages** → Source: **Deploy from a branch** → Branch: **main**, folder **/ (root)** → **Save**.
The site is live in about 1 minute at the address above.

## 2. Create the office Google Sheet (once)
1. Go to **sheets.new** while signed in to the FHK Google account. Name it **FHK GL Trip Records**.
2. **Extensions → Apps Script**. Delete everything in `Code.gs`, paste the contents of `apps-script/Code.gs` from this repo, then click **Save**.
3. In the function list at the top, choose **setup**, then click **Run**. Approve the permissions (Advanced → Go to project → Allow).
   This creates three sheets: **Trips**, **Activity log** and **Trip reports**.
4. Click **Deploy → New deployment** → type **Web app**.
   - Execute as: **Me**
   - Who has access: **Anyone**
   - Click **Deploy** and copy the **Web app URL** (it ends in `/exec`).

## 3. Connect the site to the sheet (once)
Open `index.html`, find this line near the top of the script:

```js
const ENDPOINT="";
```

Paste the Web app URL between the quotes, then commit. Done.

The trip card on the site then shows **"Connected to FHK Office sheet"** with a green dot.

## What the office sees
| Sheet | Contents |
|---|---|
| Trips | One row per GL trip: GL, tour name, days, departure, % complete, checkpoints (x/16), photos (x/9), last item ticked, report submitted time, link to the GL's tab |
| *GL name · travel date* | One tab per GL trip with the full checklist: ticked items green with a check mark and time, not-done items grey |
| Activity log | Every tick and untick, with Kuwait time and phone time |
| Trip reports | Final report from each GL: score, items not ticked, the time of every checkpoint |

To download as Excel: **File → Download → Microsoft Excel (.xlsx)**.

## Updating
- **GL list:** edit the `GLS=[...]` line in `index.html`.
- **Schedule:** edit the `SCH=[...]` list in `index.html`.
- **Changing the Apps Script later:** use **Deploy → Manage deployments → Edit → Version: New version**. This keeps the same URL.

## Notes
- If a GL has no internet, ticks wait on the phone and send automatically when they are back online.
- Anyone with the site link can pick a GL name, so share the link only with GLs.

## GL login (personal PIN)

Each Group Leader logs in to the checklist site with their name and a personal 4–6 digit PIN.
The office script only accepts ticks and reports from a logged-in GL, and only for their own trips.

- **Set or reset a PIN:** dashboard → GL performance → Manage GLs → *Set PIN* / *Reset PIN*. Share the PIN with the GL privately. Saving a PIN signs out every phone that GL uses.
- **Change PIN (GL):** on the checklist site, tap *Change PIN* next to their name (current PIN, then the new one twice). Their other phones are signed out.
- **Lost phone:** Manage GLs → *Log out phones*. The PIN stays the same.
- **Wrong PIN:** after 5 wrong tries the GL is locked out for 15 minutes (or until management resets the PIN).
- PINs are never stored in the sheet: only salted hashes, in the Apps Script project's Script properties (`GL_AUTH`), with the signing key in `AUTH_SECRET`. Do not share or edit those two properties.
- A GL with no PIN yet cannot send updates. Set PINs for all active GLs before their next tour.
