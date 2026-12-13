# FHK GL Trip Checklist — Guide

**One site, one app for everyone:** https://fhk-gl-trips.vercel.app/

Hosted on Vercel (project `fhk-gl-trips`, team Shokat's), linked to this GitHub repo: every push to `main` goes live automatically within about a minute. The old GitHub Pages address (https://jhonwilliams-ultimate.github.io/FHK-GL-CHECKLIST/) still works as a backup; both read the same records.

The site opens on a login screen with two tabs:

| Tab | Who | Credentials |
|---|---|---|
| **Group Leader** | Each GL | Their name + personal 4–6 digit PIN (set by FHK Office in Manage GLs) |
| **Admin** | FHK Office | The Admin PIN (Script properties → `DASH_PIN`) |

A GL sees only their own checklist and tours. The Admin tab opens the Admin panel. A device stays logged in until **Log out**. Old links (`admin.html`, `dashboard.html`) still work and go through the same login.

## Installing the app
- **Android (Chrome):** open the address and tap **Install** in the bar at the bottom (or Chrome menu → *Install app*).
- **iPhone (Safari):** open the address, tap **Share** → **Add to Home Screen**.
- **Laptop (Chrome / Edge):** the install icon in the address bar.

The app (**FHK GL Trips**) opens full-screen from the home screen, loads without internet, and updates itself whenever the site changes. Ticks made offline wait on the phone and send automatically once online.

## Everything is done in the Admin panel

The Admin panel works like an app: a menu on the left (on phones, tap **☰ Menu**) with Overview, Verify ticks, Needs attention, On tour now, Leaderboard, Schedule, Group Leaders and Recent activity. Tap one and only that page opens.
Nobody needs to open the Google Sheet. It stays in the background as the free storage.

- **Overview & Needs attention:** tours without a checklist, quiet GLs on tour, missing trip reports, low checklists, and every trip with ticks **waiting for your verification** (tap to open it).
- **Verify ticks (easiest):** open **Verify ticks** in the left menu (the number shows how many ticks are waiting), then tap a GL card. You see their trips, big counts (*Waiting for you / Verified / Not ticked by GL*) and each ticked item with a large **Verify** button. **Verify all … waiting** at the bottom does the rest. Tap a verified item to undo. Tabs show *Waiting*, *Verified*, *Not ticked* or *All*.
- **Verify a trip (detailed view):** open any trip (from Needs attention, On tour now, Leaderboard or GL performance). Each item has a **GL** box (ticked by the GL) and an **Admin** box. Tap the Admin box to verify that item (tap again to undo), or use **Verify section** / **Verify all**. Only verified items score points.
- **Trip report:** shown at the top of each trip: items done, checkpoints, photos, items not ticked and the checkpoint times.
- **Leaderboard:** 1 point per item ticked by the GL **and** verified by Admin (max 83 per trip). *GL standings* adds up all of a GL's trips; *Each trip separately* ranks single trips.
- **Schedule check:** **Add tour** or **Edit** a tour (date, days, Hijri date, bus, tour name, GL and an alternate GL). Changes reach the GLs within a minute.
- **GL performance → Manage GLs:** add, rename, remove or restore GLs; **Set PIN / Reset PIN** for each GL; **Log out phones** for a lost phone.
- **Recent activity:** every tick and untick, newest first, searchable. Tap a line to open that trip.
- **Backup:** downloads every record as one Excel file (`FHK GL Trip Records backup <date>.xlsx`). Take one regularly and keep it safe.

The Admin PIN is stored only in the Apps Script project (Project Settings → Script properties → `DASH_PIN`). Change it there. 10 wrong Admin PIN tries lock the Admin login for 15 minutes.

## Group Leader view
- **Login:** each GL logs in with their name and personal 4–6 digit PIN (set by the office). They can **Change PIN** themselves. Five wrong tries lock the login for 15 minutes.
- **Group name:** a dropdown of only the tours assigned to that GL, named **TOUR · DD MON YYYY · BUS · nD** (e.g. `KUN · 24 DEC 2026 · B-2 · 5D`). Picking one fills the travel date and days. Office edits to that tour update the GL's trip automatically; a tour moved to another GL or deleted shows a warning.
- The office script accepts ticks and reports only from the logged-in GL, for their own trips.
- **New trip** clears only that phone; everything already sent stays in the records.

## Changing the checklist
- Edit the items in `index.html`. Item texts must stay unique (ticks are matched by item text).
- The script keeps the newest checklist it has seen (Script properties → `CHECKLIST`). When a GL phone with the new site sends its first update, every existing trip gets the new rows automatically, keeping all GL and Admin ticks.

## Behind the scenes (for whoever maintains it)
- **Storage:** Google Sheet **FHK GL Trip Records** (owner: shokathuzefa@gmail.com), one tab per GL trip plus Leaderboard, Trips, Activity log, Trip reports, GL list and Schedule. Admin verifications made in the panel are written to the "Verified by Admin" column.
- **Office script:** Apps Script project **FHK GL Checklist Receiver** (`apps-script/Code.gs`), deployed as a Web app. Its URL is in `index.html` (`ENDPOINT`) and `admin.html` (`API`).
- **After changing `Code.gs`:** save, then **Deploy → Manage deployments → Edit (pencil) → Version: New version → Deploy**. This keeps the same URL.
- **App files:** `manifest.webmanifest` (the app), `sw.js` (offline helper; raise `CACHE` to `fhk-v2`, `fhk-v3`… if phones ever keep an old version), icons in `assets/app/`, Excel library in `assets/vendor/`.
- **Secrets:** PINs are never stored in the sheet — only salted hashes in Script properties (`GL_AUTH`), with the signing key in `AUTH_SECRET`. Do not share or edit those.
- **Rebuilding from scratch** on a new account or host: see `SETUP-FROM-SCRATCH.md`.
