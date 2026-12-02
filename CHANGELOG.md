# Changelog

All notable changes to `swa_deals_gui.pyw` (formerly `swa_deals_gui.py`,
and before that `bwi_deals_gui.py`; and its companion script,
`build_bwi_deals.py`), newest first.

## 1.17.0 — Watched-routes filter
- **Show only price-watched routes:** a new checkbox next to the home-airport
  dropdown switches the table between the full fare list and just the
  destinations that have a price watch. A note beside it shows the count
  ("Showing 7 of 104 routes"), or says so when no watches are set for that
  airport yet.
- Sorting applies within what's shown. Adding or removing a watch while the
  filter is on updates the table immediately (a selected row stays selected and
  the scroll position is kept), and fetches/auto-refresh keep the filter on.
  Watched rows keep their bold blue text and red/green price colors.
- **Exports follow what's on screen:** with the filter on, the PDF and Excel
  exports contain only the watched routes. If nothing is shown, exporting
  explains why instead of producing an empty file.
- A watched route that Southwest has dropped from its fare list (it varies day
  to day) isn't shown, since there's no fare for it; it reappears if the route
  comes back. The toggle starts off on each launch.

## 1.16.1 — Fares load automatically at startup
- The app now fetches fares as soon as the window opens, so the table is filled
  without clicking **Fetch Latest Deals** (it used to open empty). Clicking Fetch
  yourself first doesn't cause a second fetch.
- If the network isn't back yet at launch (e.g. right after waking or logging in),
  there's no error popup: the status bar says it's retrying and it tries again every
  30 seconds until the first fares load. Any other failure (e.g. Southwest changing
  its site) still shows the error right away and isn't retried.

## 1.16.0 — Price links, hover hints, one chart per route
- **Open on Southwest.com:** the right-click menu on a row has a new option that
  opens Southwest's booking page for that route on the fare's departure date (a
  one-way, 1-passenger search — the same link the Telegram alerts and the
  flight-deals page's own "Book now" buttons use).
- **Hover hint on watched rows:** pause the mouse on a row that has a price watch
  and a small note shows your target price and the watch's status (e.g. "$39
  above target", "alert sent 10/12 15:00 at $79", or "alert failed"). It appears
  after a short delay, repositions near screen edges, and is dismissed when the
  pointer leaves, on any click or right-click, on scrolling, and when the watches
  or table change.
- **One price-history chart per route:** double-clicking (or "View Price History")
  on a route that already has its chart open brings that window to the front —
  restoring it if minimized — instead of opening a duplicate. A different route, or
  the same destination from a different home airport, still gets its own window.
- The "select a row first" message now uses a title that matches what you were
  trying to do, instead of always saying "Price watch".

## 1.15.0 — Watched rows stand out
- Rows with a price watch set now show in **bold blue** in the results table, so
  you can see at a glance which destinations you're watching.
- The styling only changes font and text color, so it combines with the red/green
  price-change highlights instead of replacing them (a watched row that dropped in
  price is green with bold blue text).
- Rows are restyled in place when you add or remove a watch, so your selection and
  scroll position are kept; sorting keeps the styling. A watch only marks rows for
  the home airport whose fares are on screen.
- The watch count next to the home-airport dropdown now reads "N price watches
  active (bold blue rows)".

## 1.14.0 — Background watcher
- **`swa_watcher.py`:** a headless checker that runs your price watches without
  the app open. Each run reads `settings.json`, fetches fares for each home
  airport that has a watch, records price changes in `price_history.db`, and
  sends Telegram alerts using the same rules as the app. It logs to
  `watcher.log` and supports `--dry-run` (send nothing, change nothing) and
  `--only-between START-END` (skip quietly outside those hours).
- **Scheduled task:** `install_watcher_task.ps1` installs a Windows task that
  runs the watcher hourly from 6:00 to 23:00 (18 runs a day) and wakes the PC
  from sleep to do it (`-Uninstall` removes it). It uses one daily trigger per
  hour rather than a single repeating trigger, because on the repeating form
  Windows armed a wake timer only for the next day's first run, so the PC never
  woke for the hourly ones. Verified: the PC woke itself from sleep at the top
  of the hour (wake source "Presume Wake Timer") and the watcher ran.
- **Failure heads-up:** if every fetch fails 3 runs in a row (e.g. Southwest
  changed its site) the watcher sends one Telegram message, and another when it
  recovers, so it can't fail silently.
- **Shared code:** the non-GUI logic (fetching, price history, settings,
  Telegram, and the price-watch alert rules) moved into `swa_core.py`, used by
  both the app and the watcher so they can't drift apart. `swa_deals_gui.pyw`
  now imports it, so keep the two files together. No change in app behavior.
- **No double alerts:** the app re-reads each watch's alert state from
  `settings.json` before checking, so a drop the watcher already alerted about
  isn't announced again. The watcher writes only alert-state changes, re-reading
  the file first, so it never overwrites watches you edit in the app.
- Saving `settings.json` now retries briefly if Windows reports "Access is
  denied" (another process holding the file for a moment), since the app and the
  watcher now share it.
- Added `test_wake.ps1`, a 5-minute diagnostic that checks whether the PC can
  wake itself from sleep. `watcher.log` and the watcher's state file are
  git-ignored.

## 1.13.0 — Price watches and Telegram alerts
- **Price watches:** set a target price for any destination (right-click a
  row, or select it and use the new **Alerts** menu). When that route's fare
  drops to *or below* the target, a Telegram message is sent with the route,
  price, departure date, and a direct booking link.
- **Alerts don't spam.** After an alert, the watch alerts again only if the
  price drops *further*, or after it has gone back above the target and dipped
  again (editing a target also re-arms it). A failed send isn't marked as sent
  and is retried on the next fetch; alerts are sent on a background thread so
  the window never freezes. A watch that's already at/below target alerts as
  soon as it's created.
- **Alerts > View Price Watches** lists every watch with its target, current
  price, and status (watching / alert sent / alert failed), and lets you edit or
  remove watches. A short status next to the home-airport dropdown shows the
  watch count, the last alert sent, or a failure.
- **Alerts > Telegram Setup** configures the bot: paste the bot token, **Detect
  Chat ID**, **Send Test Message**, and Save. Includes step-by-step
  instructions, and the token field is masked by default.
- **Channels and groups:** alerts can go to a channel or group (e.g. one shared
  with a partner), not just a private chat. Detect Chat ID now lists every chat
  the bot knows about (private chats, groups, channels — including a channel
  the bot was just added to) so you can pick the right one.
- Bot token, chat ID, and watches are stored in `settings.json`, written
  atomically; a corrupt file is kept as `settings.json.bad` rather than
  overwritten. The token is stored in plain text, so `settings.json*` is
  git-ignored.
- Price-watch checks apply per home airport, and the README documents setup.

## 1.12.0 — Price history and chart
- Prices are now saved locally to a small SQLite database
  (`price_history.db`, next to the script/exe) after every fetch. A route's
  price is only written when it differs from the last one stored for that
  route, so the file grows with price *changes*, not with every fetch. Each
  home airport keeps its own history, and a route's first fetch is saved as
  its starting point.
- Double-click any row to open a price-history chart for that route: a step
  line (a price holds until it changes) with labeled points, hover tooltips
  (price, date/time, departure date), and a summary of current / lowest /
  highest price. A dashed segment extends the latest price to today to show
  it's still current. Double-clicking a column header or empty space does
  nothing.
- The chart is drawn with Tkinter's built-in canvas, so there's no new
  dependency (matplotlib would have added ~30 MB to the .exe).
- The status bar reports how many prices were saved after each fetch, and a
  failure to write history never fails the fetch itself.
- Added a tip next to the auto-refresh controls pointing out the
  double-click, and `price_history.db` to `.gitignore`.

## 1.11.0 — Price-change column, network resilience, packaging
- Added a **Change vs. Last Fetch** column showing the dollar change per
  destination since the previous fetch (`+$10`, `-$10`, `$0`; blank when
  there's nothing to compare against). It's sortable like the other columns.
- Network resilience, aimed at the intermittent `getaddrinfo failed` (DNS)
  errors seen after standby or login, when Wi-Fi/VPN/DNS aren't back yet:
  - Each request now retries up to 4 times with a short pause before giving
    up. Only connection-level failures are retried; HTTP errors fail
    immediately.
  - Auto-refresh no longer pops up an error dialog on a connection failure.
    It shows a status-bar message and quietly retries every 30 seconds,
    leaving the last good data on screen. Manual fetches still show a dialog,
    now with a clearer message.
  - The home-airport list retries every 30 seconds if it can't load at
    startup, so the dropdown fills in without restarting the app.
  - Other errors (e.g. Southwest changing its site) still show immediately
    and are not retried.
- The status line (e.g. "Loaded N destinations…") now sits at the bottom of
  the window instead of above the table.
- Window opens wider (1100px) so all columns are visible.
- Exports are saved next to the `.exe` when running as a PyInstaller build
  (previously they would have gone to a temp folder that's deleted on exit).
- Script file renamed `swa_deals_gui.py` → `swa_deals_gui.pyw`. On Windows,
  double-clicking a `.pyw` file runs it with `pythonw.exe`, which opens
  the GUI without a console window flashing up behind it. Command-line use
  still works: `python swa_deals_gui.pyw`.
- Updated `SWA Flight Checker.spec` to point at the new filename.

## 1.10.0 — Renamed to SWA Flight Checker
- App name changed from "BWI Flight Deals" to "SWA Flight Checker" (shown
  in the window title bar and the Help > About box), reflecting that it's
  no longer BWI-only since 1.9.0's home-airport picker.
- Script file renamed `bwi_deals_gui.py` → `swa_deals_gui.py` to match. Run
  it the same way, just with the new filename: `python swa_deals_gui.py`.

## 1.9.0 — Choose your home airport
- Added a "Home airport" dropdown, populated from Southwest's own list of
  origin markets (118+ airports) with a friendly "CODE — City, ST" label.
  Defaults to BWI and works immediately even before the full list finishes
  loading in the background.
- All the BWI-specific plumbing is now parameterized by the selected
  origin: distance column header, PDF/XLSX titles, and output filenames
  (`{CODE}_Flight_Deals.pdf` / `.xlsx`, so different home airports don't
  overwrite each other's exports).
- Price-change highlighting only compares fetches for the *same* home
  airport — switching origins doesn't produce misleading red/green rows
  by diffing unrelated routes.
- Renamed a couple of internal functions to match (`fetch_station_coords`
  → `fetch_station_directory`, `fetch_bwi_fares` → `fetch_fares`); no
  behavior change for BWI itself.

## 1.8.0 — About box
- Added a Help > About menu with the app name, version, a brief
  description, and the author's contact info.
- Window title now shows the app name and current version.
- `APP_NAME`/`APP_VERSION`/`APP_DESCRIPTION`/`AUTHOR_NAME`/`AUTHOR_EMAIL`
  are defined once near the top of the file — bump `APP_VERSION` there
  alongside new CHANGELOG entries.

## 1.7.0 — Auto-refresh
- Added a "minutes" input box and a Start/Stop Auto-Refresh button. When
  started, it fetches immediately and then re-fetches on that interval
  until stopped.
- Leaving the box blank and clicking Start is a no-op (auto-refresh stays
  off) rather than an error — only an actual invalid value (non-numeric,
  or under a 1-minute floor meant to avoid hammering southwest.com) pops
  an error dialog.
- If a fetch is still in flight when the next interval fires, that tick is
  skipped instead of stacking up overlapping requests.
- The interval box is disabled while auto-refresh is running, and the
  scheduled job is cancelled cleanly on Stop or on window close.

## 1.6.0 — Price-change highlighting
- The app now remembers the previous fetch's prices by airport code. On the
  next fetch, each row is compared against it and highlighted:
  - red if the price went up
  - green if the price went down
  - no highlight if it's unchanged or wasn't in the previous fetch
- Status bar shows an "N up, N down, N unchanged" summary after the second
  fetch onward.

## 1.5.0 — City/State columns
- Split the single "Destination" column into separate **City** and
  **State** columns (state holds the country name for international
  destinations, since Southwest's data doesn't distinguish the two).
- Both columns are independently sortable, same as before.

## 1.4.0 — Miles per $ column
- Added a **Miles per $** column (distance ÷ price) to the GUI, PDF, and
  XLSX exports, so cheap-but-short and pricey-but-long routes are easy to
  tell apart from pure fare price.
- XLSX version is a live formula, not a hardcoded value.

## 1.3.0 — Click-to-sort columns
- Clicking any column header in the results table sorts by that column;
  clicking again reverses direction (▲/▼ shown in the header).
- Each row's price rank is now computed once at fetch time and stays
  attached to the row — sorting by another column no longer scrambles it.
- Fixed a latent bug where "Departing" dates were compared as bare
  "M/D" strings with no year, which sorted incorrectly once dates crossed
  a year boundary (e.g. December 2026 vs. January 2027). Dates are now
  kept as real `date` objects internally and only formatted for display.

## 1.2.0 — XLSX export
- Added "Export to XLSX" / "Open XLSX", producing the same styled workbook
  layout as `build_bwi_deals.py` (banded rows, live `RANK()` formula,
  summary block with formulas for count/min/max/average).

## 1.1.0 — PDF export GUI
- Initial Tkinter GUI: "Fetch Latest Deals" pulls live fares from
  southwest.com on a background thread, shows them in a table, and
  "Export to PDF" writes a formatted landscape table via reportlab.

## 1.0.0 — Live-fetch data pipeline (`build_bwi_deals.py`)
- Established the core data source: southwest.com's own
  `stations-data` bundle (airport lat/long) and the `lfma.js` file backing
  the flight-deals page (per-route price/date hashes), fetched with plain
  HTTP requests — no browser/JS execution needed.
- Computes great-circle distance from BWI to each destination and writes
  results to a styled XLSX.
