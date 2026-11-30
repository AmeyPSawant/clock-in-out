# Clock in / clock out

A two-button time clock that logs to a Google Sheet. Built for night shifts that cross midnight, and for two-week physical timesheets.

## Setup

1. Open the Google Sheet, then Extensions > Apps Script. Paste in `Code.gs` and save. Then open Project Settings (gear icon) > Script properties > Add script property, with name `PIN` and your PIN as the value.
2. Pick `setup` in the function dropdown and click Run. Approve access. This builds the `Timesheet` and `Totals` tabs and the 10-minute auto clock-out timer. If you ran an earlier version, the old tab is kept and renamed.
3. Deploy > New deployment > Web app. Execute as: Me. Who has access: Anyone. Deploy, then copy the web app URL.
4. Paste that URL into `API` in `config.js`. This is the only file you edit for the site.
5. Push to GitHub, then turn on GitHub Pages: Settings > Pages > Deploy from a branch > `main` / root.

After you change `Code.gs` later: Deploy > Manage deployments > edit > Version: New version.

## Timesheet tab

| Shift date | Weekday | Clock in | Clock out | Hours | Timesheet | Note |
|---|---|---|---|---|---|---|

- Times show as AM/PM only. Dates and Hours come from the real date and time stored underneath.
- A shift that crosses 12:00 AM gets one row per date. The first row ends at 12:00 AM and the next date starts at 12:00 AM.
- Timesheet is the two-week physical sheet (Monday to Sunday) that the shift started in, so a shift that starts on the last day of a sheet and ends after midnight stays on that sheet.
- A blank Clock out means the shift is open. To fix a missed punch, type the full date and time into Clock out.
- Forgot to clock out? After `AUTO_OUT_HOURS` (13) the shift closes at exactly that length, the rows turn yellow, and Note says "Automatic Clock Out - adjust times". Fix Clock out to the real time. If the real time was before midnight, delete the extra row.

## Totals tab

One row per physical timesheet with the total hours as hh:mm. Rows are added automatically.

## Website

- Clock in is greyed out while a shift is open, and Clock out is greyed out otherwise. This follows the sheet, so it holds after a reload or on another device.
- The page shows three short lines: Timesheet, Clock in and Clock out. Clock out fills in when you clock out. After a reload while clocked out, it just says Not clocked in.
- A reminder checklist appears above the buttons on the last day (Sunday) of each timesheet, with the dates for the next one. It stays until you tick it. Once ticked, it shows as ticked for the rest of that day, then hides until the next one.
- Timesheet cycle: two weeks, Monday to Sunday, starting 11/30/2026 (see `ANCHOR` in both files).
- Every device shows the same state, because it lives in the sheet. The page re-checks when you return to the tab and every 30 seconds while it is open and visible. Each new device asks for the PIN once.
- The reminder tick is shared too, so ticking it on one device ticks it everywhere.
