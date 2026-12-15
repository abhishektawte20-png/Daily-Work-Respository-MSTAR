# Tracker on SharePoint (Excel for the web) - setup

**Not yet run in real Excel.** Test on `Daily_Update_Tracker_2027_DEMO.xlsx` first.

## How the workbook is organised
- **Each team has its own tab** (named after the lead). Researchers type their daily numbers there, on their own rows.
- **All_Teams** is the consolidated copy of every team. Nobody types there. It is refreshed by the *Refresh All Teams* script; Dashboard, Team_View and Due_Diligence read it.
- **Actions** is the control sheet: one yellow box per task (add joiner, remove leaver, move team, ...).
- **Control Panel** has health checks and a clickable list of all team tabs.

## One-time install (2 scripts, ~3 minutes)
Do this for each script. Open the workbook in Excel for the web, then:
1. **Automate -> New Script**. Click in the code pane, **Ctrl+A**, **Delete**.
2. Paste the whole script file, click the name at the top, rename it, **Save script**.

| File | Name it |
|---|---|
| `TrackerActions.ts` | **Tracker Actions** |
| `RefreshAllTeams.ts` | **Refresh All Teams** |
| `NonUpdaterAlert.ts` (optional, for alerts) | **Non-updater alert** |

Optional: in a script's `...` menu choose **Add button** to put a Run button on the sheet. Share a script with the workbook (`...` -> Share) so team leads see it.

## Daily use
- **Making a change:** Actions sheet -> fill ONE box (yellow cells only) -> **Automate -> Tracker Actions -> Run**. DONE/ERROR shows under the box. Several filled boxes all run.
- **Entering numbers:** open your team tab, fill the blue cells on your own rows.
- **Updating the dashboards:** **Automate -> Refresh All Teams -> Run** (about a minute). Or automate it below.

## Nightly refresh + not-updated alerts (Power Automate)
1. Power Automate -> **Scheduled cloud flow**, weekdays e.g. 18:00.
2. **Excel Online (Business) -> Run script**: this workbook, script *Refresh All Teams*.
3. Another **Run script**: *Non-updater alert*.
4. **Apply to each** on its `result` -> **Post message in Teams** / **Send an email (V2)** using `employee`, `lead`, `status`, `pendingDays`, `lastUpdate`.

## Limits (honest)
- Excel for the web cannot show pop-ups, so there is no "are you editing the right person?" warning. Team sheets lock the formulas (Review -> Unprotect Sheet has no password); Show Changes and version history show who typed what.
- A person who moves team keeps their old rows (greyed) on the old team's tab; new rows start on the new team's tab.
- People with no team lead have no team tab until you use MOVE TEAM / ADD JOINER to give them one.
- Dashboards show data as of the last refresh (Settings!B13).
