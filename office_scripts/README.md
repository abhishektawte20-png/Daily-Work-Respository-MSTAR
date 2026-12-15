# Daily Update Tracker 2027 - SharePoint setup, step by step

**Not yet run in real Excel.** Do every step on `Daily_Update_Tracker_2027_DEMO.xlsx` first. Then repeat with the clean file.

## What you get
| Colour | Tabs | Who |
|---|---|---|
| Green | Start Here, one tab per team lead, "Not assigned (Ramping pool)" | everyone (researchers type here) |
| Orange | Actions, Dashboard, Team_View, Due_Diligence, Ramping, Control Panel | team leads |
| Grey | Roster, Teams, Weightages, Base_Targets, Settings, Holidays, All_Teams, Calc, _Template | admin only (hide them) |

Researchers enter numbers on their team tab. **All_Teams** is a read-only consolidated copy, refreshed nightly (or on demand). The dashboards read All_Teams, so typing on a team tab never makes the dashboards recalculate - that is what keeps data entry fast.

## Part 1 - put the file on SharePoint
1. Open your SharePoint team site -> **Documents**. (Make a folder such as `Tracker 2027`.)
2. **Upload -> Files** and pick the workbook. ~18 MB: wait for the upload bar to finish.
3. Click the file name. It opens in Excel for the web.
4. Permissions: select the file -> **Share / Manage access**. Give researchers and leads **Can edit**. Keep admins as owners. (Everyone who types needs *edit*.)
5. Use **File -> Info -> Copy link** or pin the folder in Teams so people always open the same file.

## Part 2 - install the scripts (admin, once)
Repeat for each script (open the workbook in the browser first):
1. **Automate -> New Script**.
2. In the code pane press **Ctrl+A**, **Delete**.
3. Open the script file from this folder in Notepad, **Ctrl+A**, **Ctrl+C**, then paste into the pane with **Ctrl+V**.
4. Click the script name at the top and rename it, then **Save script**.

| Script file | Name | Needed? |
|---|---|---|
| `TrackerActions.ts` | **Tracker Actions** | yes |
| `RefreshAllTeams.ts` | **Refresh All Teams** | yes |
| `NonUpdaterAlert.ts` | **Non-updater alert** | optional (alerts) |

In `RefreshAllTeams.ts` check the line `const UTC_OFFSET_HOURS = 5.5;` - set it to your time zone (5.5 = India).

## Part 3 - add the buttons (admin, once, ~1 minute)
Office Scripts buttons cannot be pre-made in the file; you add them yourself and everyone then sees them.
1. Go to the **Actions** sheet and click an empty cell near the red text *"RUN button goes here"*.
2. **Automate** tab -> click **Tracker Actions** -> in the pane click the **...** (more options) -> **Add button**. A RUN button appears; drag it next to the text.
3. Go to **Control Panel**, click near *"REFRESH button goes here"*, and do the same with **Refresh All Teams**.
4. Click the button once to test. A result appears under the box on Actions (or the "last refreshed" time changes).
5. Share the scripts so other leads can run the buttons: in each script's **...** menu choose **Share**, and add the people / "share with workbook". If a lead's click does nothing, they need edit access and the script shared with them.

## Part 4 - first test on the DEMO (10 minutes)
1. **Actions** -> *ADD JOINER*: type a made-up name (free text), pick a team lead, a start date, leave Ramping = Yes. Click **RUN**. Expect a green DONE.
2. Open that lead's team tab: the new person has rows from the start date.
3. **Control Panel -> REFRESH**, then look at **Dashboard**: headcount went up.
4. *ADD RAMP BATCH*: names separated by `;` and leave the team lead as **Not assigned (Ramping pool)**. They appear on the pool tab and on the **Ramping** board.
5. *MOVE TEAM*: pick one of them and a real lead to assign them.
6. *REMOVE LEAVER*, *NEW BASE TARGET*, *NEW WEIGHTAGE* - try one each.

## Part 5 - go live with the clean file
1. Upload `Daily_Update_Tracker_2027.xlsx`, repeat Parts 2-3 on it (scripts attach per workbook).
2. Enter your real numbers: **Weightages** (Exhibitor/NBC is a 2026 placeholder), **Base_Targets** (Standard 15, Conf CL 32 - confirm), **Ramping** week targets (empty), **Teams** (leads), **Roster** (everyone; people with no lead sit in the pool).
3. **Settings**: tracker year, the `Look-back` and `AMBER / RED` thresholds.
4. Run **REFRESH**. Check **Control Panel -> Health checks** are all 0.

## Part 6 - nightly refresh and not-updated alerts (Power Automate, optional)
1. make.powerautomate.com -> **Create -> Scheduled cloud flow**, e.g. every weekday 18:00.
2. **+ New step -> Excel Online (Business) -> Run script**: pick the file, script **Refresh All Teams**.
3. Add another **Run script**: **Non-updater alert**.
4. **Apply to each** on that script's `result` -> **Post message in a chat or channel (Teams)** or **Send an email (V2)** using `employee`, `lead`, `status`, `pendingDays`, `lastUpdate`.
5. Save, **Test -> Manually**.

## Part 7 - tidy for researchers
1. Right-click the grey and orange tabs -> **Hide** (leads can unhide when they need them).
2. To stop people unhiding: **Review -> Protect Workbook** (desktop Excel: Review -> Protect Workbook -> Structure, set a password). Keep the password with the admin.
3. Put the file link in Teams / email together with "open **Start Here**".

## Speed - what was done and what to expect
- No volatile `TODAY()` anywhere: "today" is stamped by the Refresh script, so editing one cell recalculates only that row.
- Dashboards read the values-only All_Teams sheet, so typing on team tabs does not trigger them.
- Each team has its own tab, so people are spread across sheets.
- Opening a ~18 MB workbook still takes a few seconds, and the first open of a new file can be slower. Excel for the web supports up to 99 people editing at once. **Test with 5-10 people first**; I could not measure real browser speed from here.

## Limits (honest)
- Excel for the web cannot show pop-ups, so there is no "are you editing the right person?" prompt. Formulas are locked on team tabs (Review -> Unprotect Sheet, no password); **Show Changes** and version history show who typed what.
- Dashboards show data as of the last refresh.
- A person who moves team keeps their old rows (greyed) on the old tab; new rows start on the new tab.
