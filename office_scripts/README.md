# Office Scripts version of the tracker buttons (SharePoint / Excel for the web)

These replace the macro buttons when people work in the browser. **Not yet run in real Excel** - test on the DEMO first.

## 1. Use an .xlsx copy
Office Scripts work on `.xlsx`. Use `Daily_Update_Tracker_2027.xlsx` (or, to practise, open the DEMO `.xlsm` and **Save As -> .xlsx** - this only drops the macros).

## 2. Install the script (once)
1. Open the workbook in Excel for the web -> **Automate** tab -> **New Script**.
2. Delete the sample code, paste all of `TrackerActions.ts`, rename it **Tracker Actions**, **Save**.
3. Click **Run**. First run only creates a sheet called **Actions** (the form).
4. Optional: in the script's `...` menu choose **Add button** to put a Run button on the Actions sheet.

## 3. Daily use
On the **Actions** sheet: pick the action in B4, fill only the cells listed beside it (column C), click **Run**. The result (DONE / ERROR) shows in B18; inputs clear after a successful run.

| Action | Fill in |
|---|---|
| Add joiner | Names (B15, one name), ID (optional), Team lead, Target group, Date, Ramping Yes/No |
| Add ramp batch | Names (B15, separated by `;`), Team lead, Target group, Date |
| Advance ramp stage | Employee, Date |
| Graduate from ramping | Employee, Date |
| New ramp target | Ramp stage, Date, Number |
| Remove leaver | Employee, Date (last working day) |
| Move team | Employee, Team lead (the new one), Date (first day in new team) |
| Add team lead | Names (B15) |
| New weightage version | Date; optionally Weightage column + Number to set the changed weight |
| New base target | Target group, Date, Number |

## 4. Not-updated alerts (needs Power Automate)
1. Save `NonUpdaterAlert.ts` as a second script, **Non-updater alert**.
2. Power Automate -> **Scheduled cloud flow**, e.g. weekdays 17:00.
3. Action **Excel Online (Business) -> Run script**: pick the workbook, script "Non-updater alert".
4. Add **Apply to each** on the script's `result`; inside, **Post message in a chat or channel (Teams)** or **Send an email (V2)** using `employee`, `lead`, `status`, `pendingDays`, `lastUpdate`.

## Limits (honest)
- No pop-ups: the "are you editing the right person / are you a team lead" guardrail cannot be reproduced. Use SharePoint permissions, Show Changes and version history instead.
- The script does not re-lock Daily_Log; if you protect sheets by hand, it unprotects them when it needs to (works if there is no password).
- A big workbook (~800k formulas) may recalculate slowly in the browser; the script switches to manual calculation while it runs.
- Date cells must hold real dates (type `15-Mar-2027` or pick from the calendar).
