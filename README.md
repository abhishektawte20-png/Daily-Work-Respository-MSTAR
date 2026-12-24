# Private Co - Daily Update Tracker 2027

**One file: `Daily_Update_Tracker_2027.xlsm`** - real roster (74 active people, 7 team leads + a CCL tab), no demo numbers.
`TrackerTools.bas` is a readable copy of the macros that are already inside the workbook - you never paste it anywhere.

## Who does what
| Who | Where | How |
|---|---|---|
| Researchers | their **team tab** (named after the lead) | type their own numbers - browser or desktop |
| Team leads | **Control Panel** buttons | desktop Excel, macros enabled |
| Admin | grey tabs (Roster, Teams, Weightages, Base_Targets, Settings, Holidays, All_Teams, Calc, _Template) | hide them |

Team leaders above the leads (Shahid, Neha) are not in the tracker.

## Put it on SharePoint
1. SharePoint site > Documents > **Upload** the `.xlsm`.
2. Share > give everyone who types **Can edit**.
3. Researchers: just click the file - opens in the browser, type on your tab.
4. Team leads (once, per machine): file > **... > Open in Desktop App** > **Enable Content**. The Control Panel buttons then work.
   If Excel says macros are blocked: right-click the downloaded file > Properties > Unblock, or ask IT to trust the SharePoint site.

## Control Panel buttons (each asks a few questions in pop-up boxes)
Add Joiner - Add Ramp Batch - Move Up a Ramp Week - Remove Leaver - Move Team - Add Team Lead - New Weightage - New Base Target - New Ramp-Week Target - **Refresh All Teams**.
After changes that touch people, click **Refresh All Teams** so All_Teams, Dashboard, Team_View and Due_Diligence update.

## Test checklist (desktop Excel; test on a COPY of the file first)
1. Add Joiner -> a name, a team, a date. New rows appear on that team tab.
2. Add Ramp Batch -> 3 names; pick "Not assigned (Ramping pool)". Check Ramping tab.
3. Move Up a Ramp Week, then Graduate.
4. Move Team (pool -> a lead). Remove Leaver. Add Team Lead (new tab appears).
5. New Weightage / New Base Target / New Ramp-Week Target.
6. Refresh All Teams -> the Dashboard headcount changes. Control Panel health checks stay 0.

## Before go-live - fill in
- **Weightages**: confirm every weight, especially Exhibitor/NBC (0.824 is a 2026 placeholder).
- **Base_Targets**: Standard 15; Conf CL 32 is unconfirmed.
- **Ramping**: the weekly stage targets (empty in the clean file).
- **Teams / Roster**: real leads and people. People with no lead sit in "Not assigned (Ramping pool)".
- Hide the grey tabs (right-click > Hide) and protect workbook structure (Review > Protect Workbook).

## Tabs worth knowing
- **CCL Researchers**: CCL researchers from every team, with the CCL column headers. Their real lead is in Roster > Notes. On dashboards they appear as the team 'CCL Researchers'.
- **Weekly_Stats / Monthly_Stats**: every researcher for the week/month you pick.
- **Researcher_View**: pick a name - stats, work-status day counts, dates not updated.
- **Batches**: three tables of 11 for upcoming ramp batches; click ONBOARD.
- Roster row / Phase / Target Group columns are hidden on team tabs (formulas still use them).

## Known limits
- Buttons need **desktop Excel**; the browser cannot run macros or show pop-ups.
- Dialogs are a sequence of simple questions, not one form.
- No "you edited someone else's row" warning (not possible in the browser).
- Dashboards show data as of the last Refresh All Teams.
- Tested by running every macro in LibreOffice on a small copy (105 checks). **Not yet opened in real Excel** and the real speed with ~100 editors is unmeasured - pilot with 5-10 people first.
