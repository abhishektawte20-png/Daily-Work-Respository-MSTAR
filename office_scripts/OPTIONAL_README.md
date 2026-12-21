# Optional: nightly refresh without opening Excel

Only needed if you want All_Teams / the dashboards to refresh by themselves every night instead of a lead clicking **Refresh All Teams**.
These are Office Scripts for Excel on the web (not needed for the buttons).

- `RefreshAllTeams.ts` - same job as the Refresh button. Edit `UTC_OFFSET_HOURS` (5.5 = India) at the top.
- `NonUpdaterAlert.ts` - returns the AMBER/RED people from Due_Diligence, for a Power Automate email/Teams message.

Setup: Excel for the web > Automate > New script > paste > Save. Then Power Automate > "Run script" on a schedule.
Not run in real Excel yet - test on the demo copy first.
