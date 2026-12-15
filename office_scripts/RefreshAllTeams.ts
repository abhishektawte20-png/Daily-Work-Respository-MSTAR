// ============================================================================
//  Refresh All Teams  -  copies every team sheet into the consolidated
//  "All_Teams" sheet so Dashboard, Team_View and Due_Diligence are up to date.
//  Safe to run any time (it only rewrites All_Teams). Can also be run nightly
//  by a Power Automate flow.
// ============================================================================

const FIRST_ROW = 7;
const LAST_COL = "AR";
const NCOLS = 44;
const CHUNK = 1500;      // rows moved per call (keeps each call small)
const OLD_SCAN_LAST = 70000;
const UTC_OFFSET_HOURS = 5.5;   // your time zone (5.5 = India). Used to stamp 'today' for the pending/target maths

type Cell = string | number | boolean;

function main(workbook: ExcelScript.Workbook): string {
  const all = workbook.getWorksheet("All_Teams");
  if (!all) throw new Error("The 'All_Teams' sheet is missing.");
  const teams = workbook.getWorksheet("Teams");

  let restoreCalc: (() => void) | undefined;
  try {
    const app = workbook.getApplication();
    const oldMode = app.getCalculationMode();
    app.setCalculationMode(ExcelScript.CalculationMode.manual);
    restoreCalc = () => app.setCalculationMode(oldMode);
  } catch (e) { restoreCalc = undefined; }

  const wasProtected = all.getProtection().getProtected();
  let msg = "";
  try {
    if (wasProtected) all.getProtection().unprotect();

    // 1. collect every team's rows
    const leads = teams.getRange("A7:A26").getValues().map(r => String(r[0]).trim()).filter(s => s !== "");
    const rows: Cell[][] = [];
    const missing: string[] = [];
    for (const lead of leads) {
      const ws = workbook.getWorksheet(lead.replace(/[\\\/\?\*\[\]:]/g, "-").substring(0, 31));
      if (!ws) { missing.push(lead); continue; }
      const u = ws.getUsedRange();
      const lastRow = u.getRowIndex() + u.getRowCount();
      if (lastRow < FIRST_ROW) continue;
      const b = ws.getRange("B" + FIRST_ROW + ":B" + lastRow).getValues();
      let last = -1;
      for (let i = 0; i < b.length; i++) if (String(b[i][0]).trim() !== "") last = i;
      for (let r0 = 0; r0 <= last; r0 += CHUNK) {
        const r1 = Math.min(last, r0 + CHUNK - 1);
        const vals = ws.getRange("A" + (FIRST_ROW + r0) + ":" + LAST_COL + (FIRST_ROW + r1)).getValues();
        for (const row of vals) if (String(row[1]).trim() !== "") rows.push(row);
      }
    }
    rows.sort((x, y) => (Number(x[0]) - Number(y[0])) || String(x[1]).localeCompare(String(y[1])));

    // 2. clear the old copy, write the new one
    const oldB = all.getRange("B" + FIRST_ROW + ":B" + OLD_SCAN_LAST).getValues();
    let oldLast = -1;
    for (let i = 0; i < oldB.length; i++) if (String(oldB[i][0]).trim() !== "") oldLast = i;
    if (oldLast >= 0) all.getRange("A" + FIRST_ROW + ":" + LAST_COL + (FIRST_ROW + oldLast)).clear(ExcelScript.ClearApplyTo.contents);
    for (let i = 0; i < rows.length; i += CHUNK) {
      const part = rows.slice(i, i + CHUNK);
      all.getRange("A" + (FIRST_ROW + i) + ":" + LAST_COL + (FIRST_ROW + i + part.length - 1)).setValues(part);
    }
    if (rows.length > 0) {
      const end = FIRST_ROW + rows.length - 1;
      safe(() => all.getRange("A" + FIRST_ROW + ":A" + end).setNumberFormat("dd-mmm-yy"));
      safe(() => all.getRange("AP" + FIRST_ROW + ":AP" + end).setNumberFormat("mmm-yy"));
      safe(() => all.getRange("AM" + FIRST_ROW + ":AM" + end).setNumberFormat("0%"));
      for (const c of ["AI", "AK", "AL", "AN"]) safe(() => all.getRange(c + FIRST_ROW + ":" + c + end).setNumberFormat("0.00"));
    }
    const settings = workbook.getWorksheet("Settings");
    settings.getRange("B13").setValue(new Date(Date.now() + UTC_OFFSET_HOURS * 3600000).toISOString().replace("T", " ").substring(0, 16));
    const local = new Date(Date.now() + UTC_OFFSET_HOURS * 3600000);
    // "today" for the whole workbook (replaces the slow volatile TODAY() function)
    settings.getRange("B12").setValue(Math.round(Date.UTC(local.getUTCFullYear(), local.getUTCMonth(), local.getUTCDate()) / 86400000) + 25569);
    safe(() => settings.getRange("B12").setNumberFormat("dd-mmm-yyyy"));
    msg = rows.length + " rows from " + (leads.length - missing.length) + " team sheet(s) copied to All_Teams." +
      (missing.length > 0 ? " No sheet found for: " + missing.join(", ") + "." : "");
  } finally {
    if (wasProtected) safe(() => all.getProtection().protect({ allowAutoFilter: true, allowFormatColumns: true, allowFormatRows: true, allowSort: true }));
    try { if (restoreCalc) restoreCalc(); } catch (e) { /* ignore */ }
  }
  console.log(msg);
  return msg;
}

function safe(fn: () => void) {
  try { fn(); } catch (e) { /* cosmetic only */ }
}
