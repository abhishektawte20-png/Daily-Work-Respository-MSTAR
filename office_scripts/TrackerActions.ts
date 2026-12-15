// ============================================================================
//  Tracker Actions  -  Office Scripts replacement for the macro buttons
//  Works in Excel for the web (and desktop) on an .xlsx copy of the tracker.
//
//  How it works: Office Scripts cannot show pop-ups, so you fill a small form
//  on a sheet called "Actions" and run this one script. The first run creates
//  the form. After that: pick the action in B4, fill the cells it needs, run.
// ============================================================================

const ROST_FIRST = 7;
const ROST_LAST = 406;
const LOG_FIRST = 7;
const LOG_FORMULA_LAST = 44000; // Daily_Log formulas are pre-filled to here
const LOG_SCAN_LAST = 70000;
const LOG_LASTCOL = "AS";       // column 45

type Cell = string | number | boolean;

// Form cells on the Actions sheet
const C_ACTION = "B4";
const C_EMP = "B6";
const C_ID = "B7";
const C_LEAD = "B8";
const C_GROUP = "B9";
const C_DATE = "B10";
const C_RAMP = "B11";
const C_NUM = "B12";
const C_STAGE = "B13";
const C_WCOL = "B14";
const C_NAMES = "B15";
const C_RESULT = "B18";
const C_TIME = "B19";

const ACTIONS = [
  "Add joiner",
  "Add ramp batch",
  "Advance ramp stage",
  "Graduate from ramping",
  "New ramp target",
  "Remove leaver",
  "Move team",
  "Add team lead",
  "New weightage version",
  "New base target"
];

function main(workbook: ExcelScript.Workbook): string {
  const form = workbook.getWorksheet("Actions");
  if (!form) {
    buildForm(workbook);
    return "Actions sheet created. Fill the form and run this script again.";
  }
  // faster writes while the script runs; if the browser does not allow it, carry on regardless
  let restoreCalc: (() => void) | undefined;
  try {
    const app = workbook.getApplication();
    const oldMode = app.getCalculationMode();
    app.setCalculationMode(ExcelScript.CalculationMode.manual);
    restoreCalc = () => app.setCalculationMode(oldMode);
  } catch (e) { restoreCalc = undefined; }
  let msg = "";
  try {
    const action = text(form, C_ACTION);
    switch (action) {
      case "Add joiner": msg = addJoiner(workbook, form); break;
      case "Add ramp batch": msg = addRampBatch(workbook, form); break;
      case "Advance ramp stage": msg = advanceRamp(workbook, form); break;
      case "Graduate from ramping": msg = graduate(workbook, form); break;
      case "New ramp target": msg = newRampTarget(workbook, form); break;
      case "Remove leaver": msg = removeLeaver(workbook, form); break;
      case "Move team": msg = moveTeam(workbook, form); break;
      case "Add team lead": msg = addTeamLead(workbook, form); break;
      case "New weightage version": msg = newWeightVersion(workbook, form); break;
      case "New base target": msg = newBaseTarget(workbook, form); break;
      default: throw new Error("Pick an action in cell " + C_ACTION + ".");
    }
    form.getRange(C_RESULT).setValue("DONE: " + msg);
    safe(() => form.getRange(C_RESULT).getFormat().getFont().setColor("#2E7D32"));
    // clear the inputs so the same action is not run twice by accident
    for (const a of [C_EMP, C_ID, C_LEAD, C_GROUP, C_DATE, C_RAMP, C_NUM, C_STAGE, C_WCOL, C_NAMES]) {
      form.getRange(a).clear(ExcelScript.ClearApplyTo.contents);
    }
  } catch (e) {
    msg = "ERROR: " + (e as Error).message;
    form.getRange(C_RESULT).setValue(msg);
    safe(() => form.getRange(C_RESULT).getFormat().getFont().setColor("#C62828"));
  } finally {
    try { if (restoreCalc) restoreCalc(); } catch (e) { /* ignore */ }
  }
  try { form.getRange(C_TIME).setValue(new Date().toISOString().replace("T", " ").substring(0, 19) + " UTC"); } catch (e) { /* ignore */ }
  console.log(msg);
  return msg;
}

// ---------------------------------------------------------------- form
function buildForm(wb: ExcelScript.Workbook) {
  const ws = wb.addWorksheet("Actions");
  ws.getRange("A1").setValue("Actions - fill the cells your action needs, then run the script 'Tracker Actions'");
  ws.getRange("A2").setValue("Yellow cells are inputs. Cells are cleared after a successful run. The result appears in B18.");
  const rows: Cell[][] = [
    ["Action", "", "Pick one"],
    ["", "", ""],
    ["Employee", "", "Remove leaver, Move team, Advance ramp stage, Graduate"],
    ["Employee ID (optional)", "", "Add joiner"],
    ["Team lead", "", "Add joiner, Add ramp batch, Move team (NEW lead)"],
    ["Target group (after ramp-up)", "", "Add joiner, Add ramp batch, New base target"],
    ["Date", "", "ALL: start date / last day / first day in new team / effective-from date"],
    ["Ramping programme? (Yes/No)", "", "Add joiner"],
    ["Number", "", "New ramp target (PPD), New base target (PPD), New weightage (the new weight)"],
    ["Ramp stage", "", "New ramp target"],
    ["Weightage column", "", "New weightage version (optional: which weight changed)"],
    ["Names, separated by ;", "", "Add ramp batch; also the person's name for Add joiner / Add team lead"]
  ];
  ws.getRange("A4:C15").setValues(rows);
  ws.getRange("A17").setValue("RESULT");
  ws.getRange("A18").setValue("Last result");
  ws.getRange("A19").setValue("Last run");
  ws.getRange(C_DATE).setNumberFormat("dd-mmm-yyyy");
  // everything below is cosmetic: a failure here must never stop the form being created
  safe(() => ws.setTabColor("#FF6600"));
  safe(() => ws.getRange("A1").getFormat().getFont().setBold(true));
  safe(() => ws.getRange("A1").getFormat().getFont().setSize(14));
  safe(() => ws.getRange("A4:A19").getFormat().getFont().setBold(true));
  safe(() => ws.getRange("C4:C15").getFormat().getFont().setItalic(true));
  safe(() => ws.getRange("C4:C15").getFormat().getFont().setColor("#595959"));
  const inputs = ["B4", C_EMP, C_ID, C_LEAD, C_GROUP, C_DATE, C_RAMP, C_NUM, C_STAGE, C_WCOL, C_NAMES];
  for (const a of inputs) {
    safe(() => ws.getRange(a).getFormat().getFill().setColor("#FFF9DB"));
    safe(() => ws.getRange(a).getFormat().getFont().setColor("#0000FF"));
  }
  safe(() => ws.getRange("A:A").getFormat().setColumnWidth(190));
  safe(() => ws.getRange("B:B").getFormat().setColumnWidth(260));
  safe(() => ws.getRange("C:C").getFormat().setColumnWidth(520));
  listRule(ws, C_ACTION, ACTIONS.join(","));
  listRule(ws, C_EMP, "=Roster!$B$7:$B$406");
  listRule(ws, C_LEAD, "=Teams!$A$7:$A$26");
  listRule(ws, C_GROUP, "=Base_Targets!$A$7:$A$16");
  listRule(ws, C_RAMP, "Yes,No");
  listRule(ws, C_STAGE, "=Ramping!$F$7:$F$16");
  listRule(ws, C_WCOL, "=Weightages!$B$6:$Q$6");
  safe(() => ws.activate());
}

// run a cosmetic step; never let it abort the script
function safe(fn: () => void) {
  try { fn(); } catch (e) { /* cosmetic only */ }
}

function listRule(ws: ExcelScript.Worksheet, addr: string, source: string) {
  // dropdowns are a convenience; the script also validates every value itself
  safe(() => ws.getRange(addr).getDataValidation().setRule({ list: { inCellDropDown: true, source: source } }));
}

// ---------------------------------------------------------------- helpers
function text(ws: ExcelScript.Worksheet, addr: string): string {
  return String(ws.getRange(addr).getValue() ?? "").trim();
}

function need(label: string, v: string): string {
  if (v === "") throw new Error("Please fill in: " + label);
  return v;
}

function serialOf(ws: ExcelScript.Worksheet, addr: string, label: string): number {
  const v = ws.getRange(addr).getValue();
  if (typeof v !== "number" || v < 1) {
    throw new Error(label + " must be a real date (e.g. 15-Mar-2027).");
  }
  return Math.floor(v);
}

function numberOf(ws: ExcelScript.Worksheet, addr: string, label: string): number {
  const v = ws.getRange(addr).getValue();
  if (typeof v !== "number") throw new Error(label + " must be a number.");
  return v;
}

function yearOf(serial: number): number {
  return new Date(Math.round((serial - 25569) * 86400000)).getUTCFullYear();
}

function serialOfYmd(y: number, m: number, d: number): number {
  return Math.round(Date.UTC(y, m - 1, d) / 86400000) + 25569;
}

function fmtDate(serial: number): string {
  const d = new Date(Math.round((serial - 25569) * 86400000));
  const mon = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"][d.getUTCMonth()];
  return d.getUTCDate() + "-" + mon + "-" + d.getUTCFullYear();
}

function unprotect(ws: ExcelScript.Worksheet) {
  const p = ws.getProtection();
  if (p.getProtected()) p.unprotect();
}

// first blank row (relative to firstRow) in column `col` of sheet ws, scanning n rows; returns 0 if full
function firstEmpty(ws: ExcelScript.Worksheet, col: string, firstRow: number, lastRow: number): number {
  const vals = ws.getRange(col + firstRow + ":" + col + lastRow).getValues();
  for (let i = 0; i < vals.length; i++) {
    if (String(vals[i][0]).trim() === "") return firstRow + i;
  }
  return 0;
}

function allRoster(wb: ExcelScript.Worksheet) {
  return wb.getRange("A" + ROST_FIRST + ":K" + ROST_LAST).getValues();
}

// row number of the person's CURRENT stint (no end date); 0 if none
function currentRosterRow(ros: ExcelScript.Worksheet, name: string): number {
  const vals = allRoster(ros);
  for (let i = vals.length - 1; i >= 0; i--) {
    if (String(vals[i][1]).trim() === name && String(vals[i][5]).trim() === "") return ROST_FIRST + i;
  }
  return 0;
}

function onRoster(ros: ExcelScript.Worksheet, name: string): boolean {
  const vals = ros.getRange("B" + ROST_FIRST + ":B" + ROST_LAST).getValues();
  return vals.some(r => String(r[0]).trim() === name);
}

function firstRampStage(wb: ExcelScript.Workbook): string {
  const vals = wb.getWorksheet("Ramping").getRange("F7:F16").getValues();
  for (const r of vals) if (String(r[0]).trim() !== "") return String(r[0]).trim();
  throw new Error("No ramp stages are listed on the Ramping tab (F7:F16).");
}

function appendRampRow(wb: ExcelScript.Workbook, name: string, serial: number, stage: string) {
  const rp = wb.getWorksheet("Ramping");
  unprotect(rp);
  const r = firstEmpty(rp, "H", 7, 206);
  if (r === 0) throw new Error("The ramp-progress table on Ramping is full (200 rows).");
  rp.getRange("H" + r + ":J" + r).setValues([[name, serial, stage]]);
  rp.getRange("I" + r).setNumberFormat("dd-mmm-yyyy");
}

// create one Daily_Log row per calendar day from d1 to d2 (inclusive); returns count
function nextLogRow(lg: ExcelScript.Worksheet): number {
  const b = lg.getRange("B" + LOG_FIRST + ":B" + LOG_SCAN_LAST).getValues();
  let last = -1;
  for (let i = 0; i < b.length; i++) if (String(b[i][0]).trim() !== "") last = i;
  return LOG_FIRST + last + 1;
}

function appendLogRows(wb: ExcelScript.Workbook, name: string, d1: number, d2: number): number {
  const lg = wb.getWorksheet("Daily_Log");
  unprotect(lg);
  const n = d2 - d1 + 1;
  if (n < 1) return 0;
  const firstR = nextLogRow(lg);
  const lastR = firstR + n - 1;
  if (lastR > LOG_SCAN_LAST) throw new Error("Daily_Log is full.");
  if (lastR > LOG_FORMULA_LAST) {
    lg.getRange("C" + (LOG_FORMULA_LAST + 1) + ":" + LOG_LASTCOL + lastR)
      .copyFrom("C" + LOG_FORMULA_LAST + ":" + LOG_LASTCOL + LOG_FORMULA_LAST);
  }
  const arr: Cell[][] = [];
  for (let i = 0; i < n; i++) arr.push([d1 + i, name]);
  lg.getRange("A" + firstR + ":B" + lastR).setValues(arr);
  lg.getRange("A" + firstR + ":A" + lastR).setNumberFormat("dd-mmm-yy");
  return n;
}

// add one person to Roster + Daily_Log (+ Ramping). Returns number of log rows.
function createJoiner(wb: ExcelScript.Workbook, name: string, id: string, lead: string, grp: string,
                      start: number, ramp: boolean, batch: string): number {
  const ros = wb.getWorksheet("Roster");
  unprotect(ros);
  if (onRoster(ros, name)) throw new Error("'" + name + "' is already on the Roster. To change team use 'Move team'.");
  const yr = Number(wb.getWorksheet("Settings").getRange("B3").getValue());
  if (yearOf(start) > yr) throw new Error("Start date is after the tracker year " + yr + ".");
  const r = firstEmpty(ros, "B", ROST_FIRST, ROST_LAST);
  if (r === 0) throw new Error("The Roster is full (400 rows).");
  // check EVERYTHING has room before writing anything, so a person is never half-added
  const logStart = Math.max(start, serialOfYmd(yr, 1, 1));
  const logEnd = serialOfYmd(yr, 12, 31);
  if (nextLogRow(wb.getWorksheet("Daily_Log")) + (logEnd - logStart) > LOG_SCAN_LAST) throw new Error("Daily_Log is full.");
  if (ramp) {
    firstRampStage(wb);
    if (firstEmpty(wb.getWorksheet("Ramping"), "H", 7, 206) === 0) throw new Error("The ramp-progress table on Ramping is full (200 rows).");
  }
  ros.getRange("A" + r + ":F" + r).setValues([[id, name, lead, batch, start, ""]]);
  ros.getRange("H" + r).setValue(grp);
  ros.getRange("J" + r).setValue(start);
  ros.getRange("E" + r).setNumberFormat("dd-mmm-yyyy");
  ros.getRange("J" + r).setNumberFormat("dd-mmm-yyyy");
  if (ramp) appendRampRow(wb, name, start, firstRampStage(wb));
  return appendLogRows(wb, name, logStart, logEnd);
}

// ---------------------------------------------------------------- actions
function addJoiner(wb: ExcelScript.Workbook, f: ExcelScript.Worksheet): string {
  const name = need("Names (the joiner's full name goes in " + C_NAMES + ")", text(f, C_NAMES));
  const id = text(f, C_ID);
  const lead = need("Team lead", text(f, C_LEAD));
  const grp = need("Target group", text(f, C_GROUP));
  const start = serialOf(f, C_DATE, "Date");
  const ramp = text(f, C_RAMP).toLowerCase() === "yes";
  const n = createJoiner(wb, name, id, lead, grp, start, ramp, "");
  return name + " added to " + lead + " from " + fmtDate(start) + ". " + n + " daily rows created" +
    (ramp ? "; started in " + firstRampStage(wb) + " on Ramping." : ".");
}

function addRampBatch(wb: ExcelScript.Workbook, f: ExcelScript.Worksheet): string {
  const names = need("Names", text(f, C_NAMES)).split(";").map(s => s.trim()).filter(s => s !== "");
  const lead = need("Team lead", text(f, C_LEAD));
  const grp = need("Target group", text(f, C_GROUP));
  const start = serialOf(f, C_DATE, "Date");
  const d = new Date(Math.round((start - 25569) * 86400000));
  const batch = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"][d.getUTCMonth()] +
    "-" + String(d.getUTCFullYear()).substring(2) + " batch";
  let added = 0;
  const skipped: string[] = [];
  for (const nm of names) {
    try {
      createJoiner(wb, nm, "", lead, grp, start, true, batch);
      added++;
    } catch (e) {
      skipped.push(nm + " (" + (e as Error).message + ")");
    }
  }
  return added + " researcher(s) added to " + lead + " in " + firstRampStage(wb) + "." +
    (skipped.length > 0 ? " NOT added: " + skipped.join("; ") : "");
}

function advanceRamp(wb: ExcelScript.Workbook, f: ExcelScript.Worksheet): string {
  const name = need("Employee", text(f, C_EMP));
  const eff = serialOf(f, C_DATE, "Date");
  const ros = wb.getWorksheet("Roster");
  const r = currentRosterRow(ros, name);
  if (r === 0) throw new Error("No current Roster row for '" + name + "'.");
  const cur = String(ros.getRange("G" + r).getValue()).trim();
  if (cur === "" || cur.toLowerCase() === "graduated") throw new Error(name + " is not currently in the ramping programme.");
  const stages = wb.getWorksheet("Ramping").getRange("F7:F16").getValues().map(x => String(x[0]).trim()).filter(s => s !== "");
  const idx = stages.findIndex(s => s.toLowerCase() === cur.toLowerCase());
  const next = idx >= 0 && idx + 1 < stages.length && stages[idx + 1].toLowerCase() !== "graduated" ? stages[idx + 1] : "Graduated";
  appendRampRow(wb, name, eff, next);
  return name + " moves from " + cur + " to " + next + " from " + fmtDate(eff) + ".";
}

function graduate(wb: ExcelScript.Workbook, f: ExcelScript.Worksheet): string {
  const name = need("Employee", text(f, C_EMP));
  const eff = serialOf(f, C_DATE, "Date");
  if (currentRosterRow(wb.getWorksheet("Roster"), name) === 0) throw new Error("No current Roster row for '" + name + "'.");
  appendRampRow(wb, name, eff, "Graduated");
  return name + " graduates on " + fmtDate(eff) + " and gets the normal target from then on.";
}

function newRampTarget(wb: ExcelScript.Workbook, f: ExcelScript.Worksheet): string {
  const stage = need("Ramp stage", text(f, C_STAGE));
  const eff = serialOf(f, C_DATE, "Date");
  const v = numberOf(f, C_NUM, "Number");
  if (v <= 0) throw new Error("The target must be greater than 0.");
  const rp = wb.getWorksheet("Ramping");
  unprotect(rp);
  const r = firstEmpty(rp, "A", 7, 46);
  if (r === 0) throw new Error("The stage-target table is full.");
  rp.getRange("A" + r + ":D" + r).setValues([[eff, stage, v, "Added by script"]]);
  rp.getRange("A" + r).setNumberFormat("dd-mmm-yyyy");
  return "'" + stage + "' target becomes " + v + " from " + fmtDate(eff) + ".";
}

function removeLeaver(wb: ExcelScript.Workbook, f: ExcelScript.Worksheet): string {
  const name = need("Employee", text(f, C_EMP));
  const d = serialOf(f, C_DATE, "Date");
  const ros = wb.getWorksheet("Roster");
  unprotect(ros);
  const r = currentRosterRow(ros, name);
  if (r === 0) throw new Error("No current Roster row for '" + name + "'.");
  const start = ros.getRange("E" + r).getValue();
  if (typeof start === "number" && d < start) throw new Error("That is before their start date.");
  ros.getRange("F" + r).setValue(d);
  ros.getRange("F" + r).setNumberFormat("dd-mmm-yyyy");
  return name + " is excluded after " + fmtDate(d) + ".";
}

function moveTeam(wb: ExcelScript.Workbook, f: ExcelScript.Worksheet): string {
  const name = need("Employee", text(f, C_EMP));
  const newLead = need("Team lead (the NEW one)", text(f, C_LEAD));
  const eff = serialOf(f, C_DATE, "Date");
  const ros = wb.getWorksheet("Roster");
  unprotect(ros);
  const r = currentRosterRow(ros, name);
  if (r === 0) throw new Error("No current Roster row for '" + name + "'.");
  const old = ros.getRange("A" + r + ":K" + r).getValues()[0];
  if (String(old[2]).trim().toLowerCase() === newLead.toLowerCase()) throw new Error("They are already in that team.");
  if (typeof old[4] === "number" && eff <= old[4]) throw new Error("The move date must be after their current start date.");
  const r2 = firstEmpty(ros, "B", ROST_FIRST, ROST_LAST);
  if (r2 === 0) throw new Error("The Roster is full (400 rows).");
  ros.getRange("A" + r2 + ":F" + r2).setValues([[old[0], old[1], newLead, old[3], eff, ""]]);
  ros.getRange("H" + r2 + ":K" + r2).setValues([[old[7], old[8], old[9], old[10]]]); // G is a formula - skipped
  ros.getRange("E" + r2).setNumberFormat("dd-mmm-yyyy");
  ros.getRange("F" + r).setValue(eff - 1);
  ros.getRange("F" + r).setNumberFormat("dd-mmm-yyyy");
  return name + " moves to " + newLead + " from " + fmtDate(eff) + ". History before that stays with the old team.";
}

function addTeamLead(wb: ExcelScript.Workbook, f: ExcelScript.Worksheet): string {
  const name = need("Names (the team lead's name goes in " + C_NAMES + ")", text(f, C_NAMES));
  const tm = wb.getWorksheet("Teams");
  unprotect(tm);
  const existing = tm.getRange("A7:A26").getValues().map(x => String(x[0]).trim());
  if (existing.indexOf(name) >= 0) throw new Error("'" + name + "' is already a team lead.");
  const r = firstEmpty(tm, "A", 7, 26);
  if (r === 0) throw new Error("The Teams list is full (20).");
  tm.getRange("A" + r + ":C" + r).setValues([[name, "All Rounders", "Y"]]);
  return name + " added. Now use 'Add joiner' or 'Move team' to give them people.";
}

function newWeightVersion(wb: ExcelScript.Workbook, f: ExcelScript.Worksheet): string {
  const eff = serialOf(f, C_DATE, "Date");
  const wt = wb.getWorksheet("Weightages");
  unprotect(wt);
  const dates = wt.getRange("A7:A21").getValues();
  let lastIdx = -1;
  for (let i = 0; i < dates.length; i++) if (typeof dates[i][0] === "number") lastIdx = i;
  if (lastIdx < 0) throw new Error("Type the first weightage row by hand.");
  if (lastIdx >= 14) throw new Error("The weightage table is full (15 versions).");
  if (eff <= (dates[lastIdx][0] as number)) throw new Error("The new date must be later than the latest row (" + fmtDate(dates[lastIdx][0] as number) + ").");
  const lastR = 7 + lastIdx;
  const r = lastR + 1;
  const prev = wt.getRange("B" + lastR + ":Q" + lastR).getValues()[0];
  const col = text(f, C_WCOL);
  let note = "New version - edit the changed weights";
  if (col !== "") {
    const heads = wt.getRange("B6:Q6").getValues()[0].map(x => String(x).trim());
    const k = heads.indexOf(col);
    if (k < 0) throw new Error("Weightage column '" + col + "' not found.");
    const v = numberOf(f, C_NUM, "Number");
    if (v < 0) throw new Error("A weight cannot be negative.");
    prev[k] = v;
    note = col + " set to " + v + " (script)";
  }
  wt.getRange("A" + r).setValue(eff);
  wt.getRange("A" + r).setNumberFormat("dd-mmm-yyyy");
  wt.getRange("B" + r + ":Q" + r).setValues([prev]);
  wt.getRange("R" + r).setValue(note);
  return "New weightage row dated " + fmtDate(eff) + " added (row " + r + ")." +
    (col === "" ? " It is a copy of the previous weights - now type over the ones that changed." : " " + note + ".");
}

function newBaseTarget(wb: ExcelScript.Workbook, f: ExcelScript.Worksheet): string {
  const grp = need("Target group", text(f, C_GROUP));
  const eff = serialOf(f, C_DATE, "Date");
  const v = numberOf(f, C_NUM, "Number");
  if (v <= 0) throw new Error("The target must be greater than 0.");
  const bt = wb.getWorksheet("Base_Targets");
  unprotect(bt);
  const tbl = bt.getRange("D7:E46").getValues();
  for (let i = 0; i < tbl.length; i++) {
    if (String(tbl[i][1]).trim().toLowerCase() === grp.toLowerCase() && tbl[i][0] === eff) {
      throw new Error("A target for '" + grp + "' on that exact date already exists (row " + (7 + i) + "). Edit that row instead.");
    }
  }
  const r = firstEmpty(bt, "D", 7, 46);
  if (r === 0) throw new Error("The target table is full.");
  bt.getRange("D" + r + ":G" + r).setValues([[eff, grp, v, "Added by script"]]);
  bt.getRange("D" + r).setNumberFormat("dd-mmm-yyyy");
  return "'" + grp + "' base target becomes " + v + " from " + fmtDate(eff) + ". Earlier dates are unchanged.";
}
