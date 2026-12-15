// ============================================================================
//  Tracker Actions  -  fill ONE box on the "Actions" sheet, then run this script.
//  It runs every box you have filled in (anything different from its default).
//  Result (DONE / ERROR) is shown under each box. Works in Excel for the web.
// ============================================================================

const ROST_FIRST = 7;
const ROST_LAST = 406;
const LOG_FIRST = 7;
const LOG_LASTCOL = "AR";
const POOL = "Not assigned (Ramping pool)";   // team lead used for people who have no lead yet

type Cell = string | number | boolean;

interface Block {
  title: string;
  first: number;        // row of the first input cell (column B)
  defaults: string[];   // value of each input when the box is "empty"
  result: number;       // row of the result cell (column B)
  run: (wb: ExcelScript.Workbook, v: Cell[]) => string;
}

// sheets we un-protected for this run, to be protected again at the end
const reprotect: ExcelScript.Worksheet[] = [];

function main(workbook: ExcelScript.Workbook): string {
  const form = workbook.getWorksheet("Actions");
  if (!form) throw new Error("The 'Actions' sheet is missing. Use the latest tracker workbook.");

  const blocks: Block[] = [
    { title: "Add joiner", first: 5, defaults: ["", "", "", "Yes", "Standard"], result: 10, run: addJoiner },
    { title: "Add ramp batch", first: 13, defaults: ["", POOL, "", "Standard"], result: 17, run: addRampBatch },
    { title: "Move up a ramp week", first: 20, defaults: ["", "", "Next stage"], result: 23, run: advanceRamp },
    { title: "Remove leaver", first: 26, defaults: ["", ""], result: 28, run: removeLeaver },
    { title: "Move team", first: 31, defaults: ["", "", ""], result: 34, run: moveTeam },
    { title: "Add team lead", first: 37, defaults: [""], result: 38, run: addTeamLead },
    { title: "New weightage", first: 41, defaults: ["", "", ""], result: 44, run: newWeightage },
    { title: "New base target", first: 47, defaults: ["", "", ""], result: 50, run: newBaseTarget },
    { title: "New ramp-week target", first: 53, defaults: ["", "", ""], result: 56, run: newRampTarget }
  ];

  // faster writes while the script runs; if the browser does not allow it, carry on regardless
  let restoreCalc: (() => void) | undefined;
  try {
    const app = workbook.getApplication();
    const oldMode = app.getCalculationMode();
    app.setCalculationMode(ExcelScript.CalculationMode.manual);
    restoreCalc = () => app.setCalculationMode(oldMode);
  } catch (e) { restoreCalc = undefined; }

  let ran = 0;
  let failed = 0;
  const lines: string[] = [];
  try {
    // open every protected sheet once; they are locked again in the finally block
    for (const ws of workbook.getWorksheets()) {
      if (ws.getProtection().getProtected()) { ws.getProtection().unprotect(); reprotect.push(ws); }
    }
    const formVals = form.getRange("B5:B56").getValues();   // read the whole form once
    for (const b of blocks) {
      const cells = formVals.slice(b.first - 5, b.first - 5 + b.defaults.length).map(r => r[0]);
      const active = cells.some((c, i) => String(c ?? "").trim() !== b.defaults[i]);
      if (!active) continue;
      ran++;
      if (runBlock(workbook, form, b, cells)) lines.push(b.title + ": done");
      else { failed++; lines.push(b.title + ": ERROR"); }
    }
  } finally {
    for (const ws of reprotect) {
      safe(() => ws.getProtection().protect({ allowAutoFilter: true, allowFormatColumns: true, allowFormatRows: true, allowSort: true }));
    }
    try { if (restoreCalc) restoreCalc(); } catch (e) { /* ignore */ }
  }
  const status = ran === 0
    ? "Nothing to do - fill in one box first."
    : ran + " box(es) run, " + failed + " with errors. " + new Date().toISOString().replace("T", " ").substring(0, 19) + " UTC";
  safe(() => form.getRange("B3").setValue(status));
  console.log(status + " | " + lines.join("; "));
  return status;
}

// run one box; show DONE / ERROR under it; returns true if it worked
function runBlock(wb: ExcelScript.Workbook, form: ExcelScript.Worksheet, b: Block, cells: Cell[]): boolean {
  const out = form.getRange("B" + b.result);
  try {
    const msg = b.run(wb, cells);
    out.setValue("DONE: " + msg);
    safe(() => out.getFormat().getFont().setColor("#2E7D32"));
    form.getRange("B" + b.first + ":B" + (b.first + b.defaults.length - 1))
      .setValues(b.defaults.map(d => [d]));   // reset the box (keeps the dropdown defaults)
    return true;
  } catch (e) {
    out.setValue("ERROR: " + (e as Error).message);
    safe(() => out.getFormat().getFont().setColor("#C62828"));
    return false;
  }
}

// ---------------------------------------------------------------- helpers
function safe(fn: () => void) {
  try { fn(); } catch (e) { /* cosmetic only */ }
}

function str(v: Cell | undefined): string {
  return String(v ?? "").trim();
}

function need(label: string, v: Cell | undefined): string {
  const s = str(v);
  if (s === "") throw new Error("Please fill in: " + label);
  return s;
}

function dateOf(v: Cell | undefined, label: string): number {
  if (typeof v !== "number" || v < 1) throw new Error(label + " must be a real date (e.g. 15-Mar-2027).");
  return Math.floor(v);
}

function numOf(v: Cell | undefined, label: string): number {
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

function teamSheetName(lead: string): string {
  return lead.replace(/[\\\/\?\*\[\]:]/g, "-").substring(0, 31);
}

function firstEmpty(ws: ExcelScript.Worksheet, col: string, firstRow: number, lastRow: number): number {
  const vals = ws.getRange(col + firstRow + ":" + col + lastRow).getValues();
  for (let i = 0; i < vals.length; i++) {
    if (String(vals[i][0]).trim() === "") return firstRow + i;
  }
  return 0;
}

function currentRosterRow(ros: ExcelScript.Worksheet, name: string): number {
  const vals = ros.getRange("A" + ROST_FIRST + ":K" + ROST_LAST).getValues();
  for (let i = vals.length - 1; i >= 0; i--) {
    if (String(vals[i][1]).trim() === name && String(vals[i][5]).trim() === "") return ROST_FIRST + i;
  }
  return 0;
}

function onRoster(ros: ExcelScript.Worksheet, name: string): boolean {
  const vals = ros.getRange("B" + ROST_FIRST + ":B" + ROST_LAST).getValues();
  return vals.some(r => String(r[0]).trim() === name);
}

function leadList(wb: ExcelScript.Workbook): string[] {
  return wb.getWorksheet("Teams").getRange("A7:A26").getValues().map(r => String(r[0]).trim()).filter(s => s !== "");
}

function checkLead(wb: ExcelScript.Workbook, lead: string): ExcelScript.Worksheet {
  if (leadList(wb).indexOf(lead) < 0) throw new Error("'" + lead + "' is not on the Teams list. Use ADD TEAM LEAD first.");
  const ws = wb.getWorksheet(teamSheetName(lead));
  if (!ws) throw new Error("There is no team sheet called '" + teamSheetName(lead) + "'.");
  return ws;
}

function firstRampStage(wb: ExcelScript.Workbook): string {
  const vals = wb.getWorksheet("Ramping").getRange("F7:F16").getValues();
  for (const r of vals) if (String(r[0]).trim() !== "") return String(r[0]).trim();
  throw new Error("No ramp stages are listed on the Ramping tab (F7:F16).");
}

function appendRampRow(wb: ExcelScript.Workbook, name: string, serial: number, stage: string) {
  const rp = wb.getWorksheet("Ramping");
  const r = firstEmpty(rp, "H", 7, 206);
  if (r === 0) throw new Error("The ramp-progress table on Ramping is full (200 rows).");
  rp.getRange("H" + r + ":J" + r).setValues([[name, serial, stage]]);
  rp.getRange("I" + r).setNumberFormat("dd-mmm-yyyy");
}

// last row that holds formulas on a team sheet (its used range)
function lastFormulaRow(ws: ExcelScript.Worksheet): number {
  const u = ws.getUsedRange();
  return u.getRowIndex() + u.getRowCount();
}

// first free row on a team sheet (rows already carry formulas; "free" = no employee yet)
function nextTeamRow(ws: ExcelScript.Worksheet, lastF: number): number {
  const b = ws.getRange("B" + LOG_FIRST + ":B" + lastF).getValues();
  let last = -1;
  for (let i = 0; i < b.length; i++) if (String(b[i][0]).trim() !== "") last = i;
  return LOG_FIRST + last + 1;
}

// one daily row per calendar day d1..d2 for this person on the team sheet; returns how many NEW rows were made.
// Days the person already has on that sheet (e.g. they are returning to an old team) are reused, never duplicated.
function appendTeamRows(wb: ExcelScript.Workbook, lead: string, name: string, d1: number, d2: number): number {
  const ws = checkLead(wb, lead);
  if (d2 - d1 + 1 < 1) return 0;
  const lastF = lastFormulaRow(ws);
  const have: { [day: number]: boolean } = {};
  const ab = ws.getRange("A" + LOG_FIRST + ":B" + lastF).getValues();
  for (const r of ab) {
    if (String(r[1]).trim() === name && typeof r[0] === "number") have[r[0]] = true;
  }
  const arr: Cell[][] = [];
  for (let d = d1; d <= d2; d++) if (!have[d]) arr.push([d, name]);
  const n = arr.length;
  if (n === 0) return 0;
  const firstR = nextTeamRow(ws, lastF);
  const lastR = firstR + n - 1;
  if (lastR > lastF) {
    // out of pre-filled formula rows: copy the last formula row down
    ws.getRange("C" + (lastF + 1) + ":" + LOG_LASTCOL + lastR).copyFrom("C" + lastF + ":" + LOG_LASTCOL + lastF);
  }
  ws.getRange("A" + firstR + ":B" + lastR).setValues(arr);
  ws.getRange("A" + firstR + ":A" + lastR).setNumberFormat("dd-mmm-yy");
  return n;
}

function createJoiner(wb: ExcelScript.Workbook, name: string, lead: string, grp: string,
                      start: number, ramp: boolean, batch: string): number {
  const ros = wb.getWorksheet("Roster");
  checkLead(wb, lead);
  if (onRoster(ros, name)) throw new Error("'" + name + "' is already on the Roster. To change their team use MOVE TEAM.");
  const yr = Number(wb.getWorksheet("Settings").getRange("B3").getValue());
  if (yearOf(start) > yr) throw new Error("Start date is after the tracker year " + yr + ".");
  const r = firstEmpty(ros, "B", ROST_FIRST, ROST_LAST);
  if (r === 0) throw new Error("The Roster is full (400 rows).");
  if (ramp) {
    firstRampStage(wb);
    if (firstEmpty(wb.getWorksheet("Ramping"), "H", 7, 206) === 0) throw new Error("The ramp-progress table on Ramping is full (200 rows).");
  }
  ros.getRange("A" + r + ":F" + r).setValues([["", name, lead, batch, start, ""]]);
  ros.getRange("H" + r).setValue(grp);
  ros.getRange("J" + r).setValue(start);
  ros.getRange("E" + r).setNumberFormat("dd-mmm-yyyy");
  ros.getRange("J" + r).setNumberFormat("dd-mmm-yyyy");
  if (ramp) appendRampRow(wb, name, start, firstRampStage(wb));
  return appendTeamRows(wb, lead, name, Math.max(start, serialOfYmd(yr, 1, 1)), serialOfYmd(yr, 12, 31));
}

// ---------------------------------------------------------------- the nine boxes
function addJoiner(wb: ExcelScript.Workbook, v: Cell[]): string {
  const name = need("New joiner - full name", v[0]);
  const lead = need("Team lead", v[1]);
  const start = dateOf(v[2], "First working day");
  const ramp = str(v[3]).toLowerCase() === "yes";
  const grp = str(v[4]) || "Standard";
  const n = createJoiner(wb, name, lead, grp, start, ramp, "");
  return name + " added to " + lead + " from " + fmtDate(start) + ". " + n + " daily rows created on the " + teamSheetName(lead) + " sheet" +
    (ramp ? "; started in " + firstRampStage(wb) + " on Ramping." : ".") + " Run Refresh All Teams to update the dashboards.";
}

function addRampBatch(wb: ExcelScript.Workbook, v: Cell[]): string {
  const names = need("Names", v[0]).split(";").map(s => s.trim()).filter(s => s !== "");
  const lead = need("Team lead", v[1]);
  const start = dateOf(v[2], "Batch start date");
  const grp = str(v[3]) || "Standard";
  const d = new Date(Math.round((start - 25569) * 86400000));
  const batch = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"][d.getUTCMonth()] +
    "-" + String(d.getUTCFullYear()).substring(2) + " batch";
  let added = 0;
  const skipped: string[] = [];
  for (const nm of names) {
    const problem = tryAddOne(wb, nm, lead, grp, start, batch);
    if (problem === "") added++;
    else skipped.push(nm + " (" + problem + ")");
  }
  if (added === 0) throw new Error("Nobody was added: " + skipped.join("; "));
  return added + " researcher(s) added to " + lead + " in " + firstRampStage(wb) + "." +
    (skipped.length > 0 ? " NOT added: " + skipped.join("; ") : "");
}

// add one batch member; returns "" if it worked, otherwise the reason it did not
function tryAddOne(wb: ExcelScript.Workbook, nm: string, lead: string, grp: string, start: number, batch: string): string {
  try {
    createJoiner(wb, nm, lead, grp, start, true, batch);
    return "";
  } catch (e) {
    return (e as Error).message;
  }
}

function advanceRamp(wb: ExcelScript.Workbook, v: Cell[]): string {
  const name = need("Employee", v[0]);
  const eff = dateOf(v[1], "Effective date");
  const graduateNow = str(v[2]).toLowerCase().indexOf("graduate") === 0;
  const ros = wb.getWorksheet("Roster");
  const r = currentRosterRow(ros, name);
  if (r === 0) throw new Error("No current Roster row for '" + name + "'.");
  const cur = String(ros.getRange("G" + r).getValue()).trim();
  if (cur === "" || cur.toLowerCase() === "graduated") throw new Error(name + " is not currently in the ramping programme.");
  let next = "Graduated";
  if (!graduateNow) {
    const stages = wb.getWorksheet("Ramping").getRange("F7:F16").getValues().map(x => String(x[0]).trim()).filter(s => s !== "");
    const idx = stages.findIndex(s => s.toLowerCase() === cur.toLowerCase());
    if (idx >= 0 && idx + 1 < stages.length && stages[idx + 1].toLowerCase() !== "graduated") next = stages[idx + 1];
  }
  appendRampRow(wb, name, eff, next);
  return name + " moves from " + cur + " to " + next + " from " + fmtDate(eff) + ".";
}

function removeLeaver(wb: ExcelScript.Workbook, v: Cell[]): string {
  const name = need("Employee", v[0]);
  const d = dateOf(v[1], "Last working day");
  const ros = wb.getWorksheet("Roster");
  const r = currentRosterRow(ros, name);
  if (r === 0) throw new Error("No current Roster row for '" + name + "'.");
  const start = ros.getRange("E" + r).getValue();
  if (typeof start === "number" && d < start) throw new Error("That is before their start date.");
  ros.getRange("F" + r).setValue(d);
  ros.getRange("F" + r).setNumberFormat("dd-mmm-yyyy");
  return name + " is excluded after " + fmtDate(d) + ".";
}

function moveTeam(wb: ExcelScript.Workbook, v: Cell[]): string {
  const name = need("Employee", v[0]);
  const newLead = need("NEW team lead", v[1]);
  const eff = dateOf(v[2], "First day in the new team");
  const ros = wb.getWorksheet("Roster");
  const r = currentRosterRow(ros, name);
  if (r === 0) throw new Error("No current Roster row for '" + name + "'.");
  const old = ros.getRange("A" + r + ":K" + r).getValues()[0];
  if (String(old[2]).trim().toLowerCase() === newLead.toLowerCase()) throw new Error("They are already in that team.");
  if (typeof old[4] === "number" && eff <= old[4]) throw new Error("The move date must be after their current start date.");
  const r2 = firstEmpty(ros, "B", ROST_FIRST, ROST_LAST);
  if (r2 === 0) throw new Error("The Roster is full (400 rows).");
  const yr = Number(wb.getWorksheet("Settings").getRange("B3").getValue());
  // create the rows on the new team sheet FIRST: if that fails, nothing else has changed
  const n = appendTeamRows(wb, newLead, name, eff, serialOfYmd(yr, 12, 31));
  ros.getRange("A" + r2 + ":F" + r2).setValues([[old[0], old[1], newLead, old[3], eff, ""]]);
  ros.getRange("H" + r2 + ":K" + r2).setValues([[old[7], old[8], old[9], old[10]]]); // G is a formula - skipped
  ros.getRange("E" + r2).setNumberFormat("dd-mmm-yyyy");
  ros.getRange("F" + r).setValue(eff - 1);
  ros.getRange("F" + r).setNumberFormat("dd-mmm-yyyy");
  return name + " moves to " + newLead + " from " + fmtDate(eff) + " (" + n + " new rows on their new team sheet). Earlier days stay with the old team.";
}

function addTeamLead(wb: ExcelScript.Workbook, v: Cell[]): string {
  const name = need("New team lead - full name", v[0]);
  const tm = wb.getWorksheet("Teams");
  const leads = leadList(wb);
  if (leads.indexOf(name) >= 0) throw new Error("'" + name + "' is already a team lead.");
  const sn = teamSheetName(name);
  if (wb.getWorksheet(sn)) throw new Error("A sheet called '" + sn + "' already exists.");
  const r = firstEmpty(tm, "A", 7, 26);
  if (r === 0) throw new Error("The Teams list is full (20).");
  const tpl = wb.getWorksheet("_Template");
  if (!tpl) throw new Error("The hidden '_Template' sheet is missing.");
  let anchor = wb.getWorksheet("Due_Diligence");
  for (const l of leads) {
    const w = wb.getWorksheet(teamSheetName(l));
    if (w) anchor = w;
  }
  const ws = tpl.copy(ExcelScript.WorksheetPositionType.after, anchor);
  ws.setName(sn);
  ws.setVisibility(ExcelScript.SheetVisibility.visible);
  ws.getRange("A1").setValue(name + " - daily tracker");
  if (ws.getProtection().getProtected()) { ws.getProtection().unprotect(); reprotect.push(ws); }
  tm.getRange("A" + r + ":C" + r).setValues([[name, "All Rounders", "Y"]]);
  return name + " added with their own team tab '" + sn + "'. Now use ADD JOINER or MOVE TEAM to give them people.";
}

function newWeightage(wb: ExcelScript.Workbook, v: Cell[]): string {
  const eff = dateOf(v[0], "Applies from");
  const col = str(v[1]);
  const wt = wb.getWorksheet("Weightages");
  const dates = wt.getRange("A7:A21").getValues();
  let lastIdx = -1;
  for (let i = 0; i < dates.length; i++) if (typeof dates[i][0] === "number") lastIdx = i;
  if (lastIdx < 0) throw new Error("Type the first weightage row by hand.");
  const lastDate = dates[lastIdx][0] as number;
  if (eff < lastDate) throw new Error("The date must be on or after the latest row (" + fmtDate(lastDate) + ").");
  let k = -1;
  let val = 0;
  if (col !== "") {
    const heads = wt.getRange("B6:Q6").getValues()[0].map(x => String(x).trim());
    k = heads.indexOf(col);
    if (k < 0) throw new Error("Weight '" + col + "' not found.");
    val = numOf(v[2], "New weight");
    if (val < 0) throw new Error("A weight cannot be negative.");
  }
  let r = 7 + lastIdx;
  if (eff === lastDate) {
    if (k < 0) throw new Error("There is already a row for that date - pick which weight changed.");
  } else {
    if (lastIdx >= 14) throw new Error("The weightage table is full (15 versions).");
    const prev = wt.getRange("B" + r + ":Q" + r).getValues()[0];
    r = r + 1;
    wt.getRange("A" + r).setValue(eff);
    wt.getRange("A" + r).setNumberFormat("dd-mmm-yyyy");
    wt.getRange("B" + r + ":Q" + r).setValues([prev]);
    wt.getRange("R" + r).setValue("New version - edit the changed weights");
  }
  if (k >= 0) {
    wt.getRange(String.fromCharCode(66 + k) + r).setValue(val);
    wt.getRange("R" + r).setValue(col + " = " + val + " (added by script)");
  }
  return "Weightage row " + r + " dated " + fmtDate(eff) + (k >= 0 ? ": " + col + " = " + val + "." : " added as a copy of the latest - now type over the weights that changed.");
}

function newBaseTarget(wb: ExcelScript.Workbook, v: Cell[]): string {
  const grp = need("Target group", v[0]);
  const eff = dateOf(v[1], "Applies from");
  const t = numOf(v[2], "New target (PPD)");
  if (t <= 0) throw new Error("The target must be greater than 0.");
  const bt = wb.getWorksheet("Base_Targets");
  const tbl = bt.getRange("D7:E46").getValues();
  for (let i = 0; i < tbl.length; i++) {
    if (String(tbl[i][1]).trim().toLowerCase() === grp.toLowerCase() && tbl[i][0] === eff) {
      throw new Error("A target for '" + grp + "' on that exact date already exists (row " + (7 + i) + "). Edit that row instead.");
    }
  }
  const r = firstEmpty(bt, "D", 7, 46);
  if (r === 0) throw new Error("The target table is full.");
  bt.getRange("D" + r + ":G" + r).setValues([[eff, grp, t, "Added by script"]]);
  bt.getRange("D" + r).setNumberFormat("dd-mmm-yyyy");
  return "'" + grp + "' base target becomes " + t + " from " + fmtDate(eff) + ". Earlier dates are unchanged.";
}

function newRampTarget(wb: ExcelScript.Workbook, v: Cell[]): string {
  const stage = need("Ramp week", v[0]);
  const eff = dateOf(v[1], "Applies from");
  const t = numOf(v[2], "Target PPD");
  if (t <= 0) throw new Error("The target must be greater than 0.");
  const rp = wb.getWorksheet("Ramping");
  const r = firstEmpty(rp, "A", 7, 46);
  if (r === 0) throw new Error("The stage-target table is full.");
  rp.getRange("A" + r + ":D" + r).setValues([[eff, stage, t, "Added by script"]]);
  rp.getRange("A" + r).setNumberFormat("dd-mmm-yyyy");
  return "'" + stage + "' target becomes " + t + " from " + fmtDate(eff) + ".";
}
