// Returns everyone who is AMBER or RED on Due_Diligence, for a Power Automate
// scheduled flow to turn into Teams / email messages. Also usable on its own.

interface Alert {
  employee: string;
  lead: string;
  status: string;
  pendingDays: number;
  lastUpdate: string;
}

function main(workbook: ExcelScript.Workbook): Alert[] {
  const dd = workbook.getWorksheet("Due_Diligence");
  const rows = dd.getRange("A37:G436").getValues();
  const out: Alert[] = [];
  for (const r of rows) {
    const status = String(r[6]);
    if (status !== "RED" && status !== "AMBER") continue;
    const last = r[3];
    out.push({
      employee: String(r[0]),
      lead: String(r[1]),
      status: status,
      pendingDays: Number(r[5]),
      lastUpdate: typeof last === "number" ? new Date(Math.round(((last as number) - 25569) * 86400000)).toISOString().substring(0, 10) : String(last)
    });
  }
  // RED first, then most pending days
  out.sort((a, b) => (a.status === b.status ? b.pendingDays - a.pendingDays : a.status === "RED" ? -1 : 1));
  return out;
}
