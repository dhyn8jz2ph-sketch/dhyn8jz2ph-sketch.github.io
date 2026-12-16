/** JSON backup (same shape as the desktop app) plus Excel and CSV. */

import { APP_VERSION } from "./version.js";
import { formatUk, naturalCompare, planRows, statusPhrase } from "./logic.js";

export function backupFile(state) {
  return {
    format: "county-plastics-backup",
    version: 1,
    appVersion: APP_VERSION,
    exportedAt: new Date().toISOString(),
    assets: state.assets,
    jobs: state.jobs,
    tasks: state.tasks,
    machines: state.machines || [],
    checks: state.checks || [],
    staff: state.staff || [],
    hours: state.hours || [],
    defects: state.defects || [],
    skips: state.skips || [],
  };
}

export function readBackup(data) {
  if (!data || data.format !== "county-plastics-backup" || data.version !== 1) throw new Error("That file is not a County Plastics backup.");
  if (!Array.isArray(data.assets) || !Array.isArray(data.jobs) || !Array.isArray(data.tasks)) throw new Error("The backup is missing its records.");
  return {
    assets: data.assets,
    jobs: data.jobs,
    tasks: data.tasks,
    machines: Array.isArray(data.machines) ? data.machines : undefined,
    checks: Array.isArray(data.checks) ? data.checks : undefined,
    staff: Array.isArray(data.staff) ? data.staff : undefined,
    hours: Array.isArray(data.hours) ? data.hours : undefined,
    defects: Array.isArray(data.defects) ? data.defects : undefined,
    skips: Array.isArray(data.skips) ? data.skips : undefined,
  };
}

function download(filename, blob) {
  const url = URL.createObjectURL(blob);
  const link = document.createElement("a");
  link.href = url;
  link.download = filename;
  document.body.appendChild(link);
  link.click();
  link.remove();
  setTimeout(() => URL.revokeObjectURL(url), 1000);
}

export function downloadJson(state) {
  const stamp = state.today.replaceAll("-", "");
  download(`County-Plastics-backup-${stamp}.json`, new Blob([JSON.stringify(backupFile(state), null, 2)], { type: "application/json" }));
}

export function downloadCsv(state) {
  const header = ["Ref", "Date", "Equipment", "Category", "Work done", "Done by", "Parts", "Notes", "Cost", "Needs checking", "Check detail"];
  const lines = [header.join(",")];
  for (const job of [...state.jobs].sort((a, b) => a.ref.localeCompare(b.ref))) {
    const cells = [job.ref, formatUk(job.date, job.precision), job.equipmentText, job.category, job.workDone, job.doneBy, job.parts, job.notes, job.cost ?? "", job.needsCheck ? "Yes" : "", job.checkReason];
    lines.push(cells.map(csvCell).join(","));
  }
  const stamp = state.today.replaceAll("-", "");
  download(`County-Plastics-records-${stamp}.csv`, new Blob([lines.join("\r\n")], { type: "text/csv;charset=utf-8" }));
}

function csvCell(value) {
  const text = String(value ?? "");
  return /[",\r\n]/.test(text) ? `"${text.replaceAll('"', '""')}"` : text;
}

export function downloadExcel(state) {
  const XLSX = window.XLSX;
  if (!XLSX) throw new Error("The Excel tools have not loaded. Reload the page once while you are online.");
  const taskName = new Map(state.tasks.map((task) => [task.id, `${task.name} — ${task.equipment}`]));
  const records = [["Ref", "Date", "Precision", "Equipment", "Category", "Work done", "Done by", "Parts", "Notes", "Cost", "Needs checking", "Check detail", "Completes task"]];
  for (const job of [...state.jobs].sort((a, b) => a.ref.localeCompare(b.ref))) {
    records.push([job.ref, formatUk(job.date, job.precision), job.precision, job.equipmentText, job.category, job.workDone, job.doneBy, job.parts, job.notes, job.cost ?? "", job.needsCheck ? "Yes" : "", job.checkReason, job.planTaskId ? (taskName.get(job.planTaskId) || "") : ""]);
  }
  const planned = [["Task", "Equipment", "Interval months", "Basis", "Last done", "Next due", "Status", "Evidence"]];
  for (const row of planRows(state.tasks, state.jobs, state.today, state.hours || [], state.skips || [])) {
    planned.push([row.name, row.equipment, row.intervalMonths, row.basis, row.lastDone ? formatUk(row.lastDone, row.lastPrecision) : "", row.nextDue ? formatUk(row.nextDue, "day") : "", statusPhrase(row), row.evidence]);
  }
  const equipment = [["Code", "Name", "Category", "Location", "Notes", "Active"], ...state.assets.map((asset) => [asset.code, asset.name, asset.category, asset.location, asset.notes, asset.active ? "Yes" : "No"])];
  const checks = [["Ref", "Date", "Equipment", "As transcribed", "What to check"]];
  for (const job of state.jobs.filter((item) => item.needsCheck).sort((a, b) => a.ref.localeCompare(b.ref))) {
    checks.push([job.ref, formatUk(job.date, job.precision), job.equipmentText, job.workDone, job.checkReason]);
  }
  const book = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(book, XLSX.utils.aoa_to_sheet(records), "Records");
  XLSX.utils.book_append_sheet(book, XLSX.utils.aoa_to_sheet(planned), "Planner");
  XLSX.utils.book_append_sheet(book, XLSX.utils.aoa_to_sheet(equipment), "Equipment");
  const staffRows = [["Name", "Role or company", "Active", "Group"]];
  for (const person of [...(state.staff || [])].sort((a, b) => naturalCompare(a.name, b.name))) {
    staffRows.push([person.name, person.role, person.active ? "Yes" : "No", person.role.trim() || "County Plastics"]);
  }
  XLSX.utils.book_append_sheet(book, XLSX.utils.aoa_to_sheet(staffRows), "Staff");
  XLSX.utils.book_append_sheet(book, XLSX.utils.aoa_to_sheet(checks), "Check these");
  const hourRows = [["Date", "Machine", "Hours", "Note"]];
  for (const row of [...(state.hours || [])].sort((a, b) => b.date.localeCompare(a.date))) hourRows.push([formatUk(row.date), row.equipmentText || "", row.hours, row.note || ""]);
  const defectRows = [["Date", "Machine", "What happened", "Status", "Out of service", "Detail"]];
  for (const row of [...(state.defects || [])].sort((a, b) => b.date.localeCompare(a.date))) defectRows.push([formatUk(row.date), row.equipmentText || "", row.title, row.status === "closed" ? "✓ CLOSED" : "⚠ OPEN", row.putsOutOfService ? "Yes" : "", row.detail || ""]);
  XLSX.utils.book_append_sheet(book, XLSX.utils.aoa_to_sheet(hourRows), "Hour readings");
  XLSX.utils.book_append_sheet(book, XLSX.utils.aoa_to_sheet(defectRows), "Defects");
  const skipRows = [["Date", "Routine", "Machine", "Item", "Reason", "Removed"]];
  for (const row of [...(state.skips || [])].sort((a, b) => b.date.localeCompare(a.date))) skipRows.push([formatUk(row.date), row.taskName || "", row.machineName || "", row.itemKey || "", row.reason || "", row.removed ? "Yes" : ""]);
  XLSX.utils.book_append_sheet(book, XLSX.utils.aoa_to_sheet(skipRows), "Skips");
  const stamp = state.today.replaceAll("-", "");
  XLSX.writeFile(book, `County-Plastics-maintenance-${stamp}.xlsx`);
}

function sheetRows(workbook, name) {
  const sheet = workbook.Sheets[name];
  if (!sheet) return [];
  return XLSXRows(sheet);
}

function XLSXRows(sheet) {
  return window.XLSX.utils.sheet_to_json(sheet, { defval: "", raw: false });
}

export async function readExcelFile(file) {
  const XLSX = window.XLSX;
  if (!XLSX) throw new Error("The Excel tools have not loaded. Reload the page once while you are online.");
  const buffer = await file.arrayBuffer();
  const book = XLSX.read(buffer, { type: "array" });
  const records = sheetRows(book, "Records");
  const planner = sheetRows(book, "Planner");
  const equipment = sheetRows(book, "Equipment");
  if (!records.length && !planner.length && !equipment.length) throw new Error("The workbook has no Records, Planner or Equipment sheet this app recognises.");
  return { records, planner, equipment };
}

export function applyExcel(state, imported) {
  const assets = state.assets.map((asset) => ({ ...asset }));
  const tasks = state.tasks.map((task) => ({ ...task }));
  const jobs = state.jobs.map((job) => ({ ...job }));
  const assetByCode = new Map(assets.map((asset) => [asset.code.toLowerCase(), asset]));
  const assetByName = new Map(assets.map((asset) => [asset.name.toLowerCase(), asset]));
  for (const row of imported.equipment) {
    const code = text(row, "Code") || text(row, "Name").slice(0, 12).toUpperCase().replace(/\s+/g, "-");
    const name = text(row, "Name") || code;
    if (!name) continue;
    const active = !/^(no|inactive|false)$/i.test(text(row, "Active"));
    const existing = assetByCode.get(code.toLowerCase());
    if (existing) {
      existing.name = name;
      existing.category = text(row, "Category") || existing.category;
      existing.location = text(row, "Location");
      existing.notes = text(row, "Notes");
      existing.active = active;
    } else {
      const asset = { id: crypto.randomUUID(), code, name, category: text(row, "Category") || "Other machinery", location: text(row, "Location"), notes: text(row, "Notes"), active };
      assets.push(asset);
      assetByCode.set(code.toLowerCase(), asset);
      assetByName.set(name.toLowerCase(), asset);
    }
  }
  for (const row of imported.planner) {
    const name = text(row, "Task", "Name");
    if (!name) continue;
    const equipment = text(row, "Equipment") || name;
    const interval = Number(String(text(row, "Interval months", "Interval")).replace(/[^\d]/g, ""));
    const months = Number.isInteger(interval) && interval >= 1 && interval <= 120 ? interval : 12;
    const basis = text(row, "Basis") || "Suggested";
    const existing = tasks.find((task) => task.name.toLowerCase() === name.toLowerCase() && (task.equipment.toLowerCase() === equipment.toLowerCase()));
    if (existing) {
      existing.intervalMonths = months;
      if (basis) existing.basis = basis;
      const evidence = text(row, "Evidence");
      if (evidence) existing.evidence = evidence;
    } else {
      tasks.push({ id: crypto.randomUUID(), name, equipment, assetId: null, intervalMonths: months, basis, evidence: text(row, "Evidence"), statutory: /statutory|loler/i.test(basis + name), sortOrder: tasks.length + 1 });
    }
  }
  const jobByRef = new Map(jobs.map((job) => [job.ref, job]));
  for (const row of imported.records) {
    const equipmentText = text(row, "Equipment");
    const workDone = text(row, "Work done", "Work", "Description");
    if (!equipmentText && !workDone) continue;
    const parsed = parseDateCell(text(row, "Date"));
    if (!parsed) throw new Error(`A records row has no usable date ("${text(row, "Date") || "blank"}"). Use dd/mm/yyyy.`);
    const precisionText = text(row, "Precision").toLowerCase();
    const check = text(row, "Needs checking", "Check").toLowerCase();
    const completes = text(row, "Completes task");
    const task = tasks.find((item) => `${item.name} — ${item.equipment}`.toLowerCase() === completes.toLowerCase() || item.name.toLowerCase() === completes.toLowerCase());
    const costText = text(row, "Cost").replace(/[£,\s]/g, "");
    const cost = costText === "" ? null : Number(costText);
    const asset = assetByName.get(equipmentText.toLowerCase());
    const next = {
      bookPage: null,
      date: parsed.iso,
      precision: precisionText === "month" || precisionText === "day" ? precisionText : parsed.precision,
      equipmentText: equipmentText || "Unnamed equipment",
      assetId: asset ? asset.id : null,
      category: text(row, "Category") || "Other machinery",
      workDone: workDone || "(no description)",
      doneBy: text(row, "Done by", "By"),
      parts: text(row, "Parts"),
      notes: text(row, "Notes"),
      cost: cost != null && Number.isFinite(cost) ? cost : null,
      needsCheck: check === "yes" || check === "y" || check === "check",
      checkReason: text(row, "Check detail", "What to check"),
      planTaskId: task && !/^(no|none)$/i.test(completes) ? task.id : null,
      skipPlanner: /^(no|none)$/i.test(completes),
    };
    const ref = text(row, "Ref");
    const existing = ref ? jobByRef.get(ref) : null;
    if (existing) {
      const bookPage = existing.bookPage ?? null;
      Object.assign(existing, next, { bookPage });
    } else {
      const job = { ...next, id: crypto.randomUUID(), ref: ref || nextRefLocal(jobs) };
      jobs.push(job);
      jobByRef.set(job.ref, job);
    }
  }
  return { assets, jobs, tasks, machines: state.machines, checks: state.checks, staff: state.staff, hours: state.hours, defects: state.defects, skips: state.skips };
}

function nextRefLocal(jobs) {
  let max = 0;
  for (const job of jobs) {
    const n = Number(String(job.ref || "").replace(/^CP-/i, ""));
    if (n > max) max = n;
  }
  return `CP-${String(max + 1).padStart(4, "0")}`;
}

function text(row, ...names) {
  const keys = Object.keys(row);
  for (const name of names) {
    const key = keys.find((item) => item.trim().toLowerCase() === name.toLowerCase());
    if (key) return String(row[key] ?? "").trim();
  }
  return "";
}

function parseDateCell(value) {
  const s = String(value || "").trim();
  const uk = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
  if (uk) return { iso: `${uk[3]}-${uk[2].padStart(2, "0")}-${uk[1].padStart(2, "0")}`, precision: "day" };
  const month = s.match(/^(\d{1,2})\/(\d{4})$/);
  if (month) return { iso: `${month[2]}-${month[1].padStart(2, "0")}-01`, precision: "month" };
  const iso = s.match(/^(\d{4})-(\d{2})-(\d{2})/);
  if (iso) return { iso: `${iso[1]}-${iso[2]}-${iso[3]}`, precision: "day" };
  return null;
}
