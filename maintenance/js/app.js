import * as db from "./db.js";
import { applyExcel, backupFile, downloadCsv, downloadExcel, downloadJson, readBackup, readExcelFile } from "./io.js";
import {
  BLADE_CHANGE_STEPS, DEFAULT_FLEET, FORKLIFT_DAILY_CHECKS, GRANULATOR_DAILY_CHECKS, LEGAL_NOTES, fleetViews, statusLabel,
} from "./compliance.js";
import {
  CATEGORIES, filterJobs, formatMoney, formatUk, groupTasks, jobsPerYear, londonToday, nextRef, parseUkDate,
  planRows, statusCounts, statusPhrase, suggestTaskId, topEquipment,
} from "./logic.js";

const BACKUP_KEY = "cp-last-backup";
const SNOOZE_KEY = "cp-backup-snooze";

let data = { assets: [], jobs: [], tasks: [], machines: [], checks: [] };
let screen = "home";
let complianceKind = "forklift";
let selectedMachine = "";
let planMode = "attention";
let filters = { search: "", equipment: "All", category: "All", year: "All", onlyCheck: false };
let equipSearch = "";
let dialog = null;
let toast = "";
let persistNote = "";

const app = document.querySelector("#app");

function esc(value) {
  return String(value ?? "").replace(/[&<>"']/g, (ch) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[ch]));
}

function today() { return londonToday(); }

function rows() { return planRows(data.tasks, data.jobs, today()); }

function counts() { return statusCounts(rows()); }

function needsBackup() {
  const snooze = Number(localStorage.getItem(SNOOZE_KEY) || 0);
  if (snooze > Date.now()) return false;
  const last = Number(localStorage.getItem(BACKUP_KEY) || 0);
  return !last || Date.now() - last > 14 * 86400000;
}

function markBackedUp() {
  localStorage.setItem(BACKUP_KEY, String(Date.now()));
  localStorage.removeItem(SNOOZE_KEY);
}

async function refresh() {
  const loaded = await db.loadState();
  if (!loaded.meta.seeded) {
    const response = await fetch(new URL("../data/seed.json", import.meta.url));
    if (!response.ok) throw new Error("The starting records could not be loaded.");
    const seed = await response.json();
    await db.replaceAll(seed);
    data = { assets: seed.assets, jobs: seed.jobs, tasks: seed.tasks, machines: [], checks: [] };
  } else {
    data = loaded;
  }
  if (!data.machines) data.machines = [];
  if (!data.checks) data.checks = [];
  if (data.machines.length === 0) {
    await db.replaceMachines(DEFAULT_FLEET);
    data.machines = DEFAULT_FLEET.map((machine) => ({ ...machine }));
  }
  render();
}

function flash(text) {
  toast = text;
  render();
  setTimeout(() => { if (toast === text) { toast = ""; render(); } }, 4000);
}

function openJob(preset, existing = null) {
  dialog = {
    id: existing?.id || null,
    ref: existing?.ref || "",
    dateText: formatUk(preset?.date || existing?.date || today(), preset?.precision || existing?.precision || "day"),
    assetId: preset?.assetId || existing?.assetId || "",
    equipment: preset?.equipmentText || existing?.equipmentText || "",
    category: preset?.category || existing?.category || "Forklift",
    work: preset?.workDone || existing?.workDone || "",
    doneBy: existing?.doneBy || "",
    parts: existing?.parts || "",
    notes: existing?.notes || "",
    cost: existing?.cost == null ? "" : String(existing.cost),
    taskChoice: preset?.planTaskId || (existing?.skipPlanner ? "none" : existing?.planTaskId || ""),
    needsCheck: existing?.needsCheck || false,
    checkReason: existing?.checkReason || "",
    bookPage: existing?.bookPage ?? null,
    error: "",
  };
  render();
  document.querySelector("#job-date")?.focus();
}

async function saveDialog() {
  const parsed = parseUkDate(dialog.dateText);
  if (!parsed) { dialog.error = "Enter the date as dd/mm/yyyy, or mm/yyyy if the day was not written."; render(); return; }
  const cost = dialog.cost.trim() === "" ? null : Number(dialog.cost);
  if (cost != null && (!Number.isFinite(cost) || cost < 0)) { dialog.error = "Cost must be a number in pounds, or leave it blank."; render(); return; }
  if (!dialog.equipment.trim() || !dialog.work.trim() || !dialog.category.trim()) { dialog.error = "Choose the machine and write what was done."; render(); return; }
  const job = {
    id: dialog.id || crypto.randomUUID(),
    ref: dialog.ref || nextRef(data.jobs),
    bookPage: dialog.bookPage,
    date: parsed.iso,
    precision: parsed.precision,
    equipmentText: dialog.equipment.trim(),
    assetId: dialog.assetId || null,
    category: dialog.category.trim(),
    workDone: dialog.work.trim(),
    doneBy: dialog.doneBy.trim(),
    parts: dialog.parts.trim(),
    notes: dialog.notes.trim(),
    cost,
    needsCheck: dialog.needsCheck,
    checkReason: dialog.needsCheck ? dialog.checkReason.trim() : "",
    planTaskId: dialog.taskChoice && dialog.taskChoice !== "none" ? dialog.taskChoice : null,
    skipPlanner: dialog.taskChoice === "none",
  };
  await db.putJob(job);
  const index = data.jobs.findIndex((item) => item.id === job.id);
  if (index >= 0) data.jobs[index] = job;
  else data.jobs.push(job);
  dialog = null;
  flash(`Saved ${job.ref}.`);
}

function logTask(taskId) {
  const row = rows().find((item) => item.id === taskId);
  if (!row) return;
  const asset = data.assets.find((item) => item.id === row.assetId);
  openJob({
    date: today(),
    precision: "day",
    equipmentText: asset?.name || row.equipment,
    assetId: row.assetId,
    category: asset?.category || "Forklift",
    workDone: row.name,
    planTaskId: row.id,
  });
}

function taskList(list, withExtra) {
  const sections = groupTasks(list);
  if (!sections.length) return `<p class="empty">Nothing in this list. Jobs that are up to date are under ✓ OK.</p>`;
  return sections.map((section) => `
    <section class="group">
      <h3>${esc(section.group)}</h3>
      ${section.machines.map((machine) => `
        <div class="machine">
          <h4>${esc(machine.machine)}</h4>
          <ul class="do-list">
            ${machine.rows.map((row) => `
              <li data-task="${esc(row.id)}">
                <div>
                  <strong>${esc(row.name)}</strong>
                  <div class="detail">${row.lastDone ? `Last done ${esc(formatUk(row.lastDone, row.lastPrecision))}` : "No date yet"} · every ${row.intervalMonths} ${row.intervalMonths === 1 ? "month" : "months"}${row.nextDue ? ` · due ${esc(formatUk(row.nextDue))}` : ""}</div>
                </div>
                <span class="pill ${row.status === "OVERDUE" ? "overdue" : row.status === "DUE SOON" ? "soon" : row.status === "NO RECORD" ? "none" : "ok"}" data-status="${esc(row.status)}">${esc(statusPhrase(row))}</span>
                <button type="button" class="btn" data-log="${esc(row.id)}" title="Log this job against ${esc(row.name)}">Mark done</button>
                ${withExtra ? `<div class="plan-extra">${row.statutory ? `<span class="tag">Statutory</span>` : ""}
                  <label class="interval">Every <input data-interval="${esc(row.id)}" type="number" min="1" max="120" value="${row.intervalMonths}" aria-label="Months between ${esc(row.name)}"> months</label>
                  <span class="detail">${esc(row.basis)}. ${esc(row.evidence)}</span>
                </div>` : ""}
              </li>`).join("")}
          </ul>
        </div>`).join("")}
    </section>`).join("");
}

function charts() {
  const years = jobsPerYear(data.jobs, today());
  const maxYear = Math.max(1, ...years.map((point) => point.value));
  const emphasis = years.reduce((best, point, index, all) => point.value >= all[best].value ? index : best, 0);
  const bars = topEquipment(data.jobs);
  const maxBar = Math.max(1, ...bars.map((bar) => bar.value));
  return `<div class="charts">
    <figure class="card"><h3>Jobs recorded per year</h3>
      <div class="cols" role="img" aria-label="${esc(years.map((point) => `${point.label}: ${point.value} jobs`).join(", "))}">
        ${years.map((point, index) => `<div class="col"><div class="col-val">${point.value}</div><div class="col-track"><div class="${index === emphasis ? "col-bar accent" : "col-bar"}" style="height:${(point.value / maxYear) * 100}%"></div></div><div class="col-lab">${esc(point.label)}</div></div>`).join("")}
      </div>
    </figure>
    <figure class="card"><h3>Most-worked equipment</h3>
      <ul class="hbars">${bars.map((bar, index) => `<li><span class="h-lab">${esc(bar.label)}</span><span class="h-track"><span class="${index === 0 ? "h-bar accent" : "h-bar"}" style="width:${(bar.value / maxBar) * 100}%"></span></span><span class="h-val">${bar.value} jobs</span></li>`).join("")}</ul>
    </figure>
  </div>`;
}

function home() {
  const count = counts();
  const needs = rows().filter((row) => row.status !== "OK");
  const checks = data.jobs.filter((job) => job.needsCheck).length;
  return `<div data-screen="home">
    <div class="banner-wrap"><img src="icons/banner.png" alt="County Plastics Limited. Maintenance records and planner. Barnfield Mill, Union Street, Tyldesley, Manchester, M29 8AR."></div>
    <div class="section-head"><h2>What needs doing</h2>
      <p>Today is ${esc(formatUk(today()))} (Europe/London). Overdue jobs are first, then jobs due within 30 days. Mark done opens a job with the machine and the task already filled in.</p>
    </div>
    <div class="metrics">
      <div class="metric ${count.OVERDUE ? "mark" : ""}"><div class="num">${count.OVERDUE}</div><div class="lbl">⚠ Overdue</div></div>
      <div class="metric ${count["DUE SOON"] ? "mark" : ""}"><div class="num">${count["DUE SOON"]}</div><div class="lbl">◷ Due within 30 days</div></div>
      <div class="metric"><div class="num">${count.OK}</div><div class="lbl">✓ OK</div></div>
      <div class="metric ${count["NO RECORD"] ? "mark" : ""}"><div class="num">${count["NO RECORD"]}</div><div class="lbl">? No record (add a date)</div></div>
    </div>
    ${taskList(needs, false)}
    <p class="no-print"><button type="button" class="btn-secondary" data-go-checks title="Show only the handwriting that still needs a second look">⚠ ${checks} reading${checks === 1 ? "" : "s"} to check</button></p>
    <div class="section-head"><h2>What the book shows</h2></div>
    ${charts()}
    <p class="note">No pages for Sep 2022 to Jun 2023 are in the scan. 2026 in the book covers January to May only. Jobs done since the last entry stay overdue until they are logged.</p>
  </div>`;
}

function records() {
  const names = ["All", ...Array.from(new Set(data.jobs.map((job) => job.equipmentText))).sort((a, b) => a.localeCompare(b))];
  const categories = ["All", ...Array.from(new Set(data.jobs.map((job) => job.category))).sort()];
  const years = ["All", ...Array.from(new Set(data.jobs.map((job) => job.date.slice(0, 4)))).sort()];
  const shown = filterJobs(data.jobs, filters);
  const checks = data.jobs.filter((job) => job.needsCheck).length;
  return `<div data-screen="records">
    <div class="section-head"><h2>Records log</h2>
      <p>${shown.length} of ${data.jobs.length} jobs, newest first. Dates are dd/mm/yyyy. Where the book only gave the month, the date is mm/yyyy.</p>
    </div>
    <div class="filters">
      <label class="field grow">Search<input id="search" value="${esc(filters.search)}" placeholder="e.g. G1, hose, Heli, CP-0042"></label>
      <label class="field">Equipment<select id="filter-equipment">${names.map((name) => `<option ${name === filters.equipment ? "selected" : ""}>${esc(name)}</option>`).join("")}</select></label>
      <label class="field">Category<select id="filter-category">${categories.map((name) => `<option ${name === filters.category ? "selected" : ""}>${esc(name)}</option>`).join("")}</select></label>
      <label class="field">Year<select id="filter-year">${years.map((name) => `<option ${name === filters.year ? "selected" : ""}>${esc(name)}</option>`).join("")}</select></label>
      <label class="checkline"><input id="filter-check" type="checkbox" ${filters.onlyCheck ? "checked" : ""}> Only readings to check (${checks})</label>
    </div>
    <p class="no-print"><button type="button" class="btn" data-add>Add job</button></p>
    ${shown.length === 0 ? `<p class="empty">No jobs match these filters.</p>` : `<div class="table-wrap"><table>
      <thead><tr><th>Ref</th><th>Date</th><th>Equipment</th><th>Work done</th><th>Done by</th><th>Parts</th><th>Cost</th><th>Check</th><th>Notes</th><th class="no-print"></th></tr></thead>
      <tbody>${shown.map((job) => `<tr class="${job.needsCheck ? "check" : ""}" data-ref="${esc(job.ref)}">
        <td>${esc(job.ref)}</td><td>${esc(formatUk(job.date, job.precision))}</td><td>${esc(job.equipmentText)}</td><td>${esc(job.workDone)}</td>
        <td>${esc(job.doneBy)}</td><td>${esc(job.parts)}</td><td>${esc(formatMoney(job.cost))}</td><td>${job.needsCheck ? "⚠ Check" : ""}</td>
        <td class="muted">${esc(job.notes || job.checkReason)}</td>
        <td class="no-print"><button type="button" class="btn-secondary" data-edit="${esc(job.id)}">Edit</button> ${job.needsCheck ? `<button type="button" class="btn-secondary" data-confirm="${esc(job.id)}">Confirm</button>` : ""}</td>
      </tr>`).join("")}</tbody>
    </table></div>`}
  </div>`;
}

function planner() {
  const all = rows();
  const attention = all.filter((row) => row.status !== "OK").length;
  const ok = all.filter((row) => row.status === "OK").length;
  const shown = planMode === "ok" ? all.filter((row) => row.status === "OK") : planMode === "all" ? all : all.filter((row) => row.status !== "OK");
  return `<div data-screen="planner">
    <div class="section-head"><h2>Planner</h2>
      <p>Tasks are grouped by machine. The next due date is the latest matching job plus the interval. Change the months, then click away. Mark done logs a job and moves the date. LOLER is the statutory forklift examination, every 12 months, and there is no date in the book yet.</p>
    </div>
    <div class="segmented" role="group" aria-label="Which planned tasks to show">
      <button type="button" data-mode="attention" aria-pressed="${planMode === "attention"}">Needs attention (${attention})</button>
      <button type="button" data-mode="ok" aria-pressed="${planMode === "ok"}">✓ OK (${ok})</button>
      <button type="button" data-mode="all" aria-pressed="${planMode === "all"}">All tasks (${all.length})</button>
    </div>
    ${taskList(shown, true)}
    <div class="section-head"><h2>What the book shows</h2></div>
    ${charts()}
  </div>`;
}

function equipment() {
  const q = equipSearch.trim().toLowerCase();
  const shown = data.assets.filter((asset) => asset.active && (!q || `${asset.code} ${asset.name} ${asset.category} ${asset.location}`.toLowerCase().includes(q)));
  return `<div data-screen="equipment">
    <div class="section-head"><h2>Equipment register</h2>
      <p>${data.assets.filter((asset) => asset.active).length} machines and places in use. G1 is the USI 37 granulator. G2 is the Zerma 700/1000 granulator. The forklifts include the Goodsense 2.5t, Goodsense 3.5t, Heli 3t and VOTE 2t. Each forklift needs a LOLER examination every 12 months.</p>
    </div>
    <div class="filters"><label class="field grow">Search equipment<input id="equip-search" value="${esc(equipSearch)}" placeholder="Name or place"></label>
      <button type="button" class="btn" data-add-asset>Add asset</button></div>
    ${shown.length === 0 ? `<p class="empty">No equipment matches.</p>` : `<div class="table-wrap"><table>
      <thead><tr><th>Code</th><th>Name</th><th>Category</th><th>Location</th><th>Notes</th><th class="no-print"></th></tr></thead>
      <tbody>${shown.map((asset) => `<tr><td>${esc(asset.code)}</td><td>${esc(asset.name)}</td><td>${esc(asset.category)}</td><td>${esc(asset.location)}</td><td class="muted">${esc(asset.notes)}</td>
        <td class="no-print"><button type="button" class="btn-secondary" data-edit-asset="${esc(asset.id)}">Edit</button></td></tr>`).join("")}
      </tbody></table></div>`}
  </div>`;
}

function backup() {
  return `<div data-screen="backup">
    <div class="section-head"><h2>Backup and export</h2>
      <p>The records live in this browser, on this PC. Save a copy before clearing the browser, and when you want the same book on another computer.</p>
    </div>
    <div class="charts">
      <article class="card"><h3>Backup file</h3><p>One JSON file with every job, machine and planned task. The desktop app uses the same file.</p>
        <p class="no-print"><button type="button" class="btn" data-export="json">Save backup</button></p>
        <label class="field">Restore a backup<input id="import-json" type="file" accept="application/json,.json"></label>
      </article>
      <article class="card"><h3>Excel and CSV</h3><p>Excel has Records, Planner, Equipment and the readings still to check. CSV is the job list for a spreadsheet.</p>
        <p class="no-print"><button type="button" class="btn" data-export="xlsx">Export Excel</button> <button type="button" class="btn-secondary" data-export="csv">Export CSV</button></p>
        <label class="field">Import an Excel export<input id="import-xlsx" type="file" accept=".xlsx,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"></label>
      </article>
    </div>
    <p class="note">${persistNote}</p>
  </div>`;
}

function reminder() {
  if (!needsBackup() || screen === "backup") return "";
  return `<div class="reminder" role="status"><div><strong>Save a backup when you can.</strong> These records stay in this browser. A backup file is how you keep a copy and move them to another PC.</div>
    <span><button type="button" class="btn" data-screen-jump="backup">Back up now</button> <button type="button" class="btn-secondary" data-snooze>Later</button></span></div>`;
}

function dialogHtml() {
  if (!dialog) return "";
  if (dialog.kind === "asset") return assetDialog();
  const recent = [];
  const seen = new Set();
  for (const job of [...data.jobs].sort((a, b) => b.date.localeCompare(a.date))) {
    if (!job.assetId || seen.has(job.assetId)) continue;
    const asset = data.assets.find((item) => item.id === job.assetId && item.active);
    if (!asset) continue;
    seen.add(job.assetId);
    recent.push(asset);
    if (recent.length === 6) break;
  }
  const related = dialog.assetId ? data.tasks.filter((task) => task.assetId === dialog.assetId) : data.tasks.slice(0, 6);
  const suggestion = suggestTaskId(data.tasks, { equipmentText: dialog.equipment, workDone: dialog.work });
  const suggested = data.tasks.find((task) => task.id === suggestion);
  const hint = dialog.taskChoice === "none" ? "This job will not move a planned task." : dialog.taskChoice ? `Saving marks “${data.tasks.find((task) => task.id === dialog.taskChoice)?.name || "that task"}” done on this date.` : suggested ? `The wording matches “${suggested.name}”. Saving will move that task.` : "Nothing in the wording matches a planned task.";
  return `<dialog><header><h2>${dialog.ref ? `Edit ${esc(dialog.ref)}` : "New maintenance job"}</h2><button type="button" data-close>Close</button></header>
    <div class="modal-body">
      ${dialog.error ? `<p class="form-error">${esc(dialog.error)}</p>` : ""}
      <label class="field">Date<input id="job-date" value="${esc(dialog.dateText)}" placeholder="dd/mm/yyyy"></label>
      <label class="field">Done by<input id="job-by" value="${esc(dialog.doneBy)}" placeholder="Name or contractor"></label>
      <label class="field wide">Machine<select id="job-asset"><option value="">Choose a machine</option>${data.assets.filter((asset) => asset.active).map((asset) => `<option value="${esc(asset.id)}" ${asset.id === dialog.assetId ? "selected" : ""}>${esc(asset.name)}</option>`).join("")}</select></label>
      <div class="wide"><p class="detail">Recent machines</p><div class="chips">${recent.map((asset) => `<button type="button" class="chip" data-pick-asset="${esc(asset.id)}">${esc(asset.name)}</button>`).join("")}</div></div>
      <div class="wide"><p class="detail">Does this complete a planned task?</p><div class="chips">${related.map((task) => `<button type="button" class="${dialog.taskChoice === task.id ? "chip on" : "chip"}" data-pick-task="${esc(task.id)}">${esc(task.name)}</button>`).join("")}</div></div>
      <label class="field wide">Equipment as written<input id="job-equipment" value="${esc(dialog.equipment)}"></label>
      <label class="field">Category<input id="job-category" list="categories" value="${esc(dialog.category)}"></label>
      <datalist id="categories">${CATEGORIES.map((item) => `<option value="${esc(item)}">`).join("")}</datalist>
      <label class="field wide">Work done<textarea id="job-work" rows="3">${esc(dialog.work)}</textarea></label>
      <label class="field">Parts<input id="job-parts" value="${esc(dialog.parts)}"></label>
      <label class="field">Cost (£)<input id="job-cost" value="${esc(dialog.cost)}" inputmode="decimal"></label>
      <label class="field wide">Notes<textarea id="job-notes" rows="2">${esc(dialog.notes)}</textarea></label>
      <label class="field wide">Planned task<select id="job-task"><option value="">Match from the wording</option><option value="none" ${dialog.taskChoice === "none" ? "selected" : ""}>Do not update a planned task</option>${data.tasks.map((task) => `<option value="${esc(task.id)}" ${dialog.taskChoice === task.id ? "selected" : ""}>${esc(task.name)} — ${esc(task.equipment)}</option>`).join("")}</select></label>
      <p class="detail wide">${esc(hint)}</p>
      <label class="checkline wide"><input id="job-check" type="checkbox" ${dialog.needsCheck ? "checked" : ""}> Needs checking (uncertain reading)</label>
      ${dialog.needsCheck ? `<label class="field wide">What to check<input id="job-check-reason" value="${esc(dialog.checkReason)}"></label>` : ""}
    </div>
    <div class="modal-foot"><div>${dialog.id ? `<button type="button" class="btn-quiet" data-delete-job>Delete job</button>` : ""}</div><div><button type="button" class="btn-secondary" data-close>Cancel</button> <button type="button" class="btn" id="save-job">Save job</button></div></div>
  </dialog>`;
}

function assetDialog() {
  const asset = dialog.asset;
  return `<dialog><header><h2>${asset.id ? "Edit asset" : "New asset"}</h2><button type="button" data-close>Close</button></header>
    <div class="modal-body">
      ${dialog.error ? `<p class="form-error">${esc(dialog.error)}</p>` : ""}
      <label class="field">Code<input id="asset-code" value="${esc(asset.code)}"></label>
      <label class="field">Name<input id="asset-name" value="${esc(asset.name)}"></label>
      <label class="field">Category<input id="asset-category" value="${esc(asset.category)}"></label>
      <label class="field">Location<input id="asset-location" value="${esc(asset.location)}"></label>
      <label class="field wide">Notes<textarea id="asset-notes" rows="3">${esc(asset.notes)}</textarea></label>
    </div>
    <div class="modal-foot"><div>${asset.id ? `<button type="button" class="btn-quiet" data-delete-asset>Delete asset</button>` : ""}</div><div><button type="button" class="btn-secondary" data-close>Cancel</button> <button type="button" class="btn" id="save-asset">Save asset</button></div></div>
  </dialog>`;
}

const TITLES = { home: "What needs doing", records: "Records", planner: "Planner", compliance: "Compliance", equipment: "Equipment", backup: "Backup and export" };

function pillClass(status) {
  if (status === "OVERDUE") return "pill overdue";
  if (status === "DUE SOON") return "pill soon";
  if (status === "NO RECORD" || status === "OUT OF SERVICE") return "pill none";
  return "pill ok";
}

function compliance() {
  const views = fleetViews(data.machines || [], data.checks || [], data.jobs, today()).filter((view) => view.machine.kind === complianceKind);
  const overdue = views.filter((view) => view.countsAsOverdue).length;
  const current = views.find((view) => view.machine.id === selectedMachine) || null;
  const notes = LEGAL_NOTES[complianceKind];
  return `<div data-screen="compliance">
    <div class="section-head"><h2>Legal compliance</h2>
      <p>One card per forklift and granulator. ${overdue} in-service ${complianceKind === "forklift" ? "truck" : "machine"}${overdue === 1 ? "" : "s"} with an overdue legal item. Out of service is shown as ⛔ OUT OF SERVICE and is not counted as overdue.</p>
    </div>
    <div class="segmented no-print" role="group" aria-label="Which machines">
      <button type="button" data-kind="forklift" aria-pressed="${complianceKind === "forklift"}">Forklifts</button>
      <button type="button" data-kind="granulator" aria-pressed="${complianceKind === "granulator"}">Granulators</button>
    </div>
    <div class="fleet no-print">
      ${views.map((view) => `<button type="button" class="fleet-card${selectedMachine === view.machine.id ? " on" : ""}" data-machine="${esc(view.machine.id)}"><strong>${esc(view.machine.name)}</strong><span class="${pillClass(view.headline)}">${esc(statusLabel(view.headline))}</span><span class="detail">${view.nextItem ? `Next: ${esc(view.nextItem.title)}` : "No open legal item"}</span></button>`).join("")}
    </div>
    ${current ? machineDetail(current) : `<p class="empty">Choose a machine to see its legal schedule, history and printable sheet.</p>`}
    <details class="card no-print" style="margin-top:16px"><summary>Legal sources</summary>${notes.map((line) => `<p class="detail">${esc(line)}</p>`).join("")}</details>
  </div>`;
}

function machineDetail(view) {
  const machine = view.machine;
  const lines = machine.kind === "forklift" ? FORKLIFT_DAILY_CHECKS : GRANULATOR_DAILY_CHECKS;
  const fuel = machine.kind === "forklift" ? `<label class="field">Fuel<select data-field="fuel">
    ${["unknown", "diesel", "lpg", "electric"].map((value) => `<option value="${value}" ${machine.fuel === value ? "selected" : ""}>${value === "unknown" ? "Unknown" : value[0].toUpperCase() + value.slice(1)}</option>`).join("")}
  </select></label>` : "";
  const people = machine.kind === "forklift" ? `<label class="checkline"><input data-field="liftsPeople" type="checkbox" ${machine.liftsPeople ? "checked" : ""}> Lifts people (LOLER every 6 months)</label>` : "";
  return `<article class="card" data-truck="${esc(machine.id)}">
    <header style="display:flex;justify-content:space-between;gap:12px;flex-wrap:wrap"><h3 style="margin:0">${esc(machine.name)}</h3><span class="${pillClass(view.headline)}">${esc(statusLabel(view.headline))}</span></header>
    ${machine.historyUncertain ? `<p class="form-error">⚠ Check: the old Heli records cannot be told apart, so they are filed on this truck until you say otherwise.</p>` : ""}
    ${!machine.inService ? `<p><strong>Before return to use</strong></p><ul>${view.beforeReturn.map((item) => `<li>${esc(item.title)}: ${esc(statusLabel(item.status))}${item.nextDue ? ` due ${esc(formatUk(item.nextDue))}` : ""}</li>`).join("")}</ul>` : ""}
    <div class="filters no-print">
      <label class="checkline"><input data-field="inService" type="checkbox" ${machine.inService ? "checked" : ""}> In service</label>
      ${fuel}
      <label class="field">Serial<input data-field="serialNumber" value="${esc(machine.serialNumber)}" placeholder="Not filled in"></label>
      <label class="field">Year<input data-field="yearMade" value="${esc(machine.yearMade)}" placeholder="Not filled in"></label>
      <label class="field">Attachments<input data-field="attachments" value="${esc(machine.attachments)}" placeholder="None recorded"></label>
      ${people}
      <label class="field">Hour meter<input data-field="hourMeter" value="${machine.hourMeter ?? ""}"></label>
      <label class="field">Service months<input data-field="serviceEveryMonths" value="${esc(machine.serviceEveryMonths)}"></label>
      <label class="field">Service hours<input data-field="serviceEveryHours" value="${esc(machine.serviceEveryHours)}"></label>
      <button type="button" class="btn" data-save-machine="${esc(machine.id)}">Save machine details</button>
    </div>
    <p class="no-print" style="display:flex;gap:8px;flex-wrap:wrap">
      <button type="button" class="btn-secondary" data-print-mode="sheet">Print compliance sheet</button>
      <button type="button" class="btn-secondary" data-print-mode="daily">Print daily checklist</button>
      ${machine.kind === "granulator" ? `<button type="button" class="btn-secondary" data-print-mode="blades">Print blade-change lockout</button>` : ""}
    </p>
    <table class="screen-table">
      <thead><tr><th>Legal item</th><th>Interval</th><th>Last</th><th>Next</th><th>Status</th><th class="no-print"></th></tr></thead>
      <tbody>${view.items.map((item) => `<tr>
        <td><strong>${esc(item.title)}</strong><div class="detail">${esc(item.rule)} ${esc(item.detail)}</div></td>
        <td>${esc(item.intervalLabel)}</td>
        <td>${item.lastDate ? esc(formatUk(item.lastDate)) : "No date yet"}</td>
        <td>${item.nextDue ? esc(formatUk(item.nextDue)) : ""}</td>
        <td>${esc(statusLabel(item.status))}</td>
        <td class="no-print"><div class="record-date"><input type="date" data-date="${esc(item.key)}" value="${esc(today())}" aria-label="Date for ${esc(item.title)}"><button type="button" class="btn" data-record="${esc(machine.id)}:${esc(item.key)}">Record date</button></div></td>
      </tr>`).join("")}</tbody>
    </table>
    <h3 class="screen-table">Defects and repairs already in the book</h3>
    <div class="screen-table">${view.history.length === 0 ? `<p class="empty">No jobs are linked to this machine yet.</p>` : `<ul>${view.history.slice(0, 12).map((job) => `<li>${esc(formatUk(job.date, job.precision))} ${esc(job.ref)}: ${esc(job.workDone)}</li>`).join("")}</ul>`}</div>
    <section class="print-only print-sheet">
      <h2>County Plastics Limited</h2>
      <p>Barnfield Mill, Union Street, Tyldesley, Manchester, M29 8AR</p>
      <h3>${esc(machine.name)} — compliance sheet</h3>
      <p>${esc(statusLabel(view.headline))}. Fuel: ${esc(machine.fuel)}. Serial: ${esc(machine.serialNumber || "not filled in")}. Year: ${esc(machine.yearMade || "not filled in")}. Attachments: ${esc(machine.attachments || "none recorded")}.</p>
      ${machine.kind === "forklift" ? `<p>LOLER interval: ${machine.liftsPeople ? "6 months because it lifts people" : "12 months"}.</p>` : `<p>PUWER inspection interval: every ${esc(machine.serviceEveryMonths)} months, unless you set a different one.</p>`}
      <table><thead><tr><th>Item</th><th>Last</th><th>Next</th><th>Status</th><th>Source</th></tr></thead>
      <tbody>${view.items.map((item) => `<tr><td>${esc(item.title)}</td><td>${item.lastDate ? esc(formatUk(item.lastDate)) : "No date yet"}</td><td>${item.nextDue ? esc(formatUk(item.nextDue)) : ""}</td><td>${esc(statusLabel(item.status))}</td><td>${esc(item.source)}</td></tr>`).join("")}</tbody></table>
      <p>This sheet is a planner. The competent person’s report of thorough examination is the LOLER record for a forklift. For a granulator, the PUWER inspection record and the LEV test report are the legal records.</p>
    </section>
    <section class="print-only print-daily"><h2>Daily pre-use check — ${esc(machine.name)}</h2>
      <p>Date ________ Operator ________ Pass or fail each line. Do not use the machine if a safety item fails.</p>
      <ul>${lines.map((line) => `<li>${esc(line)} — pass / fail</li>`).join("")}</ul>
      <p>Defect reported to ________ Repaired by ________</p>
    </section>
    ${machine.kind === "granulator" ? `<section class="print-only print-blades"><h2>Blade-change lockout — ${esc(machine.name)}</h2><ol>${BLADE_CHANGE_STEPS.map((step) => `<li>${esc(step)}</li>`).join("")}</ol></section>` : ""}
  </article>`;
}

function render() {
  const count = counts();
  const attention = count.OVERDUE + count["DUE SOON"] + count["NO RECORD"];
  const checks = data.jobs.filter((job) => job.needsCheck).length;
  const body = { home: home, records, planner, compliance, equipment, backup }[screen]();
  app.innerHTML = `<div class="app">
    <aside class="sidebar">
      <div class="brand"><img src="icons/logo.png" alt=""><div><strong>COUNTY PLASTICS LIMITED</strong><span>Barnfield Mill, Union Street, Tyldesley, Manchester, M29 8AR</span></div></div>
      <nav class="nav" aria-label="Sections">
        ${["home", "records", "planner", "compliance", "equipment", "backup"].map((item) => `<button type="button" data-nav="${item}" aria-current="${screen === item ? "page" : "false"}"><span>${TITLES[item]}</span>${item === "home" && attention ? `<span class="badge">${attention}</span>` : ""}${item === "records" && checks ? `<span class="badge">${checks}</span>` : ""}</button>`).join("")}
      </nav>
      <div class="side-foot"><strong>ON THIS PC</strong>Records stay in this browser.<div style="margin-top:8px">${esc(formatUk(today()))} · Europe/London</div></div>
    </aside>
    <main class="main">
      ${reminder()}
      <div class="top"><div><h1>${TITLES[screen]}</h1><p>County Plastics Limited · maintenance records and planner</p></div>
        <div class="top-actions no-print"><button type="button" class="btn" data-export="xlsx">Export Excel</button><button type="button" class="btn-secondary" data-print>Print / PDF</button></div>
      </div>
      ${body}
    </main>
  </div>${toast ? `<div class="toast" data-toast role="status">${esc(toast)}</div>` : ""}${dialogHtml()}`;
  const open = app.querySelector("dialog");
  if (open && !open.open) open.showModal();
}

app.addEventListener("click", async (event) => {
  const target = event.target.closest("button");
  if (!target) return;
  if (target.dataset.nav) { screen = target.dataset.nav; render(); return; }
  if (target.dataset.kind) { complianceKind = target.dataset.kind; selectedMachine = ""; render(); return; }
  if (target.dataset.machine) { selectedMachine = target.dataset.machine; render(); return; }
  if (target.dataset.saveMachine) { await saveMachine(target.dataset.saveMachine); return; }
  if (target.dataset.record) { await recordCheck(target.dataset.record); return; }
  if (target.dataset.printMode) {
    document.body.dataset.print = target.dataset.printMode;
    window.print();
    document.body.dataset.print = "";
    return;
  }
  if (target.dataset.screenJump) { screen = target.dataset.screenJump; render(); return; }
  if (target.dataset.snooze) { localStorage.setItem(SNOOZE_KEY, String(Date.now() + 7 * 86400000)); render(); return; }
  if (target.dataset.log) { logTask(target.dataset.log); return; }
  if (target.dataset.add !== undefined) { openJob(null); return; }
  if (target.dataset.edit) { openJob(null, data.jobs.find((job) => job.id === target.dataset.edit)); return; }
  if (target.dataset.confirm) {
    const job = data.jobs.find((item) => item.id === target.dataset.confirm);
    job.needsCheck = false; job.checkReason = "";
    await db.putJob(job); flash(`${job.ref} confirmed.`); return;
  }
  if (target.dataset.mode) { planMode = target.dataset.mode; render(); return; }
  if (target.dataset.goChecks !== undefined) { filters.onlyCheck = true; screen = "records"; render(); return; }
  if (target.dataset.export) { await doExport(target.dataset.export); return; }
  if (target.dataset.print !== undefined) { window.print(); return; }
  if (target.dataset.close !== undefined) { dialog = null; render(); return; }
  if (target.dataset.pickAsset) { readDialog(); chooseAsset(target.dataset.pickAsset); render(); return; }
  if (target.dataset.pickTask) { readDialog(); dialog.taskChoice = target.dataset.pickTask; render(); return; }
  if (target.id === "save-job") { readDialog(); await saveDialog(); return; }
  if (target.dataset.deleteJob !== undefined) {
    if (!confirm(`Delete ${dialog.ref}? This cannot be undone.`)) return;
    await db.deleteJob(dialog.id);
    data.jobs = data.jobs.filter((job) => job.id !== dialog.id);
    dialog = null; flash("Job deleted."); return;
  }
  if (target.dataset.addAsset !== undefined) { dialog = { kind: "asset", error: "", asset: { id: "", code: "", name: "", category: "Forklift", location: "", notes: "", active: true } }; render(); return; }
  if (target.dataset.editAsset) {
    const asset = data.assets.find((item) => item.id === target.dataset.editAsset);
    dialog = { kind: "asset", error: "", asset: { ...asset } }; render(); return;
  }
  if (target.id === "save-asset") { await saveAsset(); return; }
  if (target.dataset.deleteAsset !== undefined) {
    const used = data.jobs.some((job) => job.assetId === dialog.asset.id) || data.tasks.some((task) => task.assetId === dialog.asset.id);
    if (used) { dialog.error = "This machine is used on a job or a planned task. Edit those first, or leave it in the list."; render(); return; }
    if (!confirm(`Delete ${dialog.asset.name}?`)) return;
    await db.deleteAsset(dialog.asset.id);
    data.assets = data.assets.filter((asset) => asset.id !== dialog.asset.id);
    dialog = null; flash("Asset deleted."); return;
  }
});

app.addEventListener("change", async (event) => {
  const target = event.target;
  if (target.id === "search") { filters.search = target.value; render(); return; }
  if (target.id === "filter-equipment") { filters.equipment = target.value; render(); return; }
  if (target.id === "filter-category") { filters.category = target.value; render(); return; }
  if (target.id === "filter-year") { filters.year = target.value; render(); return; }
  if (target.id === "filter-check") { filters.onlyCheck = target.checked; render(); return; }
  if (target.id === "equip-search") { equipSearch = target.value; render(); return; }
  if (target.id === "job-asset") { readDialog(); chooseAsset(target.value); render(); return; }
  if (target.id === "job-check") { readDialog(); render(); return; }
  if (target.dataset.interval) {
    const months = Number(target.value);
    const task = data.tasks.find((item) => item.id === target.dataset.interval);
    if (!task || !Number.isInteger(months) || months < 1 || months > 120) { render(); return; }
    task.intervalMonths = months;
    await db.putTask(task);
    flash("Interval updated.");
    return;
  }
  if (target.id === "import-json") { await importJson(target.files[0]); target.value = ""; return; }
  if (target.id === "import-xlsx") { await importExcel(target.files[0]); target.value = ""; return; }
});

function readDialog() {
  if (!dialog || dialog.kind === "asset") return;
  const value = (id) => document.getElementById(id)?.value ?? dialog[id];
  dialog.dateText = value("job-date");
  dialog.doneBy = value("job-by");
  dialog.equipment = value("job-equipment");
  dialog.category = value("job-category");
  dialog.work = value("job-work");
  dialog.parts = value("job-parts");
  dialog.cost = value("job-cost");
  dialog.notes = value("job-notes");
  dialog.taskChoice = value("job-task");
  dialog.needsCheck = Boolean(document.getElementById("job-check")?.checked);
  dialog.checkReason = document.getElementById("job-check-reason")?.value ?? dialog.checkReason;
  dialog.assetId = value("job-asset");
}

function chooseAsset(id) {
  dialog.assetId = id;
  const asset = data.assets.find((item) => item.id === id);
  if (asset) { dialog.equipment = asset.name; dialog.category = asset.category; }
}

async function saveAsset() {
  const asset = {
    ...dialog.asset,
    code: document.getElementById("asset-code").value.trim().toUpperCase(),
    name: document.getElementById("asset-name").value.trim(),
    category: document.getElementById("asset-category").value.trim(),
    location: document.getElementById("asset-location").value.trim(),
    notes: document.getElementById("asset-notes").value.trim(),
    active: true,
  };
  if (!asset.code || !asset.name || !asset.category) { dialog.error = "Enter a code, a name and a category."; render(); return; }
  if (data.assets.some((item) => item.code.toLowerCase() === asset.code.toLowerCase() && item.id !== asset.id)) { dialog.error = `Asset code ${asset.code} is already used.`; render(); return; }
  if (!asset.id) asset.id = crypto.randomUUID();
  await db.putAsset(asset);
  const index = data.assets.findIndex((item) => item.id === asset.id);
  if (index >= 0) data.assets[index] = asset; else data.assets.push(asset);
  dialog = null; flash("Asset saved.");
}

async function saveMachine(id) {
  const machine = (data.machines || []).find((item) => item.id === id);
  const root = document.querySelector(`[data-truck="${id}"]`);
  if (!machine || !root) return;
  const value = (name) => root.querySelector(`[data-field="${name}"]`);
  machine.inService = Boolean(value("inService")?.checked);
  if (value("fuel")) machine.fuel = value("fuel").value;
  machine.serialNumber = value("serialNumber").value.trim();
  machine.yearMade = value("yearMade").value.trim();
  machine.attachments = value("attachments").value.trim();
  if (value("liftsPeople")) machine.liftsPeople = value("liftsPeople").checked;
  const hours = value("hourMeter").value.trim();
  machine.hourMeter = hours === "" ? null : Number(hours);
  machine.serviceEveryMonths = Number(value("serviceEveryMonths").value) || machine.serviceEveryMonths;
  machine.serviceEveryHours = Number(value("serviceEveryHours").value) || machine.serviceEveryHours;
  await db.putMachine(machine);
  flash("Machine saved.");
}

async function recordCheck(token) {
  const [machineId, itemKey] = token.split(":");
  const input = document.querySelector(`[data-truck="${machineId}"] [data-date="${itemKey}"]`);
  const lastDate = input?.value || today();
  if (!lastDate) return;
  const existing = (data.checks || []).find((item) => item.machineId === machineId && item.itemKey === itemKey);
  const check = { machineId, itemKey, lastDate, lastHours: existing?.lastHours ?? null };
  await db.putCheck(check);
  data.checks = (data.checks || []).filter((item) => !(item.machineId === machineId && item.itemKey === itemKey));
  data.checks.push(check);
  flash("Date recorded.");
}

async function doExport(kind) {
  const state = { ...data, today: today() };
  if (kind === "json") downloadJson(state);
  else if (kind === "csv") downloadCsv(state);
  else downloadExcel(state);
  markBackedUp();
  flash(kind === "json" ? "Backup downloaded." : kind === "csv" ? "CSV downloaded." : "Excel downloaded.");
}

async function importJson(file) {
  if (!file) return;
  if (!confirm("Restore replaces every job, machine and planned task in this browser. Continue?")) return;
  const parsed = readBackup(JSON.parse(await file.text()));
  await db.replaceAll(parsed);
  if (Array.isArray(parsed.machines)) await db.replaceMachines(parsed.machines);
  if (Array.isArray(parsed.checks)) await db.replaceChecks(parsed.checks);
  const loaded = await db.loadState();
  data = loaded;
  if (!data.machines?.length) {
    await db.replaceMachines(DEFAULT_FLEET);
    data.machines = DEFAULT_FLEET.map((machine) => ({ ...machine }));
  }
  if (!data.checks) data.checks = [];
  markBackedUp();
  flash("Backup restored.");
}

async function importExcel(file) {
  if (!file) return;
  const imported = await readExcelFile(file);
  const next = applyExcel({ ...data }, imported);
  await db.replaceAll(next);
  data = next;
  markBackedUp();
  flash(`Imported ${imported.records.length} jobs from Excel.`);
}

async function askPersist() {
  if (!navigator.storage?.persist) { persistNote = "This browser does not offer a way to pin the records. Keep a backup file."; return; }
  try {
    const granted = await navigator.storage.persist();
    const estimate = navigator.storage.estimate ? await navigator.storage.estimate() : null;
    persistNote = granted
      ? "This browser has been asked to keep the records, and it agreed. A backup file is still the safe copy."
      : "This browser may still clear the records if space runs low. Save a backup file.";
    if (estimate?.quota) persistNote += ` About ${Math.round(estimate.quota / 1024 / 1024)} MB is available to this site.`;
  } catch {
    persistNote = "The browser did not answer the request to keep the records. Save a backup file.";
  }
}

if ("serviceWorker" in navigator) {
  navigator.serviceWorker.register("./sw.js").catch(() => {});
}

refresh().then(askPersist).catch((error) => {
  app.innerHTML = `<p class="empty">${esc(error.message || error)}</p>`;
});
