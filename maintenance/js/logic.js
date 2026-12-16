/** Dates, planner status, grouping. Same rules as the desktop app. */

export const DUE_SOON_DAYS = 30;
export const G1 = "G1 – USI 37 Granulator";
export const G2 = "G2 – Zerma 700/1000 Granulator";
export const GS35 = "Goodsense 3.5t Forklift";
export const GS25 = "Goodsense 2.5t Forklift";
export const HELI = "Heli 3t Forklift";
export const VOTE = "VOTE 2t Forklift";

export function londonToday(now = new Date()) {
  return new Intl.DateTimeFormat("en-CA", { timeZone: "Europe/London", year: "numeric", month: "2-digit", day: "2-digit" }).format(now);
}

export function pad2(n) { return String(n).padStart(2, "0"); }

export function isRealDate(year, month, day) {
  if (month < 1 || month > 12 || day < 1 || day > 31 || year < 1990 || year > 2100) return false;
  const dt = new Date(Date.UTC(year, month - 1, day));
  return dt.getUTCFullYear() === year && dt.getUTCMonth() === month - 1 && dt.getUTCDate() === day;
}

export function parseUkDate(input) {
  const s = String(input || "").trim();
  let m = /^(\d{1,2})\/(\d{1,2})\/(\d{4})$/.exec(s);
  if (m) {
    const day = Number(m[1]), month = Number(m[2]), year = Number(m[3]);
    if (!isRealDate(year, month, day)) return null;
    return { iso: `${year}-${pad2(month)}-${pad2(day)}`, precision: "day" };
  }
  m = /^(\d{1,2})\/(\d{4})$/.exec(s);
  if (m) {
    const month = Number(m[1]), year = Number(m[2]);
    if (month < 1 || month > 12 || year < 1990 || year > 2100) return null;
    return { iso: `${year}-${pad2(month)}-01`, precision: "month" };
  }
  m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(s);
  if (m && isRealDate(Number(m[1]), Number(m[2]), Number(m[3]))) return { iso: s, precision: "day" };
  return null;
}

export function formatUk(iso, precision = "day") {
  if (!iso) return "";
  const [year, month, day] = iso.split("-");
  if (!year || !month) return iso;
  if (precision === "month" || iso.length === 7) return `${month}/${year}`;
  return `${day}/${month}/${year}`;
}

export function addDays(iso, days) {
  return new Date(Date.parse(String(iso).slice(0, 10) + "T00:00:00Z") + days * 86400000).toISOString().slice(0, 10);
}

export function addMonths(iso, months) {
  const [year, month, day] = iso.split("-").map(Number);
  const baseDay = day || 1;
  const target = new Date(Date.UTC(year, month - 1 + months, 1));
  const last = new Date(Date.UTC(target.getUTCFullYear(), target.getUTCMonth() + 1, 0)).getUTCDate();
  const result = new Date(Date.UTC(target.getUTCFullYear(), target.getUTCMonth(), Math.min(baseDay, last)));
  return result.toISOString().slice(0, 10);
}

export function daysBetween(todayIso, nextIso) {
  return Math.round((Date.parse(nextIso + "T00:00:00Z") - Date.parse(todayIso + "T00:00:00Z")) / 86400000);
}

export function formatMoney(n) {
  if (n == null || Number.isNaN(n)) return "";
  return new Intl.NumberFormat("en-GB", { style: "currency", currency: "GBP" }).format(n);
}

export function keywordMatch(taskId, job) {
  const eq = job.equipmentText.toLowerCase();
  const work = job.workDone.toLowerCase();
  const blob = `${eq} ${work}`;
  switch (taskId) {
    case "g1-blades": return /\bg1\b/.test(eq) && /blade/.test(work);
    case "g2-blades": return /\bg2\b/.test(eq) && /blade/.test(work);
    case "flt-oil": return /oil change/.test(work);
    case "gs35-filters": return /goodsense/.test(eq) && /3\.5/.test(eq) && /filter/.test(work);
    case "heli-chain": return /heli/.test(eq) && /chain/.test(work);
    case "gs35-chain": return /3\.5/.test(eq) && /chain/.test(work) && !/heli/.test(eq);
    case "flt-grease": return /grease/.test(work);
    case "flt-clean": return /^clean\b/.test(work.trim()) && /flt|fork|goodsense|heli|toyota|china|vote/.test(eq);
    case "flt-tyres": return /tyre/.test(work);
    case "loler": return /loler|thorough examination/.test(blob);
    case "g1-hopper": return /\bg1\b/.test(blob) && /hopper|chute/.test(work);
    case "g1-bearing": return /\bg1\b/.test(blob) && /bearing/.test(work);
    case "electrics": return /electric|rewire|re-wire|terminal connector/.test(work);
    case "cyclone": return /cyclone/.test(work) || (/pipework/.test(work) && /granulator|\bg1\b|\bg2\b/.test(eq));
    case "pallet-rollers": return /pallet/.test(eq) && /roller|wheel/.test(work);
    case "boiler": return /boiler/.test(blob);
    case "drains": return /\bdrain/.test(work);
    case "saniflo": return /saniflo|unblock toilet/.test(work);
    case "workshop-clean": return /clean (workshop|store room)/.test(work);
    case "ring": return /doorbell/.test(blob);
    case "printers": return /printer/.test(blob);
    default: return false;
  }
}

export function jobCompletesTask(job, task) {
  if (job.planTaskId) return job.planTaskId === task.id;
  if (job.skipPlanner) return false;
  return keywordMatch(task.id, job);
}

export function suggestTaskId(tasks, job) {
  return tasks.find((task) => keywordMatch(task.id, job))?.id || null;
}

const STATUS_LABEL = { OVERDUE: "⚠ OVERDUE", "DUE SOON": "◷ DUE SOON", OK: "✓ OK", "NO RECORD": "? NO RECORD" };

export function statusPhrase(row) {
  const label = STATUS_LABEL[row.status];
  if (row.hourLeft != null) {
    if (row.hourLeft < 0) return `${label} (${-row.hourLeft} hours)`;
    if (row.status === "DUE SOON") return `${label} (${row.hourLeft} hours left)`;
    return label;
  }
  if (row.nextDue && row.days != null && row.days < 0) return `${label} (${-row.days} days)`;
  if (row.nextDue && row.status === "DUE SOON" && row.days != null) return `${label} (in ${row.days} days)`;
  return label;
}

export function planRows(tasks, jobs, todayIso, hours = [], skips = []) {
  const rows = tasks.map((task) => {
    const matched = jobs.filter((job) => jobCompletesTask(job, task)).sort((a, b) => b.date.localeCompare(a.date) || b.ref.localeCompare(a.ref));
    const last = matched[0];
    const unit = task.intervalUnit || "months";
    const value = Number(task.intervalValue || task.intervalMonths || 1);
    const skip = [...skips].filter((item) => item.taskId === task.id && !item.removed).sort((a, b) => b.date.localeCompare(a.date))[0];
    const useSkip = skip && (!last || skip.date >= last.date);
    const anchor = useSkip ? skip.date : last?.date;
    if (unit === "hours") {
      const latest = [...hours].filter((item) => item.assetId && item.assetId === task.assetId).sort((a, b) => b.date.localeCompare(a.date))[0];
      const base = useSkip && skip.hours != null ? Number(skip.hours) : task.serviceHours == null || task.serviceHours === "" ? null : Number(task.serviceHours);
      if (useSkip && (base == null || !latest)) {
        return { ...task, lastDone: anchor, lastPrecision: "day", nextDue: null, days: null, status: "OK", matchedJobRef: last?.ref || null, hourLeft: value };
      }
      if (!latest || base == null) {
        return { ...task, lastDone: last?.date || null, lastPrecision: last?.precision || null, nextDue: null, days: null, status: "NO RECORD", matchedJobRef: last?.ref || null, hourLeft: null };
      }
      const left = base + value - Number(latest.hours);
      const status = left < 0 ? "OVERDUE" : left <= 50 ? "DUE SOON" : "OK";
      return { ...task, lastDone: anchor || last?.date || null, lastPrecision: useSkip ? "day" : last?.precision || null, nextDue: null, days: null, status, matchedJobRef: last?.ref || null, hourLeft: left };
    }
    if (!anchor) return { ...task, lastDone: null, lastPrecision: null, nextDue: null, days: null, status: "NO RECORD", matchedJobRef: null, hourLeft: null };
    const nextDue = unit === "days" ? addDays(anchor, value) : unit === "weeks" ? addDays(anchor, value * 7) : addMonths(anchor, value);
    const days = daysBetween(todayIso, nextDue);
    const status = days < 0 ? "OVERDUE" : days <= DUE_SOON_DAYS ? "DUE SOON" : "OK";
    return { ...task, lastDone: anchor, lastPrecision: useSkip ? "day" : last.precision, nextDue, days, status, matchedJobRef: last?.ref || null, hourLeft: null };
  });
  rows.sort((a, b) => {
    const at = a.nextDue ? Date.parse(a.nextDue + "T00:00:00Z") : 0;
    const bt = b.nextDue ? Date.parse(b.nextDue + "T00:00:00Z") : 0;
    return at - bt || a.sortOrder - b.sortOrder;
  });
  return rows;
}

export function statusCounts(rows) {
  return {
    OVERDUE: rows.filter((row) => row.status === "OVERDUE").length,
    "DUE SOON": rows.filter((row) => row.status === "DUE SOON").length,
    OK: rows.filter((row) => row.status === "OK").length,
    "NO RECORD": rows.filter((row) => row.status === "NO RECORD").length,
  };
}

export function jobsPerYear(jobs, todayIso) {
  const years = jobs.map((job) => Number(job.date.slice(0, 4))).filter((year) => year > 1900);
  const todayYear = Number(todayIso.slice(0, 4)) || 2026;
  const start = Math.min(2022, todayYear, ...(years.length ? years : [2022]));
  const end = Math.max(2026, todayYear, ...(years.length ? years : [2026]));
  const points = [];
  for (let year = start; year <= end; year++) points.push({ label: String(year), value: jobs.filter((job) => job.date.startsWith(String(year))).length });
  return points;
}

export function topEquipment(jobs, limit = 8) {
  const counts = new Map();
  for (const job of [...jobs].sort((a, b) => a.ref.localeCompare(b.ref))) counts.set(job.equipmentText, (counts.get(job.equipmentText) || 0) + 1);
  return [...counts.entries()].sort((a, b) => b[1] - a[1]).slice(0, limit).map(([label, value]) => ({ label, value }));
}

export function taskPlace(row) {
  const blob = `${row.equipment} ${row.name} ${row.assetId || ""}`.toLowerCase();
  const both = /\bg1\b/.test(blob) && /\bg2\b/.test(blob);
  if (both || /granulator|\bg1\b|\bg2\b|asset-grn/.test(blob)) {
    const machine = both ? `${G1} and ${G2}` : /\bg1\b|asset-grn-g1/.test(blob) ? G1 : /\bg2\b|asset-grn-g2|zerm|700/.test(blob) ? G2 : row.equipment;
    return { group: "Granulators", groupOrder: 1, machine };
  }
  if (/forklift|\bflt\b|goodsense|heli|toyota|vote|china truck|asset-flt|loler/.test(blob)) {
    if (/heli/.test(blob) && /goodsense/.test(blob)) return { group: "Forklifts", groupOrder: 2, machine: "All forklifts" };
    let machine = "All forklifts";
    if (/vote|asset-flt-2t|\b2t\b/.test(blob) && !/2\.5|3\.5/.test(blob)) machine = VOTE;
    else if (/2\.5|asset-flt-gs25/.test(blob) && !/3\.5|heli/.test(blob)) machine = GS25;
    else if (/3\.5|asset-flt-gs35/.test(blob) && !/2\.5|heli/.test(blob)) machine = GS35;
    else if (/heli|asset-flt-heli/.test(blob) && !/goodsense|2\.5|3\.5/.test(blob)) machine = HELI;
    else if (/toyota/.test(blob)) machine = "Toyota FLT";
    else if (/china/.test(blob) && !/goodsense|heli/.test(blob)) machine = "China FLT";
    else if (!/each flt|all flt|all forklift/.test(blob)) machine = row.equipment;
    return { group: "Forklifts", groupOrder: 2, machine };
  }
  if (/pallet|asset-pt-/.test(blob)) return { group: "Pallet trucks", groupOrder: 3, machine: row.equipment };
  if (/building|boiler|drain|toilet|workshop|office|gate|yard|door|roof|welfare|security|housekeep|saniflo|doorbell|asset-bld|asset-svc-boil|asset-sec/.test(blob)) {
    return { group: "Buildings and site", groupOrder: 4, machine: row.equipment };
  }
  return { group: "Other", groupOrder: 5, machine: row.equipment };
}

const STATUS_RANK = { OVERDUE: 0, "DUE SOON": 1, "NO RECORD": 2, OK: 3 };
function urgency(row) {
  return STATUS_RANK[row.status] * 100000 + (row.days == null ? 50000 : row.days);
}

export function groupTasks(rows) {
  const placed = rows.map((row) => ({ row, place: taskPlace(row) }));
  placed.sort((a, b) => compareGroups(a.place.group, b.place.group) || naturalCompare(a.place.machine, b.place.machine) || naturalCompare(a.row.name, b.row.name));
  const sections = [];
  for (const item of placed) {
    let section = sections.find((entry) => entry.group === item.place.group);
    if (!section) { section = { group: item.place.group, machines: [] }; sections.push(section); }
    let machine = section.machines.find((entry) => entry.machine === item.place.machine);
    if (!machine) { machine = { machine: item.place.machine, rows: [] }; section.machines.push(machine); }
    machine.rows.push(item.row);
  }
  return sections;
}

export function nextRef(jobs) {
  let max = 0;
  for (const job of jobs) {
    const n = Number(String(job.ref || "").replace(/^CP-/i, ""));
    if (n > max) max = n;
  }
  return `CP-${String(max + 1).padStart(4, "0")}`;
}

export function filterJobs(jobs, query) {
  const search = query.search.trim().toLowerCase();
  return jobs.filter((job) => {
    if (search) {
      const blob = [job.ref, job.equipmentText, job.workDone, job.notes, job.checkReason, job.doneBy, job.parts, job.category].join(" ").toLowerCase();
      if (!blob.includes(search)) return false;
    }
    if (query.category !== "All" && job.category !== query.category) return false;
    if (query.year !== "All" && !job.date.startsWith(query.year)) return false;
    if (query.equipment !== "All" && job.equipmentText !== query.equipment) return false;
    if (query.staff && query.staff !== "All" && job.doneBy.trim().toLowerCase() !== query.staff.trim().toLowerCase()) return false;
    if (query.from && job.date < query.from) return false;
    if (query.to && job.date > query.to) return false;
    if (query.onlyCheck && !job.needsCheck) return false;
    return true;
  }).sort((a, b) => b.date.localeCompare(a.date) || b.ref.localeCompare(a.ref));
}

export const CATEGORIES = ["Building", "Building services", "Compressor", "Electrical", "Forklift", "Granulator", "Housekeeping", "IT / Network", "Office", "Other machinery", "Pallet truck", "Security", "Welfare"];

export function naturalCompare(a, b) {
  return String(a).localeCompare(String(b), "en", { numeric: true, sensitivity: "base" });
}

export function compareGroups(a, b) {
  if (a === b) return 0;
  if (a === "Other") return 1;
  if (b === "Other") return -1;
  return naturalCompare(a, b);
}

export function groupBy(items, groupOf, labelOf) {
  const buckets = new Map();
  for (const item of items) {
    const group = groupOf(item);
    const list = buckets.get(group) || [];
    list.push(item);
    buckets.set(group, list);
  }
  for (const list of buckets.values()) list.sort((a, b) => naturalCompare(labelOf(a), labelOf(b)));
  return [...buckets.entries()].sort((a, b) => compareGroups(a[0], b[0])).map(([group, grouped]) => ({ group, items: grouped }));
}

const BUILDING = new Set(["building", "building services", "welfare", "security", "housekeeping", "office"]);

export function assetGroup(asset) {
  const category = String(asset.category || "").toLowerCase();
  const name = String(asset.name || "").toLowerCase();
  const id = String(asset.id || "").toLowerCase();
  if (category === "forklift" || id.startsWith("asset-flt") || /\bforklift\b|\bflt\b/.test(name)) return "Forklifts";
  if (category === "granulator" || id.startsWith("asset-grn") || id.startsWith("asset-aux") || /granulator/.test(name)) return "Granulators";
  if (category === "pallet truck" || id.startsWith("asset-pt") || /pallet/.test(name)) return "Pallet trucks";
  if (BUILDING.has(category) || id.startsWith("asset-bld") || id === "asset-svc-boil" || /container|office|boiler|toilet|workshop|yard|gate|roof|drain|door|warehouse|signage|railing|gangway|stockroom|brew/.test(name)) return "Buildings and site";
  return "Other";
}

export function staffGroup(person) {
  return String(person.role || "").trim() || "County Plastics";
}

export function staffId(name) {
  const slug = String(name).trim().toLowerCase().replace(/[^a-z0-9]+/g, "-").replace(/^-|-$/g, "") || "person";
  return `staff-${slug}`;
}

export function namesInJobs(jobs) {
  const seen = new Map();
  for (const job of jobs) {
    const name = String(job.doneBy || "").trim();
    if (!name) continue;
    const key = name.toLowerCase();
    if (!seen.has(key)) seen.set(key, name);
  }
  return [...seen.values()].sort(naturalCompare);
}

export function staffFromNames(names) {
  return names.map((name) => ({ id: staffId(name), name, role: /premier/i.test(name) ? "Outside contractor" : "", active: true }));
}

export const BREW_ROOM = {
  id: "asset-bld-brew",
  code: "BLD-BREW",
  name: "Brew room",
  category: "Building",
  location: "Brew room",
  notes: "With the containers and the offices.",
  active: true,
};

export function compareJobs(a, b, key, dir) {
  const sign = dir === "asc" ? 1 : -1;
  let cmp = 0;
  if (key === "date") cmp = a.date.localeCompare(b.date) || naturalCompare(a.ref, b.ref);
  else if (key === "cost") cmp = (a.cost ?? -1) - (b.cost ?? -1);
  else if (key === "check") cmp = Number(a.needsCheck) - Number(b.needsCheck);
  else {
    const value = (job) => key === "ref" ? job.ref : key === "equipment" ? job.equipmentText : key === "work" ? job.workDone : key === "doneBy" ? job.doneBy : job.parts;
    cmp = naturalCompare(value(a), value(b));
  }
  return cmp * sign;
}
