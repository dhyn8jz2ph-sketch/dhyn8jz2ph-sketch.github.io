const DB_NAME = "county-plastics-maintenance";
const DB_VERSION = 5;

function openDb() {
  return new Promise((resolve, reject) => {
    const request = indexedDB.open(DB_NAME, DB_VERSION);
    request.onupgradeneeded = () => {
      const db = request.result;
      if (!db.objectStoreNames.contains("assets")) db.createObjectStore("assets", { keyPath: "id" });
      if (!db.objectStoreNames.contains("jobs")) {
        const jobs = db.createObjectStore("jobs", { keyPath: "id" });
        jobs.createIndex("ref", "ref", { unique: true });
      }
      if (!db.objectStoreNames.contains("tasks")) db.createObjectStore("tasks", { keyPath: "id" });
      if (!db.objectStoreNames.contains("meta")) db.createObjectStore("meta", { keyPath: "key" });
      if (!db.objectStoreNames.contains("machines")) db.createObjectStore("machines", { keyPath: "id" });
      if (!db.objectStoreNames.contains("checks")) db.createObjectStore("checks", { keyPath: ["machineId", "itemKey"] });
      if (!db.objectStoreNames.contains("staff")) db.createObjectStore("staff", { keyPath: "id" });
      if (!db.objectStoreNames.contains("hours")) db.createObjectStore("hours", { keyPath: "id" });
      if (!db.objectStoreNames.contains("defects")) db.createObjectStore("defects", { keyPath: "id" });
      if (!db.objectStoreNames.contains("skips")) db.createObjectStore("skips", { keyPath: "id" });
    };
    request.onsuccess = () => resolve(request.result);
    request.onerror = () => reject(request.error);
  });
}

function txDone(tx) {
  return new Promise((resolve, reject) => {
    tx.oncomplete = () => resolve();
    tx.onerror = () => reject(tx.error);
    tx.onabort = () => reject(tx.error || new Error("The save was cancelled."));
  });
}

function req(request) {
  return new Promise((resolve, reject) => {
    request.onsuccess = () => resolve(request.result);
    request.onerror = () => reject(request.error);
  });
}

async function all(store) {
  return req(store.getAll());
}

export async function loadState() {
  const db = await openDb();
  const tx = db.transaction(["assets", "jobs", "tasks", "meta", "machines", "checks", "staff", "hours", "defects", "skips"], "readonly");
  const [assets, jobs, tasks, metaRows, machines, checks, staff, hours, defects, skips] = await Promise.all([
    all(tx.objectStore("assets")),
    all(tx.objectStore("jobs")),
    all(tx.objectStore("tasks")),
    all(tx.objectStore("meta")),
    all(tx.objectStore("machines")),
    all(tx.objectStore("checks")),
    all(tx.objectStore("staff")),
    all(tx.objectStore("hours")),
    all(tx.objectStore("defects")),
    all(tx.objectStore("skips")),
  ]);
  await txDone(tx);
  db.close();
  const meta = Object.fromEntries(metaRows.map((row) => [row.key, row.value]));
  return { assets, jobs, tasks, meta, machines, checks, staff, hours, defects, skips };
}

export async function replaceAll(data) {
  const db = await openDb();
  const tx = db.transaction(["assets", "jobs", "tasks", "meta"], "readwrite");
  tx.objectStore("assets").clear();
  tx.objectStore("jobs").clear();
  tx.objectStore("tasks").clear();
  for (const asset of data.assets) tx.objectStore("assets").put(asset);
  for (const job of data.jobs) tx.objectStore("jobs").put(job);
  for (const task of data.tasks) tx.objectStore("tasks").put(task);
  tx.objectStore("meta").put({ key: "seeded", value: new Date().toISOString() });
  await txDone(tx);
  db.close();
}

export async function putJob(job) {
  const db = await openDb();
  const tx = db.transaction("jobs", "readwrite");
  tx.objectStore("jobs").put(job);
  await txDone(tx);
  db.close();
}

export async function deleteJob(id) {
  const db = await openDb();
  const tx = db.transaction("jobs", "readwrite");
  tx.objectStore("jobs").delete(id);
  await txDone(tx);
  db.close();
}

export async function putAsset(asset) {
  const db = await openDb();
  const tx = db.transaction("assets", "readwrite");
  tx.objectStore("assets").put(asset);
  await txDone(tx);
  db.close();
}

export async function deleteAsset(id) {
  const db = await openDb();
  const tx = db.transaction("assets", "readwrite");
  tx.objectStore("assets").delete(id);
  await txDone(tx);
  db.close();
}

export async function replaceMachines(machines) {
  const db = await openDb();
  const tx = db.transaction("machines", "readwrite");
  tx.objectStore("machines").clear();
  for (const machine of machines) tx.objectStore("machines").put(machine);
  await txDone(tx);
  db.close();
}

export async function replaceChecks(checks) {
  const db = await openDb();
  const tx = db.transaction("checks", "readwrite");
  tx.objectStore("checks").clear();
  for (const check of checks) tx.objectStore("checks").put(check);
  await txDone(tx);
  db.close();
}

export async function replaceStaff(staff) {
  const db = await openDb();
  const tx = db.transaction(["staff", "meta"], "readwrite");
  tx.objectStore("staff").clear();
  for (const person of staff) tx.objectStore("staff").put(person);
  tx.objectStore("meta").put({ key: "staff-seeded", value: "1" });
  await txDone(tx);
  db.close();
}

export async function putStaff(person) {
  const db = await openDb();
  const tx = db.transaction("staff", "readwrite");
  tx.objectStore("staff").put(person);
  await txDone(tx);
  db.close();
}

export async function deleteStaffRow(id) {
  const db = await openDb();
  const tx = db.transaction("staff", "readwrite");
  tx.objectStore("staff").delete(id);
  await txDone(tx);
  db.close();
}

export async function putMeta(key, value) {
  const db = await openDb();
  const tx = db.transaction("meta", "readwrite");
  tx.objectStore("meta").put({ key, value });
  await txDone(tx);
  db.close();
}

export async function putMachine(machine) {
  const db = await openDb();
  const tx = db.transaction("machines", "readwrite");
  tx.objectStore("machines").put(machine);
  await txDone(tx);
  db.close();
}

export async function putCheck(check) {
  const db = await openDb();
  const tx = db.transaction("checks", "readwrite");
  tx.objectStore("checks").put(check);
  await txDone(tx);
  db.close();
}

async function replaceStore(name, rows) {
  const db = await openDb();
  const tx = db.transaction(name, "readwrite");
  tx.objectStore(name).clear();
  for (const row of rows) tx.objectStore(name).put(row);
  await txDone(tx);
  db.close();
}

export function replaceHours(rows) { return replaceStore("hours", rows); }
export function replaceSkips(rows) { return replaceStore("skips", rows); }

export async function putSkip(row) {
  const db = await openDb();
  const tx = db.transaction("skips", "readwrite");
  tx.objectStore("skips").put(row);
  await txDone(tx);
  db.close();
}

export async function deleteSkip(id) {
  const db = await openDb();
  const tx = db.transaction("skips", "readwrite");
  tx.objectStore("skips").delete(id);
  await txDone(tx);
  db.close();
}
export function replaceDefects(rows) { return replaceStore("defects", rows); }

export async function putHour(row) {
  const db = await openDb();
  const tx = db.transaction("hours", "readwrite");
  tx.objectStore("hours").put(row);
  await txDone(tx);
  db.close();
}

export async function deleteHour(id) {
  const db = await openDb();
  const tx = db.transaction("hours", "readwrite");
  tx.objectStore("hours").delete(id);
  await txDone(tx);
  db.close();
}

export async function putDefect(row) {
  const db = await openDb();
  const tx = db.transaction("defects", "readwrite");
  tx.objectStore("defects").put(row);
  await txDone(tx);
  db.close();
}

export async function deleteDefect(id) {
  const db = await openDb();
  const tx = db.transaction("defects", "readwrite");
  tx.objectStore("defects").delete(id);
  await txDone(tx);
  db.close();
}

export async function putTask(task) {
  const db = await openDb();
  const tx = db.transaction("tasks", "readwrite");
  tx.objectStore("tasks").put(task);
  await txDone(tx);
  db.close();
}

export function deleteTask(id) {
  return openDb().then((db) => new Promise((resolve, reject) => {
    const tx = db.transaction(["tasks", "jobs"], "readwrite");
    tx.objectStore("tasks").delete(id);
    const get = tx.objectStore("jobs").getAll();
    get.onsuccess = () => {
      for (const job of get.result) {
        if (job.planTaskId === id) {
          job.planTaskId = null;
          tx.objectStore("jobs").put(job);
        }
      }
    };
    tx.oncomplete = () => { db.close(); resolve(); };
    tx.onerror = () => reject(tx.error);
  }));
}

export async function wipeDatabase() {
  await new Promise((resolve, reject) => {
    const request = indexedDB.deleteDatabase(DB_NAME);
    request.onsuccess = () => resolve();
    request.onerror = () => reject(request.error);
    request.onblocked = () => resolve();
  });
}
