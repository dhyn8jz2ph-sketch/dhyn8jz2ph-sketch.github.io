// src/shared/dates.ts
function formatUk(iso, precision = "day") {
  if (!iso) return "";
  const [year, month, day] = iso.split("-");
  if (!year || !month) return iso;
  if (precision === "month" || iso.length === 7) return `${month}/${year}`;
  return `${day}/${month}/${year}`;
}
function addMonths(iso, months) {
  const [year, month, day] = iso.split("-").map(Number);
  const baseDay = day || 1;
  const target = new Date(Date.UTC(year, month - 1 + months, 1));
  const last = new Date(Date.UTC(target.getUTCFullYear(), target.getUTCMonth() + 1, 0)).getUTCDate();
  const clamped = Math.min(baseDay, last);
  const result = new Date(Date.UTC(target.getUTCFullYear(), target.getUTCMonth(), clamped));
  return result.toISOString().slice(0, 10);
}
function daysBetween(todayIso, nextIso) {
  const today = Date.parse(todayIso + "T00:00:00Z");
  const next = Date.parse(nextIso + "T00:00:00Z");
  return Math.round((next - today) / 864e5);
}

// src/shared/compliance.ts
var FORKLIFT_DAILY_CHECKS = [
  "Tyres: no cuts, bubbles, swarf or nails. Check the side walls.",
  "Pneumatic tyres: pressure at the maker\u2019s figure. Wheels and rim flanges sound. Wheel nuts tight.",
  "Parking brake, service brakes and steering: a working test.",
  "Engine trucks: fuel, water, engine oil and transmission oil levels.",
  "Electric trucks: battery charged and not leaking, charger off, lead stored, battery restraint in place.",
  "Lift, tilt and any attachment: a working test.",
  "Hydraulics: no obvious leak. Fluid level correct with the forks parked.",
  "Overhead guard and load back-rest: secure and undamaged.",
  "Forks: no cracks at the heels or hooks, tips not bent, locks fitted.",
  "Chains: anchor pins and bolts secure, links not damaged or stretched, lubricated.",
  "Horn works. Lights work. Mirrors and other visibility aids are set.",
  "LPG trucks: no smell of gas, hose and clamps sound, cylinder secure. Turn the tank off if the truck is left."
];
var GRANULATOR_DAILY_CHECKS = [
  "Fixed guards and the feed opening are in place. You cannot reach the blades.",
  "Interlocks and guard locking work. The hopper or chamber cannot be opened while the rotor can move.",
  "Emergency stop works, and it is reset only by a deliberate action.",
  "No unusual noise, vibration or smell. The rotor area is clear of loose tools.",
  "Discharge screen and mesh guard are fitted.",
  "LEV / dust extraction is running and there is no obvious dust escape.",
  "Isolator is accessible and labelled before anyone works on the machine."
];
var BLADE_CHANGE_STEPS = [
  "Stop the granulator and wait until the rotor has stopped. Do not open a guard that has no guard locking until rundown is finished.",
  "Isolate from every energy source: electric, and any pneumatic or hydraulic supply. Lock off and keep the key. Put a warning notice on the isolator.",
  "Prove the machine is dead. Restrain the rotor so it cannot turn while blades are handled.",
  "Change blades with the maker\u2019s method. Account for every bolt. Refit the screen and guards before removing the lock.",
  "Remove locks, stand clear, and prove the guards and e-stop before the machine goes back into production."
];
var LEGAL_NOTES = {
  forklift: [
    "LOLER 1998 regulation 9(3): a thorough examination by a competent person at least every 12 months, or every 6 months if the truck lifts people or for a lifting accessory. An examination scheme drawn up by a competent person can set other intervals, and an exam is also required after exceptional circumstances. The report of a periodic exam is kept until the next report or for two years, whichever is later (regulation 11(2)(a)(iv)). https://www.legislation.gov.uk/uksi/1998/2307/regulation/9",
    "HSE L117 (Rider-operated lift trucks, ACoP) paragraphs 160\u2013166 and 162: keep a documented pre-shift check, a way to report defects and get them fixed, planned maintenance, and the thorough examination. The daily list follows paragraph 162. https://www.hse.gov.uk/pubns/priced/l117.pdf",
    "PUWER 1998 regulation 5: the truck must be maintained in an efficient state and in good repair. Regulation 6 (inspection) does not apply to lifting equipment, so the thorough examination of the mast, chains, carriage, forks and tilt is the LOLER exam, not a PUWER inspection. L117 paragraphs 160\u2013161 still expect a documented pre-use check, defect reporting and planned maintenance of the rest of the truck. https://www.legislation.gov.uk/uksi/1998/2306/regulation/5",
    "Many firms book one CFTS or equivalent visit that covers the LOLER thorough examination and the PUWER inspection together. They are still two duties. Keep the report of thorough examination.",
    "LPG: turn the tank off if the truck is left, and change cylinders outside where you can (L117 paragraphs 142\u2013145). Battery charging gives off hydrogen and needs a ventilated area with no ignition sources (L117 paragraphs 174\u2013178).",
    "This screen is a planner, not a report of thorough examination. The competent person\u2019s report is the legal record."
  ],
  granulator: [
    "PUWER 1998 is the main duty for granulators. Regulation 6: inspect at suitable intervals where deterioration could cause danger, and keep the record until the next one. Regulation 11: prevent access to dangerous parts, or stop them before a person can reach them. Guards must be maintained and not easily bypassed. Regulations 15\u201316: stop controls, including an emergency stop where one is needed. Regulation 19: a way to isolate from all energy sources. https://www.legislation.gov.uk/uksi/1998/2306",
    "HSE plastics information sheet PPS10 Safety at granulators: feed openings must stop you reaching the blades (BS EN ISO 13857 distances), interlocks with guard locking where the hopper can open before rundown ends, and a safe system including rotor restraint when the rotor is not powered. https://www.hse.gov.uk/pubns/ppis10.pdf",
    "Blade changes: lock off, prove isolation, restrain the rotor, then work. Do not treat a blade change as ordinary running maintenance.",
    "LEV and dust: COSHH 2002 regulation 9 requires a thorough examination and test of local exhaust ventilation at least every 14 months, and a record. Cyclone and pipework on these granulators are part of that if they are the extraction. https://www.hse.gov.uk/lev/index.htm",
    "Noise: HSE records granulators at about 100 dB. The Control of Noise at Work Regulations 2005 require a noise assessment where exposure may reach the action values, and control (enclosure, separate room, remote feed, hearing protection). https://www.hse.gov.uk/noise/goodpractice/plastics.htm",
    "Electricity at Work Regulations 1989 regulation 4: electrical systems must be maintained to prevent danger. There is no single statutory PAT interval for a fixed granulator. Use your electrician\u2019s interval. A yearly check is only a starting point you can change."
  ]
};
var blank = {
  fuel: "unknown",
  serialNumber: "",
  yearMade: "",
  attachments: "",
  liftsPeople: false,
  hourMeter: null,
  serviceEveryHours: 500,
  serviceEveryMonths: 6,
  notes: "",
  historyUncertain: false
};
var DEFAULT_FLEET = [
  { ...blank, id: "flt-gs35", kind: "forklift", assetId: "asset-flt-gs35", name: "Goodsense 3.5t forklift", inService: true },
  { ...blank, id: "flt-gs25", kind: "forklift", assetId: "asset-flt-gs25", name: "Goodsense 2.5t forklift", inService: true },
  { ...blank, id: "flt-vote", kind: "forklift", assetId: "asset-flt-2t", name: "VOTE 2t forklift", inService: true },
  { ...blank, id: "flt-china", kind: "forklift", assetId: "asset-flt-chn", name: "3t China truck", inService: true, notes: "Make unknown. This is a separate truck from the Heli forklifts." },
  { ...blank, id: "flt-heli-1", kind: "forklift", assetId: "asset-flt-heli", name: "Heli 3t forklift #1", inService: false, historyUncertain: true, notes: "Book entries only say \u2018Heli 3t\u2019 and cannot be told apart. They are filed on #1 until you confirm which truck. Flagged for checking." },
  { ...blank, id: "flt-heli-2", kind: "forklift", assetId: null, name: "Heli 3t forklift #2", inService: false, notes: "No separate history in the book." },
  { ...blank, id: "flt-toyota", kind: "forklift", assetId: "asset-flt-toy", name: "Toyota 1.8t forklift", inService: false },
  { ...blank, id: "grn-g1", kind: "granulator", assetId: "asset-grn-g1", name: "G1 \u2013 USI 37 Granulator", inService: true, fuel: "unknown", serviceEveryMonths: 12 },
  { ...blank, id: "grn-g2", kind: "granulator", assetId: "asset-grn-g2", name: "G2 \u2013 Zerma 700/1000 Granulator", inService: true, fuel: "unknown", serviceEveryMonths: 12 }
];
function dated(last, months, today, title, rule, source, key) {
  if (!last) {
    return { key, title, rule, source, intervalLabel: months === 0 ? "Before each time" : `Every ${months} months`, lastDate: null, nextDue: null, days: null, status: "NO RECORD", detail: "No date yet." };
  }
  if (months <= 0) {
    return { key, title, rule, source, intervalLabel: "Before each blade change", lastDate: last, nextDue: null, days: null, status: "OK", detail: `Last recorded ${formatUk(last)}. Do this again before the next blade change.` };
  }
  const nextDue = addMonths(last, months);
  const days = daysBetween(today, nextDue);
  const status = days < 0 ? "OVERDUE" : days <= 30 ? "DUE SOON" : "OK";
  return { key, title, rule, source, intervalLabel: `Every ${months} months`, lastDate: last, nextDue, days, status, detail: "" };
}
function serviceItem(machine, check, today) {
  const source = machine.kind === "forklift" ? "PUWER 1998 reg 5 and L117 paras 160\u2013161. Regulation 6 does not apply to lifting equipment. Default 500 hours or 6 months, whichever comes first. Change it to the maker\u2019s interval." : "PUWER 1998 reg 6. Interval is what your risk assessment and the maker say. 12 months is only a starting point.";
  const lastDate = check?.lastDate ?? null;
  const lastHours = check?.lastHours ?? null;
  const hoursKnown = machine.hourMeter != null && lastHours != null;
  const hoursOver = hoursKnown && machine.hourMeter >= lastHours + machine.serviceEveryHours;
  const dateItem = dated(lastDate, machine.serviceEveryMonths, today, "PUWER inspection and service", "", source, "service");
  if (!lastDate && !hoursKnown) {
    return { ...dateItem, title: "PUWER inspection and service", rule: "Inspection and service at the maker\u2019s interval.", status: "NO RECORD", detail: "No service date and no hour reading yet." };
  }
  let status = dateItem.status;
  let detail = lastDate ? `Date side: due ${formatUk(dateItem.nextDue)}.` : "No service date yet.";
  if (!hoursKnown) detail += " Hour meter not filled in, so the hour limit cannot be checked.";
  else if (hoursOver) {
    status = "OVERDUE";
    detail += ` Hour meter ${machine.hourMeter} is past ${lastHours} plus ${machine.serviceEveryHours} hours.`;
  } else detail += ` ${machine.serviceEveryHours - (machine.hourMeter - lastHours)} hours left before the hour limit.`;
  if (dateItem.status === "OVERDUE") status = "OVERDUE";
  else if (status !== "OVERDUE" && dateItem.status === "DUE SOON") status = "DUE SOON";
  else if (status !== "OVERDUE" && status !== "DUE SOON" && dateItem.status === "NO RECORD") status = hoursOver ? "OVERDUE" : "NO RECORD";
  return {
    key: "service",
    title: "PUWER inspection and service",
    rule: "Whichever comes first: the date interval or the hour interval.",
    source,
    intervalLabel: `Every ${machine.serviceEveryMonths} months or ${machine.serviceEveryHours} hours`,
    lastDate,
    nextDue: dateItem.nextDue,
    days: dateItem.days,
    status,
    detail
  };
}
function itemsFor(machine, checks, jobs, today) {
  const byKey = new Map(checks.filter((item) => item.machineId === machine.id).map((item) => [item.itemKey, item]));
  const last = (key) => byKey.get(key)?.lastDate ?? null;
  if (machine.kind === "forklift") {
    const months = machine.liftsPeople ? 6 : 12;
    const items = [
      { ...dated(last("loler"), months, today, "LOLER thorough examination", "Competent person examines the mast, chains, carriage, forks and tilt.", "LOLER 1998 reg 9(3); L117 paras 165\u2013166. Keep the report until the next one or for two years, whichever is later (reg 11).", "loler"), intervalLabel: `Every ${months} months${machine.liftsPeople ? " (lifts people or a people attachment)" : ""}` },
      serviceItem(machine, byKey.get("service"), today),
      dated(last("daily"), 0, today, "Daily pre-use check", "Operator checks the truck at the start of the shift and writes it down.", "L117 para 162. A missing date is \u2018no record\u2019, not an automatic overdue.", "daily"),
      dated(last("tyres"), 1, today, "Tyres and wheels", "Daily look is on the checklist. This is the written inspection.", "L117 paras 162 and 179.", "tyres"),
      dated(last("forks"), 12, today, "Forks", "Cracks at the heel and hooks, bent tips, locks.", "L117 para 162. Also part of the LOLER examination.", "forks"),
      dated(last("chains"), 6, today, "Chains", "Anchor pins, bolts, damaged or stretched links, lubrication.", "L117 para 162. Also part of the LOLER examination.", "chains")
    ];
    items[2] = { ...items[2], intervalLabel: "Each shift", status: last("daily") ? items[2].status : "NO RECORD", nextDue: last("daily") ? addMonths(last("daily"), 0) : null };
    if (last("daily")) {
      const age = daysBetween(last("daily"), today);
      const dailyStatus = age <= 0 ? "OK" : age === 1 ? "DUE SOON" : "OVERDUE";
      items[2] = { ...items[2], status: dailyStatus, days: -age, nextDue: last("daily"), detail: age <= 0 ? "Checked today." : `Last check ${formatUk(last("daily"))}, ${age} day${age === 1 ? "" : "s"} ago.` };
    }
    if (machine.fuel === "lpg") {
      items.push(dated(last("lpg"), 1, today, "LPG check", "Hose, clamps, cylinder security, no leak. Tank off when left.", "L117 paras 142\u2013145. Gas safety for the cylinder and installation.", "lpg"));
    }
    if (machine.fuel === "electric") {
      items.push(dated(last("battery"), 1, today, "Battery check", "Charge, leaks, restraint, and a safe charging area.", "L117 paras 174\u2013178. Hydrogen is explosive.", "battery"));
    }
    return items;
  }
  const bladeJobs = jobs.filter((job) => job.assetId === machine.assetId && /blade/.test(job.workDone.toLowerCase()));
  const lastBlade = bladeJobs.sort((a, b) => b.date.localeCompare(a.date))[0]?.date ?? last("blades");
  return [
    dated(last("puwer"), machine.serviceEveryMonths, today, "PUWER inspection", "Suitable-interval inspection of the machine, written down.", "PUWER 1998 reg 6. Record kept until the next inspection.", "puwer"),
    dated(last("guards"), 6, today, "Guards and interlocks", "Fixed guards, feed distance, guard locking. Not easily bypassed.", "PUWER 1998 reg 11. HSE PPS10.", "guards"),
    dated(last("estop"), 6, today, "Stop controls and isolation", "Normal stop, emergency stop, and the isolator for all energy.", "PUWER 1998 regs 15, 16 and 19.", "estop"),
    { ...dated(lastBlade, 0, today, "Blade-change lockout", "Isolate, lock off, prove dead, restrain the rotor, then change blades.", "PUWER reg 19 and HSE PPS10. Do this before every blade change.", "blades"), status: lastBlade ? "OK" : "NO RECORD", intervalLabel: "Before each blade change" },
    dated(last("lev"), 14, today, "LEV / dust extraction", "Thorough examination and test of the cyclone and pipework.", "COSHH 2002 reg 9: at least every 14 months.", "lev"),
    dated(last("noise"), 24, today, "Noise review", "Granulators are often about 100 dB. Review the assessment if the machine or the room changes.", "Control of Noise at Work Regulations 2005. HSE plastics noise guidance.", "noise"),
    dated(last("electrical"), 12, today, "Electrical inspection", "Fixed wiring and the machine electrics maintained so they are not dangerous. 12 months is a starting point, not a statute.", "Electricity at Work Regulations 1989 reg 4.", "electrical"),
    dated(last("daily"), 0, today, "Daily pre-use check", "Guards, interlocks, e-stop, blades area, LEV.", "PUWER regs 6 and 11. A missing date is \u2018no record\u2019.", "daily")
  ].map((item) => {
    if (item.key !== "daily") return item;
    if (!item.lastDate) return { ...item, intervalLabel: "Each shift" };
    const age = daysBetween(item.lastDate, today);
    const status = age <= 0 ? "OK" : age === 1 ? "DUE SOON" : "OVERDUE";
    return { ...item, status, days: -age, intervalLabel: "Each shift", detail: age <= 0 ? "Checked today." : `Last check ${formatUk(item.lastDate)}, ${age} day${age === 1 ? "" : "s"} ago.` };
  });
}
function jobsForMachine(machine, jobs) {
  if (!machine.assetId) return [];
  return jobs.filter((job) => job.assetId === machine.assetId).sort((a, b) => b.date.localeCompare(a.date) || b.ref.localeCompare(a.ref));
}
var RANK = { OVERDUE: 0, "DUE SOON": 1, "NO RECORD": 2, OK: 3 };
function machineView(machine, checks, jobs, today) {
  const items = itemsFor(machine, checks, jobs, today);
  const history = jobsForMachine(machine, jobs);
  const open = items.filter((item) => item.status !== "OK");
  open.sort((a, b) => RANK[a.status] - RANK[b.status] || (a.days ?? 99999) - (b.days ?? 99999));
  const beforeKeys = machine.kind === "forklift" ? ["loler", "service", "daily"] : ["puwer", "guards", "estop", "daily"];
  const beforeReturn = items.filter((item) => beforeKeys.includes(item.key) && item.status !== "OK");
  if (!machine.inService) {
    return { machine, items, history, headline: "OUT OF SERVICE", nextItem: beforeReturn[0] ?? null, beforeReturn, countsAsOverdue: false };
  }
  const headline = open[0]?.status ?? "OK";
  return { machine, items, history, headline, nextItem: open[0] ?? null, beforeReturn: [], countsAsOverdue: open.some((item) => item.status === "OVERDUE") };
}
function fleetViews(machines, checks, jobs, today) {
  return machines.map((machine) => machineView(machine, checks, jobs, today));
}
function statusLabel(status) {
  if (status === "OUT OF SERVICE") return "\u26D4 OUT OF SERVICE";
  if (status === "OVERDUE") return "\u26A0 OVERDUE";
  if (status === "DUE SOON") return "\u25F7 DUE SOON";
  if (status === "NO RECORD") return "? NO RECORD (add a date)";
  return "\u2713 OK";
}
export {
  BLADE_CHANGE_STEPS,
  DEFAULT_FLEET,
  FORKLIFT_DAILY_CHECKS,
  GRANULATOR_DAILY_CHECKS,
  LEGAL_NOTES,
  fleetViews,
  itemsFor,
  jobsForMachine,
  machineView,
  statusLabel
};
