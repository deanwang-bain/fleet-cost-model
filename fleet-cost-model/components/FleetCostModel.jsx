'use client';
import React, { useState, useMemo, useRef, useEffect } from 'react';
import { BarChart, Bar, XAxis, YAxis, CartesianGrid, Tooltip, ResponsiveContainer, AreaChart, Area, Legend, LineChart, Line, ComposedChart } from 'recharts';
import * as XLSX from 'xlsx';

/* ============================================================
   CALCULATION ENGINE (daily core, USD)
   SMU = Ready + Idle. PM nests (highest service per boundary).
   Burn resolved model x site x pit (most specific wins).
   SMU follows the unit across pits; opening SMU from earliest
   allocation. PM labor = crew x downtime x labor rate.
============================================================ */
function daysInMonth(y, m) { return new Date(y, m + 1, 0).getDate(); }
function ceilMin(v, min) { return Math.max(Math.ceil(v - 1e-9), min || 0); }
function smuTasks(tasks) { return tasks.filter(t => t.type === 'smu').sort((a, b) => a.intervalSmu - b.intervalSmu); }

function pmEventsInWindow(prev, curr, tasks) {
  if (!tasks.length || curr <= prev) return [];
  const pts = new Set();
  for (const t of tasks) { const iv = t.intervalSmu; let k = Math.floor(prev / iv) + 1; while (k * iv <= curr + 1e-9) { pts.add(k * iv); k++; } }
  const ev = [];
  for (const p of [...pts].sort((a, b) => a - b)) {
    let chosen = null;
    for (const t of tasks) { const r = p % t.intervalSmu; if (r < 1e-6 || r > t.intervalSmu - 1e-6) chosen = t; }
    if (chosen) ev.push({ point: p, task: chosen });
  }
  return ev;
}
function catOfUnit(uid, units, models) { const u = units.find(x => x.id === uid); const m = models.find(x => x.id === u.modelId); return m ? m.category : '?'; }

// most-specific burn match: pit override > site override > global
function resolveBurn(modelId, siteId, pitId, burnRates) {
  let best = null, bestScore = -1;
  for (const b of burnRates) {
    if (b.modelId !== modelId) continue;
    if (b.siteId !== '*' && b.siteId !== siteId) continue;
    if (b.pitId !== '*' && b.pitId !== pitId) continue;
    let score = 0; if (b.pitId !== '*') score += 2; if (b.siteId !== '*') score += 1;
    if (score >= bestScore) { best = b; bestScore = score; }
  }
  return best;
}

// Bottom-up availability/utilization from a pit-year driver sheet -> monthly per-machine hours.
// down = maintenance; standby = engine-off losses (weather + operational delays incl. breaks); ready = all remaining engine-on time (productive). Idle (engine-on travel during breaks) is a flat SMU/fuel adder, not a clock-time bucket.
function computeUtilMonthly(sheet, year) {
  const out = [];
  const A = (a, m) => (a && a[m] != null ? a[m] : 0);
  for (let m = 0; m < 12; m++) {
    const calDays = daysInMonth(year, m), calHours = calDays * 24;
    const shifts = (sheet.shiftsPerDay || 0) * calDays, weeks = calDays / 7;
    const occ = d => (d ? (d.per === 'week' ? weeks : shifts) * (d.times || 1) * (d.min || 0) / 60 : 0);
    const down = ((sheet.schedMaintPct || 0) + (sheet.unschedMaintPct || 0)) * calHours;
    const available = Math.max(0, calHours - down);
    const rain = A(sheet.rainFreq, m) * A(sheet.rainHrs, m);
    const slippery = A(sheet.slipperyPct, m) * rain;                       // slippery follows rain
    const fog = A(sheet.fogMin, m) / 60 * shifts;
    const holiday = A(sheet.holidayDays, m) * (sheet.shiftsPerDay || 0) * (sheet.shiftHours || 0);
    const fasting = A(sheet.fastingDays, m) * (sheet.shiftsPerDay || 0) * (sheet.fastingMinPerShift || 0) / 60;
    const stopClient = A(sheet.stopClientDays, m) * (sheet.shiftsPerDay || 0) * (sheet.shiftHours || 0);
    const weatherStandby = rain + slippery + fog + holiday + fasting + stopClient;
    let opStandby = 0; for (const k in (sheet.delays || {})) opStandby += occ(sheet.delays[k]);
    let standby = Math.min(weatherStandby + opStandby, available);
    const ready = Math.max(0, available - standby);   // all engine-on (available, not standby/down) time is treated as productive
    const idle = 0;                                    // clock-time idle removed; engine-on travel during breaks is added as a flat SMU adder (rates.idlePct) in the daily loop
    out.push({
      down, standby, idle, ready, available, calHours, rain, slippery, fog, weatherStandby, opStandby,
      pa: calHours ? available / calHours : 0, ua: available ? ready / available : 0, util: calHours ? ready / calHours : 0,
      dryUa: (available - rain - slippery - fog) > 0 ? ready / (available - rain - slippery - fog) : 0,
    });
  }
  return out;
}
const FLAT_UTIL = Array.from({ length: 12 }, () => ({ ready: 320, idle: 55, standby: 230, down: 90, pa: 0.88, ua: 0.6, util: 0.45, dryUa: 0.62, available: 640, rain: 0, slippery: 0, fog: 0, weatherStandby: 0, opStandby: 0, calHours: 720 }));

// resolve a per-unit manpower ratio for an equipment category: exact key first, then keyword-matched generic key, then _default
function ratioForCat(map, cat) {
  if (!map) return 0;
  if (map[cat] != null) return map[cat];
  const c = (cat || '').toLowerCase();
  if (/oht|dump truck|truck|hauler|prime mover/.test(c)) return map['Truck'] ?? map['Haul Truck'] ?? map['_default'] ?? 0;
  if (/excavator/.test(c)) return map['Excavator'] ?? map['_default'] ?? 0;
  if (/dozer/.test(c)) return map['Dozer'] ?? map['_default'] ?? 0;
  if (/grader/.test(c)) return map['Grader'] ?? map['_default'] ?? 0;
  if (/genset|lighting|tower|pump|welding|compres|pontoon|dewater/.test(c)) return map['Auxiliary'] ?? map['_default'] ?? 0;
  if (/light vehicle|sedan|pickup/.test(c)) return map['Light Vehicle'] ?? map['_default'] ?? 0;
  return map['_default'] ?? 0;
}
function computeManpower(data, siteUnitsMonth) {
  const { manpower, sites, units, models } = data;
  const t1 = manpower.tier1, t2 = manpower.tier2, cost = manpower.costs, mins = manpower.mins || {};
  const scope = manpower.pyramidScope || 'project';
  const counts = {};
  for (const s of sites) {
    counts[s.id] = [];
    for (let m = 0; m < 12; m++) {
      const c = {}; const set = siteUnitsMonth[s.id] ? siteUnitsMonth[s.id][m] : new Set();
      for (const uid of set) { const cat = catOfUnit(uid, units, models); c[cat] = (c[cat] || 0) + 1; }
      counts[s.id].push(c);
    }
  }
  const sitePeak = {};
  for (const s of sites) { const pk = {}; for (const mc of counts[s.id]) for (const k in mc) pk[k] = Math.max(pk[k] || 0, mc[k]); sitePeak[s.id] = pk; }
  const ratioFor = (map, cat) => ratioForCat(map, cat);
  const opsTechs = c => { let o = 0, t = 0; for (const cat in c) { o += c[cat] * ratioFor(t1.operatorPerUnit, cat); t += c[cat] * ratioFor(t1.techPerUnit, cat); } return { o, t }; };
  const pyramid = (op, tc) => {
    const base = t2.foremanBase === 'operators' ? op : op + tc;
    const foreman = base > 0 ? ceilMin(base / t2.foremanSpan, mins.foreman) : 0;
    const sectionHead = foreman > 0 ? ceilMin(foreman / t2.sectionHeadSpan, mins.sectionHead) : 0;
    const deptHead = sectionHead > 0 ? ceilMin(sectionHead / t2.deptHeadSpan, mins.deptHead) : 0;
    const divisionHead = deptHead > 0 ? ceilMin(deptHead / t2.divisionHeadSpan, mins.divisionHead) : 0;
    const projectManager = op > 0 ? (t2.projectManager || 0) : 0;
    return { foreman, sectionHead, deptHead, divisionHead, projectManager };
  };
  const bySiteMonthCost = {}; for (const s of sites) bySiteMonthCost[s.id] = Array.from({ length: 12 }, () => 0);
  bySiteMonthCost['__project__'] = Array.from({ length: 12 }, () => 0);
  const roleHeadPeak = {}, roleAnnualCost = {};
  const addRole = (r, h) => { roleHeadPeak[r] = Math.max(roleHeadPeak[r] || 0, h); };
  const addCost = (r, c) => { roleAnnualCost[r] = (roleAnnualCost[r] || 0) + c; };
  for (let m = 0; m < 12; m++) {
    let projOps = 0, projTechs = 0;
    for (const s of sites) {
      if (Object.keys(counts[s.id][m]).length === 0) continue;
      const cnt = manpower.mode === 'plan' ? sitePeak[s.id] : counts[s.id][m];
      const { o, t } = opsTechs(cnt);
      const operators = ceilMin(o, mins.operator), techs = ceilMin(t, mins.technician);
      bySiteMonthCost[s.id][m] += operators * cost.operator + techs * cost.technician;
      addRole('operator', operators); addRole('technician', techs);
      addCost('operator', operators * cost.operator); addCost('technician', techs * cost.technician);
      projOps += operators; projTechs += techs;
      if (scope === 'site') { const py = pyramid(operators, techs); let c = 0; for (const r in py) { c += py[r] * (cost[r] || 0); addRole(r, py[r]); addCost(r, py[r] * (cost[r] || 0)); } bySiteMonthCost[s.id][m] += c; }
    }
    if (scope === 'project' && projOps > 0) { const py = pyramid(projOps, projTechs); let c = 0; for (const r in py) { c += py[r] * (cost[r] || 0); addRole(r, py[r]); addCost(r, py[r] * (cost[r] || 0)); } bySiteMonthCost['__project__'][m] += c; }
  }
  const monthly = Array.from({ length: 12 }, () => 0);
  for (const k in bySiteMonthCost) for (let m = 0; m < 12; m++) monthly[m] += bySiteMonthCost[k][m];
  return { monthly, bySiteMonthCost, roleHeadPeak, roleAnnualCost };
}

function runModel(data) {
  const { year, rates, models, tasks, sites, pits, profiles, burnRates } = data;
  // unit disposals: sold units leave the fleet (stop all ongoing cost); the one-off loss/gain & proceeds are booked in the disposal year only
  let units = data.units, allocations = data.allocations;
  const _disp = (data.disposals || []).filter(x => x && x.unitId && x.sell !== false);
  if (_disp.length) { const ds = new Set(_disp.map(x => x.unitId)); units = units.filter(u => !ds.has(u.id)); allocations = allocations.filter(a => !ds.has(a.unitId)); }
  const _dispYear = data.disposalYear != null ? data.disposalYear : year;
  let _dImp = 0, _dProc = 0, _dNbv = 0;
  if (_disp.length && year === _dispYear) { const ys = new Date(year, 0, 1); for (const x of _disp) { const u = data.units.find(uu => uu.id === x.unitId); if (!u) continue; const cap = u.acquisitionCost || 0; const sv = cap * (rates.salvagePct || 0.05); const acq = new Date(u.acquisitionDate || ys); const ageMo = Math.max(0, (ys - acq) / (1000 * 60 * 60 * 24 * 30.44)); const life = u.lifetimeMonths || 1; const nbv = cap - (cap - sv) * Math.min(1, ageMo / life); const proc = Math.max(0, x.proceeds || 0); _dImp += (nbv - proc); _dProc += proc; _dNbv += nbv; } }
  const np = 1 + (rates.nonProdPct || 0); // non-production/auxiliary uplift, embedded into fuel, RM and owning (manpower excluded)
  const volScale = data.volScale ?? 1; // >1 lifts operating (Ready) hours to move more volume (multi-year growth scenario)
  const modelById = Object.fromEntries(models.map(m => [m.id, m]));
  const profileById = Object.fromEntries(profiles.map(p => [p.id, p]));
  const siteById = Object.fromEntries(sites.map(s => [s.id, s]));
  const pitById = Object.fromEntries(pits.map(p => [p.id, p]));
  const tByModel = {}, calByModel = {};
  for (const m of models) { tByModel[m.id] = smuTasks(tasks.filter(t => t.modelId === m.id)); calByModel[m.id] = tasks.filter(t => t.modelId === m.id && t.type === 'calendar'); }
  const byUnitMonth = {}, bySiteMonth = {}, siteUnitsMonth = {}, unitSiteDays = {};
  const mk = () => ({ smu: 0, fuel: 0, fuelL: 0, fuelOwner: 0, bcm: 0, rev: 0, pm: 0, repair: 0, ready: 0, idle: 0, standby: 0, down: 0, pmDt: 0, own: 0, dep: 0, rent: 0, sbRain: 0, sbFog: 0, sbCal: 0, sbDelay: 0, sbSurplus: 0 });
  for (const s of sites) { bySiteMonth[s.id] = Array.from({ length: 12 }, mk); siteUnitsMonth[s.id] = Array.from({ length: 12 }, () => new Set()); }
  const missingBurn = new Set();
  // precompute per-pit monthly utilization for the model year
  const utilCache = {};
  for (const p of pits) { const sheet = data.util && data.util[p.id] && data.util[p.id][year]; utilCache[p.id] = sheet ? computeUtilMonthly(sheet, year) : FLAT_UTIL; }
  // precompute calendar (days-in-month + day timestamps) once for the whole fleet
  const dimByMonth = Array.from({ length: 12 }, (_, m) => daysInMonth(year, m));
  const dayTs = dimByMonth.map((n, m) => { const a = new Array(n); for (let d = 1; d <= n; d++) a[d - 1] = new Date(year, m, d).getTime(); return a; });
  // group allocations by unit, with start/end parsed to numbers ONCE (avoids re-parsing dates in the daily loop)
  const allocByUnit = {};
  for (const a of allocations) { (allocByUnit[a.unitId] || (allocByUnit[a.unitId] = [])).push({ ...a, s: new Date(a.start).getTime(), e: new Date(a.end).getTime() }); }
  for (const k in allocByUnit) allocByUnit[k].sort((x, y) => x.s - y.s);
  // memoize burn resolution per model|site|pit (burn is constant within an allocation)
  const burnCache = new Map();
  const burnFor = (modelId, siteId, pitId) => { const k = modelId + '|' + siteId + '|' + pitId; let b = burnCache.get(k); if (b === undefined) { b = resolveBurn(modelId, siteId, pitId, burnRates); burnCache.set(k, b); } return b; };
  // availability hours broken out by pit and by equipment class (Production/Support/Auxiliary)
  const mkAv = () => Array.from({ length: 12 }, () => ({ ready: 0, idle: 0, standby: 0, down: 0 }));
  const availByPit = {}; for (const p of pits) availByPit[p.id] = mkAv();
  const availByClass = {};
  const availByModel = {};
  // per-pit accumulation for fuel-reimbursement claim: reimbursable fuel $, BCM produced, and fuel price
  const claimByPit = {}; for (const p of pits) claimByPit[p.id] = Array.from({ length: 12 }, () => ({ fuel: 0, bcm: 0 }));
  const priceByPit = {};
  for (const u of units) {
    byUnitMonth[u.id] = Array.from({ length: 12 }, mk); unitSiteDays[u.id] = {};
    const model = modelById[u.modelId];
    if (!model) continue;
    const profile = u.profileId ? profileById[u.profileId] : null; // auxiliary/continuous override
    const list = tByModel[u.modelId] || [], cal = calByModel[u.modelId] || [];
    const nestList = list.filter(t => !t.independent), indepList = list.filter(t => t.independent);
    const myAllocs = allocByUnit[u.id] || [];
    let cum = myAllocs.length && myAllocs[0].startSmu != null ? myAllocs[0].startSmu : 0;
    const calLast = cal.map(() => 0);
    const up = rates.repairUplift ?? 0.40;
    const costOfT = (t, lab, mk) => (t.crewSize || 0) * (t.downtimeHours || 0) * lab + (t.partsCost || 0) * (1 + mk) + (t.consumables || 0);
    for (let m = 0; m < 12; m++) {
      const dim = dimByMonth[m];
      const monthStartCum = cum;
      let mLabor = rates.laborRate, mMk2 = rates.partsMarkup, mBurn = null, mSmu = 0, mDays = 0, mSite = null;
      for (let d = 1; d <= dim; d++) {
        const ts = dayTs[m][d - 1];
        let alloc = null; for (const a of myAllocs) { if (ts >= a.s && ts <= a.e) { alloc = a; break; } }
        if (!alloc) continue;
        const pit = pitById[alloc.pitId]; if (!pit) continue;
        const site = siteById[pit.siteId]; if (!site) continue;
        siteUnitsMonth[site.id][m].add(u.id);
        (unitSiteDays[u.id][site.id] || (unitSiteDays[u.id][site.id] = Array.from({ length: 12 }, () => 0)))[m]++;
        const uu = profile ? profile.monthly[m] : utilCache[pit.id][m]; // utilization for this unit/pit/month
        let dR = uu.ready / dim, dSb = (uu.standby || 0) / dim; const dDn = (uu.down || 0) / dim;
        if (volScale !== 1) { const take = Math.min(dR * (volScale - 1), dSb); dR += take; dSb -= take; } // grow volume by converting standby (delay/weather) into operating hours, capped at available
        const dI = (rates.idlePct ?? 0.02) * dR; // idle = engine-on travel during breaks: flat % of Ready
        const fuelP = site.fuelPrice ?? rates.fuelPrice; mLabor = site.laborRate ?? rates.laborRate; mMk2 = site.partsMarkup ?? rates.partsMarkup;
        const revRate = pit.revPerBcm != null ? pit.revPerBcm : (site.revPerBcm != null ? site.revPerBcm : (rates.revPerBcm || 0));
        const burn = burnFor(u.modelId, site.id, pit.id); mBurn = burn;
        if (!burn) missingBurn.add(u.modelId);
        const pB = burn ? burn.prod : 0, sB = burn ? burn.support : 0, bcmRate = burn ? (burn.productivity ?? 0) : 0;
        const smuToday = dR + dI; cum += smuToday; mSmu += smuToday; mDays++;
        const fuel = dR * pB * fuelP + dI * sB * fuelP, fuelL = dR * pB + dI * sB;
        const fuelReimbHere = pit.fuelByOwner != null ? pit.fuelByOwner : (site.fuelByOwner != null ? site.fuelByOwner : !!rates.fuelByOwner);
        const fuelOwner = fuelReimbHere ? fuel : 0;   // fuel eligible for owner reimbursement
        const bcm = dR * bcmRate, rev = bcm * revRate;
        const um = byUnitMonth[u.id][m]; um.smu += smuToday; um.fuel += fuel * np; um.fuelL += fuelL * np; um.fuelOwner += fuelOwner; um.bcm += bcm; um.rev += rev; um.ready += dR; um.idle += dI; um.standby += dSb; um.down += dDn;
        const denomSb = (uu.weatherStandby || 0) + (uu.opStandby || 0);   // split operational standby into its causes (sums to dSb)
        if (denomSb > 0 && dSb > 0) { um.sbRain += ((uu.rain || 0) + (uu.slippery || 0)) * dSb / denomSb; um.sbFog += (uu.fog || 0) * dSb / denomSb; um.sbCal += Math.max(0, (uu.weatherStandby || 0) - (uu.rain || 0) - (uu.slippery || 0) - (uu.fog || 0)) * dSb / denomSb; um.sbDelay += (uu.opStandby || 0) * dSb / denomSb; }
        const ap = availByPit[pit.id][m]; ap.ready += dR; ap.idle += dI; ap.standby += dSb; ap.down += dDn;
        const cb = claimByPit[pit.id][m]; cb.fuel += fuelOwner; cb.bcm += bcm; priceByPit[pit.id] = fuelP;
        const cls = model.classification || 'Support'; const ac = (availByClass[cls] || (availByClass[cls] = mkAv()))[m]; ac.ready += dR; ac.idle += dI; ac.standby += dSb; ac.down += dDn;
        const amd = (availByModel[u.modelId] || (availByModel[u.modelId] = mkAv()))[m]; amd.ready += dR; amd.idle += dI; amd.standby += dSb; amd.down += dDn;
        const sm = bySiteMonth[site.id][m]; sm.smu += smuToday; sm.fuel += fuel * np; sm.fuelOwner += fuelOwner; sm.bcm += bcm; sm.rev += rev; mSite = site;
      }
      // ---- R&M from task events over the month's meter window [monthStartCum, cum] (same boundaries the detail page uses) ----
      const um = byUnitMonth[u.id][m]; um.cumEnd = cum;
      if (mDays > 0) {
        let dt = 0, schedCost = 0;
        for (const e of pmEventsInWindow(monthStartCum, cum, nestList)) { dt += e.task.downtimeHours; schedCost += costOfT(e.task, mLabor, mMk2); }
        for (const t of indepList) { const iv = t.intervalSmu; if (iv > 0) { const n = Math.floor(cum / iv + 1e-9) - Math.floor(monthStartCum / iv + 1e-9); if (n > 0) { dt += n * t.downtimeHours; schedCost += n * costOfT(t, mLabor, mMk2); } } }
        for (let i = 0; i < cal.length; i++) { calLast[i] += mDays; while (cal[i].calendarIntervalDays > 0 && calLast[i] >= cal[i].calendarIntervalDays) { dt += cal[i].downtimeHours; schedCost += costOfT(cal[i], mLabor, mMk2); calLast[i] -= cal[i].calendarIntervalDays; } }
        let pm;
        if (list.length === 0 && cal.length === 0) { const lifeFrac = u.lifetimeSmu > 0 ? cum / u.lifetimeSmu : 0.5; const ageF = Math.min(2.2, Math.max(0.3, 1 + (rates.rmAgeEscalation ?? 0.8) * (lifeFrac - 0.5))); pm = (mBurn ? (mBurn.rmPerHr || 0) : 0) * mSmu * ageF; }
        else pm = schedCost;
        const rmTotal = pm * (1 + up), repair = rmTotal - pm;
        um.pm += pm; um.repair += repair; um.pmDt += dt;
        if (mSite) { const sm = bySiteMonth[mSite.id][m]; sm.pm += pm; sm.repair += repair; sm.pmDt += dt; }
      }
    }
  }
  // ---- endogenous PA: maintenance downtime = scheduled PM hours (from the task schedule) + unscheduled breakdown hours ----
  // Unscheduled is tied to the SAME provision that drives unscheduled R&M cost: total down = scheduled × (1 + repair uplift),
  // mirroring R&M cost = PM × (1 + uplift). So one driver (repairUplift) governs both unscheduled cost and unscheduled downtime.
  // Operating (Ready) hours absorb it, so heavy-rebuild months show lower PA AND less production; older units (more rebuilds) sit lower.
  if (rates.paFromSchedule !== false) {
    const up2 = rates.repairUplift ?? 0.40;
    for (const u of units) {
      const cells = byUnitMonth[u.id];
      for (let m = 0; m < 12; m++) {
        const c = cells[m]; const clock = c.ready + c.standby + c.down; if (clock <= 0 || c.ready <= 0) continue;
        const newDown = Math.min(c.pmDt * (1 + up2), clock * 0.85);   // scheduled + unscheduled (uplift × scheduled)
        const newReady = Math.max(0, clock - newDown - c.standby);
        const factor = c.ready > 0 ? newReady / c.ready : 0;
        c.bcm *= factor; c.fuel *= factor; c.fuelL *= factor; c.fuelOwner *= factor; c.rev *= factor; c.idle *= factor; c.smu = newReady + c.idle;
        c.down = newDown; c.ready = newReady;                          // pm/repair cost & pmDt unchanged (they drive the downtime)
      }
    }
  }
  // ---- ownership / rental pass (the "owning" half) ----
  const owningBySiteMonth = {}; for (const s of sites) owningBySiteMonth[s.id] = Array.from({ length: 12 }, () => 0);
  owningBySiteMonth['__project__'] = Array.from({ length: 12 }, () => 0);
  const onBooks = (u, m) => {
    const acq = u.acquisitionDate ? new Date(u.acquisitionDate) : null;
    const disp = u.disposalDate ? new Date(u.disposalDate) : null;
    const mStart = new Date(year, m, 1), mEnd = new Date(year, m + 1, 0);
    if (acq && mEnd < acq) return false;
    if (disp && mStart > disp) return false;
    return true;
  };
  for (const u of units) {
    const sd = unitSiteDays[u.id] || {};
    const salvage = Math.min(Math.max(rates.salvagePct ?? 0, 0), 0.95);
    const depBase = u.acquisitionCost > 0 ? u.acquisitionCost * (1 - salvage) : 0;
    const depMonthly = (depBase > 0 && u.lifetimeMonths > 0) ? depBase / u.lifetimeMonths : 0; // straight-line: flat monthly, independent of SMU/usage
    const acqD = u.acquisitionDate ? new Date(u.acquisitionDate) : null;
    const elapsedMo = acqD ? Math.max(0, (year - acqD.getFullYear()) * 12 - acqD.getMonth()) : 0; // whole months from acquisition to start of model year
    for (let m = 0; m < 12; m++) {
      const dim = daysInMonth(year, m);
      let allocDays = 0; for (const sid in sd) allocDays += sd[sid][m];
      const live = onBooks(u, m);
      const monthSmu = byUnitMonth[u.id][m].smu;
      let dep = 0;
      // straight-line depreciation: flat monthly write-off while on books and within calendar life, regardless of usage
      if (u.type === 'own' && live && depMonthly > 0) {
        const monthsRemaining = (u.lifetimeMonths || 0) - (elapsedMo + m);
        if (monthsRemaining > 0) dep = depMonthly * Math.min(1, monthsRemaining);
      }
      let rent = 0, rentIsTimeCost = false;
      if (u.type === 'rental' && live) {
        if (u.rentalBasis === 'monthly') { rent = u.monthlyRentalCost || 0; rentIsTimeCost = true; } // billed every month held
        else if (allocDays > 0) { rent = Math.max(byUnitMonth[u.id][m].smu, u.minRentalHours || 0) * (u.rentalRatePerHour || 0); } // hourly: only when deployed
      }
      dep *= np; rent *= np;   // embed non-production uplift into owning
      const cell = byUnitMonth[u.id][m]; cell.dep += dep; cell.rent += rent; cell.own += dep + rent;
      const timeCost = dep + (rentIsTimeCost ? rent : 0); // applies whether or not deployed → idle share to overhead
      const useCost = rentIsTimeCost ? 0 : rent;          // hourly rental → only on deployed sites
      if (allocDays > 0) {
        for (const sid in sd) owningBySiteMonth[sid][m] += timeCost * (sd[sid][m] / dim) + useCost * (sd[sid][m] / allocDays);
        const unalloc = (dim - allocDays) / dim; if (unalloc > 0) owningBySiteMonth['__project__'][m] += timeCost * unalloc;
      } else {
        owningBySiteMonth['__project__'][m] += timeCost;
      }
    }
    // disposal accounting: a unit retired before its calendar life is fully depreciated carries residual book value.
    // We assume the machine is sold/scrapped at its salvage value (cash in), and write off the rest as a loss on disposal (non-cash impairment in P&L).
    if (u.type === 'own' && u.disposalDate && u.acquisitionCost > 0) {
      const disp = new Date(u.disposalDate);
      if (disp.getFullYear() === year) {
        const acq2 = u.acquisitionDate ? new Date(u.acquisitionDate) : null;
        const monthsHeld = acq2 ? Math.max(0, (disp.getFullYear() - acq2.getFullYear()) * 12 + (disp.getMonth() - acq2.getMonth())) : (u.lifetimeMonths || 0);
        const accumDep = Math.min(depBase, depMonthly * monthsHeld);     // straight-line accrued to the disposal date
        const nbv = u.acquisitionCost - accumDep;                        // residual book value
        const salvageVal = u.acquisitionCost * salvage;                  // recovered via used-equipment sale / scrap
        const cell = byUnitMonth[u.id][disp.getMonth()];
        cell.impair = (cell.impair || 0) + Math.max(0, nbv - salvageVal) * np;  // loss = book value above salvage (0 if fully depreciated)
        cell.salvage = (cell.salvage || 0) + salvageVal;
      }
    }
  }
  const manpower = computeManpower(data, siteUnitsMonth);
  // ---- loader / hauler match + production target ----
  // OB volume is produced by loaders (excavators). Trucks haul it; their cycle-time productivity sizes how many are needed.
  // Production P = min(loader capacity, truck haulage capacity, OB target). Loaders+support deploy to P; trucks deploy to what's
  // needed to haul P, so EXCESS trucks drop to Standby (lower UA, less fuel/SMU/R&M) without ever double-counting BCM.
  const HAUL = data.haul || {};
  const modelByIdL = {}; for (const mm of models) modelByIdL[mm.id] = mm;
  const prodByModel = {}; for (const b of burnRates) if (prodByModel[b.modelId] == null) prodByModel[b.modelId] = b.productivity || 0;
  const unitById2 = {}; for (const u of units) unitById2[u.id] = u;
  const isTruckM = m => /oht|truck|hauler|dump|prime mover/i.test((m && m.category) || '');
  const uClass2 = {}; for (const u of units) { const pr = prodByModel[u.modelId] || 0; uClass2[u.id] = pr > 0 ? 'loader' : (isTruckM(modelByIdL[u.modelId]) ? 'truck' : 'support'); }
  let nTrucks = 0, nLoaders = 0;
  for (const u of units) { if (uClass2[u.id] === 'truck') nTrucks++; else if (uClass2[u.id] === 'loader') nLoaders++; }
  // ---- per-pit truck cycle, capacity, OB target & deployment (haul params and OB target resolve pit > site > global) ----
  const unitPit = {}, unitSite = {}; for (const a of allocations) if (unitPit[a.unitId] == null) { unitPit[a.unitId] = a.pitId; const pp = pitById[a.pitId]; unitSite[a.unitId] = pp ? pp.siteId : null; }
  const defPit = (pits[0] && pits[0].id) || null;
  const pitOf = uid => unitPit[uid] || defPit;
  const haulFor = (pit, site) => { const s = (site && site.haul) || {}, p = (pit && pit.haul) || {}; const pick = k => (p[k] != null ? p[k] : (s[k] != null ? s[k] : HAUL[k])); const dRaw = p.distanceKm != null ? p.distanceKm : (s.distanceKm != null ? s.distanceKm : HAUL.distanceKm); const distArr = Array.isArray(dRaw) ? dRaw.slice(0, 12) : Array(12).fill(dRaw ?? 2.5); while (distArr.length < 12) distArr.push(distArr[distArr.length - 1] ?? 2.5); return { distArr, payload: pick('truckPayloadBcm') ?? 50, spotLoad: pick('spotLoadMin') ?? 0.6, spotDump: pick('spotDumpMin') ?? 0.5, dump: pick('dumpMin') ?? 0.7, queue: pick('queueMin') ?? 1, spdL: pick('speedLoadedKmh') ?? 0, spdE: pick('speedEmptyKmh') ?? 0 }; };
  const nTrucksByPit = {}, nLoadersByPit = {}; for (const p of pits) { nTrucksByPit[p.id] = 0; nLoadersByPit[p.id] = 0; }
  for (const u of units) { const pid = pitOf(u.id); if (nTrucksByPit[pid] == null) continue; if (uClass2[u.id] === 'truck') nTrucksByPit[pid]++; else if (uClass2[u.id] === 'loader') nLoadersByPit[pid]++; }
  const pitAgg = {}; for (const p of pits) pitAgg[p.id] = { ecapM: Array(12).fill(0), trM: Array(12).fill(0), ldrReadyM: Array(12).fill(0) };
  for (const uid in byUnitMonth) { const pid = pitOf(uid); if (!pitAgg[pid]) continue; const cls = uClass2[uid]; for (let m = 0; m < 12; m++) { const c = byUnitMonth[uid][m]; pitAgg[pid].ecapM[m] += c.bcm; if (cls === 'truck') pitAgg[pid].trM[m] += c.ready; else if (cls === 'loader') pitAgg[pid].ldrReadyM[m] += c.ready; } }
  const pitH = {};
  for (const p of pits) {
    const site = siteById[p.siteId]; const H = haulFor(p, site); const ag = pitAgg[p.id];
    const E_cap_p = ag.ecapM.reduce((a, b) => a + b, 0), loaderReady_p = ag.ldrReadyM.reduce((a, b) => a + b, 0), TR_p = ag.trM.reduce((a, b) => a + b, 0);
    const loaderProd_p = loaderReady_p > 0 ? E_cap_p / loaderReady_p : 800;
    const loadMin_p = loaderProd_p > 0 ? H.payload * 60 / loaderProd_p : 0;
    const cycleM = [], pTruckM = [], travLoadedM = [], travEmptyM = [], hcapM = [];
    for (let m = 0; m < 12; m++) { const tl = H.spdL > 0 ? H.distArr[m] / H.spdL * 60 : 0; const te = H.spdE > 0 ? H.distArr[m] / H.spdE * 60 : 0; const cyc = H.spotLoad + loadMin_p + tl + H.spotDump + H.dump + te + H.queue; const pt = cyc > 0 ? H.payload * 60 / cyc : 0; travLoadedM.push(tl); travEmptyM.push(te); cycleM.push(cyc); pTruckM.push(pt); hcapM.push(ag.trM[m] * pt); }
    const H_cap_p = hcapM.reduce((a, b) => a + b, 0);
    pitH[p.id] = { H, ag, E_cap_p, loaderReady_p, TR_p, loaderProd_p, loadMin_p, cycleM, pTruckM, travLoadedM, travEmptyM, hcapM, H_cap_p, siteId: p.siteId };
  }
  // OB target per pit (absolute BCM/yr): pit.obTarget > pit.quotaPct > site.obTarget(total, capacity-split) > site.quotaPct > global productionTarget(total, split) > global quotaPct
  const needSite = {}, needGlobal = []; const obByPit = {};
  for (const p of pits) { const site = siteById[p.siteId]; const ec = pitH[p.id].E_cap_p;
    if (p.obTarget != null && p.obTarget > 0) obByPit[p.id] = p.obTarget;
    else if (p.quotaPct != null && p.quotaPct > 0 && p.quotaPct < 1) obByPit[p.id] = p.quotaPct * ec;
    else if (site && site.obTarget != null && site.obTarget > 0) (needSite[p.siteId] = needSite[p.siteId] || { total: site.obTarget, pids: [] }).pids.push(p.id);
    else if (site && site.quotaPct != null && site.quotaPct > 0 && site.quotaPct < 1) obByPit[p.id] = site.quotaPct * ec;
    else if (data.productionTarget != null && data.productionTarget > 0) needGlobal.push(p.id);
    else if (data.quotaPct != null && data.quotaPct > 0 && data.quotaPct < 1) obByPit[p.id] = data.quotaPct * ec;
    else obByPit[p.id] = Infinity; }
  for (const sid in needSite) { const grp = needSite[sid]; const cap = grp.pids.reduce((s, pid) => s + pitH[pid].E_cap_p, 0); for (const pid of grp.pids) obByPit[pid] = cap > 0 ? grp.total * (pitH[pid].E_cap_p / cap) : grp.total / grp.pids.length; }
  if (needGlobal.length) { const cap = needGlobal.reduce((s, pid) => s + pitH[pid].E_cap_p, 0); for (const pid of needGlobal) obByPit[pid] = cap > 0 ? data.productionTarget * (pitH[pid].E_cap_p / cap) : data.productionTarget / needGlobal.length; }
  const unitDeployM = {};
  for (const p of pits) { const ph = pitH[p.id]; const obT = obByPit[p.id]; const excDeployM = Array(12).fill(1), truckDeployM = Array(12).fill(1), pM = Array(12).fill(0);
    for (let m = 0; m < 12; m++) { const obM = isFinite(obT) ? obT * (ph.E_cap_p > 0 ? ph.ag.ecapM[m] / ph.E_cap_p : 1 / 12) : Infinity; const pp = Math.min(ph.ag.ecapM[m] || Infinity, ph.hcapM[m] > 0 ? ph.hcapM[m] : Infinity, obM); pM[m] = isFinite(pp) ? pp : ph.ag.ecapM[m]; excDeployM[m] = ph.ag.ecapM[m] > 0 ? Math.min(1, pM[m] / ph.ag.ecapM[m]) : 1; truckDeployM[m] = ph.hcapM[m] > 0 ? Math.min(1, pM[m] / ph.hcapM[m]) : 1; }
    ph.excDeployM = excDeployM; ph.truckDeployM = truckDeployM; ph.pM = pM; ph.P_p = pM.reduce((a, b) => a + b, 0); ph.obT = obT; }
  for (const uid in byUnitMonth) { const ph = pitH[pitOf(uid)]; if (!ph) { unitDeployM[uid] = Array(12).fill(1); continue; } unitDeployM[uid] = uClass2[uid] === 'truck' ? ph.truckDeployM : ph.excDeployM; }
  // fleet aggregates
  const E_cap = pits.reduce((s, p) => s + pitH[p.id].E_cap_p, 0);
  const H_cap = pits.reduce((s, p) => s + pitH[p.id].H_cap_p, 0);
  const TR = pits.reduce((s, p) => s + pitH[p.id].TR_p, 0);
  const P = pits.reduce((s, p) => s + pitH[p.id].P_p, 0);
  const ecapM = Array(12).fill(0), trM = Array(12).fill(0); for (const p of pits) for (let m = 0; m < 12; m++) { ecapM[m] += pitH[p.id].ag.ecapM[m]; trM[m] += pitH[p.id].ag.trM[m]; }
  const wsum = (fn) => { let n = 0, d = 0; for (const p of pits) { const ph = pitH[p.id]; for (let m = 0; m < 12; m++) { const w = ph.ag.ecapM[m]; n += fn(ph, m) * w; d += w; } } return d > 0 ? n / d : 0; };
  const distFallback = Array.isArray(HAUL.distanceKm) ? HAUL.distanceKm.reduce((a, b) => a + b, 0) / 12 : (HAUL.distanceKm ?? 2.5);
  const dist = wsum((ph, m) => ph.H.distArr[m]) || distFallback;
  const cycleMin = wsum((ph, m) => ph.cycleM[m]), pTruck = wsum((ph, m) => ph.pTruckM[m]), travLoaded = wsum((ph, m) => ph.travLoadedM[m]), travEmpty = wsum((ph, m) => ph.travEmptyM[m]);
  const loaderProd = wsum((ph) => ph.loaderProd_p) || 800, loadMin = wsum((ph) => ph.loadMin_p), payload = wsum((ph) => ph.H.payload) || (HAUL.truckPayloadBcm ?? 50);
  const spdLoadedEff = wsum((ph) => ph.H.spdL), spdEmptyEff = wsum((ph) => ph.H.spdE);
  const spotLoadEff = wsum((ph) => ph.H.spotLoad), spotDumpEff = wsum((ph) => ph.H.spotDump), dumpEff = wsum((ph) => ph.H.dump), queueEff = wsum((ph) => ph.H.queue);
  const excDeploy = E_cap > 0 ? P / E_cap : 1, truckDeploy = H_cap > 0 ? Math.min(1, P / H_cap) : 1;
  let obTargetSum = 0, anyCap = false; for (const p of pits) { const t = pitH[p.id].obT; if (isFinite(t)) { obTargetSum += t; anyCap = true; } }
  const obTarget = anyCap ? obTargetSum : Infinity;
  // fixed overhead sized at full capacity (before deployment)
  let capFuel = 0, capPm = 0, capRepair = 0, capOwn = 0; for (const uid in byUnitMonth) for (const c of byUnitMonth[uid]) { capFuel += c.fuel; capPm += c.pm; capRepair += c.repair; capOwn += c.own; }
  let manpowerTotal = 0; for (const mm of manpower.monthly) manpowerTotal += mm;
  const otherFixed = (rates.otherPct || 0) * (capFuel + capPm + capRepair + manpowerTotal + capOwn);
  // apply deployment per unit PER MONTH; freed Ready -> Standby; variable costs scale, fixed R&M share stays
  const rmFix = Math.min(Math.max(rates.rmFixedPct ?? 0, 0), 1);
  const scaleCell = (c, dep) => { if (dep >= 1 - 1e-9) return; const rmScale = rmFix + dep * (1 - rmFix); const freed = c.ready * (1 - dep); c.fuel *= dep; c.fuelL *= dep; c.fuelOwner *= dep; c.pm *= rmScale; c.repair *= rmScale; c.bcm *= dep; c.rev *= dep; c.smu *= dep; c.ready *= dep; c.idle *= dep; c.pmDt *= dep; c.standby += freed; c.sbSurplus += freed; };
  for (const uid in byUnitMonth) { const cells = byUnitMonth[uid]; const dm = unitDeployM[uid] || Array(12).fill(1); for (let m = 0; m < 12; m++) scaleCell(cells[m], dm[m]); }
  // rebuild aggregates from scaled per-unit cells (class deployments differ, so no single scalar applies)
  for (const p of pits) availByPit[p.id] = mkAv();
  for (const k in availByClass) delete availByClass[k];
  for (const k in availByModel) delete availByModel[k];
  for (const s of sites) bySiteMonth[s.id] = Array.from({ length: 12 }, () => ({ smu: 0, fuel: 0, fuelOwner: 0, bcm: 0, rev: 0, pm: 0, repair: 0, pmDt: 0 }));
  for (const p of pits) claimByPit[p.id] = Array.from({ length: 12 }, () => ({ fuel: 0, bcm: 0 }));
  for (const uid in byUnitMonth) {
    const u = unitById2[uid]; const m = modelByIdL[u.modelId]; const cls = m ? (m.classification || 'Support') : 'Support';
    const pid = unitPit[uid], sid = unitSite[uid];
    const avc = availByClass[cls] || (availByClass[cls] = mkAv());
    const avm = availByModel[u.modelId] || (availByModel[u.modelId] = mkAv());
    for (let mo = 0; mo < 12; mo++) {
      const c = byUnitMonth[uid][mo];
      if (pid && availByPit[pid]) { const a = availByPit[pid][mo]; a.ready += c.ready; a.idle += c.idle; a.standby += c.standby; a.down += c.down; }
      avc[mo].ready += c.ready; avc[mo].idle += c.idle; avc[mo].standby += c.standby; avc[mo].down += c.down;
      avm[mo].ready += c.ready; avm[mo].idle += c.idle; avm[mo].standby += c.standby; avm[mo].down += c.down;
      if (sid && bySiteMonth[sid]) { const sm = bySiteMonth[sid][mo]; sm.smu += c.smu; sm.fuel += c.fuel; sm.fuelOwner += c.fuelOwner; sm.bcm += c.bcm; sm.rev += c.rev; sm.pm += c.pm; sm.repair += c.repair; sm.pmDt += c.pmDt; }
      if (pid && claimByPit[pid]) { claimByPit[pid][mo].fuel += c.fuelOwner; claimByPit[pid][mo].bcm += c.bcm; }
    }
  }
  const capacityBcm = E_cap, targetBcm = P, throttle = excDeploy;
  const totals = { fuel: 0, fuelLitres: 0, fuelOwner: 0, pm: 0, repair: 0, manpower: 0, owning: 0, dep: 0, rent: 0, smu: 0, pmDt: 0, bcm: 0, revenueProd: 0, impair: 0, salvage: 0, sbRain: 0, sbFog: 0, sbCal: 0, sbDelay: 0, sbSurplus: 0 };
  for (const uid in byUnitMonth) for (const r of byUnitMonth[uid]) { totals.fuel += r.fuel; totals.fuelLitres += r.fuelL || 0; totals.fuelOwner += r.fuelOwner; totals.pm += r.pm; totals.repair += r.repair; totals.smu += r.smu; totals.pmDt += r.pmDt; totals.owning += r.own; totals.dep += r.dep; totals.rent += r.rent; totals.bcm += r.bcm; totals.revenueProd += r.rev; totals.impair += r.impair || 0; totals.salvage += r.salvage || 0; totals.sbRain += r.sbRain || 0; totals.sbFog += r.sbFog || 0; totals.sbCal += r.sbCal || 0; totals.sbDelay += r.sbDelay || 0; totals.sbSurplus += r.sbSurplus || 0; }
  // one-off disposal: loss/gain → impair (non-cash P&L, cancels in EBITDA), proceeds → salvage (cash inflow), booked in the disposal year only
  const _dBooked = _disp.length && year === _dispYear;
  if (_dBooked) { totals.impair += _dImp; totals.salvage += _dProc; }
  totals.disposalProceeds = _dBooked ? _dProc : 0; totals.disposalImpair = _dBooked ? _dImp : 0; totals.disposalNBV = _dBooked ? _dNbv : 0; totals.disposalCount = _disp.length;
  totals.capacityBcm = capacityBcm; totals.targetBcm = targetBcm; totals.throttle = throttle; totals.otherFixed = otherFixed;
  const trucksNeeded = nTrucks * truckDeploy, avgTruckReady = nTrucks > 0 ? TR / nTrucks : 0;
  // fleet trucks/loaders needed = sum of per-pit deployment (each pit caps independently)
  const trucksNeededF = pits.reduce((s, p) => s + (nTrucksByPit[p.id] || 0) * (pitH[p.id].P_p > 0 && pitH[p.id].H_cap_p > 0 ? Math.min(1, pitH[p.id].P_p / pitH[p.id].H_cap_p) : 1), 0);
  const loadersNeededF = pits.reduce((s, p) => s + (nLoadersByPit[p.id] || 0) * (pitH[p.id].E_cap_p > 0 ? Math.min(1, pitH[p.id].P_p / pitH[p.id].E_cap_p) : 1), 0);
  const monthlyHaul = Array.from({ length: 12 }, (_, m) => { let tn = 0, tx = 0, ln = 0, lx = 0, pm = 0, ec = 0, hc = 0, dn = 0, dd = 0, cyn = 0, ptn = 0; for (const p of pits) { const ph = pitH[p.id]; const nt = nTrucksByPit[p.id] || 0, nl = nLoadersByPit[p.id] || 0; tn += nt * ph.truckDeployM[m]; tx += nt * (1 - ph.truckDeployM[m]); ln += nl * ph.excDeployM[m]; lx += nl * (1 - ph.excDeployM[m]); pm += ph.pM[m]; ec += ph.ag.ecapM[m]; hc += ph.hcapM[m]; const w = ph.ag.ecapM[m]; dn += ph.H.distArr[m] * w; dd += w; cyn += ph.cycleM[m] * w; ptn += ph.pTruckM[m] * w; } return { dist: dd > 0 ? dn / dd : dist, cycle: dd > 0 ? cyn / dd : cycleMin, pTruck: dd > 0 ? ptn / dd : pTruck, trucksNeeded: tn, trucksExcess: Math.max(0, tx), loadersNeeded: ln, loadersExcess: Math.max(0, lx), truckDeploy: hc > 0 ? Math.min(1, pm / hc) : 1, excDeploy: ec > 0 ? Math.min(1, pm / ec) : 1, P: pm }; });
  const byPit = pits.map(p => { const ph = pitH[p.id]; const nt = nTrucksByPit[p.id] || 0, nl = nLoadersByPit[p.id] || 0; const tDep = ph.H_cap_p > 0 ? Math.min(1, ph.P_p / ph.H_cap_p) : 1, eDep = ph.E_cap_p > 0 ? Math.min(1, ph.P_p / ph.E_cap_p) : 1; const cyc = (() => { let n = 0, d = 0; for (let m = 0; m < 12; m++) { n += ph.cycleM[m] * ph.ag.ecapM[m]; d += ph.ag.ecapM[m]; } return d > 0 ? n / d : 0; })(); const ptk = (() => { let n = 0, d = 0; for (let m = 0; m < 12; m++) { n += ph.pTruckM[m] * ph.ag.ecapM[m]; d += ph.ag.ecapM[m]; } return d > 0 ? n / d : 0; })(); const dst = (() => { let n = 0, d = 0; for (let m = 0; m < 12; m++) { n += ph.H.distArr[m] * ph.ag.ecapM[m]; d += ph.ag.ecapM[m]; } return d > 0 ? n / d : ph.H.distArr.reduce((a, b) => a + b, 0) / 12; })(); return { id: p.id, name: p.name, siteId: p.siteId, E_cap: ph.E_cap_p, H_cap: ph.H_cap_p, P: ph.P_p, nTrucks: nt, nLoaders: nl, trucksNeeded: nt * tDep, trucksExcess: Math.max(0, nt * (1 - tDep)), loadersNeeded: nl * eDep, loadersExcess: Math.max(0, nl * (1 - eDep)), obTarget: isFinite(ph.obT) ? ph.obT : null, dist: dst, cycleMin: cyc, pTruck: ptk, payload: ph.H.payload, spdLoaded: ph.H.spdL, spdEmpty: ph.H.spdE, queue: ph.H.queue, capped: eDep < 0.999, truckLimited: ph.H_cap_p > 0 && ph.H_cap_p < ph.E_cap_p - 1 && ph.H_cap_p < (isFinite(ph.obT) ? ph.obT : Infinity) }; });
  totals.haul = { dist, payload, loaderProd, loadMin, travLoaded, travEmpty, cycleMin, pTruck, nTrucks, nLoaders, TR, avgTruckReady, H_cap, E_cap, P, excDeploy, truckDeploy, trucksNeeded: trucksNeededF, trucksExcess: Math.max(0, nTrucks - trucksNeededF), loadersNeeded: loadersNeededF, loadersExcess: Math.max(0, nLoaders - loadersNeededF), trucksPerLoader: pTruck > 0 ? loaderProd / pTruck : 0, obTarget: isFinite(obTarget) ? obTarget : null, truckLimited: H_cap > 0 && H_cap < E_cap - 1 && H_cap < obTarget, capped: excDeploy < 0.999, spdLoadedEff, spdEmptyEff, spot: { spotLoad: spotLoadEff, spotDump: spotDumpEff, dump: dumpEff, queue: queueEff }, byPit, monthly: monthlyHaul };
  for (const m of manpower.monthly) totals.manpower += m;
  // Physical Availability (PA) and Use of Availability (UA). total=ready+idle+standby+down; available=total-down; operating=ready+idle
  //   PA = available/total ; UA = operating/available ; EU (effective util) = operating/total = PA*UA
  const computeAvail = arr => {
    const months = arr.map(a => { const total = a.ready + a.standby + a.down, avail = total - a.down, op = a.ready; return { ready: a.ready, idle: a.idle, standby: a.standby, down: a.down, smu: a.ready + a.idle, total, pa: total > 0 ? avail / total * 100 : 0, ua: avail > 0 ? op / avail * 100 : 0, eu: total > 0 ? op / total * 100 : 0 }; });
    const yr = arr.reduce((s, a) => ({ ready: s.ready + a.ready, idle: s.idle + a.idle, standby: s.standby + a.standby, down: s.down + a.down }), { ready: 0, idle: 0, standby: 0, down: 0 });
    const total = yr.ready + yr.standby + yr.down, avail = total - yr.down, op = yr.ready;
    yr.smu = yr.ready + yr.idle; yr.total = total; yr.pa = total > 0 ? avail / total * 100 : 0; yr.ua = avail > 0 ? op / avail * 100 : 0; yr.eu = total > 0 ? op / total * 100 : 0;
    return { months, yr };
  };
  const fleetArr = Array.from({ length: 12 }, (_, m) => { const a = { ready: 0, idle: 0, standby: 0, down: 0 }; for (const uid in byUnitMonth) { const r = byUnitMonth[uid][m]; a.ready += r.ready; a.idle += r.idle; a.standby += r.standby; a.down += r.down; } return a; });
  const availFleet = computeAvail(fleetArr);
  const availMonthly = availFleet.months, availYr = availFleet.yr;
  const availPit = {}; for (const p of pits) availPit[p.id] = computeAvail(availByPit[p.id]);
  const availClass = {}; for (const c in availByClass) availClass[c] = computeAvail(availByClass[c]);
  const availModel = {}; for (const mid in availByModel) availModel[mid] = computeAvail(availByModel[mid]);
  // ---- ancillary / support fleet (fuel & service trucks, light vehicles, manhaul buses, gensets, dewatering pumps, etc.) ----
  // 80/20: only the major production & support units are modelled in detail. This layer adds the rest as a share of the
  // modelled equipment cost — fuel (tilted toward wet months, as pumps dewater), owning (fixed monthly rental) and R&M.
  const grossUp = s => (s > 0 && s < 1) ? s / (1 - s) : 0;     // convert "share of total" into an uplift on the modelled base
  const auxFuelP = grossUp(rates.auxFuelPct ?? 0), auxOwnP = grossUp(rates.auxOwnPct ?? 0), auxRmP = grossUp(rates.auxRmPct ?? 0), auxRainSens = rates.auxRainSens ?? 0.4;
  const eqFuelMo = Array(12).fill(0); for (const sid in bySiteMonth) for (let m = 0; m < 12; m++) eqFuelMo[m] += bySiteMonth[sid][m].fuel;
  const rainMo = Array(12).fill(0); for (const p of pits) { const sh = data.util && data.util[p.id] && data.util[p.id][year]; if (sh && sh.rainHrs) for (let m = 0; m < 12; m++) rainMo[m] += (sh.rainHrs[m] || 0) * (sh.rainFreq ? (sh.rainFreq[m] || 1) : 1); }
  const rainMean = rainMo.reduce((a, b) => a + b, 0) / 12 || 1; const rainIdx = rainMo.map(v => rainMean > 0 ? v / rainMean : 1);
  const auxFuelMo = eqFuelMo.map((f, m) => f * auxFuelP * (1 + auxRainSens * (rainIdx[m] - 1)));   // more pump/genset fuel in wet months
  const auxFuel = auxFuelMo.reduce((a, b) => a + b, 0);
  const auxOwn = totals.owning * auxOwnP;          // fixed monthly rental (cash, no depreciation)
  const auxRm = (totals.pm + totals.repair) * auxRmP;
  totals.aux = { fuel: auxFuel, own: auxOwn, rm: auxRm, total: auxFuel + auxOwn + auxRm };
  totals.auxMonthly = Array.from({ length: 12 }, (_, m) => ({ fuel: auxFuelMo[m], own: auxOwn / 12, rm: auxRm / 12 }));
  totals.fuel += auxFuel; totals.fuelLitres += (rates.fuelPrice > 0 ? auxFuel / rates.fuelPrice : 0); totals.rent += auxOwn; totals.owning = totals.dep + totals.rent; totals.repair += auxRm;
  // non-production / auxiliary equipment uplift is embedded directly into fuel, RM and owning above (rates.nonProdPct).
  // other / indirect costs: a FIXED annual overhead (G&A, site management, camp) that does not move with volume or
  // utilisation. When rates.overheadAnnual is set it is used directly; otherwise it falls back to the legacy % loading.
  const subtotal = totals.fuel + totals.pm + totals.repair + totals.manpower + totals.owning;
  totals.other = (rates.overheadAnnual != null) ? rates.overheadAnnual : otherFixed;
  totals.otherFixed = totals.other;
  totals.grand = subtotal + totals.other + (totals.impair || 0);   // impairment (loss on disposal) is a non-cash charge in the P&L
  // fuel reimbursement (claim): contractor pays all fuel (in cost); owner reimburses eligible fuel up to a benchmark
  // max claim = fuelIndex (L/BCM) × BCM × fuel price, applied per pit per month; consumption above the index is unclaimable.
  const resolveFuelIdx = (pit, site) => { const v = pit.fuelIndex != null ? pit.fuelIndex : (site.fuelIndex != null ? site.fuelIndex : rates.fuelIndex); return (v != null && v > 0) ? v : null; };
  let fuelClaim = 0;
  for (const p of pits) { const site = siteById[p.siteId]; if (!site) continue; const idx = resolveFuelIdx(p, site); const price = priceByPit[p.id] || site.fuelPrice || rates.fuelPrice; for (let m = 0; m < 12; m++) { const c = claimByPit[p.id][m]; if (c.fuel <= 0) continue; const cap = idx != null ? idx * c.bcm * price : Infinity; fuelClaim += Math.min(c.fuel, cap); } }
  totals.fuelClaim = fuelClaim;                       // reimbursement revenue
  totals.fuelReimbursable = totals.fuelOwner;         // fuel eligible for claim (gross)
  totals.fuelUnclaimed = Math.max(totals.fuelOwner - fuelClaim, 0); // over-benchmark fuel the contractor eats
  totals.anyReimbursable = totals.fuelOwner > 0;
  totals.revenue = totals.revenueProd + totals.fuelClaim;
  totals.cost = totals.grand;                         // all-in O&O incl. all fuel
  totals.margin = totals.revenue - totals.cost;
  // effective (revenue-weighted) AR / AP days — payment terms can be set per pit, per site, or globally (pit > site > global)
  { const proj = data.proj || {}; const gAr = proj.arDays != null ? proj.arDays : 90, gAp = proj.apDays != null ? proj.apDays : 60;
    let arNum = 0, apNum = 0, den = 0;
    for (const p of pits) { const site = siteById[p.siteId]; const rr = p.revPerBcm != null ? p.revPerBcm : (site && site.revPerBcm != null ? site.revPerBcm : (rates.revPerBcm || 0)); let pr = 0; const cp = claimByPit[p.id]; if (cp) for (let m = 0; m < 12; m++) pr += (cp[m].bcm || 0) * rr; const arD = p.arDays != null ? p.arDays : (site && site.arDays != null ? site.arDays : gAr); const apD = p.apDays != null ? p.apDays : (site && site.apDays != null ? site.apDays : gAp); arNum += pr * arD; apNum += pr * apD; den += pr; }
    totals.arDaysEff = den > 0 ? arNum / den : gAr; totals.apDaysEff = den > 0 ? apNum / den : gAp; }
  const fleetBySite = {}; for (const s of sites) fleetBySite[s.id] = siteUnitsMonth[s.id].map(set => set.size);
  return { byUnitMonth, bySiteMonth, manpower, totals, fleetBySite, owningBySiteMonth, availMonthly, availYr, availPit, availClass, availModel, missingBurn: [...missingBurn] };
}

// ---- Multi-year projection: rolls each unit's meter forward, replaces it at end-of-life (booking replacement capex), and builds a working-capital cash flow ----
function runMulti(baseData) {
  const proj = baseData.proj || { years: 5, apDays: 60, arDays: 90 };
  const nYears = Math.max(1, Math.min(15, proj.years || 5));
  const apDays = proj.apDays ?? 60, arDays = proj.arDays ?? 90; let g = proj.volGrowth || 0;
  const gGlobal = proj.volGrowth || 0;   // effective growth is a capacity-weighted blend of per-pit/site overrides (pit > site > global), resolved after the year-0 run below
  let arDaysEff0 = arDays, apDaysEff0 = apDays;   // revenue-weighted blended terms (year 1), for display & comparison
  const baseYear = baseData.year;
  const iso = d => d.toISOString().slice(0, 10);
  const mStart = (Y, m) => iso(new Date(Y, m, 1)), mEnd = (Y, m) => iso(new Date(Y, m + 1, 0));
  // working fleet state (carries forward year to year; units retire & are replaced ('R'); growth adds new owned units ('G'))
  let fleet = baseData.units.map(u => {
    const al = baseData.allocations.find(a => a.unitId === u.id);
    return { id: u.id, assetNo: u.assetNo, modelId: u.modelId, type: u.type, pitId: al ? al.pitId : (baseData.pits[0] && baseData.pits[0].id), open: al && al.startSmu != null ? al.startSmu : 0, acq: u.acquisitionDate, capex: u.acquisitionCost || 0, lifeMo: u.lifetimeMonths || 0, lifeSmu: u.lifetimeSmu || 0, designMo: u.lifetimeMonths || 0, designSmu: u.lifetimeSmu || 0, base: u };
  });
  // model classification + per-model base counts / prototypes (for growth additions)
  const prodByModel = {}; for (const b of baseData.burnRates) if (prodByModel[b.modelId] == null) prodByModel[b.modelId] = b.productivity || 0;
  const modelById = {}; for (const m of baseData.models) modelById[m.id] = m;
  const classOfModel = mid => (prodByModel[mid] || 0) > 0 ? 'loader' : (/oht|truck|hauler|dump|prime mover/i.test((modelById[mid] && modelById[mid].category) || '') ? 'truck' : 'support');
  const baseCountByModel = {}, protoByModel = {};
  for (const fs of fleet) if (fs.type === 'own') { baseCountByModel[fs.modelId] = (baseCountByModel[fs.modelId] || 0) + 1; if (!protoByModel[fs.modelId]) protoByModel[fs.modelId] = fs; }
  let baseLoaders = 0, baseTrucks = 0, baseSupport = 0;
  for (const mid in baseCountByModel) { const c = classOfModel(mid); if (c === 'loader') baseLoaders += baseCountByModel[mid]; else if (c === 'truck') baseTrucks += baseCountByModel[mid]; else baseSupport += baseCountByModel[mid]; }
  const mkDD = (Y, list, overrides, obTarget) => {
    const dd = structuredClone(baseData); dd.year = Y;
    if (obTarget != null) dd.productionTarget = obTarget;          // growth path drives production to the target; capacity is provided by added equipment
    for (const pid in (dd.util || {})) { const sh = dd.util[pid]; if (sh && !sh[Y]) { const b = sh[baseYear] || Object.values(sh)[0]; if (b) sh[Y] = b; } }
    dd.units = list.map(fs => ({ ...fs.base, id: fs.id, assetNo: fs.assetNo, modelId: fs.modelId, type: fs.type, acquisitionDate: fs.acq, acquisitionCost: fs.capex, lifetimeMonths: fs.lifeMo, lifetimeSmu: fs.lifeSmu, disposalDate: (overrides[fs.id] && overrides[fs.id].disposal) || null }));
    dd.allocations = list.map(fs => ({ id: 'a_' + fs.id, unitId: fs.id, pitId: fs.pitId, startSmu: fs.open, start: (overrides[fs.id] && overrides[fs.id].start) || mStart(Y, 0), end: (overrides[fs.id] && overrides[fs.id].end) || mEnd(Y, 11) }));
    return dd;
  };
  const years = [], replacements = [], additions = [];
  const addSeq = {};
  let prevNWC = 0, cumFCF = 0, baseBcm = 0, basePTruck = 0, baseAvgTruckReady = 0;
  for (let yi = 0; yi < nYears; yi++) {
    const Y = baseYear + yi;
    const gf = Math.pow(1 + g, yi);
    // --- fleet growth: add owned equipment to meet this year's volume target (excavators + support scale with volume; trucks added only once the surplus is absorbed) ---
    const growthCapexByMonth = Array(12).fill(0); const addsThisYear = {};
    const obTarget = (g > 0 && yi > 0) ? baseBcm * gf : (baseData.productionTarget != null && baseData.productionTarget > 0 ? baseData.productionTarget : null);
    if (g > 0 && yi > 0) {
      const trucksNeeded = (basePTruck > 0 && baseAvgTruckReady > 0) ? obTarget / (basePTruck * baseAvgTruckReady) : baseTrucks * gf;
      const truckRatio = baseTrucks > 0 ? Math.max(1, trucksNeeded / baseTrucks) : 1;
      for (const mid in baseCountByModel) {
        const ratio = classOfModel(mid) === 'truck' ? truckRatio : gf;
        const target = Math.ceil(baseCountByModel[mid] * ratio);
        let addN = target - fleet.filter(f => f.type === 'own' && f.modelId === mid).length;
        while (addN-- > 0) {
          addSeq[mid] = (addSeq[mid] || 0) + 1; const proto = protoByModel[mid];
          const asset = proto.assetNo.replace(/[0-9].*$/, '') + 'G' + addSeq[mid];
          fleet.push({ id: proto.id + 'g' + addSeq[mid], assetNo: asset, modelId: mid, type: 'own', pitId: proto.pitId, open: 0, acq: mStart(Y, 0), capex: proto.capex, lifeMo: proto.designMo, lifeSmu: proto.designSmu, designMo: proto.designMo, designSmu: proto.designSmu, base: proto.base });
          growthCapexByMonth[0] += proto.capex; addsThisYear[mid] = (addsThisYear[mid] || 0) + 1;
        }
      }
      for (const mid in addsThisYear) additions.push({ year: Y, model: mid, code: (modelById[mid] || {}).code || mid, count: addsThisYear[mid], capex: addsThisYear[mid] * (protoByModel[mid].capex || 0) });
    }
    // PASS 1: full-year run with current fleet to find the month each unit's meter reaches target SMU
    const r1 = runModel(mkDD(Y, fleet, {}, obTarget));
    const crossK = {};
    for (const fs of fleet) if (fs.type === 'own' && fs.lifeSmu > 0) { const cells = r1.byUnitMonth[fs.id] || []; for (let m = 0; m < 12; m++) { if (cells[m] && cells[m].cumEnd >= fs.lifeSmu) { crossK[fs.id] = m; break; } } }
    // PASS 2: retire crossing units; only BUY a replacement if the fleet would otherwise fall below what production/haulage needs.
    // While surplus capacity exists, draw it down and skip the capex (the worn unit is still scrapped → salvage + impairment booked in runModel).
    const need = { loader: Math.ceil(((r1.totals.haul && r1.totals.haul.loadersNeeded) || 0) - 1e-6), truck: Math.ceil(((r1.totals.haul && r1.totals.haul.trucksNeeded) || 0) - 1e-6) };
    const ownedCls = { loader: 0, truck: 0, support: 0 };
    for (const fs of fleet) if (fs.type === 'own') ownedCls[classOfModel(fs.modelId)]++;
    const surplus = { loader: Math.max(0, ownedCls.loader - need.loader), truck: Math.max(0, ownedCls.truck - need.truck), support: 0 };  // support has no surplus pool → always replaced
    const overrides = {}, list2 = [], capexByMonth = growthCapexByMonth.slice(), nextFleet = [];
    for (const fs of fleet) {
      const k = crossK[fs.id];
      if (k == null) { list2.push(fs); nextFleet.push(fs); continue; }
      const cl = classOfModel(fs.modelId);
      let replace = true;
      if ((cl === 'truck' || cl === 'loader') && surplus[cl] > 0) { replace = false; surplus[cl] -= 1; }   // absorb the retirement with existing surplus
      overrides[fs.id] = k === 0 ? { start: mStart(Y, 0), end: mStart(Y, 0), disposal: mStart(Y, 0) } : { start: mStart(Y, 0), end: mEnd(Y, k - 1), disposal: mEnd(Y, k - 1) };
      list2.push(fs);
      if (replace) {
        const newFs = { id: fs.id + 'R', assetNo: fs.assetNo + 'R', modelId: fs.modelId, type: 'own', pitId: fs.pitId, open: 0, acq: mStart(Y, k), capex: fs.capex, lifeMo: fs.designMo, lifeSmu: fs.designSmu, designMo: fs.designMo, designSmu: fs.designSmu, base: fs.base };
        overrides[newFs.id] = { start: mStart(Y, k), end: mEnd(Y, 11) };
        list2.push(newFs); nextFleet.push(newFs);
        capexByMonth[k] += fs.capex;
        replacements.push({ year: Y, month: k, oldId: fs.id, oldAsset: fs.assetNo, newAsset: newFs.assetNo, model: fs.modelId, capex: fs.capex, replaced: true });
      } else {
        replacements.push({ year: Y, month: k, oldId: fs.id, oldAsset: fs.assetNo, newAsset: null, model: fs.modelId, capex: 0, replaced: false });   // retired into surplus, no capex
      }
    }
    const r = runModel(mkDD(Y, list2, overrides, obTarget));
    const T = r.totals;
    const yAr = T.arDaysEff != null ? T.arDaysEff : arDays, yAp = T.apDaysEff != null ? T.apDaysEff : apDays;
    if (yi === 0) { arDaysEff0 = yAr; apDaysEff0 = yAp; }
    if (yi === 0) { baseBcm = T.bcm; basePTruck = T.haul.pTruck; baseAvgTruckReady = T.haul.avgTruckReady;
      // effective volume growth = capacity-weighted blend of per-pit growth (pit > site > global)
      const bp = (T.haul && T.haul.byPit) || []; let gn = 0, gd = 0;
      for (const pp of bp) { const pit = baseData.pits.find(x => x.id === pp.id); const site = pit && baseData.sites.find(s => s.id === pit.siteId); const gp = (pit && pit.volGrowth != null) ? pit.volGrowth : ((site && site.volGrowth != null) ? site.volGrowth : gGlobal); gn += pp.E_cap * gp; gd += pp.E_cap; }
      g = gd > 0 ? gn / gd : gGlobal; }
    const growthCapex = growthCapexByMonth.reduce((s, v) => s + v, 0);
    const capexThis = capexByMonth.reduce((s, v) => s + v, 0);
    const replCapex = capexThis - growthCapex;
    // month-by-month P&L + cash flow (annual figures below are the sum of these, so the two views always tie out)
    const months = Array.from({ length: 12 }, (_, m) => {
      let fuel = 0, pm = 0, repair = 0, dep = 0, rent = 0, prodRev = 0, fo = 0, smu = 0, bcm = 0, impair = 0, salvage = 0;
      for (const uid in r.byUnitMonth) { const c = r.byUnitMonth[uid][m]; fuel += c.fuel; pm += c.pm; repair += c.repair; dep += c.dep; rent += c.rent; prodRev += c.rev; fo += c.fuelOwner; smu += c.smu; bcm += c.bcm; impair += c.impair || 0; salvage += c.salvage || 0; }
      return { m, fuel, pm, repair, dep, rent, owning: dep + rent, manpower: (r.manpower.monthly && r.manpower.monthly[m]) || 0, prodRev, fo, smu, bcm, impair, salvage };
    });
    const totFO = months.reduce((s, x) => s + x.fo, 0) || 1, otherM = T.other / 12;
    const aux = T.auxMonthly || Array.from({ length: 12 }, () => ({ fuel: 0, own: 0, rm: 0 }));
    // book the one-off unit disposal in month 0 of the disposal year: impair (non-cash P&L) and salvage proceeds (cash inflow); the totals already carry it, this puts it on the per-month cash-flow series
    if ((T.disposalImpair || T.disposalProceeds) && months[0]) { months[0].impair += T.disposalImpair || 0; months[0].salvage += T.disposalProceeds || 0; }
    for (const x of months) {
      x.fuel += aux[x.m].fuel; x.repair += aux[x.m].rm; x.owning += aux[x.m].own;   // ancillary / support fleet (fuel, R&M, fixed rental)
      x.claim = T.fuelClaim * (x.fo / totFO); x.other = otherM;
      x.revenue = x.prodRev + x.claim; x.cost = x.fuel + x.pm + x.repair + x.owning + x.manpower + x.other + x.impair; x.profit = x.revenue - x.cost;
      x.cashOpex = x.cost - x.dep - x.impair;   // dep and impairment (loss on disposal) are both non-cash
      x.ebitda = x.revenue - x.cashOpex;
      x.ar = x.revenue * 12 * yAr / 365; x.ap = x.cashOpex * 12 * yAp / 365; x.nwc = x.ar - x.ap;
      x.dNWC = x.nwc - prevNWC; prevNWC = x.nwc;
      x.cfo = x.ebitda - x.dNWC;
      x.capex = capexByMonth[x.m];
      x.fcf = x.cfo - x.capex + x.salvage; cumFCF += x.fcf; x.cumFCF = cumFCF;   // salvage proceeds from scrapped units are a cash inflow
    }
    const sum = k => months.reduce((s, x) => s + x[k], 0);
    const dep = T.dep, impair = T.impair || 0, cashOpex = T.cost - dep - impair, ebitda = T.revenue - cashOpex;
    const ownedUnits = fleet.filter(f => f.type === 'own').length;
    const retiredNoRepl = replacements.filter(x => x.year === Y && x.replaced === false).length;
    years.push({ year: Y, totals: T, bcm: T.bcm, smu: T.smu, dep, impair, salvage: T.salvage || 0, cashOpex, ebitda, ar: months[11].ar, ap: months[11].ap, nwc: months[11].nwc, dNWC: sum('dNWC'), cfo: sum('cfo'), capex: capexThis, growthCapex, replCapex, fcf: sum('fcf'), cumFCF, months, haul: T.haul, ownedUnits, retiredNoRepl, adds: Object.keys(addsThisYear).reduce((s, mid) => s + addsThisYear[mid], 0) });
    // roll meters forward for the units that carry into next year
    for (const fs of nextFleet) { const cells = r.byUnitMonth[fs.id] || []; fs.open += cells.reduce((s, c) => s + c.smu, 0); }
    fleet = nextFleet;
  }
  return { years, replacements, additions, nYears, baseYear, apDays: apDaysEff0, arDays: arDaysEff0, apDaysGlobal: apDays, arDaysGlobal: arDays, volGrowth: g, volGrowthGlobal: gGlobal };
}
const LCC_777E = [
{id:"m2k0",modelId:"m2",name:"Valve Mechanism - Check & Adjust",group:"PM",type:"smu",intervalSmu:2000,downtimeHours:8,crewSize:2,partsCost:327,consumables:0,independent:true},
{id:"m2k1",modelId:"m2",name:"TA 2 Machine - Check & Adjust",group:"PM",type:"smu",intervalSmu:2000,downtimeHours:8,crewSize:2,partsCost:409,consumables:0,independent:true},
{id:"m2k2",modelId:"m2",name:"250 SVC Hour Maintenance - Perform",group:"PM",type:"smu",intervalSmu:250,downtimeHours:6,crewSize:2,partsCost:195,consumables:0,independent:false},
{id:"m2k3",modelId:"m2",name:"500 SVC Hour Maintenance - Perform",group:"PM",type:"smu",intervalSmu:500,downtimeHours:6,crewSize:2,partsCost:567,consumables:0,independent:false},
{id:"m2k4",modelId:"m2",name:"1000 SVC Hour Maintenance - Perform",group:"PM",type:"smu",intervalSmu:1000,downtimeHours:18,crewSize:4,partsCost:976,consumables:0,independent:false},
{id:"m2k5",modelId:"m2",name:"2000 SVC Hour Maintenance - Perform",group:"PM",type:"smu",intervalSmu:2000,downtimeHours:18,crewSize:4,partsCost:1671,consumables:0,independent:false},
{id:"m2k6",modelId:"m2",name:"4000 SVC Hour Maintenance - Perform",group:"PM",type:"smu",intervalSmu:4000,downtimeHours:24,crewSize:4,partsCost:1921,consumables:0,independent:false},
{id:"m2k7",modelId:"m2",name:"Engine Oil (SAE 15W40) - Drain and Refill",group:"Fluid",type:"smu",intervalSmu:500,downtimeHours:0.25,crewSize:1,partsCost:338,consumables:0,independent:true},
{id:"m2k8",modelId:"m2",name:"Hoist, T/C, Brake Oil (SAE 30W) - Drain and Refill",group:"Fluid",type:"smu",intervalSmu:4000,downtimeHours:0.25,crewSize:1,partsCost:1106,consumables:0,independent:true},
{id:"m2k9",modelId:"m2",name:"Steering Oil (SAE 30) - Drain and Refill",group:"Fluid",type:"smu",intervalSmu:2000,downtimeHours:0.25,crewSize:1,partsCost:172,consumables:0,independent:true},
{id:"m2k10",modelId:"m2",name:"Front Wheel Oil (SAE 60) - Drain and Refill",group:"Fluid",type:"smu",intervalSmu:500,downtimeHours:0.25,crewSize:1,partsCost:56,consumables:0,independent:true},
{id:"m2k11",modelId:"m2",name:"Transmission Oil (SAE 30) - Drain and Refill",group:"Fluid",type:"smu",intervalSmu:1000,downtimeHours:0.25,crewSize:1,partsCost:351,consumables:0,independent:true},
{id:"m2k12",modelId:"m2",name:"Differential Oil (SAE 60) - Drain and Refill",group:"Fluid",type:"smu",intervalSmu:4000,downtimeHours:0.25,crewSize:1,partsCost:834,consumables:0,independent:true},
{id:"m2k13",modelId:"m2",name:"Final Drive Oil (SAE 60) - Drain and Refill",group:"Fluid",type:"smu",intervalSmu:4000,downtimeHours:0.25,crewSize:1,partsCost:316,consumables:0,independent:true},
{id:"m2k14",modelId:"m2",name:"Grease - Refill",group:"Fluid",type:"smu",intervalSmu:250,downtimeHours:0.25,crewSize:1,partsCost:61,consumables:0,independent:true},
{id:"m2k15",modelId:"m2",name:"Coolant - Drain and Refill",group:"Fluid",type:"smu",intervalSmu:12500,downtimeHours:0.25,crewSize:1,partsCost:1209,consumables:0,independent:true},
{id:"m2k16",modelId:"m2",name:"Suspension Oil (SAE 10) - Drain and Refill",group:"Fluid",type:"smu",intervalSmu:2000,downtimeHours:0.25,crewSize:1,partsCost:118,consumables:0,independent:true},
{id:"m2k17",modelId:"m2",name:"Engine - TU Reman",group:"Major",type:"smu",intervalSmu:25000,downtimeHours:106,crewSize:4,partsCost:129155,consumables:0,independent:true},
{id:"m2k18",modelId:"m2",name:"Aftercooler -New",group:"Major",type:"smu",intervalSmu:25000,downtimeHours:9,crewSize:2,partsCost:4397,consumables:0,independent:true},
{id:"m2k19",modelId:"m2",name:"Radiator - new",group:"Major",type:"smu",intervalSmu:25000,downtimeHours:18,crewSize:2,partsCost:17252,consumables:0,independent:true},
{id:"m2k20",modelId:"m2",name:"Wiring Harness - New",group:"Major",type:"smu",intervalSmu:37500,downtimeHours:24,crewSize:2,partsCost:1675,consumables:0,independent:true},
{id:"m2k21",modelId:"m2",name:"Fan Blade - NEW",group:"Major",type:"smu",intervalSmu:37500,downtimeHours:7,crewSize:2,partsCost:4234,consumables:0,independent:true},
{id:"m2k22",modelId:"m2",name:"Torque Converter - TU Reman",group:"Major",type:"smu",intervalSmu:25000,downtimeHours:18,crewSize:2,partsCost:15617,consumables:0,independent:true},
{id:"m2k23",modelId:"m2",name:"Scavenge Pump - CAT Reman",group:"Major",type:"smu",intervalSmu:25000,downtimeHours:6,crewSize:2,partsCost:3571,consumables:0,independent:true},
{id:"m2k24",modelId:"m2",name:"Drive Shaft - New",group:"Major",type:"smu",intervalSmu:37500,downtimeHours:8,crewSize:2,partsCost:7312,consumables:0,independent:true},
{id:"m2k25",modelId:"m2",name:"Transmission - TU Reman",group:"Major",type:"smu",intervalSmu:20000,downtimeHours:9,crewSize:2,partsCost:38930,consumables:0,independent:true},
{id:"m2k26",modelId:"m2",name:"Differential - TU Reman",group:"Major",type:"smu",intervalSmu:25000,downtimeHours:18,crewSize:2,partsCost:23590,consumables:0,independent:true},
{id:"m2k27",modelId:"m2",name:"Axle Shaft - New - LH",group:"Major",type:"smu",intervalSmu:37500,downtimeHours:1,crewSize:1,partsCost:5840,consumables:0,independent:true},
{id:"m2k28",modelId:"m2",name:"Axle Shaft - New - RH",group:"Major",type:"smu",intervalSmu:37500,downtimeHours:1,crewSize:1,partsCost:5398,consumables:0,independent:true},
{id:"m2k29",modelId:"m2",name:"Final Drive - TU Reman - LH",group:"Major",type:"smu",intervalSmu:25000,downtimeHours:12,crewSize:2,partsCost:34744,consumables:0,independent:true},
{id:"m2k30",modelId:"m2",name:"Final Drive - TU Reman - RH",group:"Major",type:"smu",intervalSmu:25000,downtimeHours:12,crewSize:2,partsCost:34744,consumables:0,independent:true},
{id:"m2k31",modelId:"m2",name:"Lift/Hoist Cylinder - TU Reman - LH",group:"Major",type:"smu",intervalSmu:20000,downtimeHours:10,crewSize:3,partsCost:3312,consumables:0,independent:true},
{id:"m2k32",modelId:"m2",name:"Lift/Hoist Cylinder - TU Reman - RH",group:"Major",type:"smu",intervalSmu:20000,downtimeHours:10,crewSize:3,partsCost:3312,consumables:0,independent:true},
{id:"m2k33",modelId:"m2",name:"Suspension Cylinder - TU Reman - LR",group:"Major",type:"smu",intervalSmu:20000,downtimeHours:8,crewSize:2,partsCost:4557,consumables:0,independent:true},
{id:"m2k34",modelId:"m2",name:"Suspension Cylinder - TU Reman - RR",group:"Major",type:"smu",intervalSmu:20000,downtimeHours:8,crewSize:2,partsCost:4557,consumables:0,independent:true},
{id:"m2k35",modelId:"m2",name:"Suspension Cylinder - TU Reman - LF",group:"Major",type:"smu",intervalSmu:24000,downtimeHours:12,crewSize:3,partsCost:4359,consumables:0,independent:true},
{id:"m2k36",modelId:"m2",name:"Suspension Cylinder - TU Reman - RF",group:"Major",type:"smu",intervalSmu:24000,downtimeHours:12,crewSize:3,partsCost:4359,consumables:0,independent:true},
{id:"m2k37",modelId:"m2",name:"Hydraulic control valve- CAT Reman",group:"Major",type:"smu",intervalSmu:37500,downtimeHours:12,crewSize:2,partsCost:5818,consumables:0,independent:true},
{id:"m2k38",modelId:"m2",name:"Pump Drive - TU Reman",group:"Major",type:"smu",intervalSmu:25000,downtimeHours:12,crewSize:2,partsCost:2941,consumables:0,independent:true},
{id:"m2k39",modelId:"m2",name:"Frame - Recondition",group:"Major",type:"smu",intervalSmu:25000,downtimeHours:72,crewSize:2,partsCost:13805,consumables:0,independent:true},
{id:"m2k40",modelId:"m2",name:"A Frame - Recondition",group:"Major",type:"smu",intervalSmu:20000,downtimeHours:48,crewSize:2,partsCost:4903,consumables:0,independent:true},
{id:"m2k41",modelId:"m2",name:"Axle Housing - Recondition - RE",group:"Major",type:"smu",intervalSmu:12500,downtimeHours:32,crewSize:2,partsCost:1932,consumables:0,independent:true},
{id:"m2k42",modelId:"m2",name:"Cooler Hoses/Lines - New",group:"Major",type:"smu",intervalSmu:12500,downtimeHours:8,crewSize:2,partsCost:3190,consumables:0,independent:true},
{id:"m2k43",modelId:"m2",name:"Drive Train Oil Lines - New",group:"Major",type:"smu",intervalSmu:25000,downtimeHours:4,crewSize:2,partsCost:1699,consumables:0,independent:true},
{id:"m2k44",modelId:"m2",name:"Brake Lines/Hoses New",group:"Major",type:"smu",intervalSmu:25000,downtimeHours:6,crewSize:2,partsCost:731,consumables:0,independent:true},
{id:"m2k45",modelId:"m2",name:"Steering Lines/Hoses - New",group:"Major",type:"smu",intervalSmu:25000,downtimeHours:14,crewSize:2,partsCost:2830,consumables:0,independent:true},
{id:"m2k46",modelId:"m2",name:"Front Wheel - Recondition - LH",group:"Major",type:"smu",intervalSmu:20000,downtimeHours:10,crewSize:2,partsCost:2930,consumables:0,independent:true},
{id:"m2k47",modelId:"m2",name:"Front Wheel - Recondition - RH",group:"Major",type:"smu",intervalSmu:20000,downtimeHours:10,crewSize:2,partsCost:2930,consumables:0,independent:true},
{id:"m2k48",modelId:"m2",name:"Steering Cylinder - TU Reman - LH",group:"Major",type:"smu",intervalSmu:20000,downtimeHours:6,crewSize:2,partsCost:1865,consumables:0,independent:true},
{id:"m2k49",modelId:"m2",name:"Steering Cylinder - TU Reman - RH",group:"Major",type:"smu",intervalSmu:20000,downtimeHours:6,crewSize:2,partsCost:1865,consumables:0,independent:true},
{id:"m2k50",modelId:"m2",name:"Air Conditioner - Recondition",group:"Major",type:"smu",intervalSmu:37500,downtimeHours:24,crewSize:2,partsCost:9054,consumables:0,independent:true},
{id:"m2k51",modelId:"m2",name:"Autolube System Recondition",group:"Major",type:"smu",intervalSmu:12500,downtimeHours:4,crewSize:2,partsCost:1970,consumables:0,independent:true},
{id:"m2k52",modelId:"m2",name:"Hydraulic Hoses/Lines - New",group:"Minor",type:"smu",intervalSmu:25000,downtimeHours:7,crewSize:2,partsCost:1517,consumables:0,independent:true},
{id:"m2k53",modelId:"m2",name:"Unit Injector - CAT Reman - Pos 1",group:"Minor",type:"smu",intervalSmu:25000,downtimeHours:2,crewSize:2,partsCost:1113,consumables:0,independent:true},
{id:"m2k54",modelId:"m2",name:"Unit Injector - CAT Reman - Pos 2",group:"Minor",type:"smu",intervalSmu:25000,downtimeHours:2,crewSize:2,partsCost:1113,consumables:0,independent:true},
{id:"m2k55",modelId:"m2",name:"Unit Injector - CAT Reman - Pos 3",group:"Minor",type:"smu",intervalSmu:25000,downtimeHours:2,crewSize:2,partsCost:1113,consumables:0,independent:true},
{id:"m2k56",modelId:"m2",name:"Unit Injector - CAT Reman - Pos 4",group:"Minor",type:"smu",intervalSmu:25000,downtimeHours:2,crewSize:2,partsCost:1113,consumables:0,independent:true},
{id:"m2k57",modelId:"m2",name:"Unit Injector - CAT Reman - Pos 5",group:"Minor",type:"smu",intervalSmu:25000,downtimeHours:2,crewSize:2,partsCost:1113,consumables:0,independent:true},
{id:"m2k58",modelId:"m2",name:"Unit Injector - CAT Reman - Pos 6",group:"Minor",type:"smu",intervalSmu:25000,downtimeHours:2,crewSize:2,partsCost:1113,consumables:0,independent:true},
{id:"m2k59",modelId:"m2",name:"Unit Injector - CAT Reman - Pos 7",group:"Minor",type:"smu",intervalSmu:25000,downtimeHours:2,crewSize:2,partsCost:1113,consumables:0,independent:true},
{id:"m2k60",modelId:"m2",name:"Unit Injector - CAT Reman - Pos 8",group:"Minor",type:"smu",intervalSmu:25000,downtimeHours:2,crewSize:2,partsCost:1113,consumables:0,independent:true},
{id:"m2k61",modelId:"m2",name:"Unit Injector - CAT Reman - Pos 9",group:"Minor",type:"smu",intervalSmu:25000,downtimeHours:2,crewSize:2,partsCost:1113,consumables:0,independent:true},
{id:"m2k62",modelId:"m2",name:"Unit Injector - CAT Reman - Pos 10",group:"Minor",type:"smu",intervalSmu:25000,downtimeHours:2,crewSize:2,partsCost:1113,consumables:0,independent:true},
{id:"m2k63",modelId:"m2",name:"Unit Injector - CAT Reman - Pos 11",group:"Minor",type:"smu",intervalSmu:25000,downtimeHours:2,crewSize:2,partsCost:1113,consumables:0,independent:true},
{id:"m2k64",modelId:"m2",name:"Unit Injector - CAT Reman - Pos 12",group:"Minor",type:"smu",intervalSmu:25000,downtimeHours:2,crewSize:2,partsCost:1113,consumables:0,independent:true},
{id:"m2k65",modelId:"m2",name:"Fuel Transfer Pump - Cat Reman",group:"Minor",type:"smu",intervalSmu:25000,downtimeHours:4,crewSize:1,partsCost:589,consumables:0,independent:true},
{id:"m2k66",modelId:"m2",name:"Turbocharger - TU Reman-LH",group:"Minor",type:"smu",intervalSmu:25000,downtimeHours:7,crewSize:2,partsCost:2164,consumables:0,independent:true},
{id:"m2k67",modelId:"m2",name:"Turbocharger - TU Reman-RH",group:"Minor",type:"smu",intervalSmu:25000,downtimeHours:7,crewSize:2,partsCost:2164,consumables:0,independent:true},
{id:"m2k68",modelId:"m2",name:"Water Pump - CAT Reman",group:"Minor",type:"smu",intervalSmu:25000,downtimeHours:8,crewSize:2,partsCost:1047,consumables:0,independent:true},
{id:"m2k69",modelId:"m2",name:"Batteries - New",group:"Minor",type:"smu",intervalSmu:12500,downtimeHours:1,crewSize:2,partsCost:1790,consumables:0,independent:true},
{id:"m2k70",modelId:"m2",name:"Alternator - CAT Reman",group:"Minor",type:"smu",intervalSmu:25000,downtimeHours:3,crewSize:2,partsCost:1201,consumables:0,independent:true},
{id:"m2k71",modelId:"m2",name:"Electric Starting Motor - CAT Reman - LH",group:"Minor",type:"smu",intervalSmu:25000,downtimeHours:4,crewSize:2,partsCost:1419,consumables:0,independent:true},
{id:"m2k72",modelId:"m2",name:"Electric Starting Motor - CAT Reman - RH",group:"Minor",type:"smu",intervalSmu:25000,downtimeHours:4,crewSize:2,partsCost:1419,consumables:0,independent:true},
{id:"m2k73",modelId:"m2",name:"Transmission Oil Pump - CAT Reman",group:"Minor",type:"smu",intervalSmu:25000,downtimeHours:6,crewSize:2,partsCost:4332,consumables:0,independent:true},
{id:"m2k74",modelId:"m2",name:"Hydraulic Hoist Pump - CAT Reman",group:"Minor",type:"smu",intervalSmu:18000,downtimeHours:6,crewSize:2,partsCost:2905,consumables:0,independent:true},
{id:"m2k75",modelId:"m2",name:"Steering Pump - CAT Reman",group:"Minor",type:"smu",intervalSmu:18000,downtimeHours:7,crewSize:2,partsCost:4134,consumables:0,independent:true},
{id:"m2k76",modelId:"m2",name:"Steering Metering Pump - New",group:"Minor",type:"smu",intervalSmu:18000,downtimeHours:7,crewSize:2,partsCost:2819,consumables:0,independent:true},
{id:"m2k77",modelId:"m2",name:"Steering Cylinder - Reseal - LH",group:"Minor",type:"smu",intervalSmu:20000,downtimeHours:8,crewSize:2,partsCost:153,consumables:0,independent:true},
{id:"m2k78",modelId:"m2",name:"Steering Cylinder - Reseal - RH",group:"Minor",type:"smu",intervalSmu:20000,downtimeHours:8,crewSize:2,partsCost:153,consumables:0,independent:true},
{id:"m2k79",modelId:"m2",name:"Center Arm Steering - Recondition",group:"Minor",type:"smu",intervalSmu:20000,downtimeHours:24,crewSize:2,partsCost:1035,consumables:0,independent:true},
{id:"m2k80",modelId:"m2",name:"Secondary Steering Motor - New",group:"Minor",type:"smu",intervalSmu:37500,downtimeHours:7,crewSize:2,partsCost:1075,consumables:0,independent:true},
{id:"m2k81",modelId:"m2",name:"Fan Drive - Recondition",group:"Minor",type:"smu",intervalSmu:12500,downtimeHours:12,crewSize:3,partsCost:1615,consumables:0,independent:true},
{id:"m2k82",modelId:"m2",name:"Fan Tensioner - Recondition",group:"Minor",type:"smu",intervalSmu:12500,downtimeHours:4,crewSize:2,partsCost:349,consumables:0,independent:true},
{id:"m2k83",modelId:"m2",name:"Brake Caliper - Recondition - LH",group:"Minor",type:"smu",intervalSmu:20000,downtimeHours:8,crewSize:2,partsCost:2224,consumables:0,independent:true},
{id:"m2k84",modelId:"m2",name:"Brake Caliper - Recondition - RH",group:"Minor",type:"smu",intervalSmu:20000,downtimeHours:8,crewSize:2,partsCost:2224,consumables:0,independent:true},
{id:"m2k85",modelId:"m2",name:"Air Compressor - CAT Reman",group:"Minor",type:"smu",intervalSmu:25000,downtimeHours:6,crewSize:2,partsCost:1190,consumables:0,independent:true},
{id:"m2k86",modelId:"m2",name:"Brake/Slack Adjuster - Recondition - Rear",group:"Major",type:"smu",intervalSmu:8000,downtimeHours:3,crewSize:2,partsCost:2283,consumables:0,independent:true},
{id:"m2k87",modelId:"m2",name:"Suspension Cylinder - Reseal - LF",group:"Minor",type:"smu",intervalSmu:24000,downtimeHours:8,crewSize:3,partsCost:1847,consumables:0,independent:true},
{id:"m2k88",modelId:"m2",name:"Suspension Cylinder - Reseal - RF",group:"Minor",type:"smu",intervalSmu:24000,downtimeHours:8,crewSize:3,partsCost:1847,consumables:0,independent:true},
{id:"m2k89",modelId:"m2",name:"Suspension Cylinder - Reseal - LR",group:"Minor",type:"smu",intervalSmu:20000,downtimeHours:6,crewSize:2,partsCost:1626,consumables:0,independent:true},
{id:"m2k90",modelId:"m2",name:"Suspension Cylinder - Reseal - RR",group:"Minor",type:"smu",intervalSmu:20000,downtimeHours:6,crewSize:2,partsCost:1626,consumables:0,independent:true},
{id:"m2k91",modelId:"m2",name:"Universal Joint - New",group:"Minor",type:"smu",intervalSmu:12500,downtimeHours:4,crewSize:2,partsCost:1937,consumables:0,independent:true},
{id:"m2k92",modelId:"m2",name:"Ball Stud As - New - Pos#1",group:"Minor",type:"smu",intervalSmu:10000,downtimeHours:3,crewSize:2,partsCost:484,consumables:0,independent:true},
{id:"m2k93",modelId:"m2",name:"Ball Stud As - New - Pos#2",group:"Minor",type:"smu",intervalSmu:10000,downtimeHours:3,crewSize:2,partsCost:484,consumables:0,independent:true},
{id:"m2k94",modelId:"m2",name:"Ball Stud As - New - Pos#3",group:"Minor",type:"smu",intervalSmu:10000,downtimeHours:3,crewSize:2,partsCost:484,consumables:0,independent:true},
{id:"m2k95",modelId:"m2",name:"Ball Stud As - New - Pos#4",group:"Minor",type:"smu",intervalSmu:10000,downtimeHours:3,crewSize:2,partsCost:484,consumables:0,independent:true},
{id:"m2k96",modelId:"m2",name:"Ball Stud As - New - Pos#5",group:"Minor",type:"smu",intervalSmu:10000,downtimeHours:3,crewSize:2,partsCost:484,consumables:0,independent:true},
{id:"m2k97",modelId:"m2",name:"Ball Stud As - New - Pos#6",group:"Minor",type:"smu",intervalSmu:10000,downtimeHours:3,crewSize:2,partsCost:484,consumables:0,independent:true},
{id:"m2k98",modelId:"m2",name:"Ball Stud As - New - Pos#7",group:"Minor",type:"smu",intervalSmu:10000,downtimeHours:3,crewSize:2,partsCost:484,consumables:0,independent:true},
{id:"m2k99",modelId:"m2",name:"Ball Stud As - New - Pos#8",group:"Minor",type:"smu",intervalSmu:10000,downtimeHours:3,crewSize:2,partsCost:484,consumables:0,independent:true},
{id:"m2k100",modelId:"m2",name:"Chamber Recondition - RR",group:"Minor",type:"smu",intervalSmu:25000,downtimeHours:3,crewSize:2,partsCost:357,consumables:0,independent:true},
{id:"m2k101",modelId:"m2",name:"Chamber Reconditon - FR",group:"Minor",type:"smu",intervalSmu:25000,downtimeHours:3,crewSize:2,partsCost:285,consumables:0,independent:true},
{id:"m2k102",modelId:"m2",name:"Temperature Regulator - New",group:"Minor",type:"smu",intervalSmu:25000,downtimeHours:6,crewSize:2,partsCost:559,consumables:0,independent:true},
{id:"m2k103",modelId:"m2",name:"Brake Cooler - CAT Reman",group:"Minor",type:"smu",intervalSmu:25000,downtimeHours:5,crewSize:2,partsCost:3834,consumables:0,independent:true},
{id:"m2k104",modelId:"m2",name:"Lift/Hoist Reseal - RH",group:"Minor",type:"smu",intervalSmu:20000,downtimeHours:12,crewSize:2,partsCost:875,consumables:0,independent:true},
{id:"m2k105",modelId:"m2",name:"Lift/Hoist Reseal - LH",group:"Minor",type:"smu",intervalSmu:20000,downtimeHours:12,crewSize:2,partsCost:875,consumables:0,independent:true},
{id:"m2k106",modelId:"m2",name:"Dump Body - Linering",group:"BBB",type:"smu",intervalSmu:24000,downtimeHours:75,crewSize:4,partsCost:12903,consumables:0,independent:true},
{id:"m2k107",modelId:"m2",name:"Tyre - New - 01",group:"Tyre",type:"smu",intervalSmu:13000,downtimeHours:3,crewSize:3,partsCost:17701,consumables:0,independent:true},
{id:"m2k108",modelId:"m2",name:"Tyre - New - 02",group:"Tyre",type:"smu",intervalSmu:13000,downtimeHours:3,crewSize:3,partsCost:17701,consumables:0,independent:true},
{id:"m2k109",modelId:"m2",name:"Tyre - New - 03",group:"Tyre",type:"smu",intervalSmu:13000,downtimeHours:3,crewSize:3,partsCost:17701,consumables:0,independent:true},
{id:"m2k110",modelId:"m2",name:"Tyre - New - 04",group:"Tyre",type:"smu",intervalSmu:13000,downtimeHours:3,crewSize:3,partsCost:17701,consumables:0,independent:true},
{id:"m2k111",modelId:"m2",name:"Tyre - New - 05",group:"Tyre",type:"smu",intervalSmu:13000,downtimeHours:3,crewSize:3,partsCost:17701,consumables:0,independent:true},
{id:"m2k112",modelId:"m2",name:"Tyre - New - 06",group:"Tyre",type:"smu",intervalSmu:13000,downtimeHours:3,crewSize:3,partsCost:17701,consumables:0,independent:true},
{id:"m2k113",modelId:"m2",name:"Rim - New - 01",group:"Tyre",type:"smu",intervalSmu:20000,downtimeHours:1,crewSize:3,partsCost:5702,consumables:0,independent:true},
{id:"m2k114",modelId:"m2",name:"Rim - New - 02",group:"Tyre",type:"smu",intervalSmu:20000,downtimeHours:1,crewSize:3,partsCost:5702,consumables:0,independent:true},
{id:"m2k115",modelId:"m2",name:"Rim - New - 03",group:"Tyre",type:"smu",intervalSmu:20000,downtimeHours:1,crewSize:3,partsCost:5702,consumables:0,independent:true},
{id:"m2k116",modelId:"m2",name:"Rim - New - 04",group:"Tyre",type:"smu",intervalSmu:20000,downtimeHours:1,crewSize:3,partsCost:5706,consumables:0,independent:true},
{id:"m2k117",modelId:"m2",name:"Rim - New - 05",group:"Tyre",type:"smu",intervalSmu:20000,downtimeHours:1,crewSize:3,partsCost:5706,consumables:0,independent:true},
{id:"m2k118",modelId:"m2",name:"Rim - New - 06",group:"Tyre",type:"smu",intervalSmu:20000,downtimeHours:1,crewSize:3,partsCost:5702,consumables:0,independent:true}
];
// CAT 6020B-class 224t hydraulic mining shovel — full life-cycle component strategy (C32 engine, 4 main pumps, swing & final drives, slew ring, undercarriage, GET). Intervals are planning assumptions for a hard-rock coal contractor; edit on the Equipment & PM tab or via Data I/O upload.
const LCC_6020 = [
  // --- nested routine ladder (highest service absorbs the lower) ---
  { id: 'e0', name: '250 SVC Hour Maintenance - Perform', group: 'PM', type: 'smu', intervalSmu: 250, downtimeHours: 8, crewSize: 2, partsCost: 480, consumables: 130, independent: false },
  { id: 'e1', name: '500 SVC Hour Maintenance - Perform', group: 'PM', type: 'smu', intervalSmu: 500, downtimeHours: 10, crewSize: 2, partsCost: 980, consumables: 230, independent: false },
  { id: 'e2', name: '1000 SVC Hour Maintenance - Perform', group: 'PM', type: 'smu', intervalSmu: 1000, downtimeHours: 20, crewSize: 3, partsCost: 2450, consumables: 410, independent: false },
  { id: 'e3', name: '2000 SVC Hour Maintenance - Perform', group: 'PM', type: 'smu', intervalSmu: 2000, downtimeHours: 30, crewSize: 4, partsCost: 5300, consumables: 820, independent: false },
  { id: 'e4', name: '4000 SVC Hour Maintenance - Perform', group: 'PM', type: 'smu', intervalSmu: 4000, downtimeHours: 48, crewSize: 5, partsCost: 9900, consumables: 1450, independent: false },
  // --- fluids & filters (independent) ---
  { id: 'e5', name: 'Engine Oil & Filters (SAE 15W40) - Change', group: 'Fluid', type: 'smu', intervalSmu: 500, downtimeHours: 4, crewSize: 1, partsCost: 540, consumables: 0, independent: true },
  { id: 'e6', name: 'Hydraulic Return / Kidney-Loop Filters - Change', group: 'Fluid', type: 'smu', intervalSmu: 500, downtimeHours: 3, crewSize: 1, partsCost: 690, consumables: 0, independent: true },
  { id: 'e7', name: 'Fuel Filters - Change', group: 'Fluid', type: 'smu', intervalSmu: 500, downtimeHours: 1, crewSize: 1, partsCost: 250, consumables: 0, independent: true },
  { id: 'e8', name: 'Pump Drive Gearbox Oil - Change', group: 'Fluid', type: 'smu', intervalSmu: 2000, downtimeHours: 2, crewSize: 1, partsCost: 860, consumables: 0, independent: true },
  { id: 'e9', name: 'Swing Drive Gearbox Oil - Change', group: 'Fluid', type: 'smu', intervalSmu: 2000, downtimeHours: 2, crewSize: 1, partsCost: 620, consumables: 0, independent: true },
  { id: 'e10', name: 'Final Drive / Travel Oil - Change', group: 'Fluid', type: 'smu', intervalSmu: 2000, downtimeHours: 3, crewSize: 1, partsCost: 740, consumables: 0, independent: true },
  { id: 'e11', name: 'Hydraulic Oil (full charge ~3,000 L) - Change', group: 'Fluid', type: 'smu', intervalSmu: 6000, downtimeHours: 12, crewSize: 2, partsCost: 14500, consumables: 0, independent: true },
  { id: 'e12', name: 'Coolant - Drain & Refill', group: 'Fluid', type: 'smu', intervalSmu: 6000, downtimeHours: 4, crewSize: 1, partsCost: 1850, consumables: 0, independent: true },
  { id: 'e13', name: 'Central Lube Grease - Refill', group: 'Fluid', type: 'smu', intervalSmu: 250, downtimeHours: 0.5, crewSize: 1, partsCost: 185, consumables: 0, independent: true },
  // --- ground engaging tools / bucket wear (independent, frequent) ---
  { id: 'e14', name: 'Bucket Teeth / Tips (hammerless set) - Replace', group: 'GET', type: 'smu', intervalSmu: 1000, downtimeHours: 4, crewSize: 2, partsCost: 6800, consumables: 0, independent: true },
  { id: 'e15', name: 'GET Adapters & Lip Shrouds - Replace', group: 'GET', type: 'smu', intervalSmu: 4000, downtimeHours: 8, crewSize: 3, partsCost: 12500, consumables: 0, independent: true },
  { id: 'e16', name: 'Wing & Heel Shrouds - Replace', group: 'GET', type: 'smu', intervalSmu: 6000, downtimeHours: 6, crewSize: 3, partsCost: 8200, consumables: 0, independent: true },
  { id: 'e17', name: 'Bucket Wear Package / Rebuild', group: 'GET', type: 'smu', intervalSmu: 12000, downtimeHours: 40, crewSize: 4, partsCost: 58000, consumables: 0, independent: true },
  // --- hydraulics major (independent) ---
  { id: 'e18', name: 'High-Pressure Hose Set - Replace', group: 'Hydraulic', type: 'smu', intervalSmu: 8000, downtimeHours: 16, crewSize: 3, partsCost: 22000, consumables: 0, independent: true },
  { id: 'e19', name: 'Boom Cylinders - Reseal (×2)', group: 'Hydraulic', type: 'smu', intervalSmu: 10000, downtimeHours: 24, crewSize: 3, partsCost: 18000, consumables: 0, independent: true },
  { id: 'e20', name: 'Stick & Bucket Cylinders - Reseal', group: 'Hydraulic', type: 'smu', intervalSmu: 10000, downtimeHours: 20, crewSize: 3, partsCost: 14500, consumables: 0, independent: true },
  { id: 'e21', name: 'Main Hydraulic Pumps - CAT Reman (set of 4)', group: 'Major', type: 'smu', intervalSmu: 18000, downtimeHours: 48, crewSize: 4, partsCost: 168000, consumables: 0, independent: true },
  { id: 'e22', name: 'Main Control Valve - CAT Reman', group: 'Major', type: 'smu', intervalSmu: 20000, downtimeHours: 24, crewSize: 3, partsCost: 46000, consumables: 0, independent: true },
  { id: 'e23', name: 'Boom & Stick Cylinders - Replace', group: 'Major', type: 'smu', intervalSmu: 20000, downtimeHours: 40, crewSize: 4, partsCost: 145000, consumables: 0, independent: true },
  // --- powertrain major (independent) ---
  { id: 'e24', name: 'Engine C32 - CAT Reman', group: 'Major', type: 'smu', intervalSmu: 20000, downtimeHours: 96, crewSize: 4, partsCost: 185000, consumables: 0, independent: true },
  { id: 'e25', name: 'Turbocharger - CAT Reman', group: 'Major', type: 'smu', intervalSmu: 12000, downtimeHours: 12, crewSize: 2, partsCost: 18500, consumables: 0, independent: true },
  { id: 'e26', name: 'Radiator / Cooler Package - New', group: 'Major', type: 'smu', intervalSmu: 20000, downtimeHours: 24, crewSize: 3, partsCost: 42000, consumables: 0, independent: true },
  { id: 'e27', name: 'Swing Drives - CAT Reman (×2)', group: 'Major', type: 'smu', intervalSmu: 22000, downtimeHours: 36, crewSize: 4, partsCost: 88000, consumables: 0, independent: true },
  { id: 'e28', name: 'Swing Motors - CAT Reman', group: 'Major', type: 'smu', intervalSmu: 22000, downtimeHours: 18, crewSize: 3, partsCost: 34000, consumables: 0, independent: true },
  { id: 'e29', name: 'Final Drives / Travel Motors - CAT Reman (×2)', group: 'Major', type: 'smu', intervalSmu: 18000, downtimeHours: 36, crewSize: 4, partsCost: 76000, consumables: 0, independent: true },
  // --- undercarriage (independent; shovel is largely stationary so longer life) ---
  { id: 'e30', name: 'Track Chains / Links - Replace (set)', group: 'Undercarriage', type: 'smu', intervalSmu: 18000, downtimeHours: 60, crewSize: 5, partsCost: 145000, consumables: 0, independent: true },
  { id: 'e31', name: 'Track Pads (49 ea) - Replace', group: 'Undercarriage', type: 'smu', intervalSmu: 15000, downtimeHours: 40, crewSize: 4, partsCost: 62000, consumables: 0, independent: true },
  { id: 'e32', name: 'Track / Load Rollers - Replace (set)', group: 'Undercarriage', type: 'smu', intervalSmu: 15000, downtimeHours: 30, crewSize: 4, partsCost: 48000, consumables: 0, independent: true },
  { id: 'e33', name: 'Carry Rollers - Replace (set)', group: 'Undercarriage', type: 'smu', intervalSmu: 15000, downtimeHours: 12, crewSize: 3, partsCost: 18000, consumables: 0, independent: true },
  { id: 'e34', name: 'Idler Wheels - Replace (×2)', group: 'Undercarriage', type: 'smu', intervalSmu: 16000, downtimeHours: 16, crewSize: 3, partsCost: 36000, consumables: 0, independent: true },
  { id: 'e35', name: 'Sprockets / Segments - Replace', group: 'Undercarriage', type: 'smu', intervalSmu: 16000, downtimeHours: 20, crewSize: 3, partsCost: 28000, consumables: 0, independent: true },
  // --- structural & electrical (independent, long cycle) ---
  { id: 'e36', name: 'Boom & Stick Pins & Bushings - Replace', group: 'Structural', type: 'smu', intervalSmu: 12000, downtimeHours: 24, crewSize: 3, partsCost: 32000, consumables: 0, independent: true },
  { id: 'e37', name: 'Boom / Stick Structural Inspection & Weld Repair', group: 'Structural', type: 'smu', intervalSmu: 18000, downtimeHours: 60, crewSize: 4, partsCost: 38000, consumables: 0, independent: true },
  { id: 'e38', name: 'Swing Bearing / Slew Ring - Replace', group: 'Structural', type: 'smu', intervalSmu: 36000, downtimeHours: 120, crewSize: 6, partsCost: 220000, consumables: 0, independent: true },
  { id: 'e39', name: 'Batteries - Replace', group: 'Electrical', type: 'smu', intervalSmu: 6000, downtimeHours: 1, crewSize: 1, partsCost: 2400, consumables: 0, independent: true },
  { id: 'e40', name: 'Alternator / Starter / Harness - Overhaul', group: 'Electrical', type: 'smu', intervalSmu: 24000, downtimeHours: 16, crewSize: 2, partsCost: 14000, consumables: 0, independent: true },
];
// Deterministic PRNG (mulberry32) seeded once, so opening meters are generated a single time and locked as master data (reproducible across reloads)
function _mulberry32(a) { return function () { a |= 0; a = a + 0x6D2B79F5 | 0; let t = Math.imul(a ^ a >>> 15, 1 | a); t = t + Math.imul(t ^ t >>> 7, 61 | t) ^ t; return ((t ^ t >>> 14) >>> 0) / 4294967296; }; }
const _rng = _mulberry32(20260624);
const _gen = (n, prefix, code, cat) => Array.from({ length: n }, (_, i) => {
  const openSmu = Math.round(_rng() * 50000);                       // accumulated meter hours 0-50,000 (locked seed)
  const ageMo = Math.min(132, Math.round(openSmu / 5000 * 12));      // implied age at ~5,000 SMU/yr
  const acq = new Date(2026, 0, 1); acq.setMonth(acq.getMonth() - ageMo);
  const acqStr = acq.toISOString().slice(0, 10);
  return [prefix + String(i + 1).padStart(3, '0'), code, cat, 'ME', 'own', 'Pit 1', '2026-01-01', '2031-12-31', null, null, null, acqStr, null, null, null, openSmu];
});
const MASTER_ROWS = [
  ..._gen(10, 'EX', '6020', 'Excavator 224t'),
  ..._gen(80, 'HT', '777', 'OHT 100t'),
  ..._gen(10, 'DZ9', 'D9', 'Dozer 450-500hp'),
  ..._gen(4, 'GR', '16M', 'Grader'),
  ..._gen(4, 'DZ6', 'D6', 'Dozer 150-220hp')
];
function buildSeed(customRows) {
  const ci = { asset: 0, eqModel: 1, cat: 2, planner: 3, type: 4, loc: 5, aStart: 6, aEnd: 7, disposal: 8, rentRate: 9, minRent: 10, capexDate: 11, capexVal: 12, remLife: 13, usage: 14, openSmu: 15 };
  const locName = { 'KIM-JMB': 'KIM \u2014 Jambi', 'JKT': 'Jakarta Pool', 'DMP-LHT': 'DMP \u2014 Lahat', 'MHU-KKR': 'MHU \u2014 Kukar', 'BMB-TPN': 'BMB \u2014 Tapin', 'BPN': 'Balikpapan' };
  const AUX = /genset|lighting|tower|pump|welding|compres|pontoon|dewater/i, LVRE = /light vehicle|sedan|pickup/i;
  const EXC = /excavator/i, DOZ = /dozer/i, GRD = /grader/i;
  const brandOf = code => { const c = code.toUpperCase(); if (/^(HD|PC|GD|WA|D375|D155|D85)/.test(c)) return 'Komatsu'; if (/^(EX|ZX)/.test(c)) return 'Hitachi'; if (/MILLER/.test(c)) return 'Miller'; if (/SELWOOD/.test(c)) return 'Selwood'; if (/^(7\d\d|3\d\d|9\d\d|D\d|14|16|24|140|6015|6020)/.test(c)) return 'CAT'; return ''; };
  const classOf = cat => {
    const c = (cat || '').toLowerCase();
    if (AUX.test(c) || LVRE.test(c)) return 'Auxiliary';                                  // dewatering/mining pump, genset, lighting tower, welding, compressor, pontoon, LV
    if (/oht|dump truck|prime mover|hauler/.test(c)) return 'Production';                  // haul trucks
    if (/excavator/.test(c)) { const t = +(c.match(/(\d+)\s*t/) || [])[1] || 0; return t >= 90 ? 'Production' : 'Support'; } // big exc = production, small = support
    return 'Support';                                                                      // dozer, grader, support trucks (water/fuel/lube/crane/wash), compactor, tyre handler
  };
  const profOf = cat => LVRE.test(cat) ? 'lv' : (AUX.test(cat) ? 'aux' : null);
  // Auxiliary equipment (gensets, lighting, pumps, light vehicles, etc.) is excluded from the modelled fleet for simplicity
  // and instead approximated as overheads (rates.nonProdPct on fuel+RM+owning, plus rates.otherPct for other/indirect costs).
  const ROWS = ((customRows && customRows.length) ? customRows : MASTER_ROWS).filter(r => classOf(r[ci.cat]) !== 'Auxiliary');
  const sites = [], pits = [], pitOfLoc = {}; let si = 0;
  for (const r of ROWS) { const loc = r[ci.loc] || 'Unassigned'; if (!pitOfLoc[loc]) { si++; sites.push({ id: 's' + si, name: locName[loc] || loc, fuelPrice: 0.90, laborRate: 10, partsMarkup: 0.15, revPerBcm: 2.5, fuelByOwner: true, fuelIndex: 1.5 }); pits.push({ id: 'p' + si, siteId: 's' + si, name: loc, revPerBcm: 2.5, fuelByOwner: true, fuelIndex: 1.5 }); pitOfLoc[loc] = 'p' + si; } }
  const models = [], modelIdOf = {}; let mi = 0;
  for (const r of ROWS) { const code = r[ci.eqModel] || 'UNKNOWN'; if (!modelIdOf[code]) { mi++; models.push({ id: 'm' + mi, code, brand: brandOf(code), model: code, classification: classOf(r[ci.cat]), category: r[ci.cat] || '\u2014' }); modelIdOf[code] = 'm' + mi; } }
  const burnOf = cat => { const c = (cat || '').toLowerCase(); const sz = +(c.match(/(\d+)\s*t/) || [])[1] || 0;
    // [prodBurn L/hr, supportBurn L/hr, productivity BCM/hr]. Benchmarks (Indonesian mine studies / Cat handbook):
    //   excavator fuel: Liebherr R9100 100t = 85.7 L/hr; R9300 250t = 149 L/hr.
    //   excavator productivity (sustained ~70-75% of instantaneous study peaks: R9100 100t peak 771, R9300 250t peak 1371 BCM/hr).
    //   counted at the loading tool only (big excavators); haul trucks = 0 to avoid double-counting bank volume.
    if (EXC.test(c)) {
      const p = sz >= 240 ? 155 : sz >= 200 ? 145 : sz >= 180 ? 130 : sz >= 140 ? 110 : sz >= 110 ? 95 : sz >= 95 ? 88 : sz >= 90 ? 82 : sz >= 45 ? 55 : sz >= 30 ? 40 : 28;
      const bcm = sz >= 240 ? 950 : sz >= 200 ? 870 : sz >= 180 ? 800 : sz >= 140 ? 680 : sz >= 110 ? 580 : sz >= 95 ? 500 : sz >= 90 ? 460 : 0;
      return [p, Math.round(p * 0.3), bcm];
    }
    // haul trucks: Cat 777 (100t/91t payload) field 45-93 L/hr -> ~85 heavy-production; Cat 773/775 (60t) ~35-50 L/hr.
    if (/oht|dump truck|prime mover|hauler/.test(c)) { const p = sz >= 100 ? 85 : sz >= 60 ? 55 : sz >= 30 ? 32 : 24; return [p, Math.round(p * 0.32), 0]; }
    // dozers by flywheel hp: D11 ~850hp, D10 ~600hp, D9 ~500hp, D8 ~310hp, D6 ~215hp.
    if (DOZ.test(c)) { const hp = +(c.match(/(\d+)-(\d+)hp/) || [])[2] || 0; const p = hp >= 850 ? 185 : hp >= 550 ? 145 : hp >= 450 ? 115 : hp >= 350 ? 90 : hp >= 250 ? 55 : hp >= 180 ? 38 : 30; return [p, Math.round(p * 0.3), 0]; }
    if (GRD.test(c)) return [50, 16, 0];
    if (/genset/.test(c)) return [60, 60, 0];
    if (/lighting|tower/.test(c)) return [3, 3, 0];
    if (/pump|dewater/.test(c)) return [25, 25, 0];
    if (/compres/.test(c)) return [30, 30, 0];
    if (/welding/.test(c)) return [8, 8, 0];
    if (/water truck|fuel truck|lubrication|crane|service|washing/.test(c)) return [25, 12, 0];
    if (/compactor/.test(c)) return [45, 15, 0];
    return [40, 12, 0];
  };
  // Acquisition cost (USD, new-equivalent, Indonesia) used where the master file has no capex. Benchmarks:
  //   Cat 777 new ~$1.4-1.6M (used avg $328k); Komatsu PC2000 200t ~$2.1-3M new; Hitachi EX1900 190t ~$2.5-3M; Cat 6015B 143t ~$2M.
  const capexOf = cat => { const c = (cat || '').toLowerCase(); const sz = +(c.match(/(\d+)\s*t/) || [])[1] || 0;
    if (EXC.test(c)) return sz >= 240 ? 3.4e6 : sz >= 200 ? 3.0e6 : sz >= 180 ? 2.8e6 : sz >= 140 ? 2.2e6 : sz >= 110 ? 1.6e6 : sz >= 95 ? 1.3e6 : sz >= 45 ? 0.7e6 : sz >= 30 ? 0.45e6 : 0.3e6;
    if (/oht|dump truck|hauler/.test(c)) return sz >= 100 ? 1.5e6 : sz >= 60 ? 1.0e6 : sz >= 30 ? 0.5e6 : 0.35e6;
    if (/prime mover/.test(c)) return 0.18e6;
    if (DOZ.test(c)) { const hp = +(c.match(/(\d+)-(\d+)hp/) || [])[2] || 0; return hp >= 850 ? 2.5e6 : hp >= 550 ? 1.8e6 : hp >= 450 ? 1.2e6 : hp >= 350 ? 0.9e6 : hp >= 250 ? 0.65e6 : 0.5e6; }
    if (GRD.test(c)) return 0.9e6;
    if (/wheel loader|loader/.test(c)) return 0.9e6;
    if (/drill/.test(c)) return 1.2e6;
    if (/genset/.test(c)) return 0.15e6;
    if (/lighting|tower/.test(c)) return 0.03e6;
    if (/pump|dewater/.test(c)) return 0.08e6;
    if (/compres/.test(c)) return 0.05e6;
    if (/welding/.test(c)) return 0.02e6;
    if (/water truck|fuel truck|lubrication|service|washing/.test(c)) return 0.2e6;
    if (/crane/.test(c)) return 0.5e6;
    if (/compactor/.test(c)) return 0.4e6;
    if (/light vehicle|sedan|pickup/.test(c)) return 0.035e6;
    return 0.3e6;
  };
  // Economic life [SMU hrs, calendar months]. Mining convention: major production assets ~60k hrs / ~10 yr; light vehicles ~5 yr.
  const lifeOf = cat => { const c = (cat || '').toLowerCase();
    if (/light vehicle|sedan|pickup/.test(c)) return [12000, 60];
    if (/genset|lighting|tower|pump|dewater|compres|welding/.test(c)) return [40000, 96];
    if (EXC.test(c) || /oht|dump truck|prime mover|hauler/.test(c)) return [60000, 120];
    return [50000, 120];
  };
  // all-in R&M (repair & maintenance: parts + labour + tyres) per SMU hour, by class/size. Mining benchmarks:
  //   Cat 777 (100t) ~$45-60/hr; large hydraulic exc (200-240t) ~$110-150/hr; D9 ~$70/hr; grader ~$38/hr; D6 ~$30/hr.
  const rmOf = cat => { const c = (cat || '').toLowerCase(); const sz = +(c.match(/(\d+)\s*t/) || [])[1] || 0; const hp = +(c.match(/(\d+)-(\d+)hp/) || [])[2] || 0;
    if (EXC.test(c)) return sz >= 240 ? 150 : sz >= 200 ? 120 : sz >= 180 ? 105 : sz >= 140 ? 80 : sz >= 110 ? 60 : sz >= 95 ? 48 : sz >= 45 ? 28 : 18;
    if (/oht|dump truck|hauler/.test(c)) return sz >= 100 ? 50 : sz >= 60 ? 32 : sz >= 30 ? 18 : 12;
    if (/prime mover/.test(c)) return 12;
    if (DOZ.test(c)) return hp >= 850 ? 95 : hp >= 550 ? 80 : hp >= 450 ? 70 : hp >= 350 ? 52 : hp >= 250 ? 38 : 30;
    if (GRD.test(c)) return 38;
    if (/wheel loader|loader/.test(c)) return 40;
    return 25;
  };
  const burnRates = models.map((m, i) => { const b = burnOf(m.category); return { id: 'b' + i, modelId: m.id, siteId: '*', pitId: '*', prod: b[0], support: b[1], productivity: b[2], rmPerHr: rmOf(m.category) }; });
  const units = [], allocations = []; let ua = 0;
  for (const r of ROWS) {
    const id = 'u' + (++ua), type = r[ci.type], cat = r[ci.cat];
    const openSmu = r[ci.openSmu] || 0, remLife = r[ci.remLife] || 0, rate = r[ci.rentRate];
    const life = lifeOf(cat);
    const econ = type === 'rental'
      ? (rate && rate >= 1000
        ? { acquisitionCost: null, lifetimeSmu: null, lifetimeMonths: null, rentalBasis: 'monthly', rentalRatePerHour: null, minRentalHours: null, monthlyRentalCost: rate }
        : { acquisitionCost: null, lifetimeSmu: null, lifetimeMonths: null, rentalBasis: 'hourly', rentalRatePerHour: rate || null, minRentalHours: r[ci.minRent] || null, monthlyRentalCost: null })
      : { acquisitionCost: r[ci.capexVal] || capexOf(cat), lifetimeSmu: remLife > 0 ? (openSmu + remLife) : life[0], lifetimeMonths: life[1], rentalBasis: null, rentalRatePerHour: null, minRentalHours: null, monthlyRentalCost: null };
    units.push({ id, modelId: modelIdOf[r[ci.eqModel] || 'UNKNOWN'], profileId: profOf(cat), assetNo: r[ci.asset], type, acquisitionDate: r[ci.capexDate] || r[ci.aStart] || '2024-01-01', disposalDate: r[ci.disposal] || null, ...econ });
    allocations.push({ id: 'a' + id, unitId: id, pitId: pitOfLoc[r[ci.loc] || 'Unassigned'], startSmu: openSmu, start: r[ci.aStart] || '2026-01-01', end: r[ci.aEnd] || '2026-12-31' });
  }
  const tmpl = [
    { name: 'PM1', intervalSmu: 250, downtime: 8, crew: 1, parts: 375, cons: 95 }, { name: 'PM2', intervalSmu: 500, downtime: 12, crew: 2, parts: 875, cons: 190 },
    { name: 'PM3', intervalSmu: 1000, downtime: 24, crew: 3, parts: 2200, cons: 375 }, { name: 'PM4', intervalSmu: 2000, downtime: 48, crew: 4, parts: 5600, cons: 750 },
  ];
  const lccModelId = (models.find(m => /^777/.test(m.code)) || {}).id;
  const excModelId = (models.find(m => /^6020/.test(m.code)) || {}).id;
  const tasks = [];
  for (const m of models) {
    if (m.id === lccModelId) { for (const t of LCC_777E) tasks.push({ ...t, id: m.id + '_' + t.id, modelId: m.id }); continue; }
    if (m.id === excModelId) { for (const t of LCC_6020) tasks.push({ ...t, id: m.id + '_' + t.id, modelId: m.id }); continue; }
    tmpl.forEach((p, i) => tasks.push({ id: m.id + 't' + i, modelId: m.id, name: p.name, group: 'PM', type: 'smu', intervalSmu: p.intervalSmu, downtimeHours: p.downtime, crewSize: p.crew, partsCost: p.parts, consumables: p.cons, independent: false }));
  }
  const wetMonth = m => (m <= 3 || m >= 10);
  const genUtilSheet = (wet, mtcSched, mtcUnsched) => {
    const arr = fn => Array.from({ length: 12 }, (_, m) => fn(m));
    return {
      shiftsPerDay: 2, shiftHours: 11, schedMaintPct: mtcSched, unschedMaintPct: mtcUnsched,
      delays: { meal: { times: 2, min: 30, per: 'shift' }, fridayPray: { times: 1, min: 30, per: 'week' }, dailyPray: { times: 2, min: 5, per: 'shift' }, refueling: { times: 1, min: 15, per: 'shift' }, safety: { times: 1, min: 30, per: 'week' }, blasting: { times: 1, min: 6, per: 'shift' }, shiftChange: { times: 2, min: 8, per: 'shift' }, prepareFront: { times: 1, min: 12, per: 'shift' }, prepareDisposal: { times: 1, min: 12, per: 'shift' }, gangguan: { times: 1, min: 5, per: 'shift' } },
      idleDelays: { changeLocation: { times: 2, min: 7, per: 'shift' }, travelDown: { times: 2, min: 15, per: 'shift' }, travelSafeZone: { times: 1, min: 7, per: 'shift' } },
      fastingMinPerShift: 30,
      rainFreq: arr(m => Math.round((wetMonth(m) ? 40 : 18) * wet)), rainHrs: arr(m => +(wetMonth(m) ? 3.0 : 2.0).toFixed(2)),
      slipperyPct: arr(m => wetMonth(m) ? 0.30 : 0.15), fogMin: arr(m => wetMonth(m) ? 4 : 1),
      holidayDays: arr(m => (m === 11 || m === 0) ? 1.5 : (m === 5 ? 1 : 0.5)), fastingDays: arr(m => m === 2 ? 21 : (m === 3 ? 9 : 0)), stopClientDays: arr(() => 0),
    };
  };
  const util = {};
  for (const p of pits) { util[p.id] = {}; for (let y = 0; y < 6; y++) util[p.id][2026 + y] = genUtilSheet(1.0, 0.077, 0.033); }
  const prof = base => Array.from({ length: 12 }, () => ({ ...base }));
  const profiles = [
    { id: 'aux', name: 'Auxiliary Continuous', monthly: prof({ ready: 640, idle: 10, standby: 30, down: 40 }) },
    { id: 'lv', name: 'Light Vehicle', monthly: prof({ ready: 180, idle: 200, standby: 280, down: 60 }) },
  ];
  const manpower = {
    mode: 'plan', pyramidScope: 'project',
    tier1: {
      operatorPerUnit: { 'Truck': 2.7, 'Excavator': 3.0, 'Dozer': 2.7, 'Grader': 2.7, 'Auxiliary': 0, 'Light Vehicle': 0, '_default': 2.7 },
      techPerUnit: { 'Truck': 0.5, 'Excavator': 1.0, 'Dozer': 1.0, 'Grader': 0.5, 'Auxiliary': 0.15, 'Light Vehicle': 0.05, '_default': 0.5 },
    },
    tier2: { foremanBase: 'operators', foremanSpan: 8, sectionHeadSpan: 4, deptHeadSpan: 3, divisionHeadSpan: 2, projectManager: 1 },
    costs: { operator: 700, technician: 880, foreman: 1400, sectionHead: 2200, deptHead: 3450, divisionHead: 5000, projectManager: 8150 },
    mins: { operator: 0, technician: 1, foreman: 1, sectionHead: 0, deptHead: 0, divisionHead: 0 },
  };
  const rates = { fuelPrice: 0.90, laborRate: 10, partsMarkup: 0.15, repairUplift: 0.40, revPerBcm: 2.5, fuelByOwner: true, salvagePct: 0.05, fuelIndex: null, nonProdPct: 0, otherPct: 0.20, idlePct: 0.02, rmFixedPct: 0.35, rmAgeEscalation: 0.8, auxFuelPct: 0.22, auxOwnPct: 0.20, auxRmPct: 0.20, auxRainSens: 0.4, paFromSchedule: true, overheadAnnual: 19200000 };
  // --- stagger opening SMU so major-component overhauls fall around mid-year, not clustered at year-end ---
  // Only ADVANCES the meter (never reduces it): keeps total annual major cost ~unchanged but moves the late
  // (Nov/Dec) crossings — the ones a utilisation dip would otherwise push into next year — into Apr–Aug, so the
  // cost is recognised in-year and can't be dodged by simply running less. (Smooths timing, not the cost itself.)
  {
    const ANNUAL_SMU = 4750;                                  // base operating hours/yr (~uniform across pits in the base plan)
    const lab = rates.laborRate, mk = rates.partsMarkup;
    const cOf = t => (t.crewSize || 0) * (t.downtimeHours || 0) * lab + (t.partsCost || 0) * (1 + mk) + (t.consumables || 0);
    const allocBy = {}; for (const a of allocations) allocBy[a.unitId] = a;
    let staggered = 0;
    for (const u of units) {
      if (u.type !== 'own') continue;
      const al = allocBy[u.id]; if (!al) continue;
      const majors = tasks.filter(t => t.modelId === u.modelId && t.group === 'Major' && t.type === 'smu' && t.intervalSmu > 0);
      if (!majors.length) continue;
      const open = al.startSmu || 0;
      // find the most EXPENSIVE major-component event that lands late this year (after ~Sep) — the carry-over-risk cost
      let worst = null;
      for (const t of majors) { const iv = t.intervalSmu; let k = Math.floor(open / iv) + 1; while (k * iv <= open + ANNUAL_SMU + 1e-6) { const frac = (k * iv - open) / ANNUAL_SMU; if (frac > 0.82) { const c = cOf(t); if (!worst || c > worst.cost) worst = { frac, cost: c }; } k++; } }
      if (!worst) continue;                                   // nothing costly lands in Nov/Dec — leave it alone (preserves base-case timing)
      const target = 0.18 + 0.60 * (((staggered * 0.6180339887) % 1));  // low-discrepancy spread across ~Mar–Oct (fills gaps, avoids new spikes)
      al.startSmu = open + (worst.frac - target) * ANNUAL_SMU; // advance the meter so that overhaul lands mid-year
      staggered++;
    }
  }
  return { year: 2026, rates, models, tasks, units, sites, pits, allocations, profiles, burnRates, util, manpower, productionTarget: null, quotaPct: null, proj: { years: 5, apDays: 60, arDays: 90, volGrowth: 0 }, haul: { distanceKm: [2.4, 2.4, 2.5, 2.5, 2.5, 2.6, 2.6, 2.6, 2.5, 2.5, 2.4, 2.4], truckPayloadBcm: 44, spotLoadMin: 0.6, spotDumpMin: 0.5, dumpMin: 0.7, queueMin: 1.0, speedLoadedKmh: 18, speedEmptyKmh: 25 } };
}

/* ============================================================
   UI HELPERS
============================================================ */
const MONTHS = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
const CAT_COLORS = { fuel: '#f5b21a', pm: '#7fb069', repair: '#d9694f', manpower: '#5b8fb0', owning: '#9080a8', other: '#b0926a' };
const CAT_LABELS = { fuel: 'Fuel', pm: 'PM (scheduled)', repair: 'Repair (unsched.)', manpower: 'Manpower', owning: 'Owning (dep/rental)', other: 'Other costs' };
const ROLE_ORDER = ['operator', 'technician', 'foreman', 'sectionHead', 'deptHead', 'divisionHead', 'projectManager'];
const ROLE_LABELS = { operator: 'Operator', technician: 'Technician', foreman: 'Foreman', sectionHead: 'Section Head', deptHead: 'Dept Head', divisionHead: 'Division Head', projectManager: 'Project Manager' };
const CLASS_ORDER = ['Production', 'Support', 'Auxiliary'];
const CLASS_COLORS = { Production: '#f5b21a', Support: '#5b8fb0', Auxiliary: '#7fb069' };
const CLASS_OPTS = CLASS_ORDER.map(c => ({ v: c, l: c }));
const CATEGORIES = ['Haul Truck', 'Excavator', 'Wheel Loader', 'Dozer', 'Grader', 'Drill Rig', 'Water Truck', 'Fuel/Lube Truck', 'Dewatering Pump', 'Genset', 'Light Vehicle', 'Crane', 'Compactor', 'Lighting Tower', 'Other'];
const CAT_OPTS = CATEGORIES.map(c => ({ v: c, l: c }));
const TYPE_OPTS = [{ v: 'own', l: 'Own' }, { v: 'rental', l: 'Rental' }];
const RENT_OPTS = [{ v: 'hourly', l: 'Hourly' }, { v: 'monthly', l: 'Monthly fixed' }];
const MGROUP_OPTS = ['PM', 'Fluid', 'Major', 'Minor', 'BBB', 'Tyre', 'Other'].map(g => ({ v: g, l: g }));
const SB_DELAYS = [['meal', 'Meal rest'], ['fridayPray', 'Friday pray'], ['dailyPray', 'Daily pray'], ['refueling', 'Refueling'], ['safety', 'Safety meeting'], ['blasting', 'Blasting'], ['shiftChange', 'Shift change'], ['prepareFront', 'Prepare front'], ['prepareDisposal', 'Prepare disposal'], ['gangguan', 'Gangguan / disturbance']];
const IDLE_DELAYS = [['changeLocation', 'Change location'], ['travelDown', 'Travel down'], ['travelSafeZone', 'Travel to safe zone']];
const WX_ROWS = [['rainFreq', 'Rain frequency (events)'], ['rainHrs', 'Rain hrs / event'], ['slipperyPct', 'Slippery (× rain)'], ['fogMin', 'Fog (min/shift)'], ['holidayDays', 'Holiday (days)'], ['fastingDays', 'Fasting (days)'], ['stopClientDays', 'Stop from client (days)']];

const usdM = n => '$' + (n / 1e6).toFixed(2) + 'M';
const usdK = n => '$' + (n / 1e3).toFixed(1) + 'k';
const usd = n => '$' + Math.round(n).toLocaleString('en-US');
const usd2 = n => '$' + n.toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
const num = n => Math.round(n).toLocaleString('en-US');
const mname = m => (m ? `${m.brand} ${m.model}` : '');

function Num({ value, onChange, w = 90, step = 'any' }) {
  return <input className="cell" type="number" step={step} value={value ?? ''} style={{ width: w }} onChange={e => onChange(e.target.value === '' ? null : parseFloat(e.target.value))} />;
}
// In-artifact assistant: answers clarifying questions about the executive-summary comparison, grounded in the figures passed as context (powered by Claude via the Anthropic API).
function InsightChat({ context }) {
  const [msgs, setMsgs] = useState([]);
  const [input, setInput] = useState('');
  const [busy, setBusy] = useState(false);
  const [err, setErr] = useState('');
  const scrollRef = useRef(null);
  useEffect(() => { if (scrollRef.current) scrollRef.current.scrollTop = scrollRef.current.scrollHeight; }, [msgs, busy]);
  const SUGGEST = ['Why did the margin move?', 'What\u2019s the biggest risk here?', 'Explain the cash-flow drivers simply', 'Should we sell the surplus units?'];
  const send = async (q) => {
    const question = (q != null ? q : input).trim(); if (!question || busy) return;
    setInput(''); setErr('');
    const next = [...msgs, { role: 'user', text: question }];
    setMsgs(next); setBusy(true);
    try {
      const sys = 'You are a concise mining-fleet cost analyst embedded in a scenario-comparison tool. Answer the user\u2019s question ONLY from the comparison context below; all figures are USD. Be specific and quantitative — cite the actual numbers — and keep it short (2\u20135 sentences or a tight list). If something is not in the context, say so rather than inventing figures. This is analysis, not financial advice.\n\n=== COMPARISON CONTEXT ===\n' + context;
      const res = await fetch('https://api.anthropic.com/v1/messages', { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ model: 'claude-sonnet-4-6', max_tokens: 1000, system: sys, messages: next.map(m => ({ role: m.role, content: m.text })) }) });
      if (!res.ok) throw new Error('HTTP ' + res.status);
      const data = await res.json();
      const text = (data.content || []).filter(i => i.type === 'text').map(i => i.text).join('\n').trim() || '(no response)';
      setMsgs(m => [...m, { role: 'assistant', text }]);
    } catch (e) { setErr('Could not reach the model (' + (e.message || e) + '). The chat runs only inside the Claude app.'); }
    setBusy(false);
  };
  return <div style={{ marginTop: 12, borderTop: '1px solid #332c22', paddingTop: 10 }}>
    <div className="subh" style={{ color: '#7fb0c0', marginTop: 0 }}>Ask about these insights</div>
    <div ref={scrollRef} style={{ maxHeight: 280, overflowY: 'auto', display: 'flex', flexDirection: 'column', gap: 8, marginBottom: 8 }}>
      {msgs.length === 0 && <div className="note" style={{ margin: 0 }}>Ask anything about this comparison — why margin or cash flow moved, the biggest risk, what to do about surplus units. Answers are grounded in the figures above.</div>}
      {msgs.map((m, i) => <div key={i} style={{ alignSelf: m.role === 'user' ? 'flex-end' : 'flex-start', maxWidth: '88%', background: m.role === 'user' ? '#2a2520' : '#15110d', border: '1px solid #332c22', borderRadius: 8, padding: '7px 10px', whiteSpace: 'pre-wrap', lineHeight: 1.45 }}>{m.text}</div>)}
      {busy && <div style={{ alignSelf: 'flex-start', color: '#968b78', fontStyle: 'italic', padding: '4px 6px' }}>Thinking…</div>}
    </div>
    {msgs.length === 0 && <div style={{ display: 'flex', flexWrap: 'wrap', gap: 6, marginBottom: 8 }}>{SUGGEST.map((s, i) => <button key={i} className="sbtn" onClick={() => send(s)}>{s}</button>)}</div>}
    {err && <div className="note" style={{ color: '#e0584a', marginTop: 0, marginBottom: 6 }}>{err}</div>}
    <div style={{ display: 'flex', gap: 8, alignItems: 'stretch' }}>
      <textarea rows={3} placeholder="Ask a question about this comparison…" value={input} onChange={e => setInput(e.target.value)} onKeyDown={e => { if (e.key === 'Enter' && !e.shiftKey) { e.preventDefault(); send(); } }} disabled={busy} style={{ flex: 1, minHeight: 64, resize: 'vertical', background: '#15110d', color: '#e8e2d4', border: '1px solid #4a4030', borderRadius: 6, padding: '8px 10px', fontFamily: 'inherit', fontSize: 13, lineHeight: 1.4 }} />
      <div style={{ display: 'flex', flexDirection: 'column', gap: 6 }}>
        <button className="sbtn" onClick={() => send()} disabled={busy || !input.trim()} style={{ flex: 1 }}>Send</button>
        {msgs.length > 0 && <button className="sbtn" onClick={() => { setMsgs([]); setErr(''); }}>Clear</button>}
      </div>
    </div>
    <div className="note" style={{ marginTop: 6 }}>Enter to send, Shift+Enter for a new line. Powered by Claude inside this artifact; it sees only this comparison’s figures. Analysis only — not financial advice.</div>
  </div>;
}
function Txt({ value, onChange, w = 120 }) {
  return <input className="cell" type="text" value={value ?? ''} style={{ width: w }} onChange={e => onChange(e.target.value)} />;
}
function Sel({ value, onChange, options }) {
  return <select className="cell" value={value} onChange={e => onChange(e.target.value)}>{options.map(o => <option key={o.v} value={o.v}>{o.l}</option>)}</select>;
}

/* ============================================================
   MAIN
============================================================ */
function useSort(init) { const [s, set] = useState(init || { col: null, dir: 1 }); const on = col => set(p => (p.col === col ? { col, dir: -p.dir } : { col, dir: 1 })); return [s, on]; }
const sortCmp = (a, b, dir) => { const na = a == null || a === '', nb = b == null || b === ''; if (na && nb) return 0; if (na) return 1; if (nb) return -1; if (typeof a === 'number' && typeof b === 'number') return (a - b) * dir; return String(a).localeCompare(String(b), undefined, { numeric: true }) * dir; };
const sortRows = (rows, s, acc) => { if (!s.col || !acc[s.col]) return rows; const f = acc[s.col]; return [...rows].sort((a, b) => sortCmp(f(a), f(b), s.dir)); };
const sortIdx = (items, s, acc) => { const idx = items.map((_, i) => i); if (!s.col || !acc[s.col]) return idx; const f = acc[s.col]; return idx.sort((a, b) => sortCmp(f(items[a], a), f(items[b], b), s.dir)); };
function Th({ id, sort, onSort, cls, children }) { const on = sort.col === id; return <th className={(cls || '') + ' sort' + (on ? ' on' : '')} onClick={() => onSort(id)}>{children}<span className="sar">{on ? (sort.dir > 0 ? '\u25B2' : '\u25BC') : '\u21C5'}</span></th>; }
function usePager(size = 50) { const [page, setPage] = useState(0); const [pageSize, setPageSize] = useState(size); return [page, setPage, pageSize, setPageSize]; }
const pageSlice = (arr, page, size) => { const pages = Math.max(1, Math.ceil(arr.length / size)); const p = Math.min(page, pages - 1); return arr.slice(p * size, p * size + size); };
function Pager({ total, page, size, setPage, setSize }) {
  const pages = Math.max(1, Math.ceil(total / size)); const p = Math.min(page, pages - 1);
  return <div className="pager">
    <span className="pinfo">{total.toLocaleString()} rows</span>
    <div className="pgrp">
      <button className="pbtn" disabled={p <= 0} onClick={() => setPage(0)} title="First">\u00ab</button>
      <button className="pbtn" disabled={p <= 0} onClick={() => setPage(p - 1)} title="Previous">\u2039</button>
      <span className="ppage">{total ? p + 1 : 0} / {pages}</span>
      <button className="pbtn" disabled={p >= pages - 1} onClick={() => setPage(p + 1)} title="Next">\u203a</button>
      <button className="pbtn" disabled={p >= pages - 1} onClick={() => setPage(pages - 1)} title="Last">\u00bb</button>
    </div>
    <Sel value={String(size)} onChange={v => { setSize(+v); setPage(0); }} options={[25, 50, 100, 200].map(n => ({ v: String(n), l: n + ' / page' }))} />
  </div>;
}

// one-click sensitivity scenarios — each transforms a clone of the BASE CASE's data (not the currently selected scenario), so presets never stack on one another
const PRESETS = [
  { id: 'diesel30', name: 'Diesel +30%', apply: d => { d.rates.fuelPrice = +(d.rates.fuelPrice * 1.3).toFixed(3); for (const s of d.sites) if (s.fuelPrice != null) s.fuelPrice = +(s.fuelPrice * 1.3).toFixed(3); } },
  { id: 'wet', name: 'Wet (La Ni\u00f1a) year', apply: d => { for (const pid in (d.util || {})) for (const y in d.util[pid]) { const sh = d.util[pid][y]; if (!sh) continue; sh.rainFreq = sh.rainFreq.map(v => Math.round(v * 1.35)); sh.rainHrs = sh.rainHrs.map(v => +(v * 1.15).toFixed(2)); sh.slipperyPct = sh.slipperyPct.map(v => Math.min(0.6, +(v * 1.3).toFixed(2))); } for (const b of d.burnRates) if ((b.productivity || 0) > 0) b.productivity = Math.round(b.productivity * 0.93); } },
  { id: 'dry', name: 'Dry year (+productivity)', apply: d => { for (const pid in (d.util || {})) for (const y in d.util[pid]) { const sh = d.util[pid][y]; if (!sh) continue; sh.rainFreq = sh.rainFreq.map(v => Math.round(v * 0.6)); sh.rainHrs = sh.rainHrs.map(v => +(v * 0.8).toFixed(2)); sh.slipperyPct = sh.slipperyPct.map(v => +(v * 0.6).toFixed(2)); } for (const b of d.burnRates) if ((b.productivity || 0) > 0) b.productivity = Math.round(b.productivity * 1.08); } },
  { id: 'rent', name: 'Rent instead of own', apply: d => { for (const u of d.units) if (u.type === 'own') { const mo = u.lifetimeMonths > 0 ? (u.acquisitionCost || 0) / u.lifetimeMonths : 0; u.type = 'rental'; u.rentalBasis = 'monthly'; u.monthlyRentalCost = Math.round(mo * 1.6); u.rentalRatePerHour = null; u.minRentalHours = null; } } },
  { id: 'labor20', name: 'Labor +20%', apply: d => { d.rates.laborRate = +(d.rates.laborRate * 1.2).toFixed(2); for (const s of d.sites) if (s.laborRate != null) s.laborRate = +(s.laborRate * 1.2).toFixed(2); if (d.manpower && d.manpower.costs) for (const k in d.manpower.costs) d.manpower.costs[k] = Math.round(d.manpower.costs[k] * 1.2); } },
  { id: 'rkab24', name: 'RKAB quota \u221224%', apply: d => { d.quotaPct = 0.76; } },
  { id: 'rate20', name: 'Production volume \u221220%', apply: d => { d.quotaPct = 0.80; } },
  { id: 'price20', name: 'Revenue rate \u221220% ($/BCM)', apply: d => { const f = 0.80; d.rates.revPerBcm = +(d.rates.revPerBcm * f).toFixed(4); for (const s of d.sites) if (s.revPerBcm != null) s.revPerBcm = +(s.revPerBcm * f).toFixed(4); for (const p of d.pits) if (p.revPerBcm != null) p.revPerBcm = +(p.revPerBcm * f).toFixed(4); } },
  { id: 'quota40', name: 'Quota \u221240%', apply: d => { d.quotaPct = 0.60; } },
  { id: 'underperf', name: 'Low UA + queuing + AR stretch', apply: d => { for (const pid in (d.util || {})) for (const y in d.util[pid]) { const sh = d.util[pid][y]; if (!sh) continue; sh.delays = sh.delays || {}; sh.delays.addedStandby = { times: 1, min: 45, per: 'shift' }; } d.haul = d.haul || {}; d.haul.queueMin = (d.haul.queueMin ?? 1) + 2; d.proj = d.proj || {}; d.proj.arDays = (d.proj.arDays ?? 90) + 30; } },
];

// selectable columns for the Compare table
const COMPARE_METRICS = [
  { id: 'revenue', l: 'Revenue', fmt: usdM, get: t => t.revenue },
  { id: 'grand', l: 'Total cost', fmt: usdM, get: t => t.cost },
  { id: 'margin', l: 'Gross profit', fmt: usdM, get: t => t.margin },
  { id: 'marginPct', l: 'Margin %', fmt: v => v.toFixed(1) + '%', get: t => t.revenue > 0 ? t.margin / t.revenue * 100 : 0 },
  { id: 'delta', l: '\u0394 profit vs base', special: true },
  { id: 'perHr', l: '$/SMU hr', fmt: usd, get: t => t.smu > 0 ? t.cost / t.smu : 0 },
  { id: 'costBcm', l: 'Cost $/BCM', fmt: usd2, get: t => t.bcm > 0 ? t.cost / t.bcm : 0 },
  { id: 'revBcm', l: 'Rev $/BCM', fmt: usd2, get: t => t.bcm > 0 ? t.revenue / t.bcm : 0 },
  { id: 'smu', l: 'SMU hrs', fmt: num, get: t => t.smu },
  { id: 'bcm', l: 'BCM', fmt: num, get: t => t.bcm },
  { id: 'revenueProd', l: 'Production rev', fmt: usdM, get: t => t.revenueProd },
  { id: 'fuelClaim', l: 'Fuel reimb.', fmt: usdM, get: t => t.fuelClaim || 0 },
  { id: 'fuel', l: 'Fuel cost', fmt: usdM, get: t => t.fuel },
  { id: 'pm', l: 'PM', fmt: usdM, get: t => t.pm },
  { id: 'repair', l: 'Repair', fmt: usdM, get: t => t.repair },
  { id: 'manpower', l: 'Manpower', fmt: usdM, get: t => t.manpower },
  { id: 'owning', l: 'Owning', fmt: usdM, get: t => t.owning },
  { id: 'dep', l: 'Depreciation', fmt: usdM, get: t => t.dep },
  { id: 'rent', l: 'Rental', fmt: usdM, get: t => t.rent },
  { id: 'pmDt', l: 'PM downtime hrs', fmt: num, get: t => t.pmDt },
];

// ---- Excel template / upload helpers (uploaded files are read as inert data only — never executed) ----
const sanStr = v => v == null ? '' : String(v).replace(/^[\s=+\-@\t\r\n]+/, '').replace(/[\u0000-\u001F\u007F]/g, '').trim().slice(0, 120); // strip leading formula-injection chars + control chars, cap length
const sanNum = v => { if (v == null || v === '') return null; const n = typeof v === 'number' ? v : parseFloat(String(v).replace(/[^0-9.eE+\-]/g, '')); return isFinite(n) ? n : null; };
const sanDate = v => { if (v instanceof Date) return v.toISOString().slice(0, 10); const s = sanStr(v); return /^\d{4}-\d{2}-\d{2}/.test(s) ? s.slice(0, 10) : null; };
const mapRow = (r, sch) => sch.map((c, i) => c[1] === 'n' ? sanNum(r[i]) : c[1] === 'd' ? sanDate(r[i]) : sanStr(r[i]));
const dlTemplate = (filename, sch, examples) => { const wb = XLSX.utils.book_new(); XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([sch.map(c => c[0]), ...(examples || [])]), 'Template'); XLSX.writeFile(wb, filename); };
const readXlsx = (file, cb) => { const r = new FileReader(); r.onload = () => { try { const wb = XLSX.read(r.result, { type: 'array' }); const ws = wb.Sheets[wb.SheetNames[0]]; const rows = XLSX.utils.sheet_to_json(ws, { header: 1, blankrows: false, defval: '' }); cb(rows.slice(1).filter(row => Array.isArray(row) && row.some(c => c !== '' && c != null))); } catch { alert('Could not read the file — please use the provided .xlsx template.'); } }; r.readAsArrayBuffer(file); };
const SCH_EQUIP = [['Asset No', 's'], ['Equipment Model', 's'], ['Category', 's'], ['Planner (ME/SE)', 's'], ['Type (own/rental)', 's'], ['Location', 's'], ['Alloc Start (YYYY-MM-DD)', 'd'], ['Alloc End (YYYY-MM-DD)', 'd'], ['Disposal (YYYY-MM-DD)', 'd'], ['Rental Rate/hr USD', 'n'], ['Min Rent Hrs', 'n'], ['Capex Date (YYYY-MM-DD)', 'd'], ['Capex Value USD', 'n'], ['Rem Life SMU hrs', 'n'], ['Usage/mo SMU', 'n'], ['Opening SMU', 'n']];
const EG_EQUIP = [['EX001', '6020', 'Excavator 224t', 'ME', 'own', 'Pit 1', '2026-01-01', '2031-12-31', '', '', '', '', '', '', '', 0], ['HT001', '777', 'OHT 100t', 'ME', 'own', 'Pit 1', '2026-01-01', '2031-12-31', '', '', '', '', '', '', '', 0], ['DZ001', 'D9', 'Dozer 450-500hp', 'SE', 'own', 'Pit 1', '2026-01-01', '2031-12-31', '', '', '', '', '', '', '', 0]];
const SCH_BURN = [['Model code', 's'], ['Productivity BCM/hr (excavators only)', 'n'], ['Prod burn L/hr', 'n'], ['Support burn L/hr', 'n'], ['R&M $/SMU hr', 'n']];
const SCH_SITE = [['Pit / site name', 's'], ['Revenue $/BCM', 'n'], ['Fuel price USD/L (blank=global)', 'n'], ['Labor USD/hr (blank=global)', 'n'], ['Parts markup (blank=global)', 'n'], ['Fuel reimbursable y/n (blank=global)', 's'], ['Max claim L/BCM (blank=none)', 'n']];
const SCH_RATES = [['Fuel price USD/L', 'n'], ['Labor USD/hr', 'n'], ['Parts markup', 'n'], ['Unplanned R&M provision', 'n'], ['Revenue $/BCM', 'n'], ['Salvage %', 'n'], ['Non-prod %', 'n'], ['Other %', 'n'], ['Idle %', 'n'], ['R&M fixed %', 'n'], ['Production target BCM/yr (blank=uncapped)', 'n']];
const RATE_KEYS = ['fuelPrice', 'laborRate', 'partsMarkup', 'repairUplift', 'revPerBcm', 'salvagePct', 'nonProdPct', 'otherPct', 'idlePct', 'rmFixedPct'];
const SCH_PM = [['Model code', 's'], ['Task name', 's'], ['Type (smu/calendar)', 's'], ['Interval SMU hrs', 'n'], ['Calendar interval days', 'n'], ['Downtime hrs', 'n'], ['Crew size', 'n'], ['Parts cost USD', 'n'], ['Consumables USD', 'n'], ['Independent (y/n)', 's']];
const SCH_MANP = [['Equipment category', 's'], ['Operators per unit', 'n'], ['Technicians per unit', 'n']];
const SCH_UTIL = [['Pit name', 's'], ['Shifts/day', 'n'], ['Shift hours', 'n'], ['Sched maint %', 'n'], ['Unsched maint %', 'n'], ['Meal min/occurrence', 'n'], ['Daily prayer min/occ', 'n'], ['Shift change min/occ', 'n'], ['Refuel min/occ', 'n'], ['Blasting min/occ', 'n'], ['Prep front min/occ', 'n'], ['Prep disposal min/occ', 'n'], ['Rain days/month', 'n'], ['Rain hrs/event', 'n']];
const MANP_CATS = ['Truck', 'Excavator', 'Dozer', 'Grader', 'Auxiliary', 'Light Vehicle', '_default'];

/* ============================================================
   SIMULATION LAYER  (News -> quantitative impact -> scenario)
   Each driver mutates a CLONE of the base-case data the same way
   the one-click PRESETS do, so the output is a normal scenario
   that flows through runModel / runMulti / Compare / Multi-year.
============================================================ */
const simPctMul = v => 1 + (v || 0) / 100;
const SIM_DRIVERS = [
  { id: 'fuelPrice', label: 'Diesel / fuel price', unit: '%', kind: 'pct', group: 'Cost',
    hint: 'Scales fuel price (USD/L) globally and per site — drives fuel cost and the reimbursement claim.',
    apply: (d, v) => { const f = simPctMul(v); d.rates.fuelPrice = +(d.rates.fuelPrice * f).toFixed(4); for (const s of d.sites) if (s.fuelPrice != null) s.fuelPrice = +(s.fuelPrice * f).toFixed(4); } },
  { id: 'revPerBcm', label: 'Revenue rate ($/BCM)', unit: '%', kind: 'pct', group: 'Revenue',
    hint: 'Scales the OB price earned per BCM (global + site + pit overrides). Proxy for coal-price pass-through.',
    apply: (d, v) => { const f = simPctMul(v); if (d.rates.revPerBcm != null) d.rates.revPerBcm = +(d.rates.revPerBcm * f).toFixed(5); for (const s of d.sites) if (s.revPerBcm != null) s.revPerBcm = +(s.revPerBcm * f).toFixed(5); for (const p of d.pits) if (p.revPerBcm != null) p.revPerBcm = +(p.revPerBcm * f).toFixed(5); } },
  { id: 'productivity', label: 'Productivity (BCM/hr)', unit: '%', kind: 'pct', group: 'Production',
    hint: 'Scales loader productivity — more / less volume per operating hour.',
    apply: (d, v) => { const f = simPctMul(v); for (const b of d.burnRates) if ((b.productivity || 0) > 0) b.productivity = Math.max(1, Math.round(b.productivity * f)); } },
  { id: 'labor', label: 'Labor cost', unit: '%', kind: 'pct', group: 'Cost',
    hint: 'Scales PM labor rate and every manpower role cost.',
    apply: (d, v) => { const f = simPctMul(v); d.rates.laborRate = +(d.rates.laborRate * f).toFixed(2); for (const s of d.sites) if (s.laborRate != null) s.laborRate = +(s.laborRate * f).toFixed(2); if (d.manpower && d.manpower.costs) for (const k in d.manpower.costs) d.manpower.costs[k] = Math.round(d.manpower.costs[k] * f); } },
  { id: 'parts', label: 'Spare-parts cost', unit: '%', kind: 'pct', group: 'Cost',
    hint: 'Raises the cost of all maintenance parts via the parts markup (supply-chain / tariff shock).',
    apply: (d, v) => { const f = simPctMul(v); d.rates.partsMarkup = +(((1 + (d.rates.partsMarkup || 0)) * f) - 1).toFixed(4); for (const s of d.sites) if (s.partsMarkup != null) s.partsMarkup = +(((1 + s.partsMarkup) * f) - 1).toFixed(4); } },
  { id: 'capex', label: 'Equipment capex', unit: '%', kind: 'pct', group: 'Ownership',
    hint: 'Scales owned-unit acquisition cost — flows into depreciation and replacement capex.',
    apply: (d, v) => { const f = simPctMul(v); for (const u of d.units) if (u.acquisitionCost) u.acquisitionCost = Math.round(u.acquisitionCost * f); } },
  { id: 'quota', label: 'Production quota / volume cap', unit: '%', kind: 'pct', group: 'Production',
    hint: 'Change in the allowed output cap (e.g. RKAB). −10 throttles the fleet to 90% of the current cap; fixed costs stay, so cost/BCM rises.',
    apply: (d, v) => { const f = simPctMul(v); if (d.productionTarget != null && d.productionTarget > 0) { d.productionTarget = Math.round(d.productionTarget * f); } else { const cur = (d.quotaPct != null && d.quotaPct > 0) ? d.quotaPct : 1; d.quotaPct = Math.max(0.05, Math.min(1, +(cur * f).toFixed(4))); } } },
  { id: 'rainfall', label: 'Rainfall / weather severity', unit: '%', kind: 'pct', group: 'Production',
    hint: 'Scales rain frequency, rain hours and slippery losses across all pits (La Niña / drought). Wetter = more weather standby, less production.',
    apply: (d, v) => { const f = simPctMul(v); for (const pid in (d.util || {})) for (const y in d.util[pid]) { const sh = d.util[pid][y]; if (!sh) continue; if (sh.rainFreq) sh.rainFreq = sh.rainFreq.map(x => Math.max(0, Math.round(x * f))); if (sh.rainHrs) sh.rainHrs = sh.rainHrs.map(x => +(x * Math.max(0, 1 + (f - 1) * 0.5)).toFixed(2)); if (sh.slipperyPct) sh.slipperyPct = sh.slipperyPct.map(x => Math.min(0.6, +(x * f).toFixed(3))); } } },
  { id: 'arDays', label: 'Receivable days (payment terms)', unit: 'days', kind: 'add', group: 'Cash',
    hint: 'Adds days to customer payment terms — ties up working capital in the multi-year cash flow.',
    apply: (d, v) => { d.proj = d.proj || {}; d.proj.arDays = Math.max(0, (d.proj.arDays != null ? d.proj.arDays : 90) + (v || 0)); } },
  { id: 'fxIdr', label: 'IDR/USD depreciation', unit: '%', kind: 'pct', group: 'Cost',
    hint: 'Rupiah weakening vs USD: local-currency costs (labor, manpower) get cheaper in USD; imported spare parts get dearer. Assumes labor fully local, parts half-imported.',
    apply: (d, v) => { const w = (v || 0) / 100, lf = 1 - w, pf = 1 + 0.5 * w; d.rates.laborRate = +(d.rates.laborRate * lf).toFixed(2); for (const s of d.sites) if (s.laborRate != null) s.laborRate = +(s.laborRate * lf).toFixed(2); if (d.manpower && d.manpower.costs) for (const k in d.manpower.costs) d.manpower.costs[k] = Math.round(d.manpower.costs[k] * lf); d.rates.partsMarkup = +(((1 + (d.rates.partsMarkup || 0)) * pf) - 1).toFixed(4); } },
];

// Sources drive live fetching: each carries a topic `query` (turned into a
// Google News RSS feed on the server) and/or a direct `feed` (RSS/Atom URL).
function defaultSimSources() {
  return [
    { id: 'src1', name: 'Diesel / fuel price', query: 'diesel fuel price Indonesia mining', feed: '', enabled: true },
    { id: 'src2', name: 'Thermal coal price', query: 'Newcastle thermal coal price', feed: '', enabled: true },
    { id: 'src3', name: 'Rupiah / USD (FX)', query: 'rupiah USD exchange rate Bank Indonesia', feed: '', enabled: true },
    { id: 'src4', name: 'Weather / La Niña (BMKG)', query: 'BMKG La Nina rainfall Kalimantan forecast', feed: '', enabled: true },
    { id: 'src5', name: 'RKAB / coal output quota', query: 'RKAB coal production quota Indonesia ESDM', feed: '', enabled: true },
    { id: 'src6', name: 'Spare parts / import tariffs', query: 'mining equipment spare parts import tariff Indonesia', feed: '', enabled: true },
    { id: 'src7', name: 'Mining wages / labor', query: 'Indonesia mining wage labor cost', feed: '', enabled: false },
    { id: 'src8', name: 'Mining.com (direct RSS)', query: '', feed: 'https://www.mining.com/feed/', enabled: true },
  ];
}

// Illustrative offline fallback set (pre-mapped) so the pipeline is visible without a server.
function defaultSimNews() {
  const t = new Date().toISOString().slice(0, 10);
  return [
    { id: 'd1', source: 'Demo', headline: 'Crude rallies as OPEC+ extends supply cuts into next year', date: t, link: '', note: 'Demo / illustrative.', include: true, impacts: [{ driver: 'fuelPrice', value: 12 }] },
    { id: 'd2', source: 'Demo', headline: 'BMKG flags La Niña: above-normal rain over Kalimantan this wet season', date: t, link: '', note: 'Demo / illustrative.', include: true, impacts: [{ driver: 'rainfall', value: 25 }, { driver: 'productivity', value: -6 }] },
    { id: 'd3', source: 'Demo', headline: 'Newcastle thermal coal eases on softer China buying', date: t, link: '', note: 'Demo / illustrative.', include: true, impacts: [{ driver: 'revPerBcm', value: -8 }] },
    { id: 'd4', source: 'Demo', headline: 'Rupiah slips past 16,500/USD on hawkish Fed signals', date: t, link: '', note: 'Demo / illustrative.', include: true, impacts: [{ driver: 'fxIdr', value: 6 }] },
    { id: 'd5', source: 'Demo', headline: 'Government tightens 2026 coal output quotas under RKAB', date: t, link: '', note: 'Demo / illustrative.', include: true, impacts: [{ driver: 'quota', value: -10 }] },
    { id: 'd6', source: 'Demo', headline: 'New import tariffs lift steel & heavy-equipment spare-part prices', date: t, link: '', note: 'Demo / illustrative.', include: true, impacts: [{ driver: 'parts', value: 15 }, { driver: 'capex', value: 8 }] },
  ];
}

function simComputeRaw(news) {
  const f = {}, add = {};
  for (const n of news) {
    if (!n.include) continue;
    for (const im of (n.impacts || [])) {
      const D = SIM_DRIVERS.find(x => x.id === im.driver); if (!D) continue;
      const v = +im.value || 0;
      if (D.kind === 'add') add[im.driver] = (add[im.driver] || 0) + v;
      else f[im.driver] = (f[im.driver] || 1) * (1 + v / 100);
    }
  }
  const out = {};
  for (const k in f) out[k] = Math.round((f[k] - 1) * 1000) / 10;
  for (const k in add) out[k] = Math.round(add[k]);
  return out;
}
function simComputeNet(news, override) {
  const out = { ...simComputeRaw(news) };
  for (const k in (override || {})) { const o = override[k]; if (o != null && o !== '') out[k] = +o; }
  return out;
}
function simApplyNet(d, net) {
  for (const D of SIM_DRIVERS) { const v = net[D.id]; if (v != null && Math.abs(v) > 1e-9) D.apply(d, v); }
}
function simFmtDelta(r, b) { if (!b) return ''; const d = (r - b) / Math.abs(b) * 100; return (d >= 0 ? '▲ +' : '▼ ') + d.toFixed(1) + '% vs base'; }

export default function App() {
  // ---- persistence: scenarios survive reloads and code updates by living in browser storage ----
  const LS_KEY = 'fleetCostModel.scenarios.v1';
  const lsOK = useMemo(() => { try { const k = '__fcm_t'; window.localStorage.setItem(k, '1'); window.localStorage.removeItem(k); return true; } catch { return false; } }, []);
  const loadSaved = () => {
    try {
      const raw = lsOK && window.localStorage.getItem(LS_KEY);
      if (!raw) return null;
      const p = JSON.parse(raw);
      if (!p || !Array.isArray(p.scenarios) || !p.scenarios.length) return null;
      const fresh = buildSeed();                                  // fill in any engine fields added since the scenario was saved (so recent fixes still apply), without discarding the user's edits
      for (const s of p.scenarios) { if (s && s.data) { s.data.rates = { ...fresh.rates, ...s.data.rates }; s.data.proj = { ...fresh.proj, ...s.data.proj }; s.data.haul = { ...fresh.haul, ...s.data.haul }; } }
      return p;
    } catch { return null; }
  };
  const _saved = useMemo(loadSaved, []);
  const [scenarios, setScenarios] = useState(() => (_saved ? _saved.scenarios : [{ id: 's1', name: 'Base case', data: buildSeed() }]));
  const [activeId, setActiveId] = useState(() => (_saved && _saved.scenarios.some(s => s.id === _saved.activeId) ? _saved.activeId : (_saved ? _saved.scenarios[0].id : 's1')));
  const [savedAt, setSavedAt] = useState(() => (_saved && _saved.savedAt) || null);
  const [dirty, setDirty] = useState(false);
  const [compareBase, setCompareBase] = useState('s1');
  const [compareWith, setCompareWith] = useState(null);
  const [eqVarMetric, setEqVarMetric] = useState('cost');
  const [eqVarClass, setEqVarClass] = useState('all');
  const [showLedger, setShowLedger] = useState(false);
  const [execLang, setExecLang] = useState('en');
  const [cmpDetail, setCmpDetail] = useState(false);
  const [compareCols, setCompareCols] = useState(['revenue', 'grand', 'margin', 'marginPct', 'delta', 'revBcm', 'costBcm']);
  const active = scenarios.find(s => s.id === activeId) || scenarios[0];
  const data = active.data;
  const setData = updater => setScenarios(prev => prev.map(s => s.id === active.id ? { ...s, data: typeof updater === 'function' ? updater(s.data) : updater } : s));
  const [tab, setTab] = useState('results');
  const [delArmed, setDelArmed] = useState(false);     // two-click delete confirm (no modal dialogs in the artifact sandbox)
  const [renaming, setRenaming] = useState(false);     // inline rename in place of a blocked prompt()
  const [renameVal, setRenameVal] = useState('');
  const [clearArmed, setClearArmed] = useState(false);   // two-click confirm (sandbox blocks window.confirm)
  const [resetArmed, setResetArmed] = useState(false);
  const [divestOpen, setDivestOpen] = useState(false);   // sell/divest unit planner
  const [divestSell, setDivestSell] = useState({});       // unitId -> bool (overrides the default surplus suggestion)
  const [divestResale, setDivestResale] = useState({});   // unitId -> editable resale estimate (overrides web-grounded default)
  const [detailUnit, setDetailUnit] = useState(null);
  const [multiView, setMultiView] = useState('all');
  const [siteFilter, setSiteFilter] = useState('all');
  const [availScope, setAvailScope] = useState('fleet');
  const [profileSel, setProfileSel] = useState('aux');
  const [utilSite, setUtilSite] = useState('s1');
  const [utilPit, setUtilPit] = useState('p1');
  const [utilYear, setUtilYear] = useState('2026');
  const [haulScope, setHaulScope] = useState('global');   // 'global' | 'site:ID' | 'pit:ID' — which level's haul/OB override is being edited
  const [taskModel, setTaskModel] = useState(() => (buildSeed().models[0] || {}).id || 'all');
  const [mdlClass, setMdlClass] = useState('all');
  const [eqClass, setEqClass] = useState('all');
  const [eqModel, setEqModel] = useState('all');
  const [simSources, setSimSources] = useState(() => defaultSimSources());
  const [simNews, setSimNews] = useState(() => defaultSimNews());
  const [simOverride, setSimOverride] = useState({});
  const [simBusy, setSimBusy] = useState(false);
  const [simMsg, setSimMsg] = useState('');
  const [simPrompt, setSimPrompt] = useState('Latest news affecting an Indonesian coal overburden contractor: diesel price, thermal-coal price, rupiah/USD, rainfall & La Niña, RKAB output quota, spare-part / import tariffs, mining wages, payment terms.');
  const [byClassSort, byClassSortOn] = useSort();
  const [roleSort, roleSortOn] = useSort();
  const [unitSort, unitSortOn] = useSort();
  const [mdlSort, mdlSortOn] = useSort();
  const [taskSort, taskSortOn] = useSort();
  const [eqSort, eqSortOn] = useSort();
  const [ownSort, ownSortOn] = useSort();
  const [oscSort, oscSortOn] = useSort();
  const [allocSort, allocSortOn] = useSort();
  const [unitPage, setUnitPage, unitPgSize, setUnitPgSize] = usePager(50);
  const [eqPage, setEqPage, eqPgSize, setEqPgSize] = usePager(50);
  const [ownPage, setOwnPage, ownPgSize, setOwnPgSize] = usePager(50);
  const [oscPage, setOscPage, oscPgSize, setOscPgSize] = usePager(50);
  const [allocPage, setAllocPage, allocPgSize, setAllocPgSize] = usePager(50);
  const fileRef = useRef();
  const modelCache = useRef(new WeakMap());
  const results = useMemo(() => runModel(data), [data]);
  const multi = useMemo(() => runMulti(data), [data]);
  const update = fn => setData(prev => { const d = structuredClone(prev); fn(d); return d; });
  // mark unsaved whenever scenarios change (after the initial mount), so the Save button can flag pending changes
  const _firstRun = useRef(true);
  useEffect(() => { if (_firstRun.current) { _firstRun.current = false; return; } setDirty(true); }, [scenarios]);
  const saveNow = () => { if (!lsOK) { alert('This environment blocks browser storage, so scenarios cannot be saved in-app here. Use “Export JSON” on the Data I/O tab to save a file you can re-import.'); return; } try { window.localStorage.setItem(LS_KEY, JSON.stringify({ scenarios, activeId, savedAt: Date.now() })); setSavedAt(Date.now()); setDirty(false); } catch { alert('Save failed (storage full or blocked). Use Export JSON instead.'); } };
  const clearSaved = () => { try { window.localStorage.removeItem(LS_KEY); } catch {} setSavedAt(null); setDirty(true); setClearArmed(false); };
  const onClearClick = () => { if (clearArmed) clearSaved(); else { setClearArmed(true); setTimeout(() => setClearArmed(false), 4000); } };

  const newScenario = () => { const id = 'sc' + Date.now(); setScenarios(p => [...p, { id, name: 'Scenario ' + (p.length + 1), data: buildSeed() }]); setActiveId(id); setDelArmed(false); setTab('results'); };
  const dupScenario = () => { const id = 'sc' + Date.now(); const cur = scenarios.find(s => s.id === activeId); setScenarios(p => [...p, { id, name: cur.name + ' (copy)', data: structuredClone(cur.data) }]); setActiveId(id); setDelArmed(false); };
  const startRename = () => { const cur = scenarios.find(s => s.id === activeId); setRenameVal(cur ? cur.name : ''); setRenaming(true); setDelArmed(false); };
  const commitRename = () => { const n = (renameVal || '').trim(); if (n) setScenarios(p => p.map(s => s.id === activeId ? { ...s, name: n } : s)); setRenaming(false); };
  // in-app delete (no window.confirm — the artifact iframe blocks modal dialogs, which is why the old button did nothing): first click arms, second click within 4s deletes
  const delScenario = () => { if (scenarios.length <= 1) return; const remaining = scenarios.filter(s => s.id !== activeId); setScenarios(remaining); setActiveId(remaining[0].id); setDelArmed(false); };
  const onDeleteClick = () => { if (scenarios.length <= 1) return; if (delArmed) { delScenario(); } else { setDelArmed(true); setTimeout(() => setDelArmed(false), 4000); } };
  const applyPreset = id => { const pr = PRESETS.find(p => p.id === id); if (!pr) return; const base = scenarios.find(s => s.id === 's1') || scenarios[0]; const d = structuredClone(base.data); pr.apply(d); const existing = scenarios.find(s => s.presetId === id); if (existing) { setScenarios(p => p.map(s => s.presetId === id ? { ...s, data: d } : s)); setActiveId(existing.id); } else { const sid = 'sc' + Date.now(); setScenarios(p => [...p, { id: sid, name: pr.name, presetId: id, data: d }]); setActiveId(sid); } setTab('compare'); };
  const applyPresetStack = id => { const pr = PRESETS.find(p => p.id === id); if (!pr) return; const sid = 'sc' + Date.now(); const d = structuredClone(active.data); pr.apply(d); const name = active.id === 's1' ? pr.name : active.name + ' + ' + pr.name; setScenarios(p => [...p, { id: sid, name, data: d }]); setActiveId(sid); setTab('compare'); };   // layer this preset on top of the CURRENT scenario (combinations allowed)

  // cross-scenario comparison: run the full model per scenario, cached by data identity so unchanged scenarios are not recomputed
  const compare = useMemo(() => {
    if (tab !== 'compare') return null;
    const cache = modelCache.current;
    return scenarios.map(s => { let res = cache.get(s.data); if (!res) { res = runModel(s.data); cache.set(s.data, res); } return { id: s.id, name: s.name, totals: res.totals, res, data: s.data }; });
  }, [scenarios, tab]);
  // multi-year (cash-flow) run for just the two compared scenarios, cached
  const multiCache = useRef(new WeakMap());
  const compareMulti = useMemo(() => {
    if (tab !== 'compare') return {};
    const cache = multiCache.current, out = {};
    const withId = (compareWith && scenarios.find(s => s.id === compareWith)) ? compareWith : (scenarios.find(s => s.id !== compareBase) || {}).id;
    for (const id of [compareBase, withId]) { const s = scenarios.find(x => x.id === id); if (!s || out[id]) continue; let m = cache.get(s.data); if (!m) { m = runMulti(s.data); cache.set(s.data, m); } out[id] = m; }
    return out;
  }, [scenarios, tab, compareBase, compareWith]);

  const codeById = useMemo(() => Object.fromEntries(data.models.map(m => [m.id, m.code])), [data.models]);
  const classById = useMemo(() => Object.fromEntries(data.models.map(m => [m.id, m.classification])), [data.models]);
  const CLASS_FILTER_OPTS = [{ v: 'all', l: 'All classes' }, { v: 'Production', l: 'Production' }, { v: 'Support', l: 'Support' }, { v: 'Auxiliary', l: 'Auxiliary' }];

  const unitCostRows = useMemo(() => {
    const H = results.totals.haul;
    return data.units.map(u => {
      const mdl = data.models.find(x => x.id === u.modelId);
      let f = 0, p = 0, rp = 0, s = 0, ow = 0, bcm = 0, rev = 0, readyHrs = 0; for (const r of results.byUnitMonth[u.id]) { f += r.fuel; p += r.pm; rp += r.repair; s += r.smu; ow += r.own; bcm += r.bcm; rev += r.rev; readyHrs += r.ready; }
      const isTruck = /oht|truck|hauler|dump|prime mover/i.test(mdl ? (mdl.category || '') : '');
      const moved = isTruck && H ? readyHrs * H.pTruck : bcm;   // trucks: BCM hauled at actual (post-standby) utilisation; loaders: BCM produced; support: 0
      const t = f + p + rp + ow; return { u, model: mname(mdl), type: u.type, s, f, p, rp, ow, t, bcm: moved, isTruck, rev, perHr: s > 0 ? t / s : null };
    });
  }, [data.units, data.models, results]);

  const owningRows = useMemo(() => data.units.map(u => {
    const mdl = data.models.find(x => x.id === u.modelId);
    const allocs = data.allocations.filter(a => a.unitId === u.id).slice().sort((a, b) => new Date(a.start) - new Date(b.start));
    const open = allocs.length && allocs[0].startSmu != null ? allocs[0].startSmu : 0;
    let s = 0, ow = 0, activeMonths = 0; for (const r of results.byUnitMonth[u.id]) { s += r.smu; ow += r.own; if (r.own > 0) activeMonths++; }
    const endSmu = open + s; const lifePct = u.lifetimeSmu > 0 ? endSmu / u.lifetimeSmu * 100 : null;
    return { u, model: mname(mdl), type: u.type, open, endSmu, lifePct, ow, perMo: activeMonths > 0 ? ow / activeMonths : null };
  }), [data.units, data.models, data.allocations, results]);

  const resultsUnitOrder = useMemo(() => sortRows(unitCostRows, unitSort, { asset: r => r.u.assetNo, model: r => r.model, type: r => r.type, smu: r => r.s, bcm: r => r.bcm, rev: r => r.rev, f: r => r.f, p: r => r.p, rp: r => r.rp, ow: r => r.ow, t: r => r.t, perHr: r => r.perHr }), [unitCostRows, unitSort]);
  const owningOrder = useMemo(() => sortRows(owningRows, oscSort, { asset: r => r.u.assetNo, model: r => r.model, type: r => r.type, open: r => r.open, end: r => r.endSmu, life: r => r.lifePct, ow: r => r.ow, perMo: r => r.perMo }), [owningRows, oscSort]);
  const equipUnitsOrder = useMemo(() => sortIdx(data.units, eqSort, { asset: u => u.assetNo, model: u => codeById[u.modelId] || u.modelId, prof: u => u.profileId || '', type: u => u.type, acq: u => u.acquisitionDate, disp: u => u.disposalDate }).filter(i => { const u = data.units[i]; return (eqClass === 'all' || classById[u.modelId] === eqClass) && (eqModel === 'all' || u.modelId === eqModel); }), [data.units, eqSort, eqClass, eqModel, codeById, classById]);
  const ownEditOrder = useMemo(() => sortIdx(data.units, ownSort, { asset: u => u.assetNo, model: u => codeById[u.modelId] || u.modelId, type: u => u.type, acq: u => u.acquisitionCost, lifeSmu: u => u.lifetimeSmu, lifeMo: u => u.lifetimeMonths, deprec: u => (u.type === 'own' && u.lifetimeMonths > 0) ? (u.acquisitionCost || 0) * (1 - (data.rates.salvagePct || 0)) / u.lifetimeMonths : null, basis: u => u.rentalBasis, rentHr: u => u.rentalRatePerHour, minHr: u => u.minRentalHours, fixed: u => u.monthlyRentalCost }), [data.units, ownSort, codeById]);
  const allocOrder = useMemo(() => sortIdx(data.allocations, allocSort, { unit: a => { const u = data.units.find(x => x.id === a.unitId); return u ? u.assetNo : a.unitId; }, pit: a => { const p = data.pits.find(x => x.id === a.pitId); return p ? p.name : a.pitId; }, open: a => a.startSmu, start: a => a.start, end: a => a.end }), [data.allocations, allocSort, data.units, data.pits]);

  const fleetComp = useMemo(() => {
    const H = results.totals.haul || {};
    const cnt = {}; for (const u of data.units) cnt[u.modelId] = (cnt[u.modelId] || 0) + 1;
    return data.models.filter(m => cnt[m.id]).map(m => {
      const br = data.burnRates.find(b => b.modelId === m.id && b.siteId === '*' && b.pitId === '*') || data.burnRates.find(b => b.modelId === m.id);
      const av = results.availModel[m.id];
      const smuPerUnit = av ? (av.yr.ready + av.yr.idle) / cnt[m.id] : 0;
      const loaderProd = br ? (br.productivity || 0) : 0;
      const isLoader = loaderProd > 0, isTruck = /oht|truck|hauler|dump|prime mover/i.test(m.category || '');
      const prod = isLoader ? loaderProd : (isTruck ? (H.pTruck || 0) : 0);   // trucks: hauling productivity from the cycle model
      const deploy = isTruck ? (H.truckDeploy ?? 1) : (H.excDeploy ?? 1);
      const excess = cnt[m.id] * (1 - deploy);
      return { id: m.id, code: m.code, cat: m.category, cls: m.classification, count: cnt[m.id], prod, prodHaul: !isLoader && isTruck, smu: smuPerUnit, pa: av ? av.yr.pa : 0, ua: av ? av.yr.ua : 0, excess };
    }).sort((a, b) => a.cls === b.cls ? b.count - a.count : (a.cls === 'Production' ? -1 : b.cls === 'Production' ? 1 : a.cls < b.cls ? -1 : 1));
  }, [data.units, data.models, data.burnRates, results]);

  const series = useMemo(() => {
    const gU = s => (s > 0 && s < 1) ? s / (1 - s) : 0;
    const aFP = gU(data.rates.auxFuelPct || 0), aOP = gU(data.rates.auxOwnPct || 0), aRP = gU(data.rates.auxRmPct || 0);
    const auxMo = results.totals.auxMonthly;
    const rows = MONTHS.map((mo, m) => {
      let fuel = 0, pm = 0, repair = 0, manpower = 0, owning = 0;
      if (siteFilter === 'all') {
        for (const uid in results.byUnitMonth) { const r = results.byUnitMonth[uid][m]; fuel += r.fuel; pm += r.pm; repair += r.repair; owning += r.own; }
        manpower = results.manpower.monthly[m];
        if (auxMo) { fuel += auxMo[m].fuel; repair += auxMo[m].rm; owning += auxMo[m].own; }   // ancillary / support fleet (fleet-level)
      } else if (siteFilter === '__project__') {
        manpower = results.manpower.bySiteMonthCost['__project__'][m];
        owning = results.owningBySiteMonth['__project__'][m];
      } else {
        const r = results.bySiteMonth[siteFilter][m]; fuel = r.fuel; pm = r.pm; repair = r.repair;
        manpower = results.manpower.bySiteMonthCost[siteFilter] ? results.manpower.bySiteMonthCost[siteFilter][m] : 0;
        owning = results.owningBySiteMonth[siteFilter] ? results.owningBySiteMonth[siteFilter][m] : 0;
        fuel += fuel * aFP; repair += repair * aRP; owning += owning * aOP;   // ancillary, pro-rated to this slice (no rain tilt)
      }
      return { mo, fuel, pm, repair, manpower, owning };
    });
    // monthly revenue (production + fuel reimbursement) for the cost-vs-revenue overlay line
    const sm = results.bySiteMonth || {};
    rows.forEach((r, m) => { let rev = 0; if (siteFilter === 'all' || siteFilter === '__project__') { for (const sid in sm) rev += (sm[sid][m] && sm[sid][m].rev) || 0; } else { rev = sm[siteFilter] && sm[siteFilter][m] ? (sm[siteFilter][m].rev || 0) : 0; } r.revProd = rev; });
    const revProdSum = rows.reduce((s, r) => s + r.revProd, 0);
    const claimTot = (siteFilter === 'all' || siteFilter === '__project__') ? (results.totals.fuelClaim || 0) : 0;   // spread reimbursement across months by production-revenue share so the line totals to revenue
    for (const r of rows) r.revenue = r.revProd + (revProdSum > 0 ? claimTot * r.revProd / revProdSum : 0);
    // other = fixed overhead: at fleet level use the engine's fixed total; for a single-site slice scale on that slice's direct cost
    const directSum = rows.reduce((s, r) => s + r.fuel + r.pm + r.repair + r.manpower + r.owning, 0);
    const totalOther = siteFilter === 'all' ? results.totals.other : (data.rates.otherPct || 0) * directSum;
    for (const r of rows) { r.other = totalOther / 12; r.total = r.fuel + r.pm + r.repair + r.manpower + r.owning + r.other; }
    const tot = { fuel: 0, pm: 0, repair: 0, manpower: 0, owning: 0, other: totalOther, smu: 0, bcm: 0 };
    for (const r of rows) { tot.fuel += r.fuel; tot.pm += r.pm; tot.repair += r.repair; tot.manpower += r.manpower; tot.owning += r.owning; }
    if (siteFilter === 'all') { tot.smu = results.totals.smu; tot.bcm = results.totals.bcm; }
    else if (siteFilter !== '__project__') for (const r of results.bySiteMonth[siteFilter]) { tot.smu += r.smu; tot.bcm += r.bcm; }
    tot.grand = tot.fuel + tot.pm + tot.repair + tot.manpower + tot.owning + tot.other;
    return { rows, tot };
  }, [results, siteFilter, data.rates.otherPct, data.rates.auxFuelPct, data.rates.auxOwnPct, data.rates.auxRmPct]);

  const detail = useMemo(() => {
    const uid = (detailUnit && data.units.find(x => x.id === detailUnit)) ? detailUnit : (data.units[0] && data.units[0].id);
    const u = data.units.find(x => x.id === uid); if (!u) return null;
    const m = data.models.find(x => x.id === u.modelId);
    const alloc = data.allocations.find(a => a.unitId === u.id);
    const pit = alloc && data.pits.find(p => p.id === alloc.pitId);
    const site = pit && data.sites.find(s => s.id === pit.siteId);
    const cells = results.byUnitMonth[uid] || [];
    const sum = k => cells.reduce((s, c) => s + (c[k] || 0), 0);
    const annualSMU = sum('smu'), annualBcm = sum('bcm'), fuelCost = sum('fuel'), owning = sum('own');
    const rmModel = sum('pm') + sum('repair'); // task-based schedule + unplanned, exactly as charged in the P&L
    const labor = (site && site.laborRate != null) ? site.laborRate : data.rates.laborRate;
    const markup = (site && site.partsMarkup != null) ? site.partsMarkup : data.rates.partsMarkup;
    const openSmu = alloc && alloc.startSmu != null ? alloc.startSmu : 0;
    const lifeUsed = u.lifetimeSmu > 0 ? openSmu / u.lifetimeSmu : 0;
    const tasks = data.tasks.filter(t => t.modelId === u.modelId);
    const MO = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
    const costOf = t => (t.crewSize || 0) * (t.downtimeHours || 0) * labor + (t.partsCost || 0) * (1 + markup) + (t.consumables || 0);
    const maxCum = u.lifetimeSmu > 0 ? u.lifetimeSmu : openSmu + (annualSMU || 1) * 8; // project to end of life
    const nestList = tasks.filter(t => !t.independent && t.type === 'smu' && t.intervalSmu > 0);
    const indepList = tasks.filter(t => t.independent && t.type === 'smu' && t.intervalSmu > 0);
    const calList = tasks.filter(t => t.type === 'calendar' && t.calendarIntervalDays > 0);
    // forward month-by-month projection of actual maintenance executions (whole events, real dates)
    let cum = openSmu; const calAcc = {}; calList.forEach(t => calAcc[t.id] = 0);
    const events = []; const maxMo = 144;
    for (let mi = 0; mi < maxMo && cum < maxCum; mi++) {
      const y = data.year + Math.floor(mi / 12), mo = mi % 12;
      let prev, next;
      if (mi < 12 && cells[mi] && cells[mi].cumEnd != null) { prev = mi === 0 ? openSmu : (cells[mi - 1].cumEnd ?? openSmu); next = cells[mi].cumEnd; } // year 1: exact engine boundaries
      else { prev = cum; next = cum + (annualSMU / 12 || 1); }
      cum = next;
      for (const e of pmEventsInWindow(prev, next, nestList)) events.push({ y, mo, taskId: e.task.id, name: e.task.name, cost: costOf(e.task), dt: e.task.downtimeHours || 0, smu: Math.round(e.point) });
      for (const t of indepList) { const iv = t.intervalSmu, n = Math.floor(next / iv + 1e-9) - Math.floor(prev / iv + 1e-9); for (let k = 1; k <= n; k++) events.push({ y, mo, taskId: t.id, name: t.name, cost: costOf(t), dt: t.downtimeHours || 0, smu: Math.round((Math.floor(prev / iv) + k) * iv) }); }
      for (const t of calList) { calAcc[t.id] += 30.44; while (calAcc[t.id] >= t.calendarIntervalDays) { calAcc[t.id] -= t.calendarIntervalDays; events.push({ y, mo, taskId: t.id, name: t.name, cost: costOf(t), dt: t.downtimeHours || 0, smu: Math.round(next) }); } }
    }
    const firstBy = {}; for (const e of events) if (!firstBy[e.taskId]) firstBy[e.taskId] = e;
    const thisYr = events.filter(e => e.y === data.year);
    const cntYr = {}; for (const e of thisYr) cntYr[e.taskId] = (cntYr[e.taskId] || 0) + 1;
    const sched = tasks.map(t => {
      const count = cntYr[t.id] || 0, per = costOf(t), fe = firstBy[t.id];
      return { id: t.id, name: t.name, type: t.type, interval: t.type === 'calendar' ? (t.calendarIntervalDays || 0) + ' d' : num(t.intervalSmu || 0) + ' h', count, per, thisYr: count * per, next: fe ? (MO[fe.mo] + ' ' + fe.y) : '—', nextSmu: fe ? fe.smu : null };
    }).filter(r => r.count > 0 || r.next !== '—').sort((a, b) => b.thisYr - a.thisYr || (a.next > b.next ? 1 : -1));
    const schedTotal = sched.reduce((s, t) => s + t.thisYr, 0);
    const unplannedPct = data.rates.repairUplift ?? 0.4;
    const unplanned = schedTotal * unplannedPct;
    const rmTask = schedTotal + unplanned;
    const downtime = thisYr.reduce((s, e) => s + e.dt, 0);
    const calMonths = MO.map((mo, i) => { const es = thisYr.filter(e => e.mo === i); return { mo, count: es.length, cost: es.reduce((s, e) => s + e.cost, 0), dt: es.reduce((s, e) => s + e.dt, 0) }; });
    const yrMap = {}; for (const e of events) yrMap[e.y] = (yrMap[e.y] || 0) + e.cost;
    const yearProj = Object.keys(yrMap).map(y => ({ y: +y, sched: yrMap[y], total: yrMap[y] * (1 + unplannedPct) })).sort((a, b) => a.y - b.y);
    return { u, m, pit, openSmu, lifeUsed, annualSMU, annualBcm, fuelCost, owning, rmModel, sched, schedTotal, unplannedPct, unplanned, rmTask, downtime, calMonths, yearProj, labor, markup };
  }, [detailUnit, data, results]);

  const byModel = useMemo(() => {
    const acc = {};
    for (const u of data.units) {
      const mdl = data.models.find(x => x.id === u.modelId); if (!mdl || mdl.classification !== 'Production') continue;
      acc[mdl.id] = acc[mdl.id] || { name: mname(mdl), cost: 0, smu: 0 };
      for (const r of results.byUnitMonth[u.id]) { acc[mdl.id].cost += r.fuel + r.pm + r.repair; acc[mdl.id].smu += r.smu; }
    }
    return Object.values(acc).map(x => ({ name: x.name, perHr: x.smu > 0 ? x.cost / x.smu : 0 })).filter(x => x.perHr > 0).sort((a, b) => b.perHr - a.perHr);
  }, [results, data.units, data.models]);

  const prodFleet = useMemo(() => {
    const year = data.year;
    const siteOfPit = Object.fromEntries(data.pits.map(p => [p.id, p.siteId]));
    const catOf = Object.fromEntries(data.models.map(m => [m.id, m.category || '']));
    const unitById = Object.fromEntries(data.units.map(u => [u.id, u]));
    const isProd = u => classById[u.modelId] === 'Production';
    const monthly = {}, everSite = {}; for (const s of data.sites) { monthly[s.id] = Array.from({ length: 12 }, () => new Set()); everSite[s.id] = new Set(); }
    const yStart = new Date(year, 0, 1), yEnd = new Date(year, 11, 31);
    for (const a of data.allocations) {
      const u = unitById[a.unitId]; if (!u || !isProd(u)) continue;
      const sid = siteOfPit[a.pitId]; if (!sid || !monthly[sid]) continue;
      const s = new Date(a.start), e = new Date(a.end);
      for (let m = 0; m < 12; m++) { const ms = new Date(year, m, 1), me = new Date(year, m + 1, 0); if (e >= ms && s <= me) monthly[sid][m].add(u.id); }
      if (e >= yStart && s <= yEnd) everSite[sid].add(u.id);
    }
    const prodSites = data.sites.filter(s => everSite[s.id].size > 0);
    const area = MONTHS.map((mo, m) => { const row = { mo }; for (const s of prodSites) row[s.name] = monthly[s.id][m].size; return row; });
    const EXC = /excavator/i, HAUL = /oht|dump truck|prime mover|hauler/i;
    const cluster = prodSites.map(s => { let Excavator = 0, Hauler = 0; for (const uid of everSite[s.id]) { const c = catOf[unitById[uid].modelId]; if (EXC.test(c)) Excavator++; else if (HAUL.test(c)) Hauler++; } return { site: s.name, Excavator, Hauler }; });
    return { area, cluster, sites: prodSites.map(s => s.name) };
  }, [data, classById]);

  const byClass = useMemo(() => {
    const acc = {};
    for (const u of data.units) {
      const mdl = data.models.find(x => x.id === u.modelId); if (!mdl) continue;
      const cl = mdl.classification || 'Unclassified';
      acc[cl] = acc[cl] || { cl, cost: 0, smu: 0, units: 0 };
      acc[cl].units++;
      for (const r of results.byUnitMonth[u.id]) { acc[cl].cost += r.fuel + r.pm + r.repair; acc[cl].smu += r.smu; }
    }
    const grand = Object.values(acc).reduce((a, x) => a + x.cost, 0) || 1;
    return CLASS_ORDER.filter(c => acc[c]).map(c => ({ ...acc[c], pct: acc[c].cost / grand * 100, perHr: acc[c].smu > 0 ? acc[c].cost / acc[c].smu : 0 }));
  }, [results, data.units, data.models]);

  /* ---- exporters ---- */
  const exportJSON = () => { const blob = new Blob([JSON.stringify({ scenarios, activeId }, null, 2)], { type: 'application/json' }); const a = document.createElement('a'); a.href = URL.createObjectURL(blob); a.download = 'fleet-scenarios.json'; a.click(); };
  const importJSON = e => { const f = e.target.files[0]; if (!f) return; const r = new FileReader(); r.onload = () => { try { const parsed = JSON.parse(r.result); if (parsed && Array.isArray(parsed.scenarios) && parsed.scenarios.length) { setScenarios(parsed.scenarios); setActiveId(parsed.scenarios.find(s => s.id === parsed.activeId) ? parsed.activeId : parsed.scenarios[0].id); } else { const id = 'sc' + Date.now(); setScenarios([{ id, name: f.name.replace(/\.json$/i, '') || 'Imported', data: parsed }]); setActiveId(id); } setTab('results'); } catch { alert('Invalid JSON'); } }; r.readAsText(f); };
  const xlsxRef = useRef(); const xlsxKind = useRef('equip');
  const pickXlsx = kind => { xlsxKind.current = kind; if (xlsxRef.current) { xlsxRef.current.value = ''; xlsxRef.current.click(); } };
  const onXlsx = e => {
    const f = e.target.files[0]; if (!f) return; const kind = xlsxKind.current;
    readXlsx(f, rows => {
      if (kind === 'equip') {
        const out = rows.map(r => mapRow(r, SCH_EQUIP)).filter(r => r[0] && r[1] && r[2]);
        if (!out.length) { alert('No valid equipment rows found. Each row needs Asset No, Equipment Model and Category.'); return; }
        for (const r of out) { r[4] = /rent/i.test(r[4]) ? 'rental' : 'own'; if (!r[6]) r[6] = '2026-01-01'; if (!r[7]) r[7] = '2031-12-31'; if (r[15] == null) r[15] = 0; }
        setData(buildSeed(out)); alert('Loaded ' + out.length + ' units. Fleet, models, sites, burn rates and manpower were rebuilt from the upload.'); setTab('results');
      } else if (kind === 'burn') {
        let n = 0; update(d => { for (const row of rows) { const [code, prod, pb, sb, rm] = mapRow(row, SCH_BURN); if (!code) continue; const m = d.models.find(x => x.code === code || x.model === code); if (!m) continue; const b = d.burnRates.find(x => x.modelId === m.id && x.siteId === '*' && x.pitId === '*'); if (!b) continue; if (prod != null) b.productivity = prod; if (pb != null) b.prod = pb; if (sb != null) b.support = sb; if (rm != null) b.rmPerHr = rm; n++; } }); alert('Updated production parameters for ' + n + ' model(s).');
      } else if (kind === 'sites') {
        let n = 0; update(d => { for (const row of rows) { const [name, rev, fp, lab, mk, reimb, claim] = mapRow(row, SCH_SITE); if (!name) continue; const pit = d.pits.find(p => p.name.toLowerCase() === name.toLowerCase()); const site = d.sites.find(s => s.name.toLowerCase() === name.toLowerCase()) || (pit && d.sites.find(s => s.id === pit.siteId)); if (!pit && !site) continue; if (pit) { if (rev != null) pit.revPerBcm = rev; if (claim != null) pit.fuelIndex = claim; const rl = reimb.toLowerCase(); if (rl === 'y' || rl === 'yes') pit.fuelByOwner = true; else if (rl === 'n' || rl === 'no') pit.fuelByOwner = false; } if (site) { if (rev != null) site.revPerBcm = rev; if (fp != null) site.fuelPrice = fp; if (lab != null) site.laborRate = lab; if (mk != null) site.partsMarkup = mk; } n++; } }); alert('Updated ' + n + ' site/pit row(s).');
      } else if (kind === 'rates') {
        const row = rows[0]; if (!row) { alert('No data row found below the header.'); return; }
        const vals = mapRow(row, SCH_RATES); update(d => { RATE_KEYS.forEach((k, i) => { if (vals[i] != null) d.rates[k] = vals[i]; }); d.productionTarget = vals[10] != null ? vals[10] : null; }); alert('Rates updated.');
      } else if (kind === 'pm') {
        const byModel = {}; for (const row of rows) { const r = mapRow(row, SCH_PM); if (!r[0] || !r[1]) continue; (byModel[r[0]] = byModel[r[0]] || []).push(r); }
        let nm = 0, nt = 0; update(d => { for (const code in byModel) { const m = d.models.find(x => x.code === code || x.model === code); if (!m) continue; d.tasks = d.tasks.filter(t => t.modelId !== m.id); byModel[code].forEach((r, i) => { const cal = /cal/i.test(r[2]); d.tasks.push({ id: m.id + 'u' + i, modelId: m.id, name: r[1] || 'Task', group: 'PM', type: cal ? 'calendar' : 'smu', intervalSmu: cal ? 0 : (r[3] || 0), calendarIntervalDays: cal ? (r[4] || 0) : 0, downtimeHours: r[5] || 0, crewSize: r[6] || 1, partsCost: r[7] || 0, consumables: r[8] || 0, independent: !/^n/i.test(r[9] || 'y') }); nt++; }); nm++; } }); alert('Replaced PM schedule for ' + nm + ' model(s) — ' + nt + ' task(s). (PM tasks drive maintenance downtime; R&M cost uses the $/SMU-hr benchmark.)');
      } else if (kind === 'manp') {
        let n = 0; update(d => { for (const row of rows) { const [cat, op, tech] = mapRow(row, SCH_MANP); if (!cat) continue; const key = MANP_CATS.find(c => c.toLowerCase() === cat.toLowerCase()) || cat; if (op != null) d.manpower.tier1.operatorPerUnit[key] = op; if (tech != null) d.manpower.tier1.techPerUnit[key] = tech; n++; } }); alert('Updated manpower ratios for ' + n + ' category(ies).');
      } else if (kind === 'util') {
        let n = 0; update(d => { for (const row of rows) { const v = mapRow(row, SCH_UTIL); const name = v[0]; if (!name) continue; const pit = d.pits.find(p => p.name.toLowerCase() === name.toLowerCase()); if (!pit || !d.util[pit.id]) continue; for (const y in d.util[pit.id]) { const sh = d.util[pit.id][y]; if (v[1] != null) sh.shiftsPerDay = v[1]; if (v[2] != null) sh.shiftHours = v[2]; if (v[3] != null) sh.schedMaintPct = v[3]; if (v[4] != null) sh.unschedMaintPct = v[4]; const setD = (k, val) => { if (val != null && sh.delays && sh.delays[k]) sh.delays[k].min = val; }; setD('meal', v[5]); setD('dailyPray', v[6]); setD('shiftChange', v[7]); setD('refueling', v[8]); setD('blasting', v[9]); setD('prepareFront', v[10]); setD('prepareDisposal', v[11]); if (v[12] != null) sh.rainFreq = Array(12).fill(v[12]); if (v[13] != null) sh.rainHrs = Array(12).fill(v[13]); } n++; } }); alert('Updated utilization for ' + n + ' pit(s) across all years.');
      }
    });
  };

  const exportXLSX = () => {
    const wb = XLSX.utils.book_new();
    const T = results.totals;
    const cat = [['P&L / Cost summary', 'Annual (USD)', 'Share %'], ['Production revenue (BCM)', Math.round(T.revenueProd), ''], ['Fuel reimbursement', Math.round(T.fuelClaim), ''], ['TOTAL REVENUE', Math.round(T.revenue), ''], [], ...Object.keys(CAT_LABELS).map(k => [CAT_LABELS[k], Math.round(k === 'owning' ? T.owning : T[k]), ((( k === 'owning' ? T.owning : T[k]) / T.grand) * 100).toFixed(1)]), ['TOTAL COST', Math.round(T.cost), 100], ['GROSS MARGIN', Math.round(T.margin), T.revenue > 0 ? (T.margin / T.revenue * 100).toFixed(1) + '%' : ''], [], ['Reimbursable fuel (eligible)', Math.round(T.fuelReimbursable)], ['Fuel claimed (reimbursed)', Math.round(T.fuelClaim)], ['Fuel over benchmark (unclaimed)', Math.round(T.fuelUnclaimed)], ['  of which depreciation', Math.round(T.dep)], ['  of which rental', Math.round(T.rent)], ['Total BCM', Math.round(T.bcm)], ['Revenue per BCM — OB (USD)', T.bcm > 0 ? +(T.revenueProd / T.bcm).toFixed(2) : 0], ['Cost per BCM (USD)', T.bcm > 0 ? +(T.cost / T.bcm).toFixed(2) : 0], ['Total SMU hrs', Math.round(T.smu)], ['Cost per SMU hr (USD)', +(T.cost / T.smu).toFixed(2)], ['PM downtime hrs', Math.round(T.pmDt)]];
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(cat), 'Summary');
    const mh = [['Month', ...Object.values(CAT_LABELS), 'Total'], ...series.rows.map(r => [r.mo, Math.round(r.fuel), Math.round(r.pm), Math.round(r.repair), Math.round(r.manpower), Math.round(r.owning), Math.round(r.total)])];
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(mh), 'Monthly (USD)');
    const ub = [['Asset', 'Model ID', 'Brand', 'Model', 'Class', 'Category', 'Type', 'SMU/yr', 'BCM/yr', 'Revenue', 'Fuel', 'PM', 'Repair', 'Owning', 'Total cost', 'Margin', 'Cost/SMU hr']];
    const claimRatio = T.fuelReimbursable > 0 ? T.fuelClaim / T.fuelReimbursable : 0;
    for (const u of data.units) { const mdl = data.models.find(x => x.id === u.modelId); let f = 0, p = 0, rp = 0, s = 0, ow = 0, bc = 0, rv = 0, rb = 0; for (const r of results.byUnitMonth[u.id]) { f += r.fuel; p += r.pm; rp += r.repair; s += r.smu; ow += r.own; bc += r.bcm; rv += r.rev; rb += r.fuelOwner; } rv += rb * claimRatio; const t = f + p + rp + ow; ub.push([u.assetNo, mdl ? mdl.code : '', mdl ? mdl.brand : '', mdl ? mdl.model : '', mdl ? mdl.classification : '', mdl ? mdl.category : '', u.type, Math.round(s), Math.round(bc), Math.round(rv), Math.round(f), Math.round(p), Math.round(rp), Math.round(ow), Math.round(t), Math.round(rv - t), s > 0 ? +(t / s).toFixed(2) : 0]); }
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(ub), 'By Unit (USD)');
    const man = [['Role', 'Peak headcount', 'Annual cost (USD)'], ...ROLE_ORDER.map(r => [ROLE_LABELS[r], results.manpower.roleHeadPeak[r] || 0, Math.round(results.manpower.roleAnnualCost[r] || 0)])];
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(man), 'Manpower (USD)');
    XLSX.writeFile(wb, 'fleet-cost-results.xlsx');
  };

  const siteOpts = [{ v: 'all', l: 'All sites' }, ...data.sites.map(s => ({ v: s.id, l: s.name })), { v: '__project__', l: 'Project overhead' }];
  const catOpts = [...new Set(data.models.map(m => m.category))];
  const modelOpts = data.models.map(m => ({ v: m.id, l: m.code }));
  const profOpts = data.profiles.map(p => ({ v: p.id, l: p.name }));
  const siteScopeOpts = [{ v: '*', l: 'All sites' }, ...data.sites.map(s => ({ v: s.id, l: s.name }))];
  const siteName = id => (data.sites.find(s => s.id === id) || {}).name || id;
  const pitLabel = p => `${siteName(p.siteId)} / ${p.name}`;
  const pitScopeOpts = [{ v: '*', l: 'All pits' }, ...data.pits.map(p => ({ v: p.id, l: pitLabel(p) }))];
  const pitAllocOpts = data.pits.map(p => ({ v: p.id, l: pitLabel(p) }));

  const tabs = [['results', 'Financial'], ['ops', 'Operational'], ['compare', 'Compare'], ['sim', 'Simulation'], ['multi', 'Multi-year'], ['detail', 'Equipment detail'], ['equip', 'Equipment & PM'], ['burn', 'Production & Fuel'], ['own', 'Ownership'], ['util', 'Utilization'], ['sites', 'Sites & Allocation'], ['man', 'Manpower'], ['rates', 'Rates'], ['io', 'Data I/O']];

  return (
    <div className="app">
      <style>{CSS}</style>

      <header className="hdr">
        <div className="brand"><span className="dot" /> FLEET&nbsp;O&amp;O&nbsp;COST&nbsp;MODEL</div>
        <div className="subtitle">Mining equipment owning &amp; operating cost · {data.year} · USD · daily engine</div>
        <div className="scenbar">
          <span className="scenlbl">SCENARIO</span>
          {renaming
            ? <><input className="txt" autoFocus value={renameVal} onChange={e => setRenameVal(e.target.value)} onKeyDown={e => { if (e.key === 'Enter') commitRename(); if (e.key === 'Escape') setRenaming(false); }} style={{ width: 160 }} /><button className="sbtn" onClick={commitRename}>✓ Save</button><button className="sbtn" onClick={() => setRenaming(false)}>Cancel</button></>
            : <><Sel value={activeId} onChange={v => { setActiveId(v); setDelArmed(false); }} options={scenarios.map(s => ({ v: s.id, l: s.name }))} />
          <button className="sbtn" onClick={newScenario}>+ New</button>
          <button className="sbtn" onClick={dupScenario}>Duplicate</button>
          <button className="sbtn" onClick={startRename}>Rename</button>
          <button className="sbtn" onClick={onDeleteClick} disabled={scenarios.length <= 1} style={delArmed ? { borderColor: '#e0584a', color: '#e0584a' } : {}}>{delArmed ? 'Confirm delete?' : 'Delete'}</button></>}
          <Sel value="" onChange={applyPreset} options={[{ v: '', l: '+ Preset (vs base) \u25be' }, ...PRESETS.map(p => ({ v: p.id, l: p.name }))]} />
          <Sel value="" onChange={applyPresetStack} options={[{ v: '', l: '\u2295 Stack on ' + (active.id === 's1' ? 'base' : '\u201c' + active.name + '\u201d') + ' \u25be' }, ...PRESETS.map(p => ({ v: p.id, l: '+ ' + p.name }))]} />
          <button className="sbtn" onClick={saveNow} title="Save all scenarios to this browser — they persist across reloads and code updates" style={dirty ? { borderColor: '#f5b21a', color: '#f5b21a' } : {}}>💾 Save{dirty ? ' •' : ''}</button>
          <span className="scencount" title={savedAt ? 'Last saved ' + new Date(savedAt).toLocaleString() : 'Not yet saved this session'}>{!lsOK ? 'storage off' : dirty ? 'unsaved changes' : savedAt ? 'saved ' + new Date(savedAt).toLocaleTimeString([], { hour: '2-digit', minute: '2-digit' }) : 'auto-loaded'}</span>
          <span className="scencount">{scenarios.length} saved</span>
        </div>
      </header>

      <nav className="tabs">
        {tabs.map(([k, l]) => <button key={k} className={'tab' + (tab === k ? ' on' : '')} onClick={() => setTab(k)}>{l}</button>)}
      </nav>

      {(() => {
        const inputTabs = new Set(['detail', 'equip', 'burn', 'own', 'util', 'sites', 'man', 'rates', 'io']);
        const barBase = { display: 'flex', alignItems: 'center', gap: 8, padding: '7px 14px', margin: '0 0 2px', fontSize: 12.5, flexWrap: 'wrap' };
        if (tab === 'compare') return <div style={{ ...barBase, background: '#1d1a14', borderLeft: '3px solid #9080a8' }}><span style={{ color: '#8a8170' }}>Comparing two scenarios — choose <b>Baseline</b> and <b>Compare</b> in the panel below. These selectors do <b>not</b> change the editable scenario, which stays <b style={{ color: '#e8dcc0' }}>{active.name}</b>.</span></div>;
        const editing = inputTabs.has(tab);
        return <div style={{ ...barBase, background: '#1d1a14', borderLeft: '3px solid ' + (editing ? '#f5b21a' : '#5b8fb0') }}>
          <span>{editing ? '✏️ Editing' : '👁 Showing'}: <b style={{ color: '#e8dcc0' }}>{active.name}</b></span>
          {editing && <span style={{ color: '#8a8170' }}>— edits on this tab change <b>this scenario only</b>; switch the active scenario with the <b>SCENARIO</b> selector above.</span>}
        </div>;
      })()}

      <main className="body">
        {(tab === 'results' || tab === 'ops') && (<>
          {tab === 'results' && (<>
          {results.missingBurn.length > 0 && <div className="warn">No fuel burn rate defined for: {results.missingBurn.map(id => codeById[id]).join(', ')} — those units show zero fuel. Add rows on the Production & Fuel tab.</div>}

          <Panel title="P&L — fleet, annual">
            <div className="stats">
              <Stat label="Revenue" value={usdM(results.totals.revenue)} sub={results.totals.bcm > 0 ? usd2(results.totals.revenue / results.totals.bcm) + ' / BCM (incl. fuel)' : 'per year'} big />
              <Stat label="Total cost" value={usdM(results.totals.cost)} sub={results.totals.bcm > 0 ? usd2(results.totals.cost / results.totals.bcm) + ' / BCM' : 'per year'} />
              <Stat label="Gross profit" value={usdM(results.totals.margin)} sub="revenue − cost" />
              <Stat label="Gross margin" value={results.totals.revenue > 0 ? (results.totals.margin / results.totals.revenue * 100).toFixed(1) + '%' : '—'} sub="of revenue" />
            </div>
            <div className="note">Revenue = production (BCM × $/BCM){results.totals.fuelClaim > 0 ? ' + fuel reimbursement ' + usdM(results.totals.fuelClaim) : ''}. Cost is all-in O&O including all fuel. {results.totals.anyReimbursable ? 'Fuel is reimbursable at some sites/pits: the contractor pays ' + usdM(results.totals.fuelReimbursable) + ' of eligible fuel and claims back ' + usdM(results.totals.fuelClaim) + (results.totals.fuelUnclaimed > 0 ? ', eating ' + usdM(results.totals.fuelUnclaimed) + ' of over-benchmark consumption' : ' (within benchmark)') + '.' : 'Set sites/pits to reimbursable on Sites & Allocation to model fuel claims.'} Fleet-wide; BCM counted at the loading tool only.</div>
          </Panel>

          {results.totals.throttle < 1 && <div className="warn">Production throttled to quota: capacity {num(Math.round(results.totals.capacityBcm))} BCM/yr → target {num(Math.round(results.totals.targetBcm))} BCM/yr ({(results.totals.throttle * 100).toFixed(0)}% utilisation). Variable costs (fuel, variable R&M) fall with volume; fixed costs — straight-line depreciation, manpower, overhead, and the fixed share of R&M — do not, so cost/BCM rises (operating deleverage / fixed-cost trap).</div>}

          <div className="stats">
            <Stat label={results.totals.throttle < 1 ? 'BCM moved (capped)' : 'BCM moved'} value={num(results.totals.bcm)} sub={results.totals.throttle < 1 ? 'capacity ' + num(Math.round(results.totals.capacityBcm)) : 'bank m³ / yr'} />
            <Stat label="Revenue per BCM" value={results.totals.bcm > 0 ? usd2(results.totals.revenue / results.totals.bcm) : '—'} sub={results.totals.fuelClaim > 0 ? 'incl. fuel · OB ' + usd2(results.totals.revenueProd / results.totals.bcm) : 'OB rate'} />
            <Stat label="Cost per BCM" value={results.totals.bcm > 0 ? usd2(results.totals.cost / results.totals.bcm) : '—'} sub="all-in O&O" />
            <Stat label="Cost per SMU hr" value={results.totals.smu > 0 ? usd(results.totals.cost / results.totals.smu) : '—'} sub="blended" />
          </div>
          </>)}

          {tab === 'ops' && (<>
          <Panel title="Fleet composition — by model">
            <div className="scrollx">
            <table className="tbl">
              <thead><tr><th>Model</th><th>Category</th><th>Class</th><th className="r">Units</th><th className="r">SMU/yr ea.</th><th className="r">Productivity BCM/hr</th><th className="r">Excess (standby)</th><th className="r">PA %</th><th className="r">UA %</th></tr></thead>
              <tbody>
                {fleetComp.map(r => <tr key={r.id}><td className="b">{r.code}</td><td className="mut">{r.cat}</td><td>{r.cls}</td><td className="r">{r.count}</td><td className="r">{num(Math.round(r.smu))}</td><td className="r">{r.prod > 0 ? <span title={r.prodHaul ? 'Hauling productivity from the truck cycle model' : 'Loading productivity'}>{num(Math.round(r.prod))}{r.prodHaul ? <span className="mut" style={{ fontSize: 10 }}> haul</span> : ''}</span> : <span className="mut">—</span>}</td><td className="r b" style={{ color: r.excess >= 0.5 ? '#e0584a' : undefined }}>{r.excess >= 0.5 ? Math.round(r.excess) : <span className="mut">—</span>}</td><td className="r">{r.pa.toFixed(1)}%</td><td className="r">{r.ua.toFixed(1)}%</td></tr>)}
                <tr><td className="b">Total</td><td /><td /><td className="r b">{fleetComp.reduce((s, r) => s + r.count, 0)}</td><td /><td /><td className="r b">{(() => { const e = fleetComp.reduce((s, r) => s + r.excess, 0); return e >= 0.5 ? Math.round(e) : '—'; })()}</td><td /><td /></tr>
              </tbody>
            </table>
            </div>
            <div className="note">Equipment population by model. <b>SMU/yr ea.</b> is engine-on hours per machine (Ready + Idle); of which only Ready hours produce BCM. <b>Productivity</b> is BCM/hr — loading rate for excavators, and hauling rate (from the truck cycle model) for trucks. <b>Excess (standby)</b> is units beyond what the haul/production needs that sit on standby: trucks when over-supplied for the haul, and excavators/support when production is capped by an OB target or RKAB quota. PA / UA are annual physical availability and use-of-availability for that model.</div>
          </Panel>
          </>)}

          {tab === 'results' && (<>
          <div className="rowtop">
            <div className="filter">SLICE (charts below) <Sel value={siteFilter} onChange={setSiteFilter} options={siteOpts} /></div>
          </div>

          <Panel title="Monthly cost by category vs revenue">
            <div className="scrollx">
            <div style={{ minWidth: 720 }}>
            <ResponsiveContainer width="100%" height={300}>
              <ComposedChart data={series.rows} margin={{ top: 8, right: 12, left: 8, bottom: 0 }}>
                <CartesianGrid stroke="#332c22" vertical={false} />
                <XAxis dataKey="mo" tick={{ fill: '#968b78', fontSize: 11 }} axisLine={{ stroke: '#332c22' }} tickLine={false} interval={0} />
                <YAxis tickFormatter={v => '$' + (v / 1e6).toFixed(1) + 'M'} tick={{ fill: '#968b78', fontSize: 11 }} axisLine={false} tickLine={false} width={44} />
                <Tooltip content={<TT />} cursor={{ fill: '#ffffff08' }} />
                {Object.keys(CAT_LABELS).map(k => <Bar key={k} dataKey={k} stackId="a" fill={CAT_COLORS[k]} />)}
                <Line type="monotone" dataKey="revenue" name="Revenue" stroke="#e8e2d4" strokeWidth={2.5} dot={{ r: 2, fill: '#e8e2d4' }} />
              </ComposedChart>
            </ResponsiveContainer>
            </div>
            </div>
            <Legenda />
            <div className="note" style={{ marginTop: 4 }}>Stacked bars are monthly cost by category; the <b>white line is total revenue</b> (production + fuel reimbursement). Where the line sits above the stack, the month is in the black — the gap is the monthly margin.</div>
          </Panel>

          <Panel title="Cost structure (annual)">
            <div className="catbars">
              <div className="catrow hdr"><span className="catname mut">category</span><div /><span className="catval mut">cost</span><span className="catpct mut">share</span><span className="catbcm mut">$/BCM</span></div>
              {Object.keys(CAT_LABELS).map(k => {
                const pct = series.tot[k] / series.tot.grand * 100;
                return <div key={k} className="catrow">
                  <span className="catname"><i style={{ background: CAT_COLORS[k] }} />{CAT_LABELS[k]}</span>
                  <div className="bartrack"><div className="barfill" style={{ width: pct + '%', background: CAT_COLORS[k] }} /></div>
                  <span className="catval">{usdM(series.tot[k])}</span>
                  <span className="catpct">{pct.toFixed(1)}%</span>
                  <span className="catbcm">{series.tot.bcm > 0 ? usd2(series.tot[k] / series.tot.bcm) : '—'}</span>
                </div>;
              })}
              <div className="catrow tot"><span className="catname">TOTAL</span><div /><span className="catval">{usdM(series.tot.grand)}</span><span className="catpct">100%</span><span className="catbcm">{series.tot.bcm > 0 ? usd2(series.tot.grand / series.tot.bcm) : '—'}</span></div>
            </div>
            <div className="note">$/BCM is each category's cost divided by bank volume moved in this slice. PM downtime across the fleet: {num(results.totals.pmDt)} machine-hours/yr (scheduled services). {results.totals.aux && results.totals.aux.total > 0 ? <>Includes the <b>ancillary / support fleet</b> (fuel & service trucks, LVs, manhaul, gensets, dewatering pumps) — folded into the categories above: fuel {usdM(results.totals.aux.fuel)}, owning (rental) {usdM(results.totals.aux.own)}, R&M {usdM(results.totals.aux.rm)}, totalling {usdM(results.totals.aux.total)} ({(results.totals.aux.total / results.totals.cost * 100).toFixed(0)}% of cost). Set the shares on the Rates tab.</> : ''}</div>
          </Panel>

          <Panel title="Cost per BCM — by bucket">
            <table className="tbl">
              <thead><tr><th>Cost bucket</th><th className="r">USD / BCM</th></tr></thead>
              <tbody>
                {Object.keys(CAT_LABELS).map(k => <tr key={k}><td><i className="sw" style={{ background: CAT_COLORS[k] }} />{CAT_LABELS[k]}</td><td className="r">{series.tot.bcm > 0 ? usd2(series.tot[k] / series.tot.bcm) : '—'}</td></tr>)}
                <tr><td className="b">Total cost / BCM</td><td className="r b">{series.tot.bcm > 0 ? usd2(series.tot.grand / series.tot.bcm) : '—'}</td></tr>
                <tr><td className="mut">Revenue / BCM (OB rate, incl. fuel reimb.)</td><td className="r mut">{series.tot.bcm > 0 ? usd2(results.totals.revenue / results.totals.bcm) : '—'}</td></tr>
              </tbody>
            </table>
            <div className="note">Each bucket's cost ÷ BCM moved in this slice (non-production is embedded in fuel, RM and owning). Total is the all-in cost per bank cubic metre; the revenue line is the blended rate earned per BCM.</div>
          </Panel>
          </>)}

          {tab === 'ops' && (<>
          {(() => {
            const av = availScope === 'fleet' ? { months: results.availMonthly, yr: results.availYr }
              : availScope.startsWith('cls:') ? (results.availClass[availScope.slice(4)] || { months: results.availMonthly, yr: results.availYr })
                : availScope.startsWith('mdl:') ? (results.availModel[availScope.slice(4)] || { months: results.availMonthly, yr: results.availYr })
                : (results.availPit[availScope.slice(4)] || { months: results.availMonthly, yr: results.availYr });
            const prodMids = Object.keys(results.availModel).filter(mid => { const m = data.models.find(x => x.id === mid); return m && m.classification === 'Production'; });
            const otherMids = Object.keys(results.availModel).filter(mid => !prodMids.includes(mid));
            const mdlOpt = mid => ({ v: 'mdl:' + mid, l: 'Model — ' + ((data.models.find(x => x.id === mid) || {}).code || mid) });
            const scopeOpts = [...prodMids.map(mdlOpt), { v: 'fleet', l: 'Whole fleet' },
              ...Object.keys(results.availClass).map(c => ({ v: 'cls:' + c, l: 'Class — ' + c })),
              ...otherMids.map(mdlOpt),
              ...data.pits.map(p => ({ v: 'pit:' + p.id, l: 'Pit — ' + (data.sites.find(s => s.id === p.siteId) || {}).name + ' / ' + p.name }))];
            return (
              <Panel title="Availability — PA / UA / EU by month" action={<Sel value={availScope} onChange={setAvailScope} options={scopeOpts} />}>
                <div className="stats">
                  <Stat label="Physical Availability" value={av.yr.pa.toFixed(1) + '%'} sub="uptime ÷ total time" big />
                  <Stat label="Use of Availability" value={av.yr.ua.toFixed(1) + '%'} sub="operating ÷ available" />
                  <Stat label="Effective Utilization" value={av.yr.eu.toFixed(1) + '%'} sub="operating ÷ total = PA × UA" />
                  <Stat label="Operating hrs" value={num(av.yr.ready + av.yr.idle)} sub="Ready + Idle / yr" />
                </div>
                <div className="scrollx" style={{ marginTop: 8 }}>
                <div style={{ height: 220, minWidth: 720 }}>
                  <ResponsiveContainer width="100%" height="100%">
                    <LineChart data={MONTHS.map((mo, i) => ({ mo, PA: +av.months[i].pa.toFixed(1), UA: +av.months[i].ua.toFixed(1), EU: +av.months[i].eu.toFixed(1) }))} margin={{ top: 6, right: 12, bottom: 0, left: -18 }}>
                      <CartesianGrid stroke="#2a241b" vertical={false} />
                      <XAxis dataKey="mo" tick={{ fill: '#9a8f7d', fontSize: 11 }} interval={0} />
                      <YAxis domain={[0, 100]} tick={{ fill: '#9a8f7d', fontSize: 11 }} unit="%" />
                      <Tooltip contentStyle={{ background: '#16130d', border: '1px solid #332c22', fontSize: 12 }} formatter={v => v + '%'} />
                      <Legend wrapperStyle={{ fontSize: 11 }} />
                      <Line type="monotone" dataKey="PA" stroke="#7fb069" strokeWidth={2} dot={false} />
                      <Line type="monotone" dataKey="UA" stroke="#f5b21a" strokeWidth={2} dot={false} />
                      <Line type="monotone" dataKey="EU" stroke="#5b8fb0" strokeWidth={2} dot={false} />
                    </LineChart>
                  </ResponsiveContainer>
                </div>
                </div>
                {prodMids.length > 0 && <div className="scrollx" style={{ marginTop: 8 }}>
                  <table className="tbl">
                    <thead><tr><th>Production model (annual)</th><th className="r">Units</th><th className="r">PA %</th><th className="r">UA %</th><th className="r">EU %</th></tr></thead>
                    <tbody>{prodMids.map(mid => { const m = data.models.find(x => x.id === mid); const a = results.availModel[mid].yr; const cnt = data.units.filter(u => u.modelId === mid).length; const sel = availScope === 'mdl:' + mid; return <tr key={mid} onClick={() => setAvailScope('mdl:' + mid)} style={{ cursor: 'pointer', background: sel ? '#1f1b14' : undefined }}><td className="b">{m ? m.code : mid}{m ? <span className="mut" style={{ fontWeight: 400 }}> · {m.category}</span> : ''}</td><td className="r">{cnt}</td><td className="r">{a.pa.toFixed(1)}%</td><td className="r b" style={{ color: a.ua < 45 ? '#e0584a' : (a.ua > 75 ? '#7fb069' : undefined) }}>{a.ua.toFixed(1)}%</td><td className="r">{a.eu.toFixed(1)}%</td></tr>; })}</tbody>
                  </table>
                </div>}
                <div className="note"><b>PA</b> (Physical Availability) = (total − maintenance downtime) ÷ total time. It is <b>driven by the bottom-up PM schedule</b>: scheduled downtime is the actual tasks due that month (lumpy by age and which rebuilds fall due), and unscheduled-breakdown downtime is the <b>same provision that drives R&M cost</b> — total maintenance downtime = scheduled × (1 + repair uplift) — so one parameter governs both unscheduled cost and unscheduled hours (toggle off on the Rates tab to revert to a flat reserve). Older, rebuild-heavy units therefore sit lower on PA. <b>UA</b> = operating ÷ available (drops when units stand by for surplus/quota). <b>EU</b> = PA × UA. The table breaks the year down by production model — click a row to chart it. Built from Ready/Standby/Down hours; drive the inputs on the Equipment &amp; PM and Rates tabs.</div>
              </Panel>
            );
          })()}

          {(() => {
            const H = results.totals.haul; if (!H) return null;
            const cyc = [['Spot at loader', H.spot.spotLoad], ['Loading (loader-paired)', H.loadMin], ['Travel loaded', H.travLoaded], ['Spot at dump', H.spot.spotDump], ['Dumping', H.spot.dump], ['Travel empty', H.travEmpty], ['Queue / wait', H.spot.queue]];
            const surplus = H.trucksExcess >= 1;
            return (
              <Panel title="Haulage — loader / hauler match & truck sizing">
                <div className="note" style={{ marginTop: 0 }}>OB target volume, haul distance, payload, speeds and cycle times are set on the <b>Production &amp; Fuel</b> tab. Results below reflect those inputs.</div>
                <div className="stats">
                  <Stat label="Trucks per excavator" value={H.trucksPerLoader.toFixed(1)} sub={'avg · ' + H.cycleMin.toFixed(1) + ' min cycle'} big />
                  <Stat label="Truck productivity" value={num(Math.round(H.pTruck)) + ' BCM/hr'} sub={'avg ' + H.dist.toFixed(1) + ' km · payload ' + H.payload + ' BCM'} />
                  <Stat label={surplus ? 'Surplus trucks (avg)' : (H.truckLimited ? 'Trucks short' : 'Trucks matched')} value={surplus ? '+' + Math.round(H.trucksExcess) : (H.truckLimited ? 'short' : 'OK')} sub={Math.round(H.trucksNeeded) + ' needed / ' + H.nTrucks + ' owned'} />
                  <Stat label="Surplus excavators (avg)" value={H.loadersExcess >= 0.5 ? '+' + Math.round(H.loadersExcess) : (H.capped ? '<1' : '0')} sub={H.capped ? Math.round(H.loadersNeeded) + ' needed / ' + H.nLoaders + ' owned · capped' : 'all ' + H.nLoaders + ' working'} />
                </div>
                <div className="scrollx" style={{ marginBottom: 10 }}>
                  <table className="tbl"><thead><tr><th>By month</th>{MONTHS.map(mo => <th key={mo} className="r">{mo}</th>)}</tr></thead>
                    <tbody>
                      <tr><td>Haul distance (km)</td>{H.monthly.map((x, m) => <td key={m} className="r b">{x.dist.toFixed(1)}</td>)}</tr>
                      <tr><td className="mut">Truck prod (BCM/hr)</td>{H.monthly.map((x, m) => <td key={m} className="r mut">{Math.round(x.pTruck)}</td>)}</tr>
                      <tr><td className="mut">Trucks needed / owned</td>{H.monthly.map((x, m) => <td key={m} className="r mut">{Math.round(x.trucksNeeded)}</td>)}</tr>
                      <tr><td>Truck surplus (standby)</td>{H.monthly.map((x, m) => <td key={m} className="r b" style={{ color: x.trucksExcess >= 1 ? '#e0584a' : '#7fb069' }}>{x.truckDeploy >= 0.999 && x.excDeploy < 0.999 ? 'lim' : Math.round(x.trucksExcess)}</td>)}</tr>
                      <tr><td className="mut">Excavators needed / owned</td>{H.monthly.map((x, m) => <td key={m} className="r mut">{Math.round(x.loadersNeeded)}</td>)}</tr>
                      <tr><td>Excavator surplus (standby)</td>{H.monthly.map((x, m) => <td key={m} className="r b" style={{ color: x.loadersExcess >= 0.5 ? '#e0584a' : '#7fb069' }}>{x.loadersExcess >= 0.5 ? Math.round(x.loadersExcess) : 0}</td>)}</tr>
                    </tbody>
                  </table>
                </div>
                <div className="grid2">
                  <div className="scrollx">
                    <table className="tbl"><thead><tr><th>Cycle element</th><th className="r">Minutes</th><th className="r">Share</th></tr></thead>
                      <tbody>{cyc.map(([l, v], i) => <tr key={i}><td>{l}</td><td className="r">{v.toFixed(2)}</td><td className="r mut">{(v / H.cycleMin * 100).toFixed(0)}%</td></tr>)}</tbody>
                      <tfoot><tr className="ftot"><td>Total cycle</td><td className="r b">{H.cycleMin.toFixed(2)}</td><td className="r mut">100%</td></tr></tfoot>
                    </table>
                  </div>
                  <div className="scrollx">
                    <table className="tbl"><thead><tr><th>Model</th><th className="r">Units</th><th className="r">PA</th><th className="r">UA</th><th className="r">Standby hrs</th><th>Note</th></tr></thead>
                      <tbody>{Object.keys(results.availModel).map(mid => { const m = data.models.find(x => x.id === mid); const a = results.availModel[mid].yr; const cnt = data.units.filter(u => u.modelId === mid).length; const isTk = /oht|truck|hauler|dump|prime mover/i.test(m ? m.category : ''); return <tr key={mid}><td>{m ? m.code : mid}</td><td className="r">{cnt}</td><td className="r">{a.pa.toFixed(0)}%</td><td className="r b" style={{ color: a.ua < 45 ? '#e0584a' : (a.ua > 75 ? '#7fb069' : undefined) }}>{a.ua.toFixed(0)}%</td><td className="r mut">{num(Math.round(a.standby))}</td><td className="mut" style={{ fontSize: 11 }}>{isTk && surplus ? ('~' + Math.round(H.trucksExcess) + ' parked → standby') : (isTk && H.truckLimited ? 'fully worked' : '—')}</td></tr>; })}</tbody>
                    </table>
                  </div>
                </div>
                <div className="note">A truck's cycle (spot → load → haul → spot → dump → return → queue) sets its productivity (avg {num(Math.round(H.pTruck))} BCM/hr at avg {H.dist.toFixed(1)} km, varying month to month); loading time is set by the excavator it's paired with ({num(Math.round(H.loaderProd))} BCM/hr). Matching the loaders needs <b>{H.trucksPerLoader.toFixed(1)} trucks each</b> → ~{Math.round(H.trucksNeeded)} of the {H.nTrucks} owned, leaving ~{Math.round(H.trucksExcess)} on standby. {H.capped ? <>Production is <b>capped</b> (OB target / RKAB quota below capacity), so the excavators run at {(H.excDeploy * 100).toFixed(0)}% too — about <b>{Math.round(H.loadersExcess)}</b> of {H.nLoaders} excavators (and a matching share of support gear) sit on standby alongside the surplus trucks. Standby units stop burning fuel and accruing R&M but still carry ownership cost.</> : <>All {H.nLoaders} excavators are fully deployed (production is not capped); only surplus trucks stand by. If you cut the OB target or apply an RKAB quota, excavators would join them on standby — see the excavator-surplus row above.</>}</div>
              </Panel>
            );
          })()}

          {(() => {
            // Cross-check: does the availability model's flat scheduled-maintenance assumption line up with the lumpy bottom-up PM schedule?
            const pmDtMo = MONTHS.map((_, m) => { let s = 0; for (const uid in results.byUnitMonth) s += results.byUnitMonth[uid][m].pmDt; return s; });
            const assumedMo = MONTHS.map((_, m) => {
              const calH = daysInMonth(data.year, m) * 24; let s = 0;
              for (const p of data.pits) { const sheet = data.util && data.util[p.id] && data.util[p.id][data.year]; if (!sheet) continue; let n = 0; for (const a of data.allocations) if (a.pitId === p.id) n++; s += (sheet.schedMaintPct || 0) * calH * n; }
              return s;
            });
            const totA = assumedMo.reduce((a, b) => a + b, 0), totS = pmDtMo.reduce((a, b) => a + b, 0);
            const mx = Math.max(...assumedMo, ...pmDtMo, 1);
            const ratios = pmDtMo.map((s, m) => assumedMo[m] > 0 ? s / assumedMo[m] : 0);
            const lo = Math.min(...ratios.filter(x => x > 0)), hi = Math.max(...ratios);
            return (
              <Panel title="PM schedule downtime — basis of Physical Availability">
                <div className="scrollx">
                  <table className="tbl" style={{ minWidth: 640 }}>
                    <thead><tr><th>Month</th><th className="r">Old flat reserve (h)</th><th className="r">Schedule actually needs (h)</th><th className="r">vs reserve</th><th>Shape</th></tr></thead>
                    <tbody>
                      {MONTHS.map((mo, m) => <tr key={m}><td>{mo}</td><td className="r mut">{num(Math.round(assumedMo[m]))}</td><td className="r b">{num(Math.round(pmDtMo[m]))}</td><td className="r" style={{ color: ratios[m] > 1 ? '#e0584a' : '#7fb069' }}>{(ratios[m] * 100).toFixed(0)}%</td><td><div style={{ position: 'relative', height: 12, background: '#1c1812', borderRadius: 2 }}><div style={{ position: 'absolute', height: '100%', width: (assumedMo[m] / mx * 100) + '%', background: '#3a4a2e', borderRadius: 2 }} /><div style={{ position: 'absolute', height: '100%', width: (pmDtMo[m] / mx * 100) + '%', background: '#f5b21a', borderRadius: 2, opacity: 0.85 }} /></div></td></tr>)}
                    </tbody>
                    <tfoot><tr className="ftot"><td>Year</td><td className="r mut">{num(Math.round(totA))}</td><td className="r b">{num(Math.round(totS))}</td><td className="r b">{totA > 0 ? (totS / totA * 100).toFixed(0) : '—'}%</td><td className="mut" style={{ fontSize: 11 }}>amber = schedule · green = old flat reserve</td></tr></tfoot>
                  </table>
                </div>
                <div className="note">PA is now <b>driven by this bottom-up PM schedule</b> (toggle on the Rates tab). The schedule is <b>lumpy</b> — it needs between {(lo * 100).toFixed(0)}% and {(hi * 100).toFixed(0)}% of the old flat reserve depending on which major components fall due, swinging ~{(hi / lo).toFixed(1)}× across the year — so PA dips in heavy-rebuild months and is lower for older units. The green bar shows the previous flat reserve for reference. Unscheduled-breakdown downtime is added on top as <b>{((data.rates.repairUplift ?? 0.4) * 100).toFixed(0)}% of the scheduled hours</b> — the same {((data.rates.repairUplift ?? 0.4) * 100).toFixed(0)}% repair uplift that drives unscheduled R&M <i>cost</i> — so a single parameter governs both unscheduled cost and unscheduled downtime.</div>
              </Panel>
            );
          })()}

          <div className="grid2">
            <Panel title="Cost per SMU hr — production models">
              <ResponsiveContainer width="100%" height={240}>
                <BarChart data={byModel} layout="vertical" margin={{ top: 4, right: 16, left: 8, bottom: 4 }}>
                  <CartesianGrid stroke="#332c22" horizontal={false} />
                  <XAxis type="number" tickFormatter={v => '$' + v.toFixed(0)} tick={{ fill: '#968b78', fontSize: 11 }} axisLine={false} tickLine={false} />
                  <YAxis type="category" dataKey="name" tick={{ fill: '#cdc4b2', fontSize: 11 }} width={78} axisLine={false} tickLine={false} />
                  <Tooltip content={<TT money />} cursor={{ fill: '#ffffff08' }} />
                  <Bar dataKey="perHr" fill="#f5b21a" radius={[0, 3, 3, 0]} />
                </BarChart>
              </ResponsiveContainer>
              <div className="note">Production equipment only (haul trucks + big excavators). Direct cost (excl. manpower &amp; major rebuilds), USD / SMU hr, high to low.</div>
            </Panel>

            <Panel title="Production fleet by site">
              <ResponsiveContainer width="100%" height={240}>
                <AreaChart data={prodFleet.area} margin={{ top: 8, right: 8, left: 8, bottom: 0 }}>
                  <CartesianGrid stroke="#332c22" vertical={false} />
                  <XAxis dataKey="mo" tick={{ fill: '#968b78', fontSize: 11 }} axisLine={{ stroke: '#332c22' }} tickLine={false} />
                  <YAxis tick={{ fill: '#968b78', fontSize: 11 }} axisLine={false} tickLine={false} width={24} allowDecimals={false} />
                  <Tooltip content={<TT count />} cursor={{ stroke: '#f5b21a', strokeWidth: 1 }} />
                  {prodFleet.sites.map((name, i) => <Area key={name} type="stepAfter" dataKey={name} stackId="f" stroke={['#f5b21a', '#5b8fb0', '#7fb069', '#c98a12', '#9a7bd0', '#5aa17f'][i % 6]} fill={['#f5b21a', '#5b8fb0', '#7fb069', '#c98a12', '#9a7bd0', '#5aa17f'][i % 6]} fillOpacity={0.25} />)}
                  <Legend wrapperStyle={{ fontSize: 11, color: '#968b78' }} />
                </AreaChart>
              </ResponsiveContainer>
              <div className="note">Production units only (haul trucks + big excavators), active per month.</div>
            </Panel>
          </div>

          <Panel title="Production fleet mix — excavators vs haul trucks by site">
            <ResponsiveContainer width="100%" height={260}>
              <BarChart data={prodFleet.cluster} margin={{ top: 8, right: 12, left: 8, bottom: 0 }}>
                <CartesianGrid stroke="#332c22" vertical={false} />
                <XAxis dataKey="site" tick={{ fill: '#968b78', fontSize: 11 }} axisLine={{ stroke: '#332c22' }} tickLine={false} />
                <YAxis allowDecimals={false} tick={{ fill: '#968b78', fontSize: 11 }} axisLine={false} tickLine={false} width={28} />
                <Tooltip content={<TT count />} cursor={{ fill: '#ffffff08' }} />
                <Legend wrapperStyle={{ fontSize: 11, color: '#968b78' }} />
                <Bar dataKey="Excavator" fill="#5b8fb0" radius={[3, 3, 0, 0]} />
                <Bar dataKey="Hauler" fill="#f5b21a" radius={[3, 3, 0, 0]} />
              </BarChart>
            </ResponsiveContainer>
            <div className="note">Active production units in {data.year}: excavators (loading tools) vs haul trucks per site. The loader-to-truck balance is the match-factor lever — too few trucks starves the excavator; too many queue.</div>
          </Panel>

          <Panel title="Cost by classification (Production / Support / Auxiliary)">
            <table className="tbl">
              <thead><tr><Th id="cl" sort={byClassSort} onSort={byClassSortOn}>Classification</Th><Th id="units" sort={byClassSort} onSort={byClassSortOn} cls="r">Units</Th><Th id="smu" sort={byClassSort} onSort={byClassSortOn} cls="r">Total SMU/yr</Th><Th id="cost" sort={byClassSort} onSort={byClassSortOn} cls="r">Direct cost</Th><Th id="pct" sort={byClassSort} onSort={byClassSortOn} cls="r">% of direct</Th><Th id="perHr" sort={byClassSort} onSort={byClassSortOn} cls="r">Cost/SMU hr</Th></tr></thead>
              <tbody>
                {sortRows(byClass, byClassSort, { cl: c => c.cl, units: c => c.units, smu: c => c.smu, cost: c => c.cost, pct: c => c.pct, perHr: c => c.perHr }).map(c => <tr key={c.cl}>
                  <td><span className="catname"><i style={{ background: CLASS_COLORS[c.cl] || '#888' }} />{c.cl}</span></td>
                  <td className="r">{c.units}</td><td className="r">{num(c.smu)}</td><td className="r">{usdM(c.cost)}</td><td className="r">{c.pct.toFixed(1)}%</td><td className="r b">{c.perHr > 0 ? usd(c.perHr) : '—'}</td>
                </tr>)}
              </tbody>
            </table>
            <div className="note">Direct cost = fuel + PM + repair (excludes manpower). Gensets running continuously can give Auxiliary an outsize fuel bill.</div>
          </Panel>

          <Panel title="Manpower — peak headcount & cost by role (project)">
            <table className="tbl">
              <thead><tr><Th id="role" sort={roleSort} onSort={roleSortOn}>Role</Th><Th id="hc" sort={roleSort} onSort={roleSortOn} cls="r">Peak headcount</Th><Th id="cost" sort={roleSort} onSort={roleSortOn} cls="r">Annual cost</Th><Th id="pct" sort={roleSort} onSort={roleSortOn} cls="r">% of manpower</Th></tr></thead>
              <tbody>
                {sortRows(ROLE_ORDER.map(r => ({ r, hc: results.manpower.roleHeadPeak[r] || 0, c: results.manpower.roleAnnualCost[r] || 0 })), roleSort, { role: x => ROLE_LABELS[x.r], hc: x => x.hc, cost: x => x.c, pct: x => x.c }).map(({ r, hc, c }) => <tr key={r}><td>{ROLE_LABELS[r]}</td><td className="r">{hc}</td><td className="r">{usdM(c)}</td><td className="r">{(c / results.totals.manpower * 100).toFixed(1)}%</td></tr>)}
                <tr className="totrow"><td>TOTAL</td><td className="r">{ROLE_ORDER.reduce((a, r) => a + (results.manpower.roleHeadPeak[r] || 0), 0)}</td><td className="r">{usdM(results.totals.manpower)}</td><td className="r">100%</td></tr>
              </tbody>
            </table>
          </Panel>

          <Panel title="Total cost by unit (annual)">
            <div className="scrollx">
              <table className="tbl">
                <thead><tr><Th id="asset" sort={unitSort} onSort={unitSortOn}>Asset</Th><Th id="model" sort={unitSort} onSort={unitSortOn}>Model</Th><Th id="type" sort={unitSort} onSort={unitSortOn}>Type</Th><Th id="smu" sort={unitSort} onSort={unitSortOn} cls="r">SMU/yr</Th><Th id="bcm" sort={unitSort} onSort={unitSortOn} cls="r">BCM/yr</Th><Th id="rev" sort={unitSort} onSort={unitSortOn} cls="r">Revenue</Th><Th id="f" sort={unitSort} onSort={unitSortOn} cls="r">Fuel</Th><Th id="p" sort={unitSort} onSort={unitSortOn} cls="r">PM</Th><Th id="rp" sort={unitSort} onSort={unitSortOn} cls="r">Repair</Th><Th id="ow" sort={unitSort} onSort={unitSortOn} cls="r">Own/Rent</Th><Th id="t" sort={unitSort} onSort={unitSortOn} cls="r">Total cost</Th><Th id="perHr" sort={unitSort} onSort={unitSortOn} cls="r">Cost/SMU hr</Th></tr></thead>
                <tbody>
                  {pageSlice(resultsUnitOrder, unitPage, unitPgSize).map(r => <tr key={r.u.id}><td><button className="linkid" onClick={() => { setDetailUnit(r.u.id); setTab('detail'); }} title="View cost detail">{r.u.assetNo}</button></td><td className="mut">{r.model}</td><td className="mut">{r.type}</td><td className="r">{num(r.s)}</td><td className="r">{r.bcm > 0 ? (r.isTruck ? <span className="mut" title="BCM hauled (same material as production — not added to the fleet total)">{num(Math.round(r.bcm))}</span> : num(Math.round(r.bcm))) : '—'}</td><td className="r">{r.rev > 0 ? usdK(r.rev) : '—'}</td><td className="r">{usdK(r.f)}</td><td className="r">{usdK(r.p)}</td><td className="r">{usdK(r.rp)}</td><td className="r">{usdK(r.ow)}</td><td className="r b">{usdK(r.t)}</td><td className="r">{r.perHr != null ? usd(r.perHr) : '\u2014'}</td></tr>)}
                </tbody>
                <tfoot>
                  {(() => { const T = resultsUnitOrder.reduce((a, r) => { a.s += r.s; if (!r.isTruck) a.bcm += r.bcm; a.rev += r.rev; a.f += r.f; a.p += r.p; a.rp += r.rp; a.ow += r.ow; a.t += r.t; return a; }, { s: 0, bcm: 0, rev: 0, f: 0, p: 0, rp: 0, ow: 0, t: 0 }); return (
                    <tr className="totrow"><td className="b">TOTAL ({resultsUnitOrder.length})</td><td /><td /><td className="r b">{num(Math.round(T.s))}</td><td className="r b">{T.bcm > 0 ? num(Math.round(T.bcm)) : '—'}</td><td className="r b">{T.rev > 0 ? usdK(T.rev) : '—'}</td><td className="r b">{usdK(T.f)}</td><td className="r b">{usdK(T.p)}</td><td className="r b">{usdK(T.rp)}</td><td className="r b">{usdK(T.ow)}</td><td className="r b">{usdK(T.t)}</td><td className="r b">{T.s > 0 ? usd(T.t / T.s) : '—'}</td></tr>
                  ); })()}
                </tfoot>
              </table>
            </div>
            <Pager total={resultsUnitOrder.length} page={unitPage} size={unitPgSize} setPage={setUnitPage} setSize={setUnitPgSize} />
            <div className="note"><b>Revenue</b> is production revenue (BCM × rate) and is earned only by the loading tools (excavators) — haul trucks and support equipment (dozers, graders) move or enable the same material but don't separately earn, so they show no revenue; fuel reimbursement is a fleet-level revenue line (see KPIs / cost breakdown). <b>BCM/yr</b> is each unit's actual throughput at its post-standby utilisation: produced for excavators, hauled for trucks (shown muted — the same bank volume, so it is not added into the TOTAL, which reflects production at the loading tools). Costs include owning (depreciation / rental) but exclude manpower, allocated at site level. The TOTAL row sums the whole fleet across all pages.</div>
          </Panel>
          </>)}
        </>)}

        {tab === 'compare' && (() => {
          const cmp = compare || [];
          const base = cmp.find(c => c.id === compareBase) || cmp[0];
          const cmpA = base;
          const cmpWithId = (compareWith && cmp.find(c => c.id === compareWith)) ? compareWith : (cmp.find(c => c.id !== (cmpA && cmpA.id)) || cmpA || {}).id;
          const cmpB = cmp.find(c => c.id === cmpWithId) || cmpA;
          const catKeys = Object.keys(CAT_LABELS);
          const chartData = cmp.map(c => { const row = { name: c.name }; for (const k of catKeys) row[k] = (k === 'owning' ? c.totals.owning : c.totals[k]) || 0; return row; });
          const SCN_COLORS = ['#f5b21a', '#7fb069', '#5b8fb0', '#d9694f', '#b07fc0', '#7fb0a0', '#c8a14a', '#8f8fd0', '#cf7fa0', '#6fae6a'];
          const rcpByMetric = [
            { metric: 'Revenue', ...Object.fromEntries(cmp.map(c => [c.id, c.totals.revenue])) },
            { metric: 'Cost', ...Object.fromEntries(cmp.map(c => [c.id, c.totals.cost])) },
            { metric: 'Profit', ...Object.fromEntries(cmp.map(c => [c.id, c.totals.margin])) },
          ];
          const perHrData = cmp.map(c => ({ name: c.name, perHr: c.totals.smu > 0 ? c.totals.cost / c.totals.smu : 0 }));
          return <>
            <div className="rowtop">
              <div className="filter">BASELINE <Sel value={compareBase} onChange={setCompareBase} options={scenarios.map(s => ({ v: s.id, l: s.name }))} /></div>
              <div className="filter">COMPARE <Sel value={cmpWithId} onChange={setCompareWith} options={scenarios.filter(s => s.id !== compareBase).map(s => ({ v: s.id, l: s.name }))} /></div>
            </div>
            {(() => {
              const A = cmpA, B = cmpB; if (!A || !B || A.id === B.id) return <Panel title="Key insights, risks & recommendations"><div className="note">Select two <b>different</b> scenarios (Baseline and Compare, above) to generate commentary on the variance between them.</div></Panel>;
              const a = A.totals, b = B.totals; const mA = compareMulti[A.id], mB = compareMulti[B.id];
              const dM = b.margin - a.margin, dMpct = Math.abs(a.margin) > 1 ? dM / Math.abs(a.margin) * 100 : 0;
              const marginPctA = a.revenue > 0 ? a.margin / a.revenue * 100 : 0, marginPctB = b.revenue > 0 ? b.margin / b.revenue * 100 : 0;
              const effA = a.fuelLitres > 0 ? a.fuel / a.fuelLitres : 0, effB = b.fuelLitres > 0 ? b.fuel / b.fuelLitres : 0;
              const rpbA = a.bcm > 0 ? a.revenue / a.bcm : 0, rpbB = b.bcm > 0 ? b.revenue / b.bcm : 0;
              const paA = A.res.availYr.pa, paB = B.res.availYr.pa, uaA = A.res.availYr.ua, uaB = B.res.availYr.ua, euA = A.res.availYr.eu, euB = B.res.availYr.eu;
              const avlA = A.res.availYr.ready + A.res.availYr.standby, avlB = B.res.availYr.ready + B.res.availYr.standby;
              const hA = a.haul || {}, hB = b.haul || {}, spA = hA.spot || {}, spB = hB.spot || {};
              // decompose the truck cycle so the summary can say WHICH lever moved: distance vs loaded/empty speed vs payload, not just "haul time"
              const HDA = A.data.haul || {}, HDB = B.data.haul || {};
              const distA = hA.dist || 0, distB = hB.dist || 0;                       // ecap-weighted avg haul distance (km)
              const spdLA = hA.spdLoadedEff ?? HDA.speedLoadedKmh ?? 0, spdLB = hB.spdLoadedEff ?? HDB.speedLoadedKmh ?? 0; // effective (revenue/capacity-blended) loaded / empty speed
              const spdEA = hA.spdEmptyEff ?? HDA.speedEmptyKmh ?? 0, spdEB = hB.spdEmptyEff ?? HDB.speedEmptyKmh ?? 0;
              const payloadA = hA.payload ?? HDA.truckPayloadBcm ?? 0, payloadB = hB.payload ?? HDB.truckPayloadBcm ?? 0;
              const tLA = hA.travLoaded || 0, tLB = hB.travLoaded || 0, tEA = hA.travEmpty || 0, tEB = hB.travEmpty || 0;
              const distDtL = spdLA > 0 ? 60 * (distB - distA) / spdLA : 0;            // loaded-travel change held at A-speed = the distance part
              const distDtE = spdEA > 0 ? 60 * (distB - distA) / spdEA : 0;            // empty-travel distance part
              const distDt = distDtL + distDtE;                                        // distance touches BOTH legs
              const loadedSpdDt = (tLB - tLA) - distDtL;                               // residual of loaded-travel change = the speed part
              const emptySpdDt = (tEB - tEA) - distDtE;
              const cycA = hA.cycleMin || 0;
              const payloadEqDt = payloadA > 0 ? -((payloadB - payloadA) / payloadA) * cycA : 0; // payload change re-expressed as the cycle-time change that gives the same productivity effect (more payload ≈ a shorter cycle)
              const fuelShareB = b.cost > 0 ? b.fuel / b.cost * 100 : 0;
              const sg = (v, f) => (v >= 0 ? '+' : '\u2212') + f(Math.abs(v));
              const fM2 = x => usdM(x), fP = x => x.toFixed(1) + '%', fU2 = x => '$' + x.toFixed(2), fU3 = x => '$' + x.toFixed(3), fMLx = x => (x / 1e6).toFixed(1) + ' ML', fBC = x => (x / 1e6).toFixed(2) + 'M BCM', fMinx = x => x.toFixed(2) + ' min', fNx = x => num(Math.round(x)), fKm = x => x.toFixed(2) + ' km';
              const smy = (m, k) => m.years.reduce((s, y) => s + (y[k] || 0), 0), endc = m => m.years.length ? m.years[m.years.length - 1].cumFCF : 0;
              // comprehensive variable ledger — every driver, cost bucket, UA component, cycle leg and cash-flow line (charted or not)
              const ledger = [
                ['Equipment units (total)', Object.keys(A.res.byUnitMonth).length, Object.keys(B.res.byUnitMonth).length, fNx, 'num'],
                ['Excavators / loaders', hA.nLoaders || 0, hB.nLoaders || 0, fNx, 'num'],
                ['Haul trucks', hA.nTrucks || 0, hB.nTrucks || 0, fNx, 'num'],
                ['Physical availability (PA)', paA, paB, fP, 'pct'], ['Use of availability (UA)', uaA, uaB, fP, 'pct'], ['Effective utilization (EU)', euA, euB, fP, 'pct'],
                ['UA drag · rain & slippery', A.totals.sbRain / avlA * 100, B.totals.sbRain / avlB * 100, fP, 'pct'],
                ['UA drag · fog', A.totals.sbFog / avlA * 100, B.totals.sbFog / avlB * 100, fP, 'pct'],
                ['UA drag · calendar stoppages', A.totals.sbCal / avlA * 100, B.totals.sbCal / avlB * 100, fP, 'pct'],
                ['UA drag · operational delays', A.totals.sbDelay / avlA * 100, B.totals.sbDelay / avlB * 100, fP, 'pct'],
                ['UA drag · deployment surplus', A.totals.sbSurplus / avlA * 100, B.totals.sbSurplus / avlB * 100, fP, 'pct'],
                ['Excavator productivity', hA.loaderProd || 0, hB.loaderProd || 0, x => fNx(x) + ' BCM/hr', 'num'],
                ['Truck productivity', hA.pTruck || 0, hB.pTruck || 0, x => fNx(x) + ' BCM/hr', 'num'],
                ['Truck cycle · loading', hA.loadMin || 0, hB.loadMin || 0, fMinx, 'cyc'],
                ['Truck cycle · haul loaded', hA.travLoaded || 0, hB.travLoaded || 0, fMinx, 'cyc'],
                ['Truck cycle · haul empty', hA.travEmpty || 0, hB.travEmpty || 0, fMinx, 'cyc'],
                ['Truck cycle · total', hA.cycleMin || 0, hB.cycleMin || 0, fMinx, 'cyc'],
                ['Haul distance', hA.dist || 0, hB.dist || 0, fKm, 'num'],
                ['Payload', hA.payload || 0, hB.payload || 0, x => x.toFixed(1) + ' BCM', 'num'],
                ['Total OB volume', a.bcm, b.bcm, fBC, 'big'],
                ['Revenue / BCM', rpbA, rpbB, fU2, 'usd'],
                ['Fuel consumption', a.fuelLitres, b.fuelLitres, fMLx, 'big'],
                ['Fuel price (effective)', effA, effB, fU3, 'usd'],
                ['Revenue', a.revenue, b.revenue, fM2, 'money'], ['Fuel cost', a.fuel, b.fuel, fM2, 'money'],
                ['R&M cost', a.pm + a.repair, b.pm + b.repair, fM2, 'money'], ['Owning (deprec. + rental)', a.owning, b.owning, fM2, 'money'],
                ['Manpower', a.manpower, b.manpower, fM2, 'money'], ['Overhead', a.other, b.other, fM2, 'money'],
                ['Loss on disposal (impairment)', a.impair || 0, b.impair || 0, fM2, 'money'],
                ['Total cost', a.cost, b.cost, fM2, 'money'], ['Gross profit', a.margin, b.margin, fM2, 'money'], ['Margin %', marginPctA, marginPctB, fP, 'pct'],
              ];
              if (mA && mB) { ledger.push(['EBITDA (Σ ' + mA.nYears + 'yr)', smy(mA, 'ebitda'), smy(mB, 'ebitda'), fM2, 'money'], ['Replacement capex (Σ)', smy(mA, 'replCapex'), smy(mB, 'replCapex'), fM2, 'money'], ['Growth capex (Σ)', smy(mA, 'growthCapex'), smy(mB, 'growthCapex'), fM2, 'money'], ['Salvage proceeds (Σ)', smy(mA, 'salvage'), smy(mB, 'salvage'), fM2, 'money'], ['Cumulative FCF (end)', endc(mA), endc(mB), fM2, 'money']); }
              const material = [], flat = [];
              for (const [label, va, vb, fmt, kind] of ledger) { const d = vb - va, dp = Math.abs(va) > 1e-9 ? d / Math.abs(va) * 100 : 0; const mat = kind === 'pct' ? Math.abs(d) >= 0.2 : (Math.abs(d) > 1e-6 && Math.abs(dp) >= 1); if (mat) material.push(`${label}: ${fmt(va)} → ${fmt(vb)} (${d >= 0 ? '+' : '\u2212'}${fmt(Math.abs(d))}${kind === 'pct' ? ' pp' : (Math.abs(va) > 1e-9 ? ', ' + (dp >= 0 ? '+' : '\u2212') + Math.abs(dp).toFixed(0) + '%' : '')})`); else flat.push(label); }
              // executive summary — plain-English narrative (figures woven in, full ledger collapsible below)
              const buckets = [['fuel', b.fuel - a.fuel], ['R&M', (b.pm + b.repair) - (a.pm + a.repair)], ['owning', b.owning - a.owning], ['manpower', b.manpower - a.manpower], ['overhead', b.other - a.other]];
              const topB = buckets.slice().sort((x, y) => Math.abs(y[1]) - Math.abs(x[1]))[0];
              const effPI = (effB - effA) * a.fuelLitres, volI = (b.fuelLitres - a.fuelLitres) * effA;
              const dRev = b.revenue - a.revenue, dCost = b.cost - a.cost, dPT = (hB.pTruck || 0) - (hA.pTruck || 0);
              // ===== executive summary: rank the biggest movers, drill into the dominant one (bilingual EN / ID) =====
              const L = execLang === 'id';
              const usM = x => '$' + (Math.abs(x) / 1e6).toFixed(1) + (L ? ' jt' : 'M');
              const pct0 = x => Math.abs(x).toFixed(0) + '%';
              const tr = (en, id) => L ? id : en;
              // attribute the profit move: volume vs realised rate vs cost
              const dVolRev = (b.bcm - a.bcm) * rpbA, dRateRev = (rpbB - rpbA) * b.bcm;
              const revStory = Math.abs(dRev) >= Math.abs(dCost) * 0.8;
              const primary = revStory ? (Math.abs(dVolRev) >= Math.abs(dRateRev) ? 'volume' : 'rate') : 'cost';
              // decompose ΔBCM → PA / UA-by-cause / productivity-by-leg (productivity only bites when trucks are the binding constraint)
              const dBcm = b.bcm - a.bcm;
              const bcmUA = uaA > 0 ? a.bcm * (uaB / uaA - 1) : 0;
              const bcmPA = paA > 0 ? a.bcm * (paB / paA - 1) : 0;
              const bcmProd = dBcm - bcmUA - bcmPA;
              const uaCause = [['rain', (B.totals.sbRain / (avlB || 1)) - (A.totals.sbRain / (avlA || 1))], ['delay', (B.totals.sbDelay / (avlB || 1)) - (A.totals.sbDelay / (avlA || 1))], ['cal', (B.totals.sbCal / (avlB || 1)) - (A.totals.sbCal / (avlA || 1))]];
              const legArr = [['loading', (hB.loadMin || 0) - (hA.loadMin || 0)], ['distance', distDt], ['loadedSpeed', loadedSpdDt], ['emptySpeed', emptySpdDt], ['queue', (spB.queue || 0) - (spA.queue || 0)], ['spot & dump', ((spB.spotLoad || 0) + (spB.spotDump || 0) + (spB.dump || 0)) - ((spA.spotLoad || 0) + (spA.spotDump || 0) + (spA.dump || 0))], ['payload', payloadEqDt]];
              const legDen = legArr.reduce((s, l) => s + Math.abs(l[1]), 0) || 1;
              // identify WHICH operational-delay sub-cause actually moved (rest, prayer, refuel, front/disposal setup, disturbance…) so the summary names it, not the generic bucket
              const DELAY_LBL = { meal: ['rest / meal breaks', 'waktu istirahat / makan'], fridayPray: ['Friday-prayer time', 'waktu sholat Jumat'], dailyPray: ['daily-prayer breaks', 'waktu sholat harian'], refueling: ['refuelling stops', 'waktu pengisian BBM'], safety: ['safety / toolbox meetings', 'rapat safety / K3'], blasting: ['blasting stops', 'penghentian peledakan'], shiftChange: ['shift-change time', 'waktu pergantian shift'], prepareFront: ['loading-area (front) setup', 'persiapan area muat (front)'], prepareDisposal: ['dump-area (disposal) setup', 'persiapan area buang (disposal)'], gangguan: ['operational disturbances', 'gangguan operasional'], addedStandby: ['extra standby (low-UA scenario lever)', 'standby tambahan (lever skenario UA rendah)'] };
              const dHours = data => { const o = {}; const u = data.util || {}; const yr = data.year; for (const pid in u) { const sh = u[pid][yr] || u[pid][Object.keys(u[pid])[0]]; if (!sh || !sh.delays) continue; for (let m = 0; m < 12; m++) { const cd = new Date(+(yr || 2026), m + 1, 0).getDate(); const shifts = (sh.shiftsPerDay || 0) * cd, wks = cd / 7; for (const k in sh.delays) { const d = sh.delays[k]; if (!d) continue; o[k] = (o[k] || 0) + (d.per === 'week' ? wks : shifts) * (d.times || 1) * (d.min || 0) / 60; } } } return o; };
              const delayField = (data, k) => { const u = data.util || {}; const yr = data.year; for (const pid in u) { const sh = u[pid][yr] || u[pid][Object.keys(u[pid])[0]]; const d = sh && sh.delays && sh.delays[k]; if (d) return d; } return null; };
              const dItemDet = k => { const da = delayField(A.data, k), db = delayField(B.data, k); const mA0 = da ? (da.min || 0) : 0, mB0 = db ? (db.min || 0) : 0; const tms = (db && db.times) || (da && da.times) || 1; const wk = (db && db.per === 'week') || (da && da.per === 'week'); return mA0 + '\u2192' + mB0 + ' min' + (tms > 1 ? ' \u00d7' + tms : '') + (wk ? tr('/week', '/minggu') : tr('/shift', '/shift')); };
              const dhA = dHours(A.data), dhB = dHours(B.data);
              const delayMovers = []; for (const k of new Set([...Object.keys(dhA), ...Object.keys(dhB)])) { const dv = (dhB[k] || 0) - (dhA[k] || 0); if (Math.abs(dv) > 1 && DELAY_LBL[k]) delayMovers.push({ k, dv }); }
              delayMovers.sort((x, y) => Math.abs(y.dv) - Math.abs(x.dv)); const top2 = delayMovers.slice(0, 2); const topDelay = top2[0] || null;
              const delaySub = topDelay ? (top2.length > 1
                ? { w: ['more operational standby / delays', 'lebih banyak standby / delay operasional'], g: ['less operational standby / delays', 'lebih sedikit standby / delay operasional'], det: () => top2.map(d => (L ? DELAY_LBL[d.k][1] : DELAY_LBL[d.k][0]) + ' ' + dItemDet(d.k)).join('; ') }
                : { w: ['more ' + DELAY_LBL[topDelay.k][0], 'lebih banyak ' + DELAY_LBL[topDelay.k][1]], g: ['less ' + DELAY_LBL[topDelay.k][0], 'lebih sedikit ' + DELAY_LBL[topDelay.k][1]], det: () => dItemDet(topDelay.k) }) : null;
              // identify WHICH calendar stoppage moved and in WHICH month (holidays / fasting / client-directed stops are per-month arrays)
              const MON = L ? ['Jan', 'Feb', 'Mar', 'Apr', 'Mei', 'Jun', 'Jul', 'Agu', 'Sep', 'Okt', 'Nov', 'Des'] : ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
              const CAL_COMP = [['holidayDays', ['public holidays', 'hari libur']], ['fastingDays', ['fasting-period stops', 'stop bulan puasa']], ['stopClientDays', ['client-directed stops', 'stop atas perintah klien']]];
              const calField = (data, ak, m) => { const u = data.util || {}; const yr = data.year; for (const pid in u) { const sh = u[pid][yr] || u[pid][Object.keys(u[pid])[0]]; if (sh && Array.isArray(sh[ak])) return sh[ak][m] || 0; } return 0; };
              let topCal = null; for (const [ak] of CAL_COMP) for (let m = 0; m < 12; m++) { const dv = calField(B.data, ak, m) - calField(A.data, ak, m); if (Math.abs(dv) > 1e-9 && (!topCal || Math.abs(dv) > Math.abs(topCal.dv))) topCal = { ak, m, dv, va: calField(A.data, ak, m), vb: calField(B.data, ak, m) }; }
              const fmtD = x => (x % 1 ? x.toFixed(1) : x.toFixed(0));
              const calSub = topCal ? (() => { const comp = CAL_COMP.find(c => c[0] === topCal.ak)[1]; const mon = MON[topCal.m]; return { w: ['more ' + comp[0] + ' in ' + mon, 'lebih banyak ' + comp[1] + ' di ' + mon], g: ['fewer ' + comp[0] + ' in ' + mon, 'lebih sedikit ' + comp[1] + ' di ' + mon], det: () => fmtD(topCal.va) + '\u2192' + fmtD(topCal.vb) + tr(' days', ' hari') + ' (' + mon + ')' }; })() : null;
              // PA drill-down: name whether availability moved on scheduled (PM) or unplanned (breakdown) maintenance
              const maintField = (data, k) => { const u = data.util || {}; const yr = data.year; for (const pid in u) { const sh = u[pid][yr] || u[pid][Object.keys(u[pid])[0]]; if (sh && sh[k] != null) return sh[k]; } return 0; };
              const dSched = maintField(B.data, 'schedMaintPct') - maintField(A.data, 'schedMaintPct'), dUnsched = maintField(B.data, 'unschedMaintPct') - maintField(A.data, 'unschedMaintPct');
              const paSub = (Math.abs(dSched) > 1e-9 || Math.abs(dUnsched) > 1e-9) ? (Math.abs(dUnsched) >= Math.abs(dSched)
                ? { w: ['lower availability — more unplanned breakdowns', 'ketersediaan turun — lebih banyak breakdown tak terencana'], g: ['higher availability — fewer unplanned breakdowns', 'ketersediaan naik — lebih sedikit breakdown'], det: () => (maintField(A.data, 'unschedMaintPct') * 100).toFixed(1) + '%\u2192' + (maintField(B.data, 'unschedMaintPct') * 100).toFixed(1) + tr('% unplanned downtime (of calendar)', '% downtime tak terencana (dari kalender)') }
                : { w: ['lower availability — more scheduled / PM downtime', 'ketersediaan turun — lebih banyak downtime PM terjadwal'], g: ['higher availability — less PM downtime', 'ketersediaan naik — lebih sedikit downtime PM'], det: () => (maintField(A.data, 'schedMaintPct') * 100).toFixed(1) + '%\u2192' + (maintField(B.data, 'schedMaintPct') * 100).toFixed(1) + tr('% scheduled maintenance (of calendar)', '% maintenance terjadwal (dari kalender)') }) : null;
              const drivers = [];
              const uaDen = uaCause.reduce((s, c) => s + Math.abs(c[1]), 0) || 1;
              // a cause is only a real driver if its own standby HOURS actually moved — otherwise a 14.4%→14.4% "reason" is just a denominator artifact (treat as flat)
              const sbA0 = { rain: A.totals.sbRain, delay: A.totals.sbDelay, cal: A.totals.sbCal }, sbB0 = { rain: B.totals.sbRain, delay: B.totals.sbDelay, cal: B.totals.sbCal };
              const causeChanged = k => Math.abs((sbB0[k] || 0) - (sbA0[k] || 0)) > Math.max(150, 0.01 * Math.abs(sbA0[k] || 0));
              if (Math.abs(bcmPA) > 0.003 * a.bcm && Math.abs(paB - paA) > 0.1) drivers.push(paSub ? { key: 'pa', bcm: bcmPA, sub: paSub } : { key: 'pa', bcm: bcmPA });
              for (const [k, dv] of uaCause) { const im = bcmUA * (dv / uaDen); if (Math.abs(im) > a.bcm * 0.002 && causeChanged(k)) { const sub = k === 'delay' ? delaySub : k === 'cal' ? calSub : null; drivers.push(sub ? { key: k, bcm: im, sub } : { key: k, bcm: im }); } }
              for (const [k, dl] of legArr) { const im = bcmProd * (Math.abs(dl) / legDen) * (dl >= 0 ? 1 : -1); if (Math.abs(im) > a.bcm * 0.002 && Math.abs(dl) > 1e-6) drivers.push({ key: k, bcm: im }); }
              drivers.sort((x, y) => Math.abs(y.bcm) - Math.abs(x.bcm));
              const topR = drivers.filter(d => Math.sign(d.bcm) === Math.sign(dBcm)).slice(0, 5);
              // granular bilingual labels + the specific metric behind each driver
              const DL = {
                pa: { w: ['lower machine availability (more breakdowns / PM downtime)', 'ketersediaan alat lebih rendah (lebih banyak breakdown / PM)'], g: ['higher machine availability', 'ketersediaan alat lebih tinggi'], det: () => 'PA ' + paA.toFixed(0) + '%\u2192' + paB.toFixed(0) + '%' },
                rain: { w: ['higher rain / wet-weather standby', 'durasi standby hujan lebih tinggi'], g: ['lower rain / wet-weather standby', 'durasi standby hujan lebih rendah'], det: () => (A.totals.sbRain / (avlA || 1) * 100).toFixed(1) + '%\u2192' + (B.totals.sbRain / (avlB || 1) * 100).toFixed(1) + tr('% of avail. time', '% waktu tersedia') },
                delay: { w: ['more operational delays / breaks', 'lebih banyak delay operasional / istirahat'], g: ['fewer operational delays / breaks', 'lebih sedikit delay operasional / istirahat'], det: () => (A.totals.sbDelay / (avlA || 1) * 100).toFixed(1) + '%\u2192' + (B.totals.sbDelay / (avlB || 1) * 100).toFixed(1) + tr('% of avail. time', '% waktu tersedia') },
                cal: { w: ['more calendar stoppages (holidays / client stops)', 'lebih banyak penghentian kalender (libur / stop klien)'], g: ['fewer calendar stoppages', 'lebih sedikit penghentian kalender'], det: () => (A.totals.sbCal / (avlA || 1) * 100).toFixed(1) + '%\u2192' + (B.totals.sbCal / (avlB || 1) * 100).toFixed(1) + '%' },
                loading: { w: ['slower loading at the face', 'pemuatan di front lebih lambat'], g: ['faster loading at the face', 'pemuatan di front lebih cepat'], det: () => (hA.loadMin || 0).toFixed(2) + '\u2192' + (hB.loadMin || 0).toFixed(2) + ' min' },
                distance: { w: ['a longer haul distance', 'jarak angkut lebih jauh'], g: ['a shorter haul distance', 'jarak angkut lebih dekat'], det: () => distA.toFixed(2) + '\u2192' + distB.toFixed(2) + tr(' km avg one-way (adds time on both the loaded and empty legs)', ' km rata-rata sekali jalan (menambah waktu pada leg bermuatan & kosong)') },
                loadedSpeed: { w: ['slower loaded-haul speed', 'kecepatan angkut bermuatan lebih lambat'], g: ['faster loaded-haul speed', 'kecepatan angkut bermuatan lebih cepat'], det: () => spdLA.toFixed(0) + '\u2192' + spdLB.toFixed(0) + tr(' km/h loaded', ' km/jam bermuatan') },
                emptySpeed: { w: ['slower empty-return speed', 'kecepatan kembali (kosong) lebih lambat'], g: ['faster empty-return speed', 'kecepatan kembali (kosong) lebih cepat'], det: () => spdEA.toFixed(0) + '\u2192' + spdEB.toFixed(0) + tr(' km/h empty', ' km/jam kosong') },
                queue: { w: ['longer queuing time (lower productivity)', 'waktu antri lebih lama (produktivitas turun)'], g: ['shorter queuing time (higher productivity)', 'waktu antri lebih singkat (produktivitas naik)'], det: () => (spA.queue || 0).toFixed(2) + '\u2192' + (spB.queue || 0).toFixed(2) + ' min' },
                'spot & dump': { w: ['longer spotting & dumping (working-area setup)', 'spotting & dumping lebih lama (setup area kerja)'], g: ['shorter spotting & dumping', 'spotting & dumping lebih singkat'], det: () => ((spA.spotLoad || 0) + (spA.spotDump || 0) + (spA.dump || 0)).toFixed(2) + '\u2192' + ((spB.spotLoad || 0) + (spB.spotDump || 0) + (spB.dump || 0)).toFixed(2) + ' min' },
                payload: { w: ['lower truck payload per trip', 'muatan per rit truk lebih rendah'], g: ['higher truck payload per trip', 'muatan per rit truk lebih tinggi'], det: () => payloadA.toFixed(0) + '\u2192' + payloadB.toFixed(0) + tr(' BCM/trip', ' BCM/rit') },
              };
              const lblOf = d => { const src = d.sub || DL[d.key]; return (d.bcm < 0 ? src.w : src.g)[L ? 1 : 0]; };
              const detOf = d => (d.sub || DL[d.key]).det();
              const bkt = { fuel: tr('fuel', 'BBM'), 'R&M': 'R&M', owning: tr('owning', 'kepemilikan'), manpower: tr('manpower', 'tenaga kerja'), overhead: tr('overhead', 'overhead') };
              const exec = [];
              // 1 — headline: profit + the single biggest cause (or "flat" when the P&L barely moves)
              const flatPnl = Math.abs(dM) < Math.max(0.005 * Math.abs(a.margin), 1e5);   // <0.5% of base margin or <$0.1M ⇒ no real P&L variance
              const causeWord = primary === 'volume' ? tr('lower production volume', 'volume produksi lebih rendah') : primary === 'rate' ? tr('a softer realised rate per BCM', 'tarif realisasi per BCM yang lebih rendah') : tr('higher operating cost', 'biaya operasi yang lebih tinggi');
              if (flatPnl) {
                exec.push(tr('Profitability is broadly flat', 'Profitabilitas relatif datar') + ' (' + marginPctB.toFixed(0) + tr('% margin, unchanged vs base)', '% margin, tidak berubah vs base)') + tr(' — the P&L is essentially the same; any difference is below.', ' — laba-rugi pada dasarnya sama; perbedaan ada di bawah.'));
              } else {
                exec.push(tr('Profitability', 'Profitabilitas') + ' ' + (dM < 0 ? tr('falls', 'turun') : tr('rises', 'naik')) + ' ' + usM(dM) + ' (' + (dM < 0 ? '\u2212' : '+') + pct0(dMpct) + ' ' + tr('vs base', 'vs base') + '), ' + tr('to a', 'menjadi') + ' ' + marginPctB.toFixed(0) + tr('% margin — driven mainly by ', '% margin — terutama didorong oleh ') + causeWord + '.');
              }
              // 2 — drill into the dominant cause (only when the P&L actually moved)
              if (!flatPnl && primary === 'volume' && Math.abs(dBcm) > 0.005 * a.bcm && topR.length) {
                exec.push(tr('Volume', 'Volume') + ' ' + (dBcm < 0 ? tr('falls', 'turun') : tr('rises', 'naik')) + ' ' + pct0(dBcm / a.bcm * 100) + ' (' + (a.bcm / 1e6).toFixed(1) + '\u2192' + (b.bcm / 1e6).toFixed(1) + tr(' M BCM', ' jt BCM') + '). ' + (topR.length > 1 ? tr('The ' + topR.length + ' biggest reasons', topR.length + ' penyebab terbesar') : tr('Main reason', 'Penyebab utama')) + ':');
                topR.forEach((d, i) => { const sh = Math.abs(dBcm) > 1 ? Math.round(d.bcm / dBcm * 100) : 0; exec.push('\u2003' + (i + 1) + ') ' + lblOf(d) + ' \u2014 ' + detOf(d) + (sh > 0 ? ' (~' + sh + tr('% of the change', '% dari perubahan') + ')' : '')); });
              } else if (!flatPnl && primary === 'rate') {
                exec.push(tr('Realised rate falls', 'Tarif realisasi turun') + ' $' + rpbA.toFixed(2) + '\u2192$' + rpbB.toFixed(2) + tr('/BCM — a commercial / quota effect, not operational.', '/BCM — efek komersial / kuota, bukan operasional.'));
              } else if (!flatPnl && primary === 'cost') {
                const buckets = [['fuel', b.fuel - a.fuel], ['R&M', (b.pm + b.repair) - (a.pm + a.repair)], ['owning', b.owning - a.owning], ['manpower', b.manpower - a.manpower], ['overhead', b.other - a.other]].sort((x, y) => Math.abs(y[1]) - Math.abs(x[1]));
                const topB = buckets[0];
                // drill the top cost bucket into its most granular cause
                let sub = '';
                if (topB[0] === 'fuel') { const effA = a.fuelLitres > 0 ? a.fuel / a.fuelLitres : (A.data.rates.fuelPrice || 0), effB = b.fuelLitres > 0 ? b.fuel / b.fuelLitres : (B.data.rates.fuelPrice || 0); const priceImp = (effB - effA) * b.fuelLitres, volImp = effA * (b.fuelLitres - a.fuelLitres); sub = Math.abs(priceImp) >= Math.abs(volImp) ? tr('mostly price: diesel $', 'terutama harga: solar $') + effA.toFixed(2) + '\u2192$' + effB.toFixed(2) + '/L' : tr('mostly volume: ', 'terutama volume: ') + (a.fuelLitres / 1e6).toFixed(1) + '\u2192' + (b.fuelLitres / 1e6).toFixed(1) + tr(' ML burned', ' ML terpakai'); }
                else if (topB[0] === 'R&M') { const dPm = b.pm - a.pm, dRep = b.repair - a.repair; sub = Math.abs(dRep) >= Math.abs(dPm) ? tr('mostly unplanned repairs ', 'terutama perbaikan tak terencana ') + usM(dRep) : tr('mostly scheduled PM / components ', 'terutama PM / komponen terjadwal ') + usM(dPm); }
                else if (topB[0] === 'owning') { const dDep = b.dep - a.dep, dRent = b.rent - a.rent; sub = Math.abs(dRent) >= Math.abs(dDep) ? tr('mostly rental ', 'terutama sewa ') + usM(dRent) : tr('mostly depreciation (capex/replacement) ', 'terutama depresiasi (capex/replacement) ') + usM(dDep); }
                else if (topB[0] === 'overhead') { sub = '$' + (a.other / 1e6).toFixed(1) + 'M\u2192$' + (b.other / 1e6).toFixed(1) + tr('M fixed overhead', 'jt overhead tetap'); }
                exec.push(tr('Revenue is broadly flat — this is a cost story. Biggest mover: ', 'Pendapatan relatif datar — ini soal biaya. Penggerak terbesar: ') + bkt[topB[0]] + ' ' + (topB[1] > 0 ? tr('rises', 'naik') : tr('falls', 'turun')) + ' ' + usM(topB[1]) + (sub ? ' (' + sub + ')' : '') + '.');
              }
              // 3 — cash flow: headline + up to 3 ranked drivers (EBITDA, working capital, capex, disposal proceeds), same format as the P&L reasons; flat when immaterial
              if (mA && mB) { const dF = endc(mB) - endc(mA);
                const cfFlat = Math.abs(dF) < Math.max(1e6, 0.02 * Math.abs(endc(mA) || 1));
                if (cfFlat) {
                  exec.push(tr('Cash flow is broadly flat over ', 'Arus kas relatif datar selama ') + mB.nYears + tr('yr — cumulative free cash flow is essentially unchanged vs base.', ' thn — arus kas bebas kumulatif pada dasarnya tidak berubah vs base.'));
                } else {
                  const dEb = smy(mB, 'ebitda') - smy(mA, 'ebitda');
                  const dWc = -((smy(mB, 'dNWC')) - (smy(mA, 'dNWC')));    // +ve = working-capital release (cash in), −ve = drain
                  const dCx = -((smy(mB, 'capex')) - (smy(mA, 'capex')));  // +ve = less capex (cash in)
                  const dSv = (smy(mB, 'salvage')) - (smy(mA, 'salvage'));  // +ve = more disposal / salvage proceeds
                  const arCh = Math.round(mB.arDays) !== Math.round(mA.arDays), apCh = Math.round(mB.apDays) !== Math.round(mA.apDays);
                  const wcTerm = arCh ? (tr('AR ', 'AR ') + Math.round(mA.arDays) + '\u2192' + Math.round(mB.arDays) + 'd') : apCh ? (tr('AP ', 'AP ') + Math.round(mA.apDays) + '\u2192' + Math.round(mB.apDays) + 'd') : '';
                  const cfD = [
                    { v: dEb, up: tr('higher cumulative EBITDA', 'EBITDA kumulatif lebih tinggi'), dn: tr('lower cumulative EBITDA', 'EBITDA kumulatif lebih rendah') },
                    { v: dWc, up: tr('a working-capital release', 'pelepasan modal kerja') + (wcTerm ? ' (' + wcTerm + ')' : ''), dn: tr('a working-capital drain', 'beban modal kerja') + (wcTerm ? ' (' + wcTerm + ')' : '') },
                    { v: dCx, up: tr('lower replacement capex', 'capex peremajaan lebih rendah'), dn: tr('higher replacement capex', 'capex peremajaan lebih tinggi') },
                    { v: dSv, up: tr('disposal / salvage proceeds', 'hasil penjualan / salvage'), dn: tr('lower disposal proceeds', 'hasil penjualan lebih rendah') },
                  ].filter(d => Math.sign(d.v) === Math.sign(dF) && Math.abs(d.v) > Math.max(0.5e6, 0.04 * Math.abs(dF))).sort((x, y) => Math.abs(y.v) - Math.abs(x.v)).slice(0, 3);
                  exec.push(tr('Cash flow', 'Arus kas') + ' ' + (dF < 0 ? tr('weakens', 'melemah') : tr('improves', 'membaik')) + ': ' + tr('cumulative free cash flow over ', 'arus kas bebas kumulatif selama ') + mB.nYears + tr('yr ', ' thn ') + (dF < 0 ? tr('falls', 'turun') : tr('rises', 'naik')) + ' ' + usM(dF) + '.' + (cfD.length ? ' ' + (cfD.length > 1 ? tr('The ' + cfD.length + ' biggest drivers', cfD.length + ' penggerak terbesar') : tr('Main driver', 'Penggerak utama')) + ':' : ''));
                  cfD.forEach((d, i) => { const sh = Math.abs(dF) > 1 ? Math.round(d.v / dF * 100) : 0; exec.push('\u2003' + (i + 1) + ') ' + (d.v >= 0 ? d.up : d.dn) + ' ' + usM(d.v) + (sh > 0 ? ' (~' + sh + tr('% of the change', '% dari perubahan') + ')' : '')); });
                } }
              if (exec.length === 1 && !material.length) exec.push(tr('Beyond that, the two scenarios are economically very similar.', 'Selain itu, kedua skenario secara ekonomi sangat mirip.'));
              const flatLine = flat.length ? `Broadly unchanged (≤1%): ${flat.join(', ')}.` : null;
              // RISKS
              const risks = [];
              if (marginPctB < 10) risks.push(tr(`Margin is thin at ${marginPctB.toFixed(1)}% — little buffer against further cost or rate shocks.`, `Margin tipis di ${marginPctB.toFixed(1)}% — sedikit ruang terhadap kenaikan biaya atau tekanan tarif.`));
              if (dM < -0.01 * Math.abs(a.margin)) risks.push(tr(`Profit erodes ${usdM(Math.abs(dM))} vs baseline; if this is a plausible downside it is a live exposure.`, `Laba tergerus ${usdM(Math.abs(dM))} vs baseline; bila ini skenario yang masuk akal, ini eksposur nyata.`));
              if (mA && mB && (endc(mB) - endc(mA)) < -1) risks.push(tr(`Cumulative ${mB.nYears}-yr free cash flow is ${usdM(Math.abs(endc(mB) - endc(mA)))} lower than baseline (${usdM(endc(mA))} → ${usdM(endc(mB))}).`, `Arus kas bebas kumulatif ${mB.nYears} thn ${usdM(Math.abs(endc(mB) - endc(mA)))} lebih rendah dari baseline (${usdM(endc(mA))} → ${usdM(endc(mB))}).`));
              if (fuelShareB > 28 && Math.abs(effB - effA) > 0.01) risks.push(tr(`Fuel is ${fuelShareB.toFixed(0)}% of all-in cost and the swing is price-led — heavy diesel exposure; absent a pass-through clause it lands on margin.`, `BBM ${fuelShareB.toFixed(0)}% dari total biaya dan pergerakannya dipicu harga — eksposur diesel besar; tanpa klausul pass-through, beban jatuh ke margin.`));
              if ((hB.trucksExcess || 0) >= 2) risks.push(tr(`~${Math.round(hB.trucksExcess)} surplus trucks carry ownership cost while idle (UA ${uaB.toFixed(0)}%).`, `~${Math.round(hB.trucksExcess)} truk surplus menanggung biaya kepemilikan saat menganggur (UA ${uaB.toFixed(0)}%).`));
              if (hB.capped) risks.push(tr(`Production is capped below capacity (quota/target), so excavators and support gear are under-deployed.`, `Produksi dibatasi di bawah kapasitas (kuota/target), sehingga excavator & alat pendukung kurang terdeploy.`));
              if (rpbB < rpbA - 0.02) risks.push(tr(`Realised $/BCM falls — rate or quota pressure compressing unit economics.`, `$/BCM realisasi turun — tekanan tarif atau kuota menekan ekonomi per unit.`));
              if (!risks.length) risks.push(tr('No material risks flagged by the variance thresholds.', 'Tidak ada risiko material yang terdeteksi oleh ambang varians.'));
              // option modelling: derive a new scenario from B and jump the comparison to it
              const surplusTrucks = Math.round(hB.trucksExcess || 0), surplusLoaders = Math.round(hB.loadersExcess || 0);
              const sellApply = d => { const isTk = mid => { const m = d.models.find(x => x.id === mid); return /oht|truck|hauler|dump|prime mover/i.test((m && m.category) || ''); }; const isLd = mid => { const bb = d.burnRates.find(x => x.modelId === mid); return bb && (bb.productivity || 0) > 0; }; const meter = u => { const al = d.allocations.find(a => a.unitId === u.id); return al && al.startSmu != null ? al.startSmu : 0; }; const drop = (pred, n) => { if (n < 1) return; const cand = d.units.filter(u => u.type === 'own' && pred(u.modelId)).sort((x, y) => meter(y) - meter(x)).slice(0, n); const ids = new Set(cand.map(u => u.id)); d.units = d.units.filter(u => !ids.has(u.id)); d.allocations = d.allocations.filter(a => !ids.has(a.unitId)); }; drop(isTk, surplusTrucks); drop(isLd, surplusLoaders); };
              const addOptionScenario = (label, applyFn) => { const src = scenarios.find(s => s.id === B.id) || active; const dd = structuredClone(src.data); applyFn(dd); const sid = 'sc' + Date.now(); setScenarios(p => [...p, { id: sid, name: src.name + ' + ' + label, data: dd }]); setCompareBase(src.id); setCompareWith(sid); };
              // ---- Divest planner: per-unit net book value + web-grounded, editable resale estimate ----
              const _salvPct = (B.data.rates.salvagePct != null ? B.data.rates.salvagePct : 0.05);
              const _yStart = new Date(B.data.year, 0, 1);
              const _ageMo = u => Math.max(0, (_yStart - new Date(u.acquisitionDate || _yStart)) / (1000 * 60 * 60 * 24 * 30.44));
              const nbvOf = u => { const cap = u.acquisitionCost || 0; const sv = cap * _salvPct; const life = u.lifetimeMonths || 1; return cap - (cap - sv) * Math.min(1, _ageMo(u) / life); };
              const remLifeOf = u => Math.max(0, 1 - Math.min(1, _ageMo(u) / (u.lifetimeMonths || 1)));
              const modelCode = u => { const m = B.data.models.find(x => x.id === u.modelId); return (m && (m.code || m.name)) || u.modelId; };
              // representative used-market values (web-grounded: MachineryTrader / Machineryline listings, Jan 2026), scaled by remaining life — fully editable
              const resaleAnchor = u => { const m = B.data.models.find(x => x.id === u.modelId); const s = (((m && (m.code || m.name)) || '') + ' ' + ((m && m.category) || '')).toLowerCase(); return /6020|shovel|hydraulic mining/.test(s) ? 2500000 : /777|oht|off-highway|hauler|haul truck|dump/.test(s) ? 600000 : /\bd9\b/.test(s) ? 400000 : /16m|grader/.test(s) ? 300000 : /\bd6\b/.test(s) ? 180000 : (u.acquisitionCost || 0) * 0.3; };
              const defaultResale = u => Math.max(10000, Math.round(resaleAnchor(u) * Math.min(1, Math.max(0.2, 0.35 + 0.65 * remLifeOf(u))) / 5000) * 5000);
              const divCand = B.data.units.filter(u => u.type === 'own').map(u => ({ u, nbv: nbvOf(u), resaleDef: defaultResale(u), model: modelCode(u) })).sort((x, y) => x.nbv - y.nbv).slice(0, Math.min(24, Math.max(8, (surplusTrucks + surplusLoaders) + 4)));
              const divEffSell = (uid, idx) => divestSell[uid] !== undefined ? divestSell[uid] : (idx < (surplusTrucks + surplusLoaders));
              const divResale = c => divestResale[c.u.id] != null ? divestResale[c.u.id] : c.resaleDef;
              const applyDivest = () => { const picks = divCand.filter((c, idx) => divEffSell(c.u.id, idx)).map(c => ({ unitId: c.u.id, proceeds: Math.max(0, divResale(c)), sell: true })); if (!picks.length) return; const src = scenarios.find(s => s.id === B.id) || active; const dd = structuredClone(src.data); dd.disposals = picks; dd.disposalYear = dd.year; const sid = 'sc' + Date.now(); setScenarios(p => [...p, { id: sid, name: src.name + ' + sell ' + picks.length + ' unit' + (picks.length > 1 ? 's' : ''), data: dd }]); setCompareBase(src.id); setCompareWith(sid); setDivestOpen(false); };
              // MANAGEMENT OPTIONS (each with pros / cons; some carry a one-click scenario)
              const options = [];
              const surplusN = surplusTrucks + surplusLoaders;
              if (surplusN >= 2) {
                options.push({ title: `Sell / divest surplus units (~${surplusN})`, planner: true, pros: ['One-off cash inflow from the used-equipment sale (improves near-term FCF and liquidity).', 'Removes ongoing depreciation, insurance, registration and standby ownership cost of idle assets.', 'Frees up capital and yard/maintenance capacity; lifts return on capital employed.'], cons: ['Likely a loss on disposal / impairment if sale price is below net book value (P&L hit, though the cash effect is only the shortfall vs proceeds).', 'Loses surge capacity and breakdown cover — costly to re-acquire if volume or quota later recovers.', 'If the units are pledged as bank collateral, a sale may need lender consent, breach the security / borrowing-base covenant, or trigger partial debt repayment.', 'Used heavy-equipment market can be thin and discounted; possible tax on the disposal.'] });
                options.push({ title: 'Off-hire / sublease or redeploy the surplus', pros: ['Generates rental income or cuts idle cost while RETAINING ownership — bank collateral and balance sheet stay intact.', 'Fully reversible if volume returns; keeps the fleet available for ramp-up.'], cons: ['May be hard to place units; mobilisation, transport and recommissioning costs.', 'Wear, R&M and depreciation continue; counterparty / credit risk on any sublease.'] });
                options.push({ title: 'Retain as standby (status quo)', pros: ['Maximum flexibility for volume / quota upside and breakdown cover.', 'No impairment; collateral and lending arrangements untouched.'], cons: ['Idle units keep accruing depreciation and standing ownership cost.', 'Capital tied up in non-earning assets — drags ROCE; replacement capex is already deferred (demand-driven), but the carrying cost remains.'] });
              }
              if (fuelShareB > 25 && Math.abs(effB - effA) > 0.01) options.push({ title: 'Manage diesel-price exposure (pass-through or hedge)', btn: 'fuel pass-through', apply: d => { d.rates.fuelByOwner = true; d.rates.fuelIndex = null; for (const p of d.pits) p.fuelByOwner = true; }, pros: ['A fuel price-adjustment / pass-through clause removes most diesel risk and protects margin and cash.', 'Hedging gives budget certainty over the contract horizon.'], cons: ['Client may resist a pass-through or trade it for a lower base rate.', 'Hedging carries premium, margin-call and basis risk; reimbursement indexation can lag pump prices.'] });
              if (hB.capped) options.push({ title: 'Pursue RKAB quota uplift / additional pit access', btn: 'lift quota', apply: d => { d.quotaPct = null; d.productionTarget = null; }, pros: ['Converts idle capacity into volume and revenue; improves fixed-cost absorption.', 'Defers any fleet-disposal decision by using the equipment you already own.'], cons: ['Regulatory approval is uncertain and can be slow.', 'May require capex (haul roads, additional support gear) and environmental / permitting work.'] });
              if (marginPctB < 10) options.push({ title: 'Re-open commercial terms (rate / BCM or volume)', btn: '+10% rate', apply: d => { const f = 1.1; d.rates.revPerBcm = +(d.rates.revPerBcm * f).toFixed(4); for (const s of d.sites) if (s.revPerBcm != null) s.revPerBcm = +(s.revPerBcm * f).toFixed(4); for (const p of d.pits) if (p.revPerBcm != null) p.revPerBcm = +(p.revPerBcm * f).toFixed(4); }, pros: ['A higher rate/BCM lifts margin directly; more volume dilutes fixed overhead and uses idle capacity.'], cons: ['Commercial pushback and relationship risk; volume needs quota headroom and possibly capex; tender / competitive exposure.'] });
              if (Math.abs((b.pm + b.repair) - (a.pm + a.repair)) > 0.03 * a.cost) options.push({ title: 'Tighten maintenance strategy', pros: ['Reviewing PM intervals and component lives on the worst-variance units (see equipment table) can cut the R&M swing.', 'Better PA scheduling lifts availability without buying iron.'], cons: ['Under-maintaining to save cost raises breakdown and unplanned-downtime risk; needs reliable component-life data.'] });
              if (!options.length) options.push({ title: 'No structural action indicated', pros: ['Variances are immaterial — the two scenarios are economically similar.'], cons: ['Continue to monitor the drivers above for drift.'] });
              const Col = ({ title, items, color }) => <div style={{ flex: '1 1 300px', minWidth: 260 }}><div className="subh" style={{ color, marginTop: 0 }}>{title}</div><ul style={{ margin: 0, paddingLeft: 18 }}>{items.map((t, i) => <li key={i} style={{ marginBottom: 6, lineHeight: 1.4 }}>{t}</li>)}</ul></div>;
              const DivestPlanner = () => { let tProc = 0, tNbv = 0, tLoss = 0, tGain = 0, nSel = 0; divCand.forEach((c, idx) => { if (divEffSell(c.u.id, idx)) { const r = Math.max(0, divResale(c)); tProc += r; tNbv += c.nbv; if (r < c.nbv) tLoss += c.nbv - r; else tGain += r - c.nbv; nSel++; } }); const netPnl = tGain - tLoss; const k = x => '$' + (Math.abs(x) >= 1e6 ? (x / 1e6).toFixed(2) + 'M' : Math.round(x / 1000) + 'k');
                return <div style={{ marginTop: 10, borderTop: '1px solid #332c22', paddingTop: 10 }}>
                  <div className="note" style={{ marginTop: 0 }}>Units are proposed <b>lowest net book value first</b> (the most-depreciated, cheapest-to-write-off iron). Resale figures are <b>web-grounded</b> (recent used-market listings, scaled by remaining life) and <b>editable</b> — adjust to your own valuation. Tick the units to sell; the model books the <b>proceeds as a cash inflow</b> and any <b>shortfall vs book value as an impairment in the P&amp;L</b> (non-cash, so it does not hit EBITDA), and removes the units from every future year.</div>
                  <div className="scrollx"><table className="tbl" style={{ minWidth: 560 }}>
                    <thead><tr><th style={{ width: 34, textAlign: 'center' }}>Sell</th><th>Unit</th><th>Model</th><th className="r">Book value</th><th className="r">Est. resale</th><th className="r">Gain / (loss)</th></tr></thead>
                    <tbody>{divCand.map((c, idx) => { const sell = divEffSell(c.u.id, idx); const r = Math.max(0, divResale(c)); const gl = r - c.nbv; return <tr key={c.u.id} style={sell ? { background: '#f5b21a14' } : {}}>
                      <td style={{ textAlign: 'center' }}><input type="checkbox" checked={sell} onChange={e => setDivestSell(s => ({ ...s, [c.u.id]: e.target.checked }))} /></td>
                      <td>{c.u.assetNo || c.u.id}</td><td className="mut">{c.model}</td>
                      <td className="r">{k(c.nbv)}</td>
                      <td className="r"><Num value={r} onChange={v => setDivestResale(s => ({ ...s, [c.u.id]: v }))} w={88} /></td>
                      <td className="r" style={{ color: gl >= 0 ? '#7fb069' : '#e0584a' }}>{gl >= 0 ? '+' : '\u2212'}{k(Math.abs(gl))}</td>
                    </tr>; })}</tbody>
                  </table></div>
                  <div style={{ display: 'flex', flexWrap: 'wrap', gap: 16, marginTop: 8, alignItems: 'center' }}>
                    <div className="note" style={{ margin: 0, flex: '1 1 320px' }}><b>{nSel}</b> unit{nSel === 1 ? '' : 's'} selected · cash proceeds <b style={{ color: '#7fb069' }}>{k(tProc)}</b> · book value {k(tNbv)} · {tLoss > 0 ? <>impairment / loss (P&amp;L) <b style={{ color: '#e0584a' }}>{k(tLoss)}</b></> : 'no impairment'}{tGain > 0 ? <> · gain on disposal <b style={{ color: '#7fb069' }}>{k(tGain)}</b></> : ''} · net P&amp;L impact <b style={{ color: netPnl >= 0 ? '#7fb069' : '#e0584a' }}>{netPnl >= 0 ? '+' : '\u2212'}{k(Math.abs(netPnl))}</b></div>
                    <button className="sbtn" disabled={!nSel} onClick={applyDivest} style={nSel ? { borderColor: '#7fb069', color: '#7fb069' } : {}}>Apply as scenario ↳ compare</button>
                  </div>
                </div>; };
              const OptCard = ({ o }) => <div style={{ border: '1px solid #332c22', borderRadius: 6, padding: '10px 12px', marginBottom: 10 }}><div style={{ marginBottom: 6, display: 'flex', alignItems: 'center', gap: 8, flexWrap: 'wrap' }}><span className="b">{o.title}</span>{o.planner ? <button className="sbtn" onClick={() => setDivestOpen(v => !v)} style={divestOpen ? { borderColor: '#f5b21a', color: '#f5b21a' } : {}}>{divestOpen ? '▾ Hide divest planner' : '▸ Choose units to sell…'}</button> : o.apply && <button className="sbtn" onClick={() => addOptionScenario(o.btn, o.apply)}>+ Add as scenario ↳ compare</button>}</div><div style={{ display: 'flex', flexWrap: 'wrap', gap: 16 }}><div style={{ flex: '1 1 260px', minWidth: 240 }}><div style={{ color: '#7fb069', fontSize: 11, fontWeight: 600, marginBottom: 3 }}>PROS</div><ul style={{ margin: 0, paddingLeft: 16 }}>{o.pros.map((p, i) => <li key={i} style={{ marginBottom: 3, lineHeight: 1.4 }}>{p}</li>)}</ul></div><div style={{ flex: '1 1 260px', minWidth: 240 }}><div style={{ color: '#e0584a', fontSize: 11, fontWeight: 600, marginBottom: 3 }}>CONS</div><ul style={{ margin: 0, paddingLeft: 16 }}>{o.cons.map((p, i) => <li key={i} style={{ marginBottom: 3, lineHeight: 1.4 }}>{p}</li>)}</ul></div></div>{o.planner && divestOpen && <DivestPlanner />}</div>;
              // context for the in-artifact insight chat — the actual figures behind this comparison
              const _nf = x => (isFinite(x) ? Math.round(x).toLocaleString('en-US') : '—');
              const chatCtx = ['Baseline = "' + A.name + '"; Compare = "' + B.name + '". All figures USD.', '',
                'EXECUTIVE SUMMARY:', ...exec.map(e => '• ' + e), '',
                'KEY RISKS:', ...risks.map(r => '• ' + r), '',
                'HEADLINE METRICS (baseline → compare):',
                '• Revenue: $' + _nf(a.revenue) + ' → $' + _nf(b.revenue),
                '• Total cost: $' + _nf(a.cost) + ' → $' + _nf(b.cost),
                '• Operating margin: $' + _nf(a.margin) + ' → $' + _nf(b.margin) + ' (' + marginPctB.toFixed(1) + '% of revenue)',
                '• Production: ' + _nf(a.bcm) + ' → ' + _nf(b.bcm) + ' BCM; realised $/BCM ' + rpbA.toFixed(2) + ' → ' + rpbB.toFixed(2),
                '• Cost split — fuel $' + _nf(a.fuel) + '→$' + _nf(b.fuel) + ', R&M $' + _nf(a.pm + a.repair) + '→$' + _nf(b.pm + b.repair) + ', owning $' + _nf(a.owning) + '→$' + _nf(b.owning) + ', manpower $' + _nf(a.manpower) + '→$' + _nf(b.manpower) + ', overhead $' + _nf(a.other) + '→$' + _nf(b.other),
                '• Availability PA ' + paA.toFixed(1) + '%→' + paB.toFixed(1) + '%, UA ' + uaA.toFixed(1) + '%→' + uaB.toFixed(1) + '%',
                '• Truck productivity ' + Math.round(hA.pTruck || 0) + '→' + Math.round(hB.pTruck || 0) + ' BCM/hr, haul distance ' + (hA.dist || 0).toFixed(2) + '→' + (hB.dist || 0).toFixed(2) + ' km, ~' + Math.round(hB.trucksExcess || 0) + ' surplus trucks / ' + Math.round(hB.loadersExcess || 0) + ' surplus excavators',
                ...(mA && mB ? ['• Cumulative ' + mB.nYears + 'yr free cash flow: $' + _nf(endc(mA)) + ' → $' + _nf(endc(mB))] : []),
                '', 'FULL VARIANCE LEDGER:', ...material.map(m => '• ' + m)].join('\n');
              return <Panel title={(L ? 'Ringkasan eksekutif — ' : 'Executive summary — ') + B.name + ' vs ' + A.name} action={<button className="sbtn" onClick={() => setExecLang(x => x === 'en' ? 'id' : 'en')}>{execLang === 'en' ? '🌐 Bahasa Indonesia' : '🌐 English'}</button>}>
                <div style={{ display: 'flex', flexWrap: 'wrap', gap: 24 }}>
                  <Col title={tr('Executive summary', 'Ringkasan eksekutif')} items={exec} color="#7fb0c0" />
                  <Col title={tr('Key risks', 'Risiko utama')} items={risks} color="#e0584a" />
                </div>
                <button className="sbtn" style={{ marginTop: 6 }} onClick={() => setShowLedger(s => !s)}>{showLedger ? (L ? '▾ Sembunyikan' : '▾ Hide') : (L ? '▸ Tampilkan' : '▸ Show')} {tr('full variance ledger', 'rincian varians lengkap')} ({material.length})</button>
                {showLedger && <div style={{ marginTop: 10, borderTop: '1px solid #332c22', paddingTop: 10 }}>
                  <div className="subh" style={{ marginTop: 0 }}>Full variance ledger — every variable</div>
                  <ul style={{ margin: 0, paddingLeft: 18, columns: 2, columnGap: 28 }}>{material.map((t, i) => <li key={i} style={{ marginBottom: 4, lineHeight: 1.35, breakInside: 'avoid' }}>{t}</li>)}</ul>
                  {flatLine && <div className="note" style={{ marginTop: 8 }}>{flatLine}</div>}
                </div>}
                <div className="subh" style={{ color: '#f5b21a' }}>Management options — pros &amp; cons</div>
                {options.map((o, i) => <OptCard key={i} o={o} />)}
                <div className="note">The executive summary keeps the headline movers; expand the ledger to see <b>every</b> driver, cost bucket, UA component, cycle leg and cash-flow line. Options are trade-offs for management to weigh — not financial advice. The <b>Sell / divest</b> option opens an interactive planner: it proposes the lowest-book-value units, shows a web-grounded (editable) resale estimate per unit, and on <b>Apply</b> clones <i>{B.name}</i> with those units sold — booking the <b>proceeds as a cash inflow</b> and any <b>shortfall vs net book value as a P&amp;L impairment</b> (non-cash, excluded from EBITDA), and removing the units from every future year. It ignores any bank-collateral / covenant constraints, which remain a management judgement.</div>
                <InsightChat key={A.id + '|' + B.id} context={chatCtx} />
              </Panel>;
            })()}
            {scenarios.length < 2 && <div className="warn">Only one scenario saved. Use <b>+ New</b> or <b>Duplicate</b> in the Scenario bar up top to add more, then compare them here.</div>}
            {(() => {
              const A = cmpA, B = cmpB, withId = cmpWithId;
              if (!A || !B) return null;
              const vcell = (a, b, fmt, dir, dp) => {
                const d = b - a, base = Math.abs(a) > 1e-9 ? d / Math.abs(a) * 100 : 0;
                const good = dir === 0 ? null : (d * dir > 1e-9 ? true : (d * dir < -1e-9 ? false : null));
                const col = good == null ? '#968b78' : (good ? '#7fb069' : '#e0584a');
                return <><td className="r">{fmt(a)}</td><td className="r b">{fmt(b)}</td><td className="r" style={{ color: col }}>{d >= 0 ? '+' : '\u2212'}{fmt(Math.abs(d))}</td><td className="r" style={{ color: col, fontSize: 11 }}>{Math.abs(a) > 1e-9 ? (base >= 0 ? '+' : '\u2212') + Math.abs(base).toFixed(dp ?? 1) + '%' : '—'}</td></>;
              };
              const fInt = x => num(Math.round(x)), fPct = x => x.toFixed(1) + '%', fBcmHr = x => num(Math.round(x)), fBcm = x => (x / 1e6).toFixed(2) + 'M', fUsd2 = x => '$' + x.toFixed(2), fUsd3 = x => '$' + x.toFixed(3), fML = x => (x / 1e6).toFixed(1), fM = x => usdM(x);
              const driverRows = [
                ['Equipment units (total)', c => Object.keys(c.res.byUnitMonth).length, fInt, 0],
                ['Excavators / loaders', c => (c.totals.haul || {}).nLoaders || 0, fInt, 0],
                ['Haul trucks', c => (c.totals.haul || {}).nTrucks || 0, fInt, 0],
                ['Physical availability (PA)', c => c.res.availYr.pa, fPct, 1],
                ['Use of availability (UA)', c => c.res.availYr.ua, fPct, 1],
                ['Effective utilization (EU)', c => c.res.availYr.eu, fPct, 1],
                ['Excavator productivity (BCM/hr)', c => (c.totals.haul || {}).loaderProd || 0, fBcmHr, 1],
                ['Truck productivity (BCM/hr)', c => (c.totals.haul || {}).pTruck || 0, fBcmHr, 1],
                ['Total OB volume (BCM)', c => c.totals.bcm, fBcm, 1],
                ['Revenue / BCM', c => c.totals.bcm > 0 ? c.totals.revenue / c.totals.bcm : 0, fUsd2, 1],
                ['Fuel consumption (ML)', c => c.totals.fuelLitres || 0, fML, -1],
                ['Fuel price — effective ($/L)', c => (c.totals.fuelLitres > 0 ? c.totals.fuel / c.totals.fuelLitres : (c.data.rates.fuelPrice || 0)), fUsd3, -1],
              ];
              const costRows = [
                ['Revenue', c => c.totals.revenue, fM, 1],
                ['Fuel', c => c.totals.fuel, fM, -1],
                ['R&M (PM + repair)', c => c.totals.pm + c.totals.repair, fM, -1],
                ['Owning (deprec. + rental)', c => c.totals.owning, fM, -1],
                ['Manpower', c => c.totals.manpower, fM, -1],
                ['Overhead', c => c.totals.other, fM, -1],
                ...(((A.totals.impair || 0) > 1 || (B.totals.impair || 0) > 1) ? [['Loss on disposal', c => c.totals.impair || 0, fM, -1]] : []),
                ['Total cost', c => c.totals.cost, fM, -1],
                ['Gross profit', c => c.totals.margin, fM, 1],
              ];
              // equipment-by-equipment variance: join by unit id (same fleet across scenarios)
              const unitAgg = (res, uid, metric) => {
                const cells = res.byUnitMonth[uid]; if (!cells) return null;
                if (metric === 'pa') { let rd = 0, sb = 0, dn = 0; for (const c of cells) { rd += c.ready; sb += c.standby; dn += c.down; } const t = rd + sb + dn; return t > 0 ? (rd + sb) / t * 100 : 0; }
                let v = 0; for (const c of cells) { v += metric === 'cost' ? (c.fuel + c.pm + c.repair + c.own) : metric === 'fuel' ? c.fuel : metric === 'rm' ? (c.pm + c.repair) : metric === 'own' ? c.own : metric === 'bcm' ? c.bcm : metric === 'smu' ? c.smu : 0; }
                return v;
              };
              const EQM = { cost: ['Total cost', fM], fuel: ['Fuel', fM], rm: ['R&M', fM], own: ['Owning', fM], bcm: ['BCM', fBcm], smu: ['SMU hrs', fInt], pa: ['PA %', fPct] };
              const eqFmt = EQM[eqVarMetric][1], eqIsPct = eqVarMetric === 'pa';
              const codeOf = mid => (A.data.models.find(m => m.id === mid) || {}).code || mid;
              const classOf2 = mid => (A.data.models.find(m => m.id === mid) || {}).classification || 'Support';
              const eqRows = A.data.units
                .filter(u => eqVarClass === 'all' || classOf2(u.modelId) === eqVarClass)
                .map(u => { const a = unitAgg(A.res, u.id, eqVarMetric), b = unitAgg(B.res, u.id, eqVarMetric); return { asset: u.assetNo, model: codeOf(u.modelId), a: a || 0, b: b || 0, d: (b || 0) - (a || 0) }; })
                .filter(r => Math.abs(r.d) > (eqIsPct ? 0.05 : 1))
                .sort((x, y) => Math.abs(y.d) - Math.abs(x.d));
              const eqTot = eqRows.reduce((s, r) => ({ a: s.a + r.a, b: s.b + r.b }), { a: 0, b: 0 });
              return <>
                <Panel title={'Operational & driver variance — ' + B.name + ' vs ' + A.name}>
                  <div className="scrollx">
                    <table className="tbl" style={{ minWidth: 560 }}>
                      <thead><tr><th>Driver</th><th className="r">{A.name}</th><th className="r">{B.name}</th><th className="r">Variance</th><th className="r">%</th></tr></thead>
                      <tbody>
                        {driverRows.map(([label, get, fmt, dir], i) => <tr key={i}><td>{label}</td>{vcell(get(A), get(B), fmt, dir, 1)}</tr>)}
                      </tbody>
                    </table>
                  </div>
                  <div className="note">Baseline (budget) vs comparison scenario. Green = favourable, red = adverse (for fuel consumption and price, an increase is adverse). PA/UA/EU variances are in percentage points. Fuel consumption is volume (cost ÷ price), so it isolates the <i>physical</i> burn from the price effect shown on the row below — together they bridge the fuel-cost variance in the next table.</div>
                </Panel>
                {(() => {
                  const avA = A.res.availYr, avB = B.res.availYr; const availA = avA.ready + avA.standby, availB = avB.ready + avB.standby;
                  const fMin = x => x.toFixed(2) + ''; const pp = (a, b) => { const d = b - a; return { d, txt: (d >= 0 ? '+' : '\u2212') + Math.abs(d).toFixed(1) }; };
                  // UA decomposition: standby causes as % of available time (each is a drag on UA; UA = 100% - sum of these)
                  const uaRows = [
                    ['Rain & slippery', A.totals.sbRain, B.totals.sbRain, 'rain'],
                    ['Fog', A.totals.sbFog, B.totals.sbFog, 'fog'],
                    ['Calendar stoppages (holiday / fasting / client)', A.totals.sbCal, B.totals.sbCal, 'cal'],
                    ['Operational delays (rest, prayer, blasting, refuel, setup…)', A.totals.sbDelay, B.totals.sbDelay, 'delay'],
                    ['Deployment surplus (idle trucks / capped excavators)', A.totals.sbSurplus, B.totals.sbSurplus, 'surplus'],
                  ];
                  // break the operational-delays bucket into the specific named delays (split total sbDelay by each delay's share of planned standby hours, year-scoped)
                  const DLBL = { meal: 'Rest / meal breaks', fridayPray: 'Friday-prayer time', dailyPray: 'Daily-prayer breaks', refueling: 'Refuelling stops', safety: 'Safety / toolbox meetings', blasting: 'Blasting stops', shiftChange: 'Shift-change time', prepareFront: 'Loading-area (front) setup', prepareDisposal: 'Dump-area (disposal) setup', gangguan: 'Operational disturbances', addedStandby: 'Extra standby (scenario lever)' };
                  const dH = data => { const o = {}; const u = data.util || {}; const yr = data.year; for (const pid in u) { const sh = u[pid][yr] || u[pid][Object.keys(u[pid])[0]]; if (!sh || !sh.delays) continue; for (let m = 0; m < 12; m++) { const cd = new Date(+(yr || 2026), m + 1, 0).getDate(); const shifts = (sh.shiftsPerDay || 0) * cd, wks = cd / 7; for (const k in sh.delays) { const d = sh.delays[k]; if (!d) continue; o[k] = (o[k] || 0) + (d.per === 'week' ? wks : shifts) * (d.times || 1) * (d.min || 0) / 60; } } } return o; };
                  const dhA = dH(A.data), dhB = dH(B.data); const denA = Object.values(dhA).reduce((s, v) => s + v, 0) || 1, denB = Object.values(dhB).reduce((s, v) => s + v, 0) || 1;
                  const delayKeyRows = [...new Set([...Object.keys(dhA), ...Object.keys(dhB)])].map(k => ({ k, ha: A.totals.sbDelay * (dhA[k] || 0) / denA, hb: B.totals.sbDelay * (dhB[k] || 0) / denB })).filter(r => r.ha > 1 || r.hb > 1).sort((x, y) => Math.abs(y.hb - y.ha) - Math.abs(x.hb - x.ha));
                  const hA = A.totals.haul || {}, hB = B.totals.haul || {}, spA = hA.spot || {}, spB = hB.spot || {};
                  const cycRows = [
                    ['Spot at loader', spA.spotLoad || 0, spB.spotLoad || 0],
                    ['Loading (set by excavator pairing)', hA.loadMin || 0, hB.loadMin || 0],
                    ['Haul loaded', hA.travLoaded || 0, hB.travLoaded || 0],
                    ['Haul empty (return)', hA.travEmpty || 0, hB.travEmpty || 0],
                    ['Spot at dump + dump + queue', (spA.spotDump || 0) + (spA.dump || 0) + (spA.queue || 0), (spB.spotDump || 0) + (spB.dump || 0) + (spB.queue || 0)],
                  ];
                  return <>
                    <Panel title={'Utilization (UA) variance decomposition — ' + B.name + ' vs ' + A.name}>
                      <div className="scrollx">
                        <table className="tbl" style={{ minWidth: 600 }}>
                          <thead><tr><th>Component (share of available time)</th><th className="r">{A.name}</th><th className="r">{B.name}</th><th className="r">Δ (pp)</th><th className="r">Δ (hrs)</th></tr></thead>
                          <tbody>
                            <tr className="totrow"><td className="b">Use of availability (UA)</td><td className="r b">{avA.ua.toFixed(1)}%</td><td className="r b">{avB.ua.toFixed(1)}%</td>{(() => { const p = pp(avA.ua, avB.ua); return <><td className="r b" style={{ color: p.d >= 0 ? '#7fb069' : '#e0584a' }}>{p.txt}</td><td /></>; })()}</tr>
                            {uaRows.map(([label, sa, sb, rowKey], i) => { const pa = availA > 0 ? sa / availA * 100 : 0, pb = availB > 0 ? sb / availB * 100 : 0; const p = pp(pa, pb); const parent = <tr key={i}><td className="mut" style={{ paddingLeft: 18 }}>− {label}</td><td className="r">{pa.toFixed(1)}%</td><td className="r b">{pb.toFixed(1)}%</td><td className="r" style={{ color: p.d <= 0 ? '#7fb069' : '#e0584a' }}>{p.txt}</td><td className="r mut" style={{ fontSize: 11 }}>{(sb - sa) >= 0 ? '+' : '\u2212'}{num(Math.round(Math.abs(sb - sa)))}</td></tr>; if (rowKey !== 'delay' || !delayKeyRows.length) return parent; const subs = delayKeyRows.map((r, j) => { const spa = availA > 0 ? r.ha / availA * 100 : 0, spb = availB > 0 ? r.hb / availB * 100 : 0; const sp = pp(spa, spb); return <tr key={'dly' + j}><td style={{ paddingLeft: 36, fontSize: 11, color: '#9a8' }}>· {DLBL[r.k] || r.k}</td><td className="r mut" style={{ fontSize: 11 }}>{spa.toFixed(1)}%</td><td className="r" style={{ fontSize: 11 }}>{spb.toFixed(1)}%</td><td className="r" style={{ color: sp.d <= 0 ? '#7fb069' : '#e0584a', fontSize: 11 }}>{sp.txt}</td><td className="r mut" style={{ fontSize: 11 }}>{(r.hb - r.ha) >= 0 ? '+' : '\u2212'}{num(Math.round(Math.abs(r.hb - r.ha)))}</td></tr>; }); return [parent, ...subs]; })}
                          </tbody>
                        </table>
                      </div>
                      <div className="note">UA = operating ÷ available, so every standby cause below is a <b>drag</b> on UA and the five shares plus UA sum to 100% of available time. <b>Operational delays are broken out by specific cause</b> (rest, prayer, blasting, refuel, setup, extra scenario standby…), each split from the bucket by its share of planned standby hours — so you can see exactly which delay moved (e.g. higher rest time or an added-standby lever), not just the aggregate. Read the Δ (pp) column to see what moved; for UA a positive Δ is good (green), and for each standby cause a smaller share is good.</div>
                    </Panel>
                    <Panel title={'Productivity variance decomposition — ' + B.name + ' vs ' + A.name}>
                      <div className="scrollx">
                        <table className="tbl" style={{ minWidth: 560 }}>
                          <thead><tr><th>Truck cycle (min)</th><th className="r">{A.name}</th><th className="r">{B.name}</th><th className="r">Δ</th></tr></thead>
                          <tbody>
                            {cycRows.map(([label, ca, cb], i) => { const d = cb - ca; return <tr key={i}><td className="mut">{label}</td><td className="r">{fMin(ca)}</td><td className="r b">{fMin(cb)}</td><td className="r" style={{ color: Math.abs(d) < 0.005 ? '#968b78' : (d < 0 ? '#7fb069' : '#e0584a') }}>{d >= 0 ? '+' : '\u2212'}{fMin(Math.abs(d))}</td></tr>; })}
                            <tr className="totrow"><td className="b">Total cycle time</td><td className="r b">{fMin(hA.cycleMin || 0)}</td><td className="r b">{fMin(hB.cycleMin || 0)}</td>{(() => { const d = (hB.cycleMin || 0) - (hA.cycleMin || 0); return <td className="r b" style={{ color: d < 0 ? '#7fb069' : '#e0584a' }}>{d >= 0 ? '+' : '\u2212'}{fMin(Math.abs(d))}</td>; })()}</tr>
                            <tr className="totrow"><td className="b">Truck productivity (BCM/hr)</td><td className="r b">{num(Math.round(hA.pTruck || 0))}</td><td className="r b">{num(Math.round(hB.pTruck || 0))}</td>{(() => { const d = (hB.pTruck || 0) - (hA.pTruck || 0); return <td className="r b" style={{ color: d >= 0 ? '#7fb069' : '#e0584a' }}>{d >= 0 ? '+' : '\u2212'}{num(Math.round(Math.abs(d)))}</td>; })()}</tr>
                            <tr><td className="mut">Haul distance (km)</td><td className="r">{(hA.dist || 0).toFixed(2)}</td><td className="r b">{(hB.dist || 0).toFixed(2)}</td>{(() => { const d = (hB.dist || 0) - (hA.dist || 0); return <td className="r" style={{ color: Math.abs(d) < 0.005 ? '#968b78' : (d < 0 ? '#7fb069' : '#e0584a') }}>{d >= 0 ? '+' : '\u2212'}{Math.abs(d).toFixed(2)}</td>; })()}</tr>
                            <tr><td className="mut">Payload (BCM/load)</td><td className="r">{(hA.payload || 0).toFixed(1)}</td><td className="r b">{(hB.payload || 0).toFixed(1)}</td>{(() => { const d = (hB.payload || 0) - (hA.payload || 0); return <td className="r" style={{ color: Math.abs(d) < 0.05 ? '#968b78' : (d > 0 ? '#7fb069' : '#e0584a') }}>{d >= 0 ? '+' : '\u2212'}{Math.abs(d).toFixed(1)}</td>; })()}</tr>
                            <tr className="totrow"><td className="b">Excavator productivity (BCM/hr)</td><td className="r b">{num(Math.round(hA.loaderProd || 0))}</td><td className="r b">{num(Math.round(hB.loaderProd || 0))}</td>{(() => { const d = (hB.loaderProd || 0) - (hA.loaderProd || 0); return <td className="r b" style={{ color: d >= 0 ? '#7fb069' : '#e0584a' }}>{d >= 0 ? '+' : '\u2212'}{num(Math.round(Math.abs(d)))}</td>; })()}</tr>
                          </tbody>
                        </table>
                      </div>
                      <div className="note">Truck productivity is payload ÷ cycle time, so a lower BCM/hr traces directly to a longer cycle — the rows above show <i>which leg</i>: longer hauls (distance/speed up), slower loading (excavator pairing), or more spot/dump/queue. Excavator productivity is the loader burn rate (e.g. a wet year cuts it; payload and pairing then flow into the truck loading time). Green = faster cycle / higher productivity.</div>
                    </Panel>
                  </>;
                })()}
                <Panel title={'Cost & revenue bucket variance — ' + B.name + ' vs ' + A.name}>
                  <div className="scrollx">
                    <table className="tbl" style={{ minWidth: 560 }}>
                      <thead><tr><th>Bucket</th><th className="r">{A.name}</th><th className="r">{B.name}</th><th className="r">Variance</th><th className="r">%</th></tr></thead>
                      <tbody>
                        {costRows.map(([label, get, fmt, dir], i) => <tr key={i} className={label === 'Total cost' || label === 'Gross profit' || label === 'Revenue' ? 'totrow' : ''}><td className={label === 'Total cost' || label === 'Gross profit' || label === 'Revenue' ? 'b' : ''}>{label}</td>{vcell(get(A), get(B), fmt, dir, 1)}</tr>)}
                      </tbody>
                    </table>
                  </div>
                  <div className="note">All-in O&O cost buckets. Variance = comparison − baseline; green reduces cost / lifts profit, red the reverse. This ties to the driver table above: e.g. a fuel-cost variance decomposes into the fuel-consumption (volume) and fuel-price rows there.</div>
                </Panel>
                {(() => {
                  const mA = compareMulti[A.id], mB = compareMulti[B.id]; if (!mA || !mB) return null;
                  const sm = (m, k) => m.years.reduce((s, y) => s + (y[k] || 0), 0);
                  const endCum = m => m.years.length ? m.years[m.years.length - 1].cumFCF : 0;
                  const cfRows = [
                    ['EBITDA (Σ horizon)', sm(mA, 'ebitda'), sm(mB, 'ebitda'), fM, 1],
                    ['Δ working capital', sm(mA, 'dNWC'), sm(mB, 'dNWC'), fM, -1],
                    ['Operating cash flow', sm(mA, 'cfo'), sm(mB, 'cfo'), fM, 1],
                    ['Growth capex', sm(mA, 'growthCapex'), sm(mB, 'growthCapex'), fM, -1],
                    ['Replacement capex', sm(mA, 'replCapex'), sm(mB, 'replCapex'), fM, -1],
                    ['Salvage proceeds', sm(mA, 'salvage'), sm(mB, 'salvage'), fM, 1],
                    ['Free cash flow (Σ horizon)', sm(mA, 'fcf'), sm(mB, 'fcf'), fM, 1],
                    ['Cumulative FCF (end)', endCum(mA), endCum(mB), fM, 1],
                  ];
                  const yrsA = mA.years, yrsB = mB.years, n = Math.max(yrsA.length, yrsB.length);
                  return <Panel title={'Cash-flow comparison (' + mA.baseYear + '\u2013' + (mA.baseYear + mA.nYears - 1) + ') — ' + B.name + ' vs ' + A.name}>
                    <div className="scrollx">
                      <table className="tbl" style={{ minWidth: 560 }}>
                        <thead><tr><th>Cash flow ({mA.nYears}-yr)</th><th className="r">{A.name}</th><th className="r">{B.name}</th><th className="r">Variance</th><th className="r">%</th></tr></thead>
                        <tbody>
                          {cfRows.map(([label, a, b, fmt, dir], i) => <tr key={i} className={label.startsWith('Free cash') || label.startsWith('Cumulative') || label.startsWith('Operating') ? 'totrow' : ''}><td className={label.startsWith('Free cash') || label.startsWith('Cumulative') || label.startsWith('Operating') ? 'b' : ''}>{label}</td>{vcell(a, b, fmt, dir, 0)}</tr>)}
                        </tbody>
                      </table>
                    </div>
                    <div className="scrollx" style={{ marginTop: 10 }}>
                      <table className="tbl" style={{ minWidth: 480 }}>
                        <thead><tr><th>FCF by year</th>{Array.from({ length: n }, (_, i) => <th key={i} className="r">{mA.baseYear + i}</th>)}</tr></thead>
                        <tbody>
                          <tr><td className="mut">{A.name}</td>{Array.from({ length: n }, (_, i) => <td key={i} className="r mut">{yrsA[i] ? fM(yrsA[i].fcf) : '—'}</td>)}</tr>
                          <tr><td className="b">{B.name}</td>{Array.from({ length: n }, (_, i) => <td key={i} className="r b">{yrsB[i] ? fM(yrsB[i].fcf) : '—'}</td>)}</tr>
                          <tr><td className="mut">Δ</td>{Array.from({ length: n }, (_, i) => { const d = (yrsB[i] ? yrsB[i].fcf : 0) - (yrsA[i] ? yrsA[i].fcf : 0); return <td key={i} className="r" style={{ color: d >= 0 ? '#7fb069' : '#e0584a', fontSize: 11 }}>{d >= 0 ? '+' : '\u2212'}{fM(Math.abs(d))}</td>; })}</tr>
                        </tbody>
                      </table>
                    </div>
                    <div className="note">Full multi-year cash flow for each scenario (demand-driven replacement capex, growth capex, salvage proceeds and working-capital movements all included), so the comparison reflects cash, not just P&L. A scenario can look worse on profit yet better on cash — e.g. deferring replacement capex into surplus, or releasing working capital. Pre-tax and pre-financing.</div>
                  </Panel>;
                })()}
                <Panel title="Equipment-by-equipment variance" action={<><Sel value={eqVarMetric} onChange={setEqVarMetric} options={Object.keys(EQM).map(k => ({ v: k, l: EQM[k][0] }))} /> <Sel value={eqVarClass} onChange={setEqVarClass} options={[{ v: 'all', l: 'All classes' }, { v: 'Production', l: 'Production' }, { v: 'Support', l: 'Support' }]} /></>}>
                  {eqRows.length === 0 ? <div className="note">No per-unit differences for this metric between the two scenarios (the change may not affect individual units, e.g. a fleet-wide overhead or quota).</div> : <>
                    <div className="scrollx" style={{ maxHeight: 420, overflowY: 'auto' }}>
                      <table className="tbl" style={{ minWidth: 520 }}>
                        <thead><tr><th>Asset</th><th>Model</th><th className="r">{A.name}</th><th className="r">{B.name}</th><th className="r">Variance</th><th className="r">%</th></tr></thead>
                        <tbody>
                          {eqRows.map((r, i) => { const dp = Math.abs(r.a) > 1e-9 ? r.d / Math.abs(r.a) * 100 : 0; const col = eqIsPct ? (r.d > 0 ? '#7fb069' : '#e0584a') : (r.d < 0 ? '#7fb069' : '#e0584a'); return <tr key={i}><td>{r.asset}</td><td className="mut">{r.model}</td><td className="r">{eqFmt(r.a)}</td><td className="r b">{eqFmt(r.b)}</td><td className="r" style={{ color: col }}>{r.d >= 0 ? '+' : '\u2212'}{eqFmt(Math.abs(r.d))}</td><td className="r" style={{ color: col, fontSize: 11 }}>{Math.abs(r.a) > 1e-9 ? (dp >= 0 ? '+' : '\u2212') + Math.abs(dp).toFixed(0) + '%' : '—'}</td></tr>; })}
                        </tbody>
                        {!eqIsPct && <tfoot><tr className="totrow"><td className="b">Total ({eqRows.length})</td><td /><td className="r b">{eqFmt(eqTot.a)}</td><td className="r b">{eqFmt(eqTot.b)}</td><td className="r b" style={{ color: (eqTot.b - eqTot.a) < 0 ? '#7fb069' : '#e0584a' }}>{(eqTot.b - eqTot.a) >= 0 ? '+' : '\u2212'}{eqFmt(Math.abs(eqTot.b - eqTot.a))}</td><td /></tr></tfoot>}
                      </table>
                    </div>
                    <div className="note">Units sorted by largest absolute change, matched by asset ID across the two scenarios. For cost/fuel/R&M/owning, green = lower in the comparison; for BCM/SMU/PA, green = higher. Use the class filter to focus on production gear. {eqVarMetric === 'pa' ? 'PA is in percentage points.' : 'The footer totals reconcile to the fleet bucket above.'}</div>
                  </>}
                </Panel>
              </>;
            })()}
            <Panel title="Scenario comparison — P&L" action={<span className="mut" style={{ fontSize: 11 }}>columns:</span>}>
              <div className="chips">
                {COMPARE_METRICS.map(m => <button key={m.id} className={'chip' + (compareCols.includes(m.id) ? ' on' : '')} onClick={() => setCompareCols(c => c.includes(m.id) ? c.filter(x => x !== m.id) : [...c, m.id])}>{m.l}</button>)}
              </div>
              <div className="scrollx">
                <table className="tbl">
                  <thead><tr><th>Scenario</th>{COMPARE_METRICS.filter(m => compareCols.includes(m.id)).map(m => <th key={m.id} className="r">{m.l}</th>)}</tr></thead>
                  <tbody>
                    {cmp.map(c => { const t = c.totals; const isBase = base && c.id === base.id; return <tr key={c.id} className={c.id === activeId ? 'activerow' : ''}>
                      <td>{c.name}{c.id === activeId && <span className="mut"> · active</span>}{isBase && <span className="mut"> · base</span>}</td>
                      {COMPARE_METRICS.filter(m => compareCols.includes(m.id)).map(m => {
                        if (m.special) { const d = base ? t.margin - base.totals.margin : 0; const dp = base && base.totals.margin ? d / Math.abs(base.totals.margin) * 100 : 0; return <td key={m.id} className={'r' + (d < 0 ? ' over' : '')}>{isBase ? '—' : (d >= 0 ? '+' : '') + usdM(d) + (base.totals.margin ? ' (' + (dp >= 0 ? '+' : '') + dp.toFixed(1) + '%)' : '')}</td>; }
                        return <td key={m.id} className="r">{m.fmt(m.get(t))}</td>;
                      })}
                    </tr>; })}
                  </tbody>
                </table>
              </div>
              <div className="note">Click a column chip to show/hide it. Δ profit vs base compares gross profit against the selected baseline. Switch which scenario you're editing with the Scenario selector in the header.</div>
            </Panel>

            <Panel title="Revenue · cost · profit — by metric across scenarios">
              <ResponsiveContainer width="100%" height={300}>
                <BarChart data={rcpByMetric} margin={{ top: 8, right: 8, left: 8, bottom: 0 }}>
                  <CartesianGrid stroke="#332c22" vertical={false} />
                  <XAxis dataKey="metric" tick={{ fill: '#968b78', fontSize: 12 }} axisLine={{ stroke: '#332c22' }} tickLine={false} interval={0} />
                  <YAxis tickFormatter={v => '$' + (v / 1e6).toFixed(0) + 'M'} tick={{ fill: '#968b78', fontSize: 11 }} axisLine={false} tickLine={false} width={44} />
                  <Tooltip content={<TT money />} cursor={{ fill: '#ffffff08' }} />
                  <Legend wrapperStyle={{ fontSize: 11 }} />
                  {cmp.map((c, i) => <Bar key={c.id} dataKey={c.id} name={c.name} fill={SCN_COLORS[i % SCN_COLORS.length]} radius={[3, 3, 0, 0]} />)}
                </BarChart>
              </ResponsiveContainer>
              <div className="note">Each cluster is one metric (revenue, all-in cost, gross profit); each coloured bar is a scenario, so you read revenue-vs-revenue, cost-vs-cost and profit-vs-profit directly across scenarios. Profit bars dip below zero where cost exceeds revenue.</div>
            </Panel>

            <div className="grid2">
              <Panel title="Cost by category — by scenario">
                <ResponsiveContainer width="100%" height={300}>
                  <BarChart data={chartData} margin={{ top: 8, right: 8, left: 8, bottom: 0 }}>
                    <CartesianGrid stroke="#332c22" vertical={false} />
                    <XAxis dataKey="name" tick={{ fill: '#968b78', fontSize: 11 }} axisLine={{ stroke: '#332c22' }} tickLine={false} interval={0} />
                    <YAxis tickFormatter={v => '$' + (v / 1e6).toFixed(0) + 'M'} tick={{ fill: '#968b78', fontSize: 11 }} axisLine={false} tickLine={false} width={44} />
                    <Tooltip content={<TT />} cursor={{ fill: '#ffffff08' }} />
                    {catKeys.map(k => <Bar key={k} dataKey={k} stackId="a" fill={CAT_COLORS[k]} name={CAT_LABELS[k]} />)}
                  </BarChart>
                </ResponsiveContainer>
                <Legenda />
              </Panel>
              <Panel title="Cost per SMU hr — by scenario">
                <ResponsiveContainer width="100%" height={300}>
                  <BarChart data={perHrData} margin={{ top: 8, right: 8, left: 8, bottom: 0 }}>
                    <CartesianGrid stroke="#332c22" vertical={false} />
                    <XAxis dataKey="name" tick={{ fill: '#968b78', fontSize: 11 }} axisLine={{ stroke: '#332c22' }} tickLine={false} interval={0} />
                    <YAxis tickFormatter={v => '$' + v.toFixed(0)} tick={{ fill: '#968b78', fontSize: 11 }} axisLine={false} tickLine={false} width={40} />
                    <Tooltip content={<TT money />} cursor={{ fill: '#ffffff08' }} />
                    <Bar dataKey="perHr" fill="#f5b21a" radius={[3, 3, 0, 0]} />
                  </BarChart>
                </ResponsiveContainer>
                <div className="note">Blended O&O cost per SMU hour across the whole fleet, by scenario.</div>
              </Panel>
            </div>
            <div className="note">Comparison runs the full model for each scenario (cached per scenario, so only edited ones recompute). With many scenarios the first open of this tab may take a moment.</div>
          </>;
        })()}

        {tab === 'multi' && (() => {
          const yrs = multi.years;
          const repByYear = {}; for (const r of multi.replacements) (repByYear[r.year] || (repByYear[r.year] = [])).push(r);
          const f0 = x => '$' + (x / 1e6).toFixed(1) + 'M';
          const anyImpair = multi.years.some(y => (y.impair || 0) > 1);
          const pnlRows = [
            ['Revenue', y => y.totals.revenue, false],
            ['Fuel', y => y.totals.fuel, true], ['R&M', y => y.totals.pm + y.totals.repair, true], ['Depreciation', y => y.totals.dep, true], ['Rental', y => y.totals.rent, true], ['Manpower', y => y.totals.manpower, true], ['Overhead', y => y.totals.other, true],
            ...(anyImpair ? [['Loss on disposal (impairment)', y => y.impair || 0, true]] : []),
            ['Total cost', y => y.totals.cost, false], ['Gross profit', y => y.totals.margin, false],
          ];
          return (<>
            <Panel title="Multi-year projection — assumptions" action={<Sel value={multiView} onChange={setMultiView} options={[{ v: 'all', l: 'Year by year' }, ...multi.years.map(y => ({ v: String(y.year), l: y.year + ' · monthly' }))]} />}>
              <div className="rategrid">
                <label>Projection years <Num value={data.proj.years} onChange={v => update(d => d.proj.years = Math.max(1, Math.min(15, Math.round(v))))} w={70} /></label>
                <label>Volume growth %/yr <span className="mut">(default)</span> <Num value={+((data.proj.volGrowth || 0) * 100).toFixed(1)} onChange={v => update(d => d.proj.volGrowth = (v || 0) / 100)} w={70} /></label>
                <label>AR days <span className="mut">(default)</span> <Num value={data.proj.arDays} onChange={v => update(d => d.proj.arDays = Math.max(0, v))} w={70} /></label>
                <label>AP days <span className="mut">(default)</span> <Num value={data.proj.apDays} onChange={v => update(d => d.proj.apDays = Math.max(0, v))} w={70} /></label>
              </div>
              <div className="note">Each year rolls every machine's meter forward by its annual SMU; depreciation tapers as units age and resets when a unit is replaced. <b>Volume growth</b> is met by <b>adding owned equipment</b>: excavators and support scale with the volume target each year, while haul trucks are added only once the existing surplus is absorbed — so the build-up shows as <b>growth capex</b> (separate from replacement capex), and the new units then age and replace on their own cycle. Other utilisation and rates are held at current settings across all {multi.nYears} years (edit the base case on the other tabs, or stack a preset, to flex them). Figures are nominal USD, pre-tax and pre-financing.</div>
            </Panel>

            {multiView === 'all' ? (<>

            <Panel title={'P&L projection — ' + multi.baseYear + '\u2013' + (multi.baseYear + multi.nYears - 1)}>
              <div className="scrollx">
                <table className="tbl" style={{ minWidth: 560 }}>
                  <thead><tr><th>USD</th>{yrs.map(y => <th key={y.year} className="r">{y.year}</th>)}</tr></thead>
                  <tbody>
                    {pnlRows.map(([label, get, indent], i) => <tr key={i} className={label === 'Total cost' || label === 'Gross profit' ? 'totrow' : ''}><td className={indent ? 'mut' : 'b'} style={indent ? { paddingLeft: 18 } : null}>{label}</td>{yrs.map(y => <td key={y.year} className={'r' + (indent ? ' mut' : ' b')}>{f0(get(y))}</td>)}</tr>)}
                    <tr><td className="mut" style={{ paddingLeft: 18 }}>Margin %</td>{yrs.map(y => <td key={y.year} className="r mut">{(y.totals.margin / y.totals.revenue * 100).toFixed(1)}%</td>)}</tr>
                    <tr><td className="mut" style={{ paddingLeft: 18 }}>BCM (M)</td>{yrs.map(y => <td key={y.year} className="r mut">{(y.bcm / 1e6).toFixed(1)}</td>)}</tr>
                    <tr><td className="mut" style={{ paddingLeft: 18 }}>Owned excavators / trucks</td>{yrs.map(y => <td key={y.year} className="r mut">{y.haul ? y.haul.nLoaders + ' / ' + y.haul.nTrucks : '—'}</td>)}</tr>
                    <tr><td className="mut" style={{ paddingLeft: 18 }}>Units added (growth)</td>{yrs.map(y => <td key={y.year} className="r b" style={{ color: y.adds > 0 ? '#7fb069' : undefined }}>{y.adds > 0 ? '+' + y.adds : '—'}</td>)}</tr>
                    <tr><td className="mut" style={{ paddingLeft: 18 }}>Retired into surplus (no capex)</td>{yrs.map(y => <td key={y.year} className="r b" style={{ color: y.retiredNoRepl > 0 ? '#7fb069' : undefined }}>{y.retiredNoRepl > 0 ? '\u2212' + y.retiredNoRepl : '—'}</td>)}</tr>
                    <tr><td className="mut" style={{ paddingLeft: 18 }}>Trucks needed / owned</td>{yrs.map(y => <td key={y.year} className="r mut">{y.haul ? Math.round(y.haul.trucksNeeded) + ' / ' + y.haul.nTrucks : '—'}</td>)}</tr>
                    <tr><td className="mut" style={{ paddingLeft: 18 }}>Surplus trucks (standby)</td>{yrs.map(y => <td key={y.year} className="r b" style={{ color: y.haul && y.haul.trucksExcess >= 1 ? '#e0584a' : undefined }}>{y.haul ? (y.haul.trucksExcess >= 1 ? '+' + Math.round(y.haul.trucksExcess) : (y.haul.truckLimited ? 'short' : '0')) : '—'}</td>)}</tr>
                  </tbody>
                </table>
              </div>
              <div className="note">Depreciation falls over time as the existing (part-aged) fleet writes down; R&M is lumpy year to year as major components fall due, then drops the year after a unit is replaced and its meter resets. Surplus trucks are units beyond what the haul needs — they sit on standby (lower UA, no fuel/R&M) but still carry ownership cost; see the Haulage panel on the Results tab to flex OB distance and target.</div>
            </Panel>

            <Panel title="Replacement capex projection">
              <div className="scrollx">
                <table className="tbl" style={{ minWidth: 480 }}>
                  <thead><tr><th>Year</th><th className="r">Units replaced</th><th className="r">Retired into surplus</th><th className="r">Replacement capex</th><th>Replaced assets</th></tr></thead>
                  <tbody>
                    {yrs.map(y => { const rs = repByYear[y.year] || []; const rep = rs.filter(r => r.replaced !== false); const ret = rs.filter(r => r.replaced === false); return <tr key={y.year}><td>{y.year}</td><td className="r b">{rep.length || '—'}</td><td className="r b" style={{ color: ret.length ? '#7fb069' : undefined }}>{ret.length ? '\u2212' + ret.length : '—'}</td><td className="r b">{rep.length ? f0(y.replCapex) : '—'}</td><td className="mut" style={{ fontSize: 11 }}>{rep.length ? rep.map(r => r.oldAsset + '\u2192' + r.newAsset).slice(0, 6).join(', ') + (rep.length > 6 ? ' +' + (rep.length - 6) : '') : '—'}</td></tr>; })}
                  </tbody>
                  <tfoot><tr className="totrow"><td>Total</td><td className="r b">{multi.replacements.filter(r => r.replaced !== false).length}</td><td className="r b" style={{ color: '#7fb069' }}>{(() => { const n = multi.replacements.filter(r => r.replaced === false).length; return n ? '\u2212' + n : '—'; })()}</td><td className="r b">{f0(yrs.reduce((s, y) => s + y.replCapex, 0))}</td><td /></tr></tfoot>
                </table>
              </div>
              <div className="note">When a unit's meter reaches its target lifetime SMU it is retired that month (stops incurring all cost) and scrapped/sold for its salvage value. A like-for-like replacement (same ID + an &ldquo;R&rdquo; suffix, e.g. HT001 → HT001R) is bought <b>only if the fleet would otherwise fall below what production and haulage need</b>; while surplus capacity exists, the worn unit is instead <b>retired into the surplus and no capex is spent</b> (shown in the green column). This is why owned units draw down over time when there is slack, and replacement spend is far lower than a naïve 1-for-1 renewal. Capex is at current real cost (no escalation); the new unit depreciates fresh and resets its R&M clock. Support gear has no surplus pool, so it is always replaced. Switch to a monthly view to see the exact month each replacement lands.</div>
            </Panel>

            {multi.additions.length > 0 && (() => { const addByYear = {}; for (const a of multi.additions) (addByYear[a.year] || (addByYear[a.year] = [])).push(a); return (
              <Panel title="Fleet additions — growth capex">
                <div className="scrollx">
                  <table className="tbl">
                    <thead><tr><th>Year</th><th className="r">Units added</th><th className="r">Growth capex</th><th>Equipment</th></tr></thead>
                    <tbody>
                      {yrs.map(y => { const as = addByYear[y.year] || []; const n = as.reduce((s, a) => s + a.count, 0); return <tr key={y.year}><td>{y.year}</td><td className="r b">{n || '—'}</td><td className="r b">{y.growthCapex > 0 ? f0(y.growthCapex) : '—'}</td><td className="mut" style={{ fontSize: 11 }}>{as.length ? as.map(a => '+' + a.count + '× ' + a.code).join(', ') : '—'}</td></tr>; })}
                    </tbody>
                    <tfoot><tr className="totrow"><td>Total</td><td className="r b">{multi.additions.reduce((s, a) => s + a.count, 0)}</td><td className="r b">{f0(yrs.reduce((s, y) => s + y.growthCapex, 0))}</td><td /></tr></tfoot>
                  </table>
                </div>
                <div className="note">To sustain the volume-growth target the contractor buys equipment: excavators and support scale with volume, and haul trucks are added only after the existing surplus is used up (which is why trucks lag the excavators here). Growth capex is booked at the start of the year the capacity is needed, at current real unit cost. These units then age and enter the replacement cycle like any other.</div>
              </Panel>
            ); })()}

            <Panel title="Cash flow projection">
              <div className="scrollx">
                <table className="tbl" style={{ minWidth: 600 }}>
                  <thead><tr><th>USD</th>{yrs.map(y => <th key={y.year} className="r">{y.year}</th>)}</tr></thead>
                  <tbody>
                    <tr><td className="b">EBITDA</td>{yrs.map(y => <td key={y.year} className="r b">{f0(y.ebitda)}</td>)}</tr>
                    <tr><td className="mut" style={{ paddingLeft: 18 }}>Receivables (AR, {Math.round(multi.arDays)}d)</td>{yrs.map(y => <td key={y.year} className="r mut">{f0(y.ar)}</td>)}</tr>
                    <tr><td className="mut" style={{ paddingLeft: 18 }}>Payables (AP, {Math.round(multi.apDays)}d)</td>{yrs.map(y => <td key={y.year} className="r mut">{f0(y.ap)}</td>)}</tr>
                    <tr><td className="mut" style={{ paddingLeft: 18 }}>Net working capital</td>{yrs.map(y => <td key={y.year} className="r mut">{f0(y.nwc)}</td>)}</tr>
                    <tr><td className="mut" style={{ paddingLeft: 18 }}>(\u0394 working capital)</td>{yrs.map(y => <td key={y.year} className="r mut" style={{ color: y.dNWC > 0 ? '#e0584a' : '#7fb069' }}>{y.dNWC >= 0 ? '(' + f0(y.dNWC).replace('$', '$') + ')' : f0(-y.dNWC)}</td>)}</tr>
                    <tr className="totrow"><td>Operating cash flow</td>{yrs.map(y => <td key={y.year} className="r b">{f0(y.cfo)}</td>)}</tr>
                    <tr><td className="mut" style={{ paddingLeft: 18 }}>Growth capex</td>{yrs.map(y => <td key={y.year} className="r mut" style={{ color: y.growthCapex > 0 ? '#e0584a' : undefined }}>{y.growthCapex > 0 ? '(' + f0(y.growthCapex) + ')' : '—'}</td>)}</tr>
                    <tr><td className="mut" style={{ paddingLeft: 18 }}>Replacement capex</td>{yrs.map(y => <td key={y.year} className="r mut" style={{ color: y.replCapex > 0 ? '#e0584a' : undefined }}>{y.replCapex > 0 ? '(' + f0(y.replCapex) + ')' : '—'}</td>)}</tr>
                    {multi.years.some(y => (y.salvage || 0) > 1) && <tr><td className="mut" style={{ paddingLeft: 18 }}>Salvage proceeds</td>{yrs.map(y => <td key={y.year} className="r mut" style={{ color: y.salvage > 0 ? '#7fb069' : undefined }}>{y.salvage > 0 ? f0(y.salvage) : '—'}</td>)}</tr>}
                    <tr className="totrow"><td>Free cash flow</td>{yrs.map(y => <td key={y.year} className="r b" style={{ color: y.fcf < 0 ? '#e0584a' : '#7fb069' }}>{f0(y.fcf)}</td>)}</tr>
                    <tr><td className="mut" style={{ paddingLeft: 18 }}>Cumulative FCF</td>{yrs.map(y => <td key={y.year} className="r b">{f0(y.cumFCF)}</td>)}</tr>
                  </tbody>
                </table>
              </div>
              <ResponsiveContainer width="100%" height={240}>
                <BarChart data={yrs.map(y => ({ year: y.year, EBITDA: y.ebitda, 'Free cash flow': y.fcf }))} margin={{ top: 8, right: 8, left: 8, bottom: 0 }}>
                  <CartesianGrid stroke="#332c22" vertical={false} />
                  <XAxis dataKey="year" tick={{ fill: '#968b78', fontSize: 12 }} axisLine={{ stroke: '#332c22' }} tickLine={false} />
                  <YAxis tickFormatter={v => '$' + (v / 1e6).toFixed(0) + 'M'} tick={{ fill: '#968b78', fontSize: 11 }} axisLine={false} tickLine={false} width={44} />
                  <Tooltip content={<TT money />} cursor={{ fill: '#ffffff08' }} />
                  <Legend wrapperStyle={{ fontSize: 11 }} />
                  <Bar dataKey="EBITDA" fill="#5b8fb0" radius={[3, 3, 0, 0]} />
                  <Bar dataKey="Free cash flow" fill="#f5b21a" radius={[3, 3, 0, 0]} />
                </BarChart>
              </ResponsiveContainer>
              <div className="note">EBITDA = gross profit + depreciation (depreciation is non-cash; rental stays a cash cost). Operating cash flow = EBITDA less the change in net working capital, where receivables run at {Math.round(multi.arDays)} days of revenue and payables at {Math.round(multi.apDays)} days of cash operating cost — so the AR&gt;AP gap ties up cash, most visibly in year one as the position builds and in any year revenue grows. Free cash flow then deducts replacement capex. Pre-tax and pre-interest; a debt schedule or tax layer can be added on top.</div>
            </Panel>
            </>) : (() => {
              const y = multi.years.find(yy => String(yy.year) === multiView); if (!y) return null;
              const ms = y.months; const tot = ms.reduce((a, x) => { for (const k of ['revenue', 'fuel', 'pm', 'repair', 'owning', 'manpower', 'other', 'cost', 'profit', 'bcm']) a[k] += x[k]; return a; }, { revenue: 0, fuel: 0, pm: 0, repair: 0, owning: 0, manpower: 0, other: 0, cost: 0, profit: 0, bcm: 0 });
              const mrows = [['Revenue', x => x.revenue, false], ['Fuel', x => x.fuel, true], ['R&M', x => x.pm + x.repair, true], ['Owning', x => x.owning, true], ['Manpower', x => x.manpower, true], ['Overhead', x => x.other, true], ['Total cost', x => x.cost, false], ['Gross profit', x => x.profit, false]];
              return (<>
                <Panel title={'Monthly P&L — ' + y.year}>
                  <div className="scrollx">
                    <table className="tbl" style={{ minWidth: 760 }}>
                      <thead><tr><th>USD</th>{ms.map(x => <th key={x.m} className="r">{MONTHS[x.m]}</th>)}<th className="r">FY</th></tr></thead>
                      <tbody>
                        {mrows.map(([label, get, indent], i) => <tr key={i} className={label === 'Total cost' || label === 'Gross profit' ? 'totrow' : ''}><td className={indent ? 'mut' : 'b'} style={indent ? { paddingLeft: 14 } : null}>{label}</td>{ms.map(x => <td key={x.m} className={'r' + (indent ? ' mut' : ' b')}>{usdK(get(x))}</td>)}<td className={'r b'}>{usdK(label === 'R&M' ? tot.pm + tot.repair : get(tot))}</td></tr>)}
                        <tr><td className="mut" style={{ paddingLeft: 14 }}>Margin %</td>{ms.map(x => <td key={x.m} className="r mut">{x.revenue > 0 ? (x.profit / x.revenue * 100).toFixed(0) : '—'}%</td>)}<td className="r mut">{tot.revenue > 0 ? (tot.profit / tot.revenue * 100).toFixed(0) : '—'}%</td></tr>
                        <tr><td className="mut" style={{ paddingLeft: 14 }}>BCM</td>{ms.map(x => <td key={x.m} className="r mut">{x.bcm > 0 ? num(Math.round(x.bcm / 1e3)) + 'k' : '—'}</td>)}<td className="r mut">{num(Math.round(tot.bcm / 1e6))}M</td></tr>
                      </tbody>
                    </table>
                  </div>
                  <div className="note">Month-by-month P&L for {y.year}, built from the same per-unit monthly cells as the annual figure (the {y.year} column on the year-by-year P&L equals this row's FY total). R&M spikes in the months a machine crosses a major-component interval; revenue includes fuel reimbursement.</div>
                </Panel>
                <Panel title={'Capex (growth + replacement) — ' + y.year + ' (monthly)'}>
                  <div className="scrollx">
                    <table className="tbl" style={{ minWidth: 760 }}>
                      <thead><tr><th>USD</th>{ms.map(x => <th key={x.m} className="r">{MONTHS[x.m]}</th>)}<th className="r">FY</th></tr></thead>
                      <tbody>
                        <tr><td className="b">Capex (growth + repl.)</td>{ms.map(x => <td key={x.m} className="r b" style={{ color: x.capex > 0 ? '#e0584a' : undefined }}>{x.capex > 0 ? usdK(x.capex) : '—'}</td>)}<td className="r b">{y.capex > 0 ? usdK(y.capex) : '—'}</td></tr>
                      </tbody>
                    </table>
                  </div>
                  <div className="note">{y.capex > 0 ? ('Replacement lands in the month each unit reaches its target lifetime SMU \u2014 ' + ms.filter(x => x.capex > 0).map(x => MONTHS[x.m]).join(', ') + ' in ' + y.year + '. The old unit retires that month (stops all cost) and the suffixed replacement (e.g. HT001 \u2192 HT001R) enters service the same month, depreciating fresh and resetting its R&M clock.') : ('No units reach target lifetime SMU in ' + y.year + ' \u2014 no replacement capex this year.')}</div>
                </Panel>
                <Panel title={'Cash flow — ' + y.year + ' (monthly)'}>
                  <div className="scrollx">
                    <table className="tbl" style={{ minWidth: 760 }}>
                      <thead><tr><th>USD</th>{ms.map(x => <th key={x.m} className="r">{MONTHS[x.m]}</th>)}<th className="r">FY</th></tr></thead>
                      <tbody>
                        <tr><td className="b">EBITDA</td>{ms.map(x => <td key={x.m} className="r b">{usdK(x.ebitda)}</td>)}<td className="r b">{usdK(y.ebitda)}</td></tr>
                        <tr><td className="mut" style={{ paddingLeft: 14 }}>Net working capital</td>{ms.map(x => <td key={x.m} className="r mut">{usdK(x.nwc)}</td>)}<td className="r mut">{usdK(y.nwc)}</td></tr>
                        <tr><td className="mut" style={{ paddingLeft: 14 }}>(Δ working capital)</td>{ms.map(x => <td key={x.m} className="r mut" style={{ color: x.dNWC > 0 ? '#e0584a' : '#7fb069' }}>{x.dNWC >= 0 ? '(' + usdK(x.dNWC) + ')' : usdK(-x.dNWC)}</td>)}<td className="r mut" style={{ color: y.dNWC > 0 ? '#e0584a' : '#7fb069' }}>{y.dNWC >= 0 ? '(' + usdK(y.dNWC) + ')' : usdK(-y.dNWC)}</td></tr>
                        <tr className="totrow"><td>Operating cash flow</td>{ms.map(x => <td key={x.m} className="r b">{usdK(x.cfo)}</td>)}<td className="r b">{usdK(y.cfo)}</td></tr>
                        <tr><td className="mut" style={{ paddingLeft: 14 }}>Capex (growth + repl.)</td>{ms.map(x => <td key={x.m} className="r mut" style={{ color: x.capex > 0 ? '#e0584a' : undefined }}>{x.capex > 0 ? '(' + usdK(x.capex) + ')' : '—'}</td>)}<td className="r mut" style={{ color: y.capex > 0 ? '#e0584a' : undefined }}>{y.capex > 0 ? '(' + usdK(y.capex) + ')' : '—'}</td></tr>
                        {ms.some(x => (x.salvage || 0) > 0) && <tr><td className="mut" style={{ paddingLeft: 14 }}>Salvage proceeds</td>{ms.map(x => <td key={x.m} className="r mut" style={{ color: x.salvage > 0 ? '#7fb069' : undefined }}>{x.salvage > 0 ? usdK(x.salvage) : '—'}</td>)}<td className="r mut" style={{ color: (y.salvage || 0) > 0 ? '#7fb069' : undefined }}>{(y.salvage || 0) > 0 ? usdK(y.salvage) : '—'}</td></tr>}
                        <tr className="totrow"><td>Free cash flow</td>{ms.map(x => <td key={x.m} className="r b" style={{ color: x.fcf < 0 ? '#e0584a' : '#7fb069' }}>{usdK(x.fcf)}</td>)}<td className="r b" style={{ color: y.fcf < 0 ? '#e0584a' : '#7fb069' }}>{usdK(y.fcf)}</td></tr>
                        <tr><td className="mut" style={{ paddingLeft: 14 }}>Cumulative FCF</td>{ms.map(x => <td key={x.m} className="r b">{usdK(x.cumFCF)}</td>)}<td className="r b">{usdK(y.cumFCF)}</td></tr>
                      </tbody>
                    </table>
                  </div>
                  <div className="note">Same basis as the annual view: EBITDA = gross profit + depreciation; operating cash flow nets the monthly change in working capital (receivables {Math.round(multi.arDays)}d, payables {Math.round(multi.apDays)}d on annualised run-rate; blended revenue-weighted across pits); free cash flow then deducts replacement capex. Cumulative FCF runs continuously across years, so January here picks up from the prior December. Pre-tax and pre-financing.</div>
                </Panel>
              </>);
            })()}
          </>);
        })()}

        {tab === 'detail' && detail && (<>
          <Panel title="Select equipment" action={<select className="cell" style={{ width: 320 }} value={detail.u.id} onChange={e => setDetailUnit(e.target.value)}>{data.units.map(u => <option key={u.id} value={u.id}>{u.assetNo} — {mname(data.models.find(m => m.id === u.modelId))}</option>)}</select>}>
            <div className="dgrid">
              <div><span className="dlabel">Model</span><span className="dval">{mname(detail.m)}</span></div>
              <div><span className="dlabel">Class / category</span><span className="dval">{detail.m ? detail.m.classification : '—'} · {detail.m ? detail.m.category : '—'}</span></div>
              <div><span className="dlabel">Pit</span><span className="dval">{detail.pit ? detail.pit.name : '—'}</span></div>
              <div><span className="dlabel">Type</span><span className="dval">{detail.u.type}{detail.u.acquisitionDate ? ' · acq ' + detail.u.acquisitionDate : ''}</span></div>
              <div><span className="dlabel">Opening SMU</span><span className="dval">{num(detail.openSmu)} h</span></div>
              <div><span className="dlabel">Lifetime / used</span><span className="dval">{detail.u.lifetimeSmu ? num(detail.u.lifetimeSmu) + ' h · ' + (detail.lifeUsed * 100).toFixed(0) + '%' : '—'}</span></div>
              <div><span className="dlabel">SMU this year</span><span className="dval">{num(Math.round(detail.annualSMU))} h</span></div>
              <div><span className="dlabel">BCM this year</span><span className="dval">{detail.annualBcm > 0 ? num(Math.round(detail.annualBcm)) : '—'}</span></div>
            </div>
          </Panel>

          <Panel title="Annual cost build-up for this unit">
            <div className="stats">
              <Stat label="Fuel" value={usdK(detail.fuelCost)} sub="contractor-incurred" />
              <Stat label="R&M (in P&L)" value={usdK(detail.rmModel)} sub="task-based schedule + unplanned" big />
              <Stat label="Owning (depreciation)" value={usdK(detail.owning)} sub="straight-line" />
              <Stat label="Total direct" value={usdK(detail.fuelCost + detail.rmModel + detail.owning)} sub={detail.annualBcm > 0 ? usd((detail.fuelCost + detail.rmModel + detail.owning) / detail.annualBcm) + ' /BCM' : '—'} />
            </div>
            <div className="note">Direct cost only (fuel + R&M + depreciation). Manpower, non-production and site overhead are pooled at fleet level and not charged to a single unit. The R&M figure above is exactly what the P&L books for this unit — the bottom-up task schedule below, totalled and grossed up by the unplanned provision. There is no separate benchmark: the P&L equals the schedule.</div>
          </Panel>

          <Panel title="Estimated maintenance schedule (this year)">
            <div className="scrollx">
              <table className="tbl" style={{ minWidth: 720 }}>
                <thead><tr><th>Maintenance task</th><th>Type</th><th className="r">Interval</th><th className="r">Times this yr</th><th className="r">Next due</th><th className="r">Cost/service</th><th className="r">This-yr cost</th></tr></thead>
                <tbody>
                  {detail.sched.length === 0 && <tr><td colSpan={7} className="mut">No costed PM tasks defined for this model. Add a PM schedule on the Equipment &amp; PM tab or via the Data I/O upload.</td></tr>}
                  {detail.sched.map((t, i) => <tr key={i}><td>{t.name}</td><td className="mut">{t.type === 'calendar' ? 'Calendar' : 'SMU'}</td><td className="r mut">{t.interval}</td><td className="r b">{t.count}</td><td className="r mut">{t.next}{t.nextSmu != null ? ' · ' + num(t.nextSmu) + 'h' : ''}</td><td className="r">{usd(t.per)}</td><td className="r b">{t.thisYr > 0 ? usdK(t.thisYr) : '—'}</td></tr>)}
                </tbody>
                <tfoot>
                  <tr className="ftot"><td colSpan={6}>Scheduled maintenance this year</td><td className="r b">{usdK(detail.schedTotal)}</td></tr>
                  <tr><td colSpan={6}>+ Unplanned R&M provision ({(detail.unplannedPct * 100).toFixed(0)}% of scheduled)</td><td className="r b">{usdK(detail.unplanned)}</td></tr>
                  <tr className="ftot"><td colSpan={6}>Total R&M this year (task-based estimate)</td><td className="r b amber">{usdK(detail.rmTask)}</td></tr>
                </tfoot>
              </table>
            </div>
            <div className="note">Each task fires only when this unit's meter actually crosses an interval — projected from its opening SMU ({num(detail.openSmu)} h) at ~{num(Math.round(detail.annualSMU / 12))} SMU/month. So a long-interval service (e.g. a major component rebuild) is counted as a <b>whole event in the year the meter reaches it</b>, not smeared across every year. Cost/service = crew × downtime × labour (${num(detail.labor)}/hr) + parts × (1 + {(detail.markup * 100).toFixed(0)}%) + consumables. Nested SVC-ladder tasks are absorbed by the highest service due (no double-counting); the {(detail.unplannedPct * 100).toFixed(0)}% unplanned provision is added on top across all equipment.</div>
          </Panel>

          <Panel title="Execution calendar — this year">
            <div className="scrollx">
              <table className="tbl" style={{ minWidth: 600 }}>
                <thead><tr><th>Month</th><th className="r">Services</th><th className="r">Downtime hrs</th><th className="r">Maintenance cost</th></tr></thead>
                <tbody>
                  {detail.calMonths.map((c, i) => <tr key={i}><td>{c.mo} {data.year}</td><td className="r">{c.count || '—'}</td><td className="r mut">{c.dt > 0 ? c.dt.toFixed(0) : '—'}</td><td className="r b">{c.cost > 0 ? usdK(c.cost) : '—'}</td></tr>)}
                </tbody>
                <tfoot><tr className="ftot"><td>Total {data.year}</td><td className="r">{detail.calMonths.reduce((s, c) => s + c.count, 0)}</td><td className="r mut">{detail.downtime.toFixed(0)}</td><td className="r b">{usdK(detail.schedTotal)}</td></tr></tfoot>
              </table>
            </div>
            <div className="note">When scheduled maintenance actually lands across the year for this unit — the lumpiness comes from major services hitting in specific months as the meter crosses their thresholds.</div>
          </Panel>

          {detail.yearProj.length > 1 && <Panel title="Multi-year R&M projection (to end of life)">
            <div className="scrollx">
              <table className="tbl" style={{ minWidth: 480 }}>
                <thead><tr><th>Year</th><th className="r">Scheduled</th><th className="r">+ Unplanned ({(detail.unplannedPct * 100).toFixed(0)}%)</th><th className="r">Total R&M</th></tr></thead>
                <tbody>
                  {detail.yearProj.map(p => <tr key={p.y}><td>{p.y}</td><td className="r">{usdK(p.sched)}</td><td className="r mut">{usdK(p.total - p.sched)}</td><td className="r b">{usdK(p.total)}</td></tr>)}
                </tbody>
                <tfoot><tr className="ftot"><td>Lifetime</td><td className="r">{usdK(detail.yearProj.reduce((s, p) => s + p.sched, 0))}</td><td className="r mut">{usdK(detail.yearProj.reduce((s, p) => s + (p.total - p.sched), 0))}</td><td className="r b amber">{usdK(detail.yearProj.reduce((s, p) => s + p.total, 0))}</td></tr></tfoot>
              </table>
            </div>
            <div className="note">Task-based R&M projected over the unit's remaining life at steady utilisation — the spikes are the years major components fall due. The model year (first row) is exactly what the P&L books for this unit; later years use the same task logic at steady SMU, so this is a genuine forward maintenance-cost curve, not a smoothed average.</div>
          </Panel>}

          <Panel title="Reconciliation with P&L">
            <div className="note" style={{ marginTop: 0 }}>This unit's R&M in the P&L is <b>{usdK(detail.rmModel)}</b>, which is <b>exactly</b> the task schedule above ({usdK(detail.schedTotal)} scheduled + {(detail.unplannedPct * 100).toFixed(0)}% unplanned = {usdK(detail.rmTask)}). The P&L is built bottom-up from each machine's own meter and task list — there is no separate benchmark and no smoothing, so the headline number and this schedule always agree. The only exception is a model with <i>no</i> task list at all, which falls back to a $/SMU-hr benchmark to avoid showing zero R&M. <b>Note:</b> sparse task lists understate cost — only the 777 carries a full component strategy here; the 6020, dozers and grader use a light 4-task template, so their R&M is light until you enrich the schedule (Data I/O → upload PM).</div>
          </Panel>
        </>)}

        {tab === 'equip' && (<>
          <Panel title="Equipment models" action={<><Sel value={mdlClass} onChange={setMdlClass} options={CLASS_FILTER_OPTS} /> <button className="add" onClick={() => update(d => d.models.push({ id: 'm' + Date.now(), code: 'NEW_MODEL', brand: 'CAT', model: 'New', classification: 'Production', category: 'Haul Truck' }))}>+ model</button></>}>
            <div className="scrollx">
              <table className="tbl">
                <thead><tr><Th id="code" sort={mdlSort} onSort={mdlSortOn}>Model ID</Th><Th id="brand" sort={mdlSort} onSort={mdlSortOn}>Brand</Th><Th id="model" sort={mdlSort} onSort={mdlSortOn}>Model</Th><Th id="class" sort={mdlSort} onSort={mdlSortOn}>Classification</Th><Th id="cat" sort={mdlSort} onSort={mdlSortOn}>Category</Th><th></th></tr></thead>
                <tbody>
                  {sortIdx(data.models, mdlSort, { code: m => m.code, brand: m => m.brand, model: m => m.model, class: m => m.classification, cat: m => m.category }).filter(i => mdlClass === 'all' || data.models[i].classification === mdlClass).map(i => { const m = data.models[i]; return <tr key={m.id}>
                    <td><Txt value={m.code} onChange={v => update(d => d.models[i].code = v)} w={110} /></td>
                    <td><Txt value={m.brand} onChange={v => update(d => d.models[i].brand = v)} w={80} /></td>
                    <td><Txt value={m.model} onChange={v => update(d => d.models[i].model = v)} w={90} /></td>
                    <td><Sel value={m.classification} onChange={v => update(d => d.models[i].classification = v)} options={CLASS_OPTS} /></td>
                    <td><Txt value={m.category} onChange={v => update(d => d.models[i].category = v)} w={130} /></td>
                    <td><button className="del" onClick={() => update(d => d.models.splice(i, 1))}>×</button></td>
                  </tr>; })}
                </tbody>
              </table>
            </div>
            <div className="note">Fuel burn &amp; productivity are not on the model — they vary by site/pit and live on the Production & Fuel tab. Classification &amp; Category are pick-lists to keep names consistent (Category drives manpower ratios).</div>
          </Panel>

          <Panel title="Maintenance & component tasks (per model)" action={<><Sel value={taskModel} onChange={setTaskModel} options={[{ v: 'all', l: 'All models' }, ...modelOpts]} /> <button className="add" onClick={() => update(d => d.tasks.push({ id: 't' + Date.now(), modelId: taskModel === 'all' ? d.models[0].id : taskModel, name: 'New task', group: 'PM', type: 'smu', intervalSmu: 250, downtimeHours: 8, crewSize: 1, partsCost: 400, consumables: 100, independent: true }))}>+ task</button></>}>
            <div className="scrollx">
              <table className="tbl">
                <thead><tr><Th id="model" sort={taskSort} onSort={taskSortOn}>Model</Th><Th id="name" sort={taskSort} onSort={taskSortOn}>Task</Th><Th id="group" sort={taskSort} onSort={taskSortOn}>Group</Th><Th id="nest" sort={taskSort} onSort={taskSortOn} cls="r">Nest</Th><Th id="interval" sort={taskSort} onSort={taskSortOn} cls="r">Interval SMU</Th><Th id="down" sort={taskSort} onSort={taskSortOn} cls="r">Downtime hrs</Th><Th id="crew" sort={taskSort} onSort={taskSortOn} cls="r">Crew</Th><Th id="manhrs" sort={taskSort} onSort={taskSortOn} cls="r">Man-hrs</Th><Th id="parts" sort={taskSort} onSort={taskSortOn} cls="r">Parts (USD)</Th><Th id="cons" sort={taskSort} onSort={taskSortOn} cls="r">Consum.</Th><th></th></tr></thead>
                <tbody>
                  {sortRows(data.tasks.map((t, i) => [t, i]).filter(([t]) => taskModel === 'all' || t.modelId === taskModel), taskSort, { model: ([t]) => codeById[t.modelId] || t.modelId, name: ([t]) => t.name, group: ([t]) => t.group || 'PM', nest: ([t]) => t.independent ? 0 : 1, interval: ([t]) => t.intervalSmu, down: ([t]) => t.downtimeHours, crew: ([t]) => t.crewSize, manhrs: ([t]) => (t.crewSize || 0) * (t.downtimeHours || 0), parts: ([t]) => t.partsCost, cons: ([t]) => t.consumables }).map(([t, i]) => <tr key={t.id}>
                    <td><Sel value={t.modelId} onChange={v => update(d => d.tasks[i].modelId = v)} options={modelOpts} /></td>
                    <td><Txt value={t.name} onChange={v => update(d => d.tasks[i].name = v)} w={150} /></td>
                    <td><Sel value={t.group || 'PM'} onChange={v => update(d => d.tasks[i].group = v)} options={MGROUP_OPTS} /></td>
                    <td className="r"><input type="checkbox" checked={!t.independent} onChange={e => update(d => d.tasks[i].independent = !e.target.checked)} title="Nest (highest service absorbs lower)" /></td>
                    <td className="r"><Num value={t.intervalSmu} onChange={v => update(d => d.tasks[i].intervalSmu = v)} w={74} /></td>
                    <td className="r"><Num value={t.downtimeHours} onChange={v => update(d => d.tasks[i].downtimeHours = v)} w={60} /></td>
                    <td className="r"><Num value={t.crewSize} onChange={v => update(d => d.tasks[i].crewSize = v)} w={48} /></td>
                    <td className="r mut">{(t.crewSize || 0) * (t.downtimeHours || 0)}</td>
                    <td className="r"><Num value={t.partsCost} onChange={v => update(d => d.tasks[i].partsCost = v)} w={90} /></td>
                    <td className="r"><Num value={t.consumables} onChange={v => update(d => d.tasks[i].consumables = v)} w={80} /></td>
                    <td><button className="del" onClick={() => update(d => d.tasks.splice(i, 1))}>×</button></td>
                  </tr>)}
                </tbody>
              </table>
            </div>
            <div className="note"><b>Nest</b> (✓) = part of the service ladder where the highest service due absorbs lower ones (the 250/500/1000/2000 SVC). Unchecked = fires independently every interval (fluids, major/minor components, tyres). Labor cost = crew × downtime × labor rate. CAT 777E carries the full imported life-cycle component strategy ({data.tasks.filter(t => t.modelId === 'm2').length} rows); other models use a light PM template.</div>
          </Panel>

          <Panel title="Equipment units" action={<><Sel value={eqClass} onChange={v => { setEqClass(v); setEqPage(0); }} options={CLASS_FILTER_OPTS} /> <Sel value={eqModel} onChange={v => { setEqModel(v); setEqPage(0); }} options={[{ v: 'all', l: 'All models' }, ...modelOpts]} /> <button className="add" onClick={() => update(d => { const id = 'u' + Date.now(); d.units.push({ id, modelId: d.models[0].id, profileId: null, assetNo: 'NEW-01', type: 'own', acquisitionDate: d.year + '-01-01', disposalDate: null, acquisitionCost: 1000000, lifetimeSmu: 50000, lifetimeMonths: 96, rentalBasis: null, rentalRatePerHour: null, minRentalHours: null, monthlyRentalCost: null }); d.allocations.push({ id: 'a_' + id, unitId: id, pitId: d.pits[0].id, startSmu: 0, start: d.year + '-01-01', end: d.year + '-12-31' }); })}>+ unit</button></>}>
            <div className="scrollx">
              <table className="tbl">
                <thead><tr><Th id="asset" sort={eqSort} onSort={eqSortOn}>Asset no</Th><Th id="model" sort={eqSort} onSort={eqSortOn}>Model</Th><Th id="prof" sort={eqSort} onSort={eqSortOn}>Utilization profile</Th><Th id="type" sort={eqSort} onSort={eqSortOn}>Type</Th><Th id="acq" sort={eqSort} onSort={eqSortOn}>Acquisition date</Th><Th id="disp" sort={eqSort} onSort={eqSortOn}>Disposal date</Th><th></th></tr></thead>
                <tbody>
                  {pageSlice(equipUnitsOrder, eqPage, eqPgSize).map(i => { const u = data.units[i]; return <tr key={u.id}>
                    <td><Txt value={u.assetNo} onChange={v => update(d => d.units[i].assetNo = v)} w={80} /></td>
                    <td><Sel value={u.modelId} onChange={v => update(d => d.units[i].modelId = v)} options={modelOpts} /></td>
                    <td><Sel value={u.profileId || ''} onChange={v => update(d => d.units[i].profileId = v || null)} options={[{ v: '', l: '(follow pit plan)' }, ...data.profiles.map(p => ({ v: p.id, l: p.name }))]} /></td>
                    <td><Sel value={u.type} onChange={v => update(d => d.units[i].type = v)} options={TYPE_OPTS} /></td>
                    <td><input className="cell" type="date" value={u.acquisitionDate || ''} onChange={e => update(d => d.units[i].acquisitionDate = e.target.value)} /></td>
                    <td><input className="cell" type="date" value={u.disposalDate || ''} onChange={e => update(d => d.units[i].disposalDate = e.target.value || null)} /></td>
                    <td><button className="del" onClick={() => update(d => { d.units.splice(i, 1); d.allocations = d.allocations.filter(a => a.unitId !== u.id); })}>×</button></td>
                  </tr>; })}
                </tbody>
              </table>
            </div>
            <Pager total={equipUnitsOrder.length} page={eqPage} size={eqPgSize} setPage={setEqPage} setSize={setEqPgSize} />
            <div className="note">Opening SMU now lives on each unit's first allocation (Sites &amp; Allocation tab), not here. Type = Own / Rental (ownership &amp; rental cost not yet modelled — that's the "owning" half, a future add).</div>
          </Panel>
        </>)}

        {tab === 'burn' && (<>
          <Panel title="Haulage & OB target — inputs (per site / pit)">
            {(() => {
              const isGlobal = haulScope === 'global';
              const kind = haulScope.startsWith('site:') ? 'site' : haulScope.startsWith('pit:') ? 'pit' : 'global';
              const id = isGlobal ? null : haulScope.slice(haulScope.indexOf(':') + 1);
              const obj = kind === 'site' ? data.sites.find(s => s.id === id) : kind === 'pit' ? data.pits.find(p => p.id === id) : data;
              const inh = kind === 'pit' ? '(blank = inherit site / global)' : kind === 'site' ? '(blank = inherit global)' : '';
              // read a haul field at this scope (global reads data.haul.<k>; site/pit read .haul.<k> override, may be undefined)
              const hv = k => isGlobal ? data.haul[k] : (obj && obj.haul ? obj.haul[k] : undefined);
              const setHv = (k, v) => update(d => { const o = kind === 'site' ? d.sites.find(s => s.id === id) : kind === 'pit' ? d.pits.find(p => p.id === id) : null; if (isGlobal) { d.haul[k] = v; } else { o.haul = o.haul || {}; if (v === '' || v == null) delete o.haul[k]; else o.haul[k] = v; } });
              const obAbs = isGlobal ? (data.productionTarget || 0) : (obj ? (obj.obTarget || 0) : 0);
              const setObAbs = v => update(d => { if (isGlobal) d.productionTarget = v > 0 ? v : null; else { const o = kind === 'site' ? d.sites.find(s => s.id === id) : d.pits.find(p => p.id === id); o.obTarget = v > 0 ? v : null; } });
              const quota = isGlobal ? (data.quotaPct ?? '') : (obj ? (obj.quotaPct ?? '') : '');
              const setQuota = v => update(d => { const tgt = isGlobal ? d : (kind === 'site' ? d.sites.find(s => s.id === id) : d.pits.find(p => p.id === id)); tgt.quotaPct = (v === '' || v == null || v <= 0 || v >= 1) ? null : v; });
              const scopeOpts = [{ v: 'global', l: 'Global default' }, ...data.sites.map(s => ({ v: 'site:' + s.id, l: 'Site — ' + s.name })), ...data.pits.map(p => ({ v: 'pit:' + p.id, l: 'Pit — ' + (data.sites.find(s => s.id === p.siteId) || {}).name + ' / ' + p.name }))];
              const dmRaw = isGlobal ? data.haul.distanceKm : (obj && obj.haul ? obj.haul.distanceKm : undefined);
              const dm = Array.isArray(dmRaw) ? dmRaw : (dmRaw != null ? Array(12).fill(dmRaw) : null);
              const setDistAll = v => update(d => { const o = isGlobal ? d.haul : ((kind === 'site' ? d.sites.find(s => s.id === id) : d.pits.find(p => p.id === id)).haul = (kind === 'site' ? d.sites.find(s => s.id === id) : d.pits.find(p => p.id === id)).haul || {}); o.distanceKm = Array(12).fill(v); });
              const setDistM = (m, nv) => update(d => { let o; if (isGlobal) o = d.haul; else { const t = kind === 'site' ? d.sites.find(s => s.id === id) : d.pits.find(p => p.id === id); t.haul = t.haul || {}; o = t.haul; } const cur = Array.isArray(o.distanceKm) ? o.distanceKm.slice() : (o.distanceKm != null ? Array(12).fill(o.distanceKm) : Array(12).fill(data.haul.distanceKm && Array.isArray(data.haul.distanceKm) ? data.haul.distanceKm[m] : 2.5)); cur[m] = nv; o.distanceKm = cur; });
              const clearOverrides = () => update(d => { const o = kind === 'site' ? d.sites.find(s => s.id === id) : d.pits.find(p => p.id === id); if (o) { delete o.haul; o.obTarget = null; o.quotaPct = null; } });
              return (<>
                <div className="manctl" style={{ marginBottom: 10 }}>
                  <div className="ctl"><label>Editing scope</label><Sel value={haulScope} onChange={setHaulScope} options={scopeOpts} /></div>
                  {!isGlobal && <button className="sbtn" onClick={clearOverrides}>clear this {kind}'s overrides</button>}
                </div>
                <div className="rategrid">
                  <label>OB target (BCM/yr) <Num value={obAbs} onChange={setObAbs} w={120} /></label>
                  <label>RKAB quota (0–1) <Num value={quota} onChange={setQuota} w={70} /></label>
                  <label>Truck payload (BCM) <Num value={hv('truckPayloadBcm')} onChange={v => setHv('truckPayloadBcm', v)} w={70} /></label>
                  <label>Speed loaded (km/h) <Num value={hv('speedLoadedKmh')} onChange={v => setHv('speedLoadedKmh', v)} w={70} /></label>
                  <label>Speed empty (km/h) <Num value={hv('speedEmptyKmh')} onChange={v => setHv('speedEmptyKmh', v)} w={70} /></label>
                  <label>Spot @ load (min) <Num value={hv('spotLoadMin')} onChange={v => setHv('spotLoadMin', v)} w={60} /></label>
                  <label>Spot @ dump (min) <Num value={hv('spotDumpMin')} onChange={v => setHv('spotDumpMin', v)} w={60} /></label>
                  <label>Dump (min) <Num value={hv('dumpMin')} onChange={v => setHv('dumpMin', v)} w={60} /></label>
                  <label>Queue (min) <Num value={hv('queueMin')} onChange={v => setHv('queueMin', v)} w={60} /></label>
                </div>
                <div style={{ marginTop: 10 }}>
                  <div className="catname" style={{ marginBottom: 6 }}>OB haul distance by month (km){isGlobal ? ' — lengthens as the pit deepens' : ''}
                    {dm && <button className="iobtn sm" style={{ marginLeft: 8 }} onClick={() => setDistAll(+(dm.reduce((a, b) => a + b, 0) / 12).toFixed(2))}>flatten to avg</button>}
                    {!isGlobal && !dm && <button className="add" style={{ marginLeft: 8 }} onClick={() => setDistAll(+(Array.isArray(data.haul.distanceKm) ? (data.haul.distanceKm.reduce((a, b) => a + b, 0) / 12) : (data.haul.distanceKm ?? 2.5)).toFixed(2))}>+ override distance</button>}
                  </div>
                  {dm ? <div className="scrollx"><table className="tbl"><thead><tr>{MONTHS.map(mo => <th key={mo} className="r">{mo}</th>)}</tr></thead>
                    <tbody><tr>{dm.map((v, m) => <td key={m} className="r"><Num value={v} onChange={nv => setDistM(m, nv)} w={62} /></td>)}</tr></tbody>
                  </table></div> : <div className="note" style={{ marginTop: 0 }}>Inheriting distance from {kind === 'pit' ? 'site / global' : 'global'} (avg {(Array.isArray(data.haul.distanceKm) ? data.haul.distanceKm.reduce((a, b) => a + b, 0) / 12 : (data.haul.distanceKm ?? 2.5)).toFixed(1)} km).</div>}
                </div>
                <div className="note">{isGlobal
                  ? <>These are the <b>global defaults</b>. Select a site or pit above to set overrides for that level. OB volume is produced by the loaders; the truck cycle (distance ÷ speeds + spot/load/dump/queue) sets how many trucks are needed, and the OB target / RKAB quota caps production. Leave OB target at 0 for no cap.</>
                  : <>Editing <b>{kind === 'site' ? 'site' : 'pit'} «{obj && obj.name}»</b> {inh}. Any blank haul field falls back {kind === 'pit' ? 'to the site, then the global default' : 'to the global default'}. <b>OB target</b> is an absolute BCM/yr for this {kind}; a <b>site</b> target is split across its pits by capacity. <b>RKAB quota</b> applies as a fraction of this {kind}'s own capacity. Resolution order: pit → site → global.</>}</div>
              </>);
            })()}
          </Panel>
          {(() => { const bp = (results.totals.haul && results.totals.haul.byPit) || []; if (bp.length <= 1) return null; return (
            <Panel title="Resolved haulage by pit (after pit → site → global inheritance)">
              <div className="scrollx"><table className="tbl">
                <thead><tr><th>Pit</th><th className="r">OB target</th><th className="r">Avg dist (km)</th><th className="r">Spd L/E (km/h)</th><th className="r">Payload</th><th className="r">Queue (min)</th><th className="r">Truck prod (BCM/hr)</th><th className="r">Trucks need/excess</th><th className="r">Exc. excess</th><th>Status</th></tr></thead>
                <tbody>{bp.map(p => <tr key={p.id}><td className="b">{p.name}</td><td className="r">{p.obTarget != null ? num(Math.round(p.obTarget)) : <span className="mut">uncapped</span>}</td><td className="r">{p.dist.toFixed(2)}</td><td className="r">{p.spdLoaded.toFixed(0)}/{p.spdEmpty.toFixed(0)}</td><td className="r">{p.payload}</td><td className="r">{p.queue.toFixed(2)}</td><td className="r">{Math.round(p.pTruck)}</td><td className="r">{Math.round(p.trucksNeeded)}/{Math.round(p.trucksExcess)}</td><td className="r">{p.loadersExcess >= 0.5 ? Math.round(p.loadersExcess) : '—'}</td><td className="mut">{p.truckLimited ? 'truck-limited' : p.capped ? 'capped' : 'full'}</td></tr>)}</tbody>
              </table></div>
              <div className="note">Each pit runs its own cycle and caps independently on its own loader capacity, truck haulage capacity and OB target / quota. <b>Truck-limited</b> = too few trucks for the OB available; <b>capped</b> = production held below capacity by an OB target / RKAB quota; <b>full</b> = unconstrained.</div>
            </Panel>); })()}
          <Panel title="Equipment production parameters — by model × site × pit" action={<button className="add" onClick={() => update(d => d.burnRates.push({ id: 'b' + Date.now(), modelId: d.models[0].id, siteId: '*', pitId: '*', productivity: 0, prod: 100, support: 30, rmPerHr: 30 }))}>+ row</button>}>
            <div className="scrollx">
              <table className="tbl">
                <thead><tr><th>Model ID</th><th>Site scope</th><th>Pit scope</th><th className="r">Productivity BCM/hr</th><th className="r">Prod burn L/hr</th><th className="r">Support burn L/hr</th><th className="r">R&amp;M $/SMU hr</th><th></th></tr></thead>
                <tbody>
                  {data.burnRates.map((b, i) => <tr key={b.id}>
                    <td><Sel value={b.modelId} onChange={v => update(d => d.burnRates[i].modelId = v)} options={modelOpts} /></td>
                    <td><Sel value={b.siteId} onChange={v => update(d => d.burnRates[i].siteId = v)} options={siteScopeOpts} /></td>
                    <td><Sel value={b.pitId} onChange={v => update(d => d.burnRates[i].pitId = v)} options={pitScopeOpts} /></td>
                    <td className="r"><Num value={b.productivity} onChange={v => update(d => d.burnRates[i].productivity = v)} w={80} /></td>
                    <td className="r"><Num value={b.prod} onChange={v => update(d => d.burnRates[i].prod = v)} w={70} /></td>
                    <td className="r"><Num value={b.support} onChange={v => update(d => d.burnRates[i].support = v)} w={70} /></td>
                    <td className="r"><Num value={b.rmPerHr} onChange={v => update(d => d.burnRates[i].rmPerHr = v)} w={80} /></td>
                    <td><button className="del" onClick={() => update(d => d.burnRates.splice(i, 1))}>×</button></td>
                  </tr>)}
                </tbody>
              </table>
            </div>
            <div className="note"><b>Productivity (BCM/hr)</b> drives production &amp; revenue and accrues on Ready (digging) hours. To avoid double-counting material, it's set on the <b>loading tool</b> (big excavators) only — haul trucks move the same bank volume, so they're left at 0. <b>Prod / Support burn (L/hr)</b> apply to Ready and Idle hours respectively. Most specific match wins: pit beats site beats "All". Lube is no longer a factor here — model lubricant changes as Fluid tasks on the Equipment &amp; PM tab.</div>
          </Panel>
        </>)}

        {tab === 'own' && (<>
          <Panel title="Ownership & rental economics — by unit (ID)">
            <div className="scrollx">
              <table className="tbl">
                <thead><tr><Th id="asset" sort={ownSort} onSort={ownSortOn}>Asset</Th><Th id="model" sort={ownSort} onSort={ownSortOn}>Model</Th><Th id="type" sort={ownSort} onSort={ownSortOn}>Type</Th><Th id="acq" sort={ownSort} onSort={ownSortOn} cls="r">Acq cost $</Th><Th id="lifeSmu" sort={ownSort} onSort={ownSortOn} cls="r">Life SMU</Th><Th id="lifeMo" sort={ownSort} onSort={ownSortOn} cls="r">Life mo</Th><Th id="deprec" sort={ownSort} onSort={ownSortOn} cls="r">Deprec $/mo</Th><Th id="basis" sort={ownSort} onSort={ownSortOn}>Rent basis</Th><Th id="rentHr" sort={ownSort} onSort={ownSortOn} cls="r">Rent $/hr</Th><Th id="minHr" sort={ownSort} onSort={ownSortOn} cls="r">Min hr/mo</Th><Th id="fixed" sort={ownSort} onSort={ownSortOn} cls="r">Fixed $/mo</Th></tr></thead>
                <tbody>
                  {pageSlice(ownEditOrder, ownPage, ownPgSize).map(i => { const u = data.units[i];
                    const mdl = data.models.find(x => x.id === u.modelId);
                    const isOwn = u.type === 'own', isHourly = u.type === 'rental' && u.rentalBasis === 'hourly', isMonthly = u.type === 'rental' && u.rentalBasis === 'monthly';
                    return <tr key={u.id}>
                      <td>{u.assetNo}</td><td className="mut">{mname(mdl)}</td>
                      <td><Sel value={u.type} onChange={v => update(d => d.units[i].type = v)} options={TYPE_OPTS} /></td>
                      <td className="r">{isOwn ? <Num value={u.acquisitionCost} onChange={v => update(d => d.units[i].acquisitionCost = v)} w={100} /> : <span className="mut">—</span>}</td>
                      <td className="r">{isOwn ? <Num value={u.lifetimeSmu} onChange={v => update(d => d.units[i].lifetimeSmu = v)} w={80} /> : <span className="mut">—</span>}</td>
                      <td className="r">{isOwn ? <Num value={u.lifetimeMonths} onChange={v => update(d => d.units[i].lifetimeMonths = v)} w={64} /> : <span className="mut">—</span>}</td>
                      <td className="r b">{isOwn && u.lifetimeMonths > 0 ? usd((u.acquisitionCost || 0) * (1 - (data.rates.salvagePct || 0)) / u.lifetimeMonths) : <span className="mut">—</span>}</td>
                      <td>{u.type === 'rental' ? <Sel value={u.rentalBasis || 'hourly'} onChange={v => update(d => d.units[i].rentalBasis = v)} options={RENT_OPTS} /> : <span className="mut">—</span>}</td>
                      <td className="r">{isHourly ? <Num value={u.rentalRatePerHour} onChange={v => update(d => d.units[i].rentalRatePerHour = v)} w={64} /> : <span className="mut">—</span>}</td>
                      <td className="r">{isHourly ? <Num value={u.minRentalHours} onChange={v => update(d => d.units[i].minRentalHours = v)} w={64} /> : <span className="mut">—</span>}</td>
                      <td className="r">{isMonthly ? <Num value={u.monthlyRentalCost} onChange={v => update(d => d.units[i].monthlyRentalCost = v)} w={84} /> : <span className="mut">—</span>}</td>
                    </tr>;
                  })}
                </tbody>
              </table>
            </div>
            <Pager total={ownEditOrder.length} page={ownPage} size={ownPgSize} setPage={setOwnPage} setSize={setOwnPgSize} />
            <div className="note">Economics are per <b>unit</b>, not per model — older assets can carry a lower acquisition cost, and two units of the same model can sit on different rental terms. Owned: straight-line depreciation = acq cost ÷ life months. Rental — <b>Hourly</b>: max(SMU, min hrs) × rate, billed only in months the unit is deployed; <b>Monthly fixed</b>: flat amount billed every month the unit is held (deployed or not). Acquisition/disposal dates (Equipment tab) bound both.</div>
          </Panel>

          <Panel title="Owning cost & remaining life — by unit">
            <div className="stats" style={{ marginBottom: 14 }}>
              <Stat label="Owning cost" value={usdM(results.totals.owning)} sub={(results.totals.owning / results.totals.grand * 100).toFixed(0) + '% of O&O'} big />
              <Stat label="Depreciation" value={usdM(results.totals.dep)} sub="owned units" />
              <Stat label="Rental" value={usdM(results.totals.rent)} sub="rented units" />
              <Stat label="Owning per SMU hr" value={results.totals.smu > 0 ? usd(results.totals.owning / results.totals.smu) : '—'} sub="blended" />
            </div>
            <div className="scrollx">
              <table className="tbl">
                <thead><tr><Th id="asset" sort={oscSort} onSort={oscSortOn}>Asset</Th><Th id="model" sort={oscSort} onSort={oscSortOn}>Model</Th><Th id="type" sort={oscSort} onSort={oscSortOn}>Type</Th><Th id="open" sort={oscSort} onSort={oscSortOn} cls="r">Open SMU</Th><Th id="end" sort={oscSort} onSort={oscSortOn} cls="r">Year-end SMU</Th><Th id="life" sort={oscSort} onSort={oscSortOn} cls="r">SMU life used</Th><Th id="ow" sort={oscSort} onSort={oscSortOn} cls="r">Annual owning $</Th><Th id="perMo" sort={oscSort} onSort={oscSortOn} cls="r">Avg $/mo</Th></tr></thead>
                <tbody>
                  {pageSlice(owningOrder, oscPage, oscPgSize).map(r => <tr key={r.u.id}><td>{r.u.assetNo}</td><td className="mut">{r.model}</td><td className="mut">{r.type}</td><td className="r">{num(r.open)}</td><td className="r">{num(r.endSmu)}</td><td className={'r' + (r.lifePct > 90 ? ' over' : '')}>{r.lifePct != null ? r.lifePct.toFixed(0) + '%' : '\u2014'}</td><td className="r b">{usdK(r.ow)}</td><td className="r">{r.perMo != null ? usdK(r.perMo) : '\u2014'}</td></tr>)}
                </tbody>
              </table>
            </div>
            <Pager total={owningOrder.length} page={oscPage} size={oscPgSize} setPage={setOscPage} setSize={setOscPgSize} />
            <div className="note">SMU life used = (opening + projected year-end SMU) ÷ target life SMU; &gt;90% flags units approaching end-of-life by hours even if calendar life remains. Owning attributes to sites by allocated-day share on Results; idle-month depreciation &amp; monthly-fixed rental fall to project overhead.</div>
          </Panel>
        </>)}

        {tab === 'util' && (() => {
          const yearOpts = Array.from({ length: 6 }, (_, i) => ({ v: String(data.year + i), l: String(data.year + i) }));
          const sitePits = data.pits.filter(p => p.siteId === utilSite);
          const sheet = data.util && data.util[utilPit] && data.util[utilPit][utilYear];
          const um = sheet ? computeUtilMonthly(sheet, +utilYear) : null;
          const setS = fn => update(d => { if (d.util && d.util[utilPit] && d.util[utilPit][utilYear]) fn(d.util[utilPit][utilYear]); });
          // delays are operational patterns held constant across months AND years, so edit/remove them on every year-sheet of this pit (otherwise a change to 2026 alone would still leave 2027-2031 unchanged)
          const setDelayAll = fn => update(d => { if (d.util && d.util[utilPit]) for (const y in d.util[utilPit]) { const sh = d.util[utilPit][y]; if (sh && sh.delays) fn(sh); } });
          const createSheet = () => update(d => { d.util = d.util || {}; d.util[utilPit] = d.util[utilPit] || {}; const tmpl = (d.util.p1 && d.util.p1[2026]) || (d.util[utilPit] && Object.values(d.util[utilPit])[0]); d.util[utilPit][utilYear] = tmpl ? structuredClone(tmpl) : { shiftsPerDay: 2, shiftHours: 11, schedMaintPct: 0.08, unschedMaintPct: 0.03, delays: {}, idleDelays: {}, fastingMinPerShift: 60, rainFreq: Array(12).fill(20), rainHrs: Array(12).fill(2.5), slipperyPct: Array(12).fill(0.2), fogMin: Array(12).fill(1), holidayDays: Array(12).fill(0.5), fastingDays: Array(12).fill(0), stopClientDays: Array(12).fill(0) }; });
          return (<>
            <div className="manctl">
              <div className="ctl"><label>Site</label><Sel value={utilSite} onChange={v => { setUtilSite(v); const fp = data.pits.find(p => p.siteId === v); if (fp) setUtilPit(fp.id); }} options={data.sites.map(s => ({ v: s.id, l: s.name }))} /></div>
              <div className="ctl"><label>Pit</label><Sel value={utilPit} onChange={setUtilPit} options={sitePits.length ? sitePits.map(p => ({ v: p.id, l: p.name })) : [{ v: '', l: '—' }]} /></div>
              <div className="ctl"><label>Year</label><Sel value={utilYear} onChange={setUtilYear} options={yearOpts} /></div>
            </div>
            {!sheet ? (
              <Panel title="Utilization plan"><div className="note">No utilization sheet for this pit &amp; year yet. <button className="add" onClick={createSheet}>Create sheet</button> (clones the Pit North 2026 template).</div></Panel>
            ) : (<>
              <Panel title="Shift basis & maintenance downtime">
                <div className="manctl">
                  <div className="ctl"><label>Shifts / day</label><Num value={sheet.shiftsPerDay} onChange={v => setS(s => s.shiftsPerDay = v)} w={60} /></div>
                  <div className="ctl"><label>Shift hours</label><Num value={sheet.shiftHours} onChange={v => setS(s => s.shiftHours = v)} w={60} /></div>
                  <div className="ctl"><label>Sched. maint (% cal)</label><Num value={sheet.schedMaintPct} onChange={v => setS(s => s.schedMaintPct = v)} w={70} /></div>
                  <div className="ctl"><label>Unsched. maint (% cal)</label><Num value={sheet.unschedMaintPct} onChange={v => setS(s => s.unschedMaintPct = v)} w={70} /></div>
                  <div className="ctl"><label>Fasting min/shift</label><Num value={sheet.fastingMinPerShift} onChange={v => setS(s => s.fastingMinPerShift = v)} w={70} /></div>
                </div>
                <div className="note">Downtime = sched + unsched maintenance (% of calendar) → drives PA. The rest of the losses below are taken out of available time.</div>
              </Panel>

              <Panel title="Operational delays (constant across months & years)">
                <div className="scrollx">
                  <table className="tbl">
                    <thead><tr><th>Delay</th><th>Status</th><th className="r">Times</th><th className="r">Min</th><th>Per</th></tr></thead>
                    <tbody>
                      {(() => {
                        const knownKeys = new Set(SB_DELAYS.map(([k]) => k));
                        const extra = Object.keys(sheet.delays || {}).filter(k => !knownKeys.has(k)).map(k => [k, k.replace(/([A-Z]+)/g, ' $1').replace(/^./, c => c.toUpperCase()).trim()]);
                        return [...SB_DELAYS, ...extra].map(([k, l]) => sheet.delays[k] && <tr key={k}><td>{l}</td><td className="mut">{knownKeys.has(k) ? 'Standby' : 'Standby · added by scenario'}</td><td className="r"><Num value={sheet.delays[k].times} onChange={v => setDelayAll(s => { if (s.delays[k]) s.delays[k].times = v; })} w={50} /></td><td className="r"><Num value={sheet.delays[k].min} onChange={v => setDelayAll(s => { if (s.delays[k]) s.delays[k].min = v; })} w={60} /></td><td className="mut">{sheet.delays[k].per}{!knownKeys.has(k) && <button className="sbtn" style={{ marginLeft: 8 }} onClick={() => setDelayAll(s => { delete s.delays[k]; })}>✕ remove</button>}</td></tr>);
                      })()}
                    </tbody>
                  </table>
                </div>
                <div className="note">Standby = engine off but available (meal, prayer, blasting, safety, prep, shift change) — this reduces Ready/production time. Edits and removals here <b>apply to every year (2026–2031)</b> of this pit, since delays are treated as a constant operating pattern. Delays added by a <b>scenario or preset</b> (e.g. extra rest/standby time) appear here too, tagged <i>added by scenario</i>, and can be edited or removed. Idle (engine-on travel & repositioning during breaks) is no longer modelled here per delay; it's a flat % of Ready set on the <b>Rates</b> tab (default 2%) that adds SMU and fuel for costing only, without reducing production or availability.</div>
              </Panel>

              <Panel title="Weather & calendar losses (per month)">
                <div className="scrollx">
                  <table className="tbl util">
                    <thead><tr><th>Driver</th>{MONTHS.map(mo => <th key={mo} className="r">{mo}</th>)}</tr></thead>
                    <tbody>
                      {WX_ROWS.map(([k, l]) => <tr key={k}><td>{l}</td>{(sheet[k] || []).map((v, mi) => <td key={mi} className="r"><Num value={v} onChange={x => setS(s => s[k][mi] = x)} w={62} /></td>)}</tr>)}
                    </tbody>
                  </table>
                </div>
              </Panel>

              <Panel title={`Computed — per machine, ${utilYear} (hours/month & %)`}>
                <div className="scrollx">
                  <table className="tbl util">
                    <thead><tr><th>Metric</th>{MONTHS.map(mo => <th key={mo} className="r">{mo}</th>)}</tr></thead>
                    <tbody>
                      <tr><td className="cap">Down</td>{um.map((x, i) => <td key={i} className="r">{Math.round(x.down)}</td>)}</tr>
                      <tr><td className="cap">Standby</td>{um.map((x, i) => <td key={i} className="r">{Math.round(x.standby)}</td>)}</tr>
                      <tr><td className="cap">Idle</td>{um.map((x, i) => <td key={i} className="r">{Math.round(x.idle)}</td>)}</tr>
                      <tr><td className="cap">Ready</td>{um.map((x, i) => <td key={i} className="r b">{Math.round(x.ready)}</td>)}</tr>
                      <tr className="derived"><td>SMU (R+I)</td>{um.map((x, i) => <td key={i} className="r">{Math.round(x.ready + x.idle)}</td>)}</tr>
                      <tr className="derived"><td>PA %</td>{um.map((x, i) => <td key={i} className="r">{(x.pa * 100).toFixed(0)}</td>)}</tr>
                      <tr className="derived"><td>UA %</td>{um.map((x, i) => <td key={i} className="r">{(x.ua * 100).toFixed(0)}</td>)}</tr>
                      <tr className="derived"><td>Util % (R/cal)</td>{um.map((x, i) => <td key={i} className="r">{(x.util * 100).toFixed(0)}</td>)}</tr>
                      <tr className="derived"><td>Dry UA %</td>{um.map((x, i) => <td key={i} className="r">{(x.dryUa * 100).toFixed(0)}</td>)}</tr>
                    </tbody>
                  </table>
                </div>
                <div className="note">Production &amp; support units inherit this plan from the pit they're allocated to (and the model year). SMU accrues on Ready + Idle. A unit moving pits mid-month picks up each pit's pattern day-by-day.</div>
              </Panel>

              <Panel title="Continuous / override profiles (auxiliary)" action={<Sel value={profileSel} onChange={setProfileSel} options={data.profiles.map(p => ({ v: p.id, l: p.name }))} />}>
                {(() => {
                  const pi = data.profiles.findIndex(p => p.id === profileSel); if (pi < 0) return null; const p = data.profiles[pi];
                  return <table className="tbl narrow">
                    <thead><tr><th>Status (hrs/month)</th><th className="r">Value</th></tr></thead>
                    <tbody>{['ready', 'idle', 'standby', 'down'].map(k => <tr key={k}><td className="cap">{k}</td><td className="r"><Num value={Math.round(p.monthly[0][k])} onChange={v => update(d => { for (let mi = 0; mi < 12; mi++) d.profiles[pi].monthly[mi][k] = v; })} w={70} /></td></tr>)}</tbody>
                  </table>;
                })()}
                <div className="note">Units set to one of these profiles (instead of "follow pit plan", on the Equipment tab) use flat monthly hours — for gensets, pumps &amp; LVs that run on a duty cycle, not the production loss tree.</div>
              </Panel>
            </>)}
          </>);
        })()}

        {tab === 'sites' && (<>
          <Panel title="Sites — rate overrides (blank = use global)" action={<button className="add" onClick={() => update(d => d.sites.push({ id: 's' + Date.now(), name: 'New site', fuelPrice: null, laborRate: null, partsMarkup: null, revPerBcm: 2.5 }))}>+ site</button>}>
            <table className="tbl">
              <thead><tr><th>Site</th><th className="r">Revenue $/BCM</th><th>Fuel</th><th className="r">Max claim L/BCM</th><th className="r">Fuel price $/L</th><th className="r">Labor rate $/hr</th><th className="r">Parts markup</th><th className="r">AR days</th><th className="r">AP days</th><th className="r">Growth %/yr</th><th></th></tr></thead>
              <tbody>
                {data.sites.map((s, i) => <tr key={s.id}>
                  <td><Txt value={s.name} onChange={v => update(d => d.sites[i].name = v)} /></td>
                  <td className="r"><Num value={s.revPerBcm} onChange={v => update(d => d.sites[i].revPerBcm = v)} w={80} /></td>
                  <td><Sel value={s.fuelByOwner == null ? '' : (s.fuelByOwner ? 'y' : 'n')} onChange={v => update(d => d.sites[i].fuelByOwner = v === '' ? null : v === 'y')} options={[{ v: '', l: 'Global default' }, { v: 'n', l: 'Contractor pays' }, { v: 'y', l: 'Reimbursable' }]} /></td>
                  <td className="r"><Num value={s.fuelIndex} onChange={v => update(d => d.sites[i].fuelIndex = v)} w={80} /></td>
                  <td className="r"><Num value={s.fuelPrice} onChange={v => update(d => d.sites[i].fuelPrice = v)} w={80} /></td>
                  <td className="r"><Num value={s.laborRate} onChange={v => update(d => d.sites[i].laborRate = v)} w={80} /></td>
                  <td className="r"><Num value={s.partsMarkup} onChange={v => update(d => d.sites[i].partsMarkup = v)} w={70} /></td>
                  <td className="r"><Num value={s.arDays} onChange={v => update(d => d.sites[i].arDays = (v === '' || v == null) ? null : Math.max(0, v))} w={60} /></td>
                  <td className="r"><Num value={s.apDays} onChange={v => update(d => d.sites[i].apDays = (v === '' || v == null) ? null : Math.max(0, v))} w={60} /></td>
                  <td className="r"><Num value={s.volGrowth != null ? +(s.volGrowth * 100).toFixed(1) : ''} onChange={v => update(d => d.sites[i].volGrowth = (v === '' || v == null) ? null : v / 100)} w={70} /></td>
                  <td><button className="del" onClick={() => update(d => { d.sites.splice(i, 1); d.pits = d.pits.filter(p => p.siteId !== s.id); })}>×</button></td>
                </tr>)}
              </tbody>
            </table>
            <div className="note"><b>Fuel = Reimbursable</b> means the contractor pays diesel and bills it back to the owner as revenue, up to <b>Max claim</b> (litres of fuel per BCM moved). Consumption above that benchmark is unclaimable — the contractor eats it. Blank Max claim = full reimbursement (no cap). <b>AR / AP days</b> set the working-capital terms for this site's customer (receivables) and suppliers (payables); blank = use the global default on the Multi-year tab. A pit can override revenue, fuel <b>and AR/AP days</b> below.</div>
          </Panel>

          <Panel title="Pits (within sites)" action={<button className="add" onClick={() => update(d => d.pits.push({ id: 'p' + Date.now(), siteId: d.sites[0].id, name: 'New pit', revPerBcm: null, fuelByOwner: null, fuelIndex: null }))}>+ pit</button>}>
            <table className="tbl">
              <thead><tr><th>Pit</th><th>Site</th><th className="r">Revenue $/BCM (blank = site)</th><th>Fuel</th><th className="r">Max claim L/BCM</th><th className="r">AR days</th><th className="r">AP days</th><th className="r">Growth %/yr</th><th></th></tr></thead>
              <tbody>
                {data.pits.map((p, i) => <tr key={p.id}>
                  <td><Txt value={p.name} onChange={v => update(d => d.pits[i].name = v)} /></td>
                  <td><Sel value={p.siteId} onChange={v => update(d => d.pits[i].siteId = v)} options={data.sites.map(s => ({ v: s.id, l: s.name }))} /></td>
                  <td className="r"><Num value={p.revPerBcm} onChange={v => update(d => d.pits[i].revPerBcm = v)} w={90} /></td>
                  <td><Sel value={p.fuelByOwner == null ? '' : (p.fuelByOwner ? 'y' : 'n')} onChange={v => update(d => d.pits[i].fuelByOwner = v === '' ? null : v === 'y')} options={[{ v: '', l: 'Inherit site' }, { v: 'n', l: 'Contractor pays' }, { v: 'y', l: 'Reimbursable' }]} /></td>
                  <td className="r"><Num value={p.fuelIndex} onChange={v => update(d => d.pits[i].fuelIndex = v)} w={80} /></td>
                  <td className="r"><Num value={p.arDays} onChange={v => update(d => d.pits[i].arDays = (v === '' || v == null) ? null : Math.max(0, v))} w={60} /></td>
                  <td className="r"><Num value={p.apDays} onChange={v => update(d => d.pits[i].apDays = (v === '' || v == null) ? null : Math.max(0, v))} w={60} /></td>
                  <td className="r"><Num value={p.volGrowth != null ? +(p.volGrowth * 100).toFixed(1) : ''} onChange={v => update(d => d.pits[i].volGrowth = (v === '' || v == null) ? null : v / 100)} w={70} /></td>
                  <td><button className="del" onClick={() => update(d => d.pits.splice(i, 1))}>×</button></td>
                </tr>)}
              </tbody>
            </table>
            <div className="note">Pit-level AR/AP days and volume growth override the site (blank = inherit site, then global). The Multi-year cash flow blends AR/AP <b>revenue-weighted</b> and growth <b>capacity-weighted</b> across all pits.</div>
            <div className="note">A pit belongs to a site. Units are allocated to pits; productivity, burn, revenue and fuel terms resolve at pit level (pit → site → global) and roll up. Max claim blank = inherit site.</div>
          </Panel>

          <Panel title="Allocations — unit → pit → date range (with opening SMU)" action={<button className="add" onClick={() => update(d => d.allocations.push({ id: 'a' + Date.now(), unitId: d.units[0].id, pitId: d.pits[0].id, startSmu: 0, start: d.year + '-01-01', end: d.year + '-12-31' }))}>+ allocation</button>}>
            <div className="scrollx">
              <table className="tbl">
                <thead><tr><Th id="unit" sort={allocSort} onSort={allocSortOn}>Unit</Th><Th id="pit" sort={allocSort} onSort={allocSortOn}>Site / Pit</Th><Th id="open" sort={allocSort} onSort={allocSortOn} cls="r">Opening SMU</Th><Th id="start" sort={allocSort} onSort={allocSortOn}>Start</Th><Th id="end" sort={allocSort} onSort={allocSortOn}>End</Th><th></th></tr></thead>
                <tbody>
                  {pageSlice(allocOrder, allocPage, allocPgSize).map(i => { const a = data.allocations[i]; return <tr key={a.id}>
                    <td><Sel value={a.unitId} onChange={v => update(d => d.allocations[i].unitId = v)} options={data.units.map(u => ({ v: u.id, l: u.assetNo }))} /></td>
                    <td><Sel value={a.pitId} onChange={v => update(d => d.allocations[i].pitId = v)} options={pitAllocOpts} /></td>
                    <td className="r"><Num value={a.startSmu} onChange={v => update(d => d.allocations[i].startSmu = v)} w={80} /></td>
                    <td><input className="cell" type="date" value={a.start} onChange={e => update(d => d.allocations[i].start = e.target.value)} /></td>
                    <td><input className="cell" type="date" value={a.end} onChange={e => update(d => d.allocations[i].end = e.target.value)} /></td>
                    <td><button className="del" onClick={() => update(d => d.allocations.splice(i, 1))}>×</button></td>
                  </tr>; })}
                </tbody>
              </table>
            </div>
            <Pager total={allocOrder.length} page={allocPage} size={allocPgSize} setPage={setAllocPage} setSize={setAllocPgSize} />
            <div className="note">A unit may have several allocations across the year. Opening SMU is taken from the unit's <b>earliest</b> allocation; the meter then runs continuously across moves (later allocations can leave it blank). PM cost lands at the pit active on the trigger date. Unallocated days = zero activity.</div>
          </Panel>
        </>)}

        {tab === 'man' && (
          <Panel title="Manpower org — ratio-driven (USD)">
            <div className="manctl">
              <div className="ctl"><label>Staffing mode</label><Sel value={data.manpower.mode} onChange={v => update(d => d.manpower.mode = v)} options={[{ v: 'plan', l: 'Staff to plan (peak)' }, { v: 'flex', l: 'Flex monthly' }]} /></div>
              <div className="ctl"><label>Supervision scope</label><Sel value={data.manpower.pyramidScope} onChange={v => update(d => d.manpower.pyramidScope = v)} options={[{ v: 'project', l: 'Project-pooled' }, { v: 'site', l: 'Per site' }]} /></div>
              <div className="ctl"><label>Foreman base</label><Sel value={data.manpower.tier2.foremanBase} onChange={v => update(d => d.manpower.tier2.foremanBase = v)} options={[{ v: 'operators', l: 'Operators only' }, { v: 'both', l: 'Operators + techs' }]} /></div>
            </div>

            <div className="subh">Tier 1 — bodies per unit (roster coverage included)</div>
            <table className="tbl">
              <thead><tr><th>Category</th><th className="r">Operators / unit</th><th className="r">Technicians / unit</th></tr></thead>
              <tbody>
                {catOpts.map(cat => <tr key={cat}>
                  <td>{cat}</td>
                  <td className="r"><Num value={ratioForCat(data.manpower.tier1.operatorPerUnit, cat)} onChange={v => update(d => d.manpower.tier1.operatorPerUnit[cat] = v)} w={70} /></td>
                  <td className="r"><Num value={ratioForCat(data.manpower.tier1.techPerUnit, cat)} onChange={v => update(d => d.manpower.tier1.techPerUnit[cat] = v)} w={70} /></td>
                </tr>)}
              </tbody>
            </table>

            <div className="subh">Tier 2 — span of control & cost</div>
            <table className="tbl">
              <thead><tr><th>Role</th><th className="r">Span (1 per N below)</th><th className="r">Min headcount</th><th className="r">Cost $/person/month</th><th className="r">Peak HC</th></tr></thead>
              <tbody>
                {[['operator', null], ['technician', null], ['foreman', 'foremanSpan'], ['sectionHead', 'sectionHeadSpan'], ['deptHead', 'deptHeadSpan'], ['divisionHead', 'divisionHeadSpan'], ['projectManager', null]].map(([role, spanKey]) => <tr key={role}>
                  <td>{ROLE_LABELS[role]}</td>
                  <td className="r">{spanKey ? <Num value={data.manpower.tier2[spanKey]} onChange={v => update(d => d.manpower.tier2[spanKey] = v)} w={60} /> : (role === 'projectManager' ? <Num value={data.manpower.tier2.projectManager} onChange={v => update(d => d.manpower.tier2.projectManager = v)} w={60} /> : <span className="mut">ratio·unit</span>)}</td>
                  <td className="r">{data.manpower.mins[role] !== undefined ? <Num value={data.manpower.mins[role]} onChange={v => update(d => d.manpower.mins[role] = v)} w={50} /> : <span className="mut">—</span>}</td>
                  <td className="r"><Num value={data.manpower.costs[role]} onChange={v => update(d => d.manpower.costs[role] = v)} w={110} /></td>
                  <td className="r b">{results.manpower.roleHeadPeak[role] || 0}</td>
                </tr>)}
              </tbody>
            </table>
            <div className="note">Manpower is period-fixed (independent of hours). Headcount = ceil(base / span), with minimums. Project-pooled puts one supervisory pyramid across all pits; per-site duplicates it.</div>
          </Panel>
        )}

        {tab === 'rates' && (
          <Panel title="Global rates & assumptions (USD)">
            <table className="tbl narrow">
              <tbody>
                <tr><td>Model year</td><td className="r"><Num value={data.year} onChange={v => update(d => d.year = v)} w={80} /></td><td className="mut">calendar basis</td></tr>
                <tr><td>Fuel price</td><td className="r"><Num value={data.rates.fuelPrice} onChange={v => update(d => d.rates.fuelPrice = v)} /></td><td className="mut">USD / litre</td></tr>
                <tr><td>Labor rate</td><td className="r"><Num value={data.rates.laborRate} onChange={v => update(d => d.rates.laborRate = v)} /></td><td className="mut">USD / man-hour (PM)</td></tr>
                <tr><td>Parts markup</td><td className="r"><Num value={data.rates.partsMarkup} onChange={v => update(d => d.rates.partsMarkup = v)} w={70} /></td><td className="mut">e.g. 0.15 = +15%</td></tr>
                <tr><td>Unplanned R&M provision</td><td className="r"><Num value={data.rates.repairUplift} onChange={v => update(d => d.rates.repairUplift = v)} w={70} /></td><td className="mut">unscheduled / breakdown repair as a share of scheduled maintenance, applied across all equipment, e.g. 0.40 = +40% on top of scheduled</td></tr>
                <tr><td>Revenue rate</td><td className="r"><Num value={data.rates.revPerBcm} onChange={v => update(d => d.rates.revPerBcm = v)} w={70} /></td><td className="mut">USD / BCM (global default; site/pit can override)</td></tr>
                <tr><td>Fuel reimbursable</td><td className="r"><Sel value={data.rates.fuelByOwner ? 'y' : 'n'} onChange={v => update(d => d.rates.fuelByOwner = v === 'y')} options={[{ v: 'n', l: 'No — contractor pays' }, { v: 'y', l: 'Yes — reimbursable' }]} /></td><td className="mut">global default; override per site/pit on Sites &amp; Allocation</td></tr>
                <tr><td>Max claimable fuel</td><td className="r"><Num value={data.rates.fuelIndex} onChange={v => update(d => d.rates.fuelIndex = v)} w={70} /></td><td className="mut">L/BCM claim ceiling; blank = full reimbursement (no cap)</td></tr>
                <tr><td>Salvage value</td><td className="r"><Num value={data.rates.salvagePct} onChange={v => update(d => d.rates.salvagePct = v)} w={70} /></td><td className="mut">residual at end of life, e.g. 0.05 = 5%; only 95% is depreciated</td></tr>
                <tr><td>Ancillary fleet — fuel</td><td className="r"><Num value={data.rates.auxFuelPct} onChange={v => update(d => d.rates.auxFuelPct = v)} w={70} /></td><td className="mut">un-modelled support fleet (fuel/water/service trucks, light vehicles, manhaul buses, gensets, dewatering pumps) as a <b>share of total fuel</b>, e.g. 0.22 = ancillary is 22% of fuel. Tilted toward wet months (pumps) by the rain sensitivity below.</td></tr>
                <tr><td>Ancillary fleet — owning</td><td className="r"><Num value={data.rates.auxOwnPct} onChange={v => update(d => d.rates.auxOwnPct = v)} w={70} /></td><td className="mut">same support fleet as a <b>share of total owning cost</b>, booked as a <b>fixed monthly rental</b> (cash, no depreciation), e.g. 0.20 = 20%</td></tr>
                <tr><td>Ancillary fleet — R&M</td><td className="r"><Num value={data.rates.auxRmPct} onChange={v => update(d => d.rates.auxRmPct = v)} w={70} /></td><td className="mut">support fleet maintenance as a <b>share of total R&M</b>, e.g. 0.20 = 20%</td></tr>
                <tr><td>Ancillary fuel — rain sensitivity</td><td className="r"><Num value={data.rates.auxRainSens} onChange={v => update(d => d.rates.auxRainSens = v)} w={70} /></td><td className="mut">how much harder pumps/gensets run in wet months: ancillary fuel in a month scales by 1 + this × (month rain ÷ average − 1), e.g. 0.4 = a month with double-average rain carries +40% ancillary fuel</td></tr>
                <tr><td>Fixed overhead $M/yr</td><td className="r"><Num value={data.rates.overheadAnnual != null ? data.rates.overheadAnnual / 1e6 : ''} onChange={v => update(d => d.rates.overheadAnnual = (v != null && v !== '') ? v * 1e6 : null)} w={70} /></td><td className="mut"><b>Fixed annual overhead</b> (G&amp;A, site management, camp, supervision) in $M — held flat regardless of volume or utilisation, so cutting production no longer cuts overhead. This is the active basis; <b>clear it</b> to fall back to the % loading below. e.g. 19.2 = $19.2M/yr</td></tr>
                <tr><td>Other costs % <span className="mut">(fallback)</span></td><td className="r"><Num value={data.rates.otherPct} onChange={v => update(d => d.rates.otherPct = v)} w={70} /></td><td className="mut">legacy basis used only when Fixed overhead above is blank: indirect / G&amp;A sized as % of full-capacity direct cost, e.g. 0.20 = 20%. <i>Note: this version scales with direct cost, so it falls when volume is cut — prefer the fixed $ above.</i></td></tr>
                <tr><td>R&M fixed share</td><td className="r"><Num value={data.rates.rmFixedPct} onChange={v => update(d => d.rates.rmFixedPct = v)} w={70} /></td><td className="mut">portion of R&M that is fixed (calendar PM, standing workshop, scheduled rebuilds) and does not fall with volume; the rest scales with SMU, e.g. 0.35 = 35% fixed</td></tr>
                <tr><td>PA basis</td><td className="r"><Sel value={data.rates.paFromSchedule === false ? 'flat' : 'sched'} onChange={v => update(d => d.rates.paFromSchedule = v === 'sched')} options={[{ v: 'sched', l: 'From schedule' }, { v: 'flat', l: 'Flat reserve' }]} /></td><td className="mut">how Physical Availability is computed. <b>From schedule</b> (recommended): maintenance downtime = scheduled PM hours (actual tasks due each month, lumpy by age &amp; rebuild cycle) × (1 + repair uplift), so the same uplift above drives both unscheduled R&M cost and unscheduled downtime, and PA varies by month and unit age. <b>Flat reserve</b>: the old constant {(() => { const s = data.util && data.pits[0] && data.util[data.pits[0].id] && data.util[data.pits[0].id][data.year]; return s ? (((s.schedMaintPct || 0) + (s.unschedMaintPct || 0)) * 100).toFixed(1) : '—'; })()}% reserve every month.</td></tr>
                <tr><td>R&M age escalation</td><td className="r"><Num value={data.rates.rmAgeEscalation} onChange={v => update(d => d.rates.rmAgeEscalation = v)} w={70} /></td><td className="mut">fallback only — applies to models with no task list, where R&M uses the $/SMU-hr benchmark. Models with a task schedule (e.g. the 777) ignore this; their age effect comes from real major-component services falling due as the meter climbs</td></tr>
                <tr><td>Production target (BCM/yr)</td><td className="r"><Num value={data.productionTarget} onChange={v => update(d => d.productionTarget = v)} w={110} /></td><td className="mut">annual quota cap; blank = uncapped (run at full capacity). If below capacity the fleet throttles down — variable costs fall, fixed costs (depreciation, manpower) don't, so cost/BCM rises.</td></tr>
                <tr><td>Idle (% of Ready)</td><td className="r"><Num value={data.rates.idlePct} onChange={v => update(d => d.rates.idlePct = v)} w={70} /></td><td className="mut">engine-on travel/repositioning during breaks, e.g. 0.02 = 2%; adds SMU + fuel only, does not reduce production or availability</td></tr>
              </tbody>
            </table>
            <div className="note">Sites can override fuel price, labor rate and markup. Fuel burn & productivity live on the Production & Fuel tab and resolve pit → site → all. In Indonesian OB contracts fuel is frequently owner-supplied (or a reimbursable pass-through with a price-adjustment clause), so quoted $/BCM rates are usually <i>net of fuel</i> — set "Fuel supplied by owner" to Yes to compare like-for-like.</div>
            <div className="assump">
              <div className="subh">Assumptions baked in</div>
              <ul>
                <li>All cost in USD. SMU = engine-on hours = Ready + Idle.</li>
                <li>PM services nest (highest due only); PM labor = crew × downtime × labor rate.</li>
                <li>Fuel burn resolves by model × site × pit (most specific wins).</li>
                <li>Manpower period-fixed, ratio-driven, supervision pooled at project level.</li>
                <li>Owning is per-unit: owned assets use <b>straight-line depreciation</b> ((cost − salvage) ÷ life-months) — a flat monthly charge while on books, independent of usage/SMU; rental is hourly max(SMU, min) × rate, or monthly fixed.</li>
                <li>Opening SMU from the unit's first allocation; meter continuous across moves.</li>
                <li>Non-production / auxiliary equipment (gensets, lighting, pumps, fuel/water/service trucks, light vehicles) is excluded from the unit list and embedded as a <b>+10% uplift on fuel, RM and owning</b> (manpower excluded; fuel reimbursement is still computed on actual fuel). <b>Other costs</b> (indirect, G&A, site overhead, supervision, mobilization) add <b>20%</b> on all direct cost.</li>
              </ul>
              <div className="subh">Deferred (TODO)</div>
              <ul>
                <li>Major component rebuilds (engine / transmission / final drive) as high-SMU events.</li>
                <li>Mob/demob + transit downtime per move; tire/undercarriage; load-factor genset burn.</li>
              </ul>
            </div>
          </Panel>
        )}

        {tab === 'io' && (<>
          <Panel title="Data import / export">
            <div className="io">
              <button className="iobtn" onClick={exportJSON}>↓ Export model (JSON)</button>
              <button className="iobtn" onClick={() => fileRef.current.click()}>↑ Import model (JSON)</button>
              <input ref={fileRef} type="file" accept="application/json" style={{ display: 'none' }} onChange={importJSON} />
              <button className="iobtn amber" onClick={exportXLSX}>↓ Export results (Excel)</button>
              <button className="iobtn" style={resetArmed ? { borderColor: '#e0584a', color: '#e0584a' } : {}} onClick={() => { if (resetArmed) { setScenarios([{ id: 's1', name: 'Base case', data: buildSeed() }]); setActiveId('s1'); setResetArmed(false); } else { setResetArmed(true); setTimeout(() => setResetArmed(false), 4000); } }}>{resetArmed ? '↺ Confirm reset?' : '↺ Reset to sample'}</button>
              <button className="iobtn" onClick={saveNow} title="Persist scenarios to this browser">💾 Save scenarios</button>
              <button className="iobtn" style={clearArmed ? { borderColor: '#e0584a', color: '#e0584a' } : {}} onClick={onClearClick}>{clearArmed ? '🗑 Confirm clear?' : '🗑 Clear saved (browser)'}</button>
            </div>
            <div className="note">Scenarios are now <b>auto-loaded from this browser</b> on start and persist across reloads and code updates — click <b>💾 Save</b> (here or in the top bar) to store the current set; an <i>unsaved changes</i> flag appears when you edit after the last save. {lsOK ? '' : 'NOTE: this environment is blocking browser storage, so in-app save is unavailable — use Export JSON to keep a file.'} <b>Export/Import JSON</b> round-trips the full model to a file (portable backup, e.g. to share or move between machines); Excel exports the computed results. <b>Clear saved</b> forgets the browser copy (current on-screen scenarios stay until reload).</div>
          </Panel>

          <Panel title="Upload master data (Excel)">
            <div className="note" style={{ marginTop: 0 }}>For each data set, download the blank template, fill it in, then upload. Uploads are read as <b>inert data only</b> — cell contents are never executed; leading formula characters (<code>= + - @</code>), control characters and over-long text are stripped, numbers/dates are type-checked, and unknown columns are ignored. Keep the template's column order.</div>
            <table className="tbl">
              <thead><tr><th>Data set</th><th>What it sets</th><th>Template</th><th>Upload</th></tr></thead>
              <tbody>
                <tr><td className="b">Equipment master list</td><td className="mut">rebuilds the whole fleet — units, models, sites, pits, allocations, burn rates and manpower</td><td><button className="iobtn sm" onClick={() => dlTemplate('equipment-template.xlsx', SCH_EQUIP, EG_EQUIP)}>↓ Template</button></td><td><button className="iobtn sm amber" onClick={() => pickXlsx('equip')}>↑ Upload</button></td></tr>
                <tr><td className="b">Production &amp; fuel</td><td className="mut">per-model productivity, prod/support burn, R&amp;M $/SMU-hr (matched by model code)</td><td><button className="iobtn sm" onClick={() => dlTemplate('production-template.xlsx', SCH_BURN, data.models.map(m => [m.code, '', '', '', '']))}>↓ Template</button></td><td><button className="iobtn sm amber" onClick={() => pickXlsx('burn')}>↑ Upload</button></td></tr>
                <tr><td className="b">Sites &amp; pits</td><td className="mut">revenue $/BCM, fuel price, labor, markup, fuel reimbursable, max claim (matched by name)</td><td><button className="iobtn sm" onClick={() => dlTemplate('sites-template.xlsx', SCH_SITE, data.pits.map(p => [p.name, '', '', '', '', '', '']))}>↓ Template</button></td><td><button className="iobtn sm amber" onClick={() => pickXlsx('sites')}>↑ Upload</button></td></tr>
                <tr><td className="b">Rates &amp; target</td><td className="mut">global cost rates, overheads, salvage, idle, R&amp;M fixed share, production target</td><td><button className="iobtn sm" onClick={() => dlTemplate('rates-template.xlsx', SCH_RATES, [[data.rates.fuelPrice, data.rates.laborRate, data.rates.partsMarkup, data.rates.repairUplift, data.rates.revPerBcm, data.rates.salvagePct, data.rates.nonProdPct, data.rates.otherPct, data.rates.idlePct, data.rates.rmFixedPct, data.productionTarget ?? '']])}>↓ Template</button></td><td><button className="iobtn sm amber" onClick={() => pickXlsx('rates')}>↑ Upload</button></td></tr>
                <tr><td className="b">PM schedule</td><td className="mut">per-model maintenance tasks (interval, downtime, parts) — drives PM downtime; matched by model code</td><td><button className="iobtn sm" onClick={() => dlTemplate('pm-schedule-template.xlsx', SCH_PM, data.tasks.map(t => { const m = data.models.find(x => x.id === t.modelId); return [m ? m.code : '', t.name, t.type, t.type === 'calendar' ? '' : (t.intervalSmu || ''), t.type === 'calendar' ? (t.calendarIntervalDays || '') : '', t.downtimeHours, t.crewSize, t.partsCost, t.consumables, t.independent ? 'y' : 'n']; }))}>↓ Template</button></td><td><button className="iobtn sm amber" onClick={() => pickXlsx('pm')}>↑ Upload</button></td></tr>
                <tr><td className="b">Manpower ratios</td><td className="mut">operators &amp; technicians per unit, by equipment category</td><td><button className="iobtn sm" onClick={() => dlTemplate('manpower-template.xlsx', SCH_MANP, MANP_CATS.map(c => [c, data.manpower.tier1.operatorPerUnit[c] ?? '', data.manpower.tier1.techPerUnit[c] ?? '']))}>↓ Template</button></td><td><button className="iobtn sm amber" onClick={() => pickXlsx('manp')}>↑ Upload</button></td></tr>
                <tr><td className="b">Utilization</td><td className="mut">per-pit shift pattern, maintenance %, key delays and rain (applied to all years)</td><td><button className="iobtn sm" onClick={() => dlTemplate('utilization-template.xlsx', SCH_UTIL, data.pits.map(p => { const sh = data.util[p.id] && Object.values(data.util[p.id])[0]; const dm = (k) => sh && sh.delays && sh.delays[k] ? sh.delays[k].min : ''; return sh ? [p.name, sh.shiftsPerDay, sh.shiftHours, sh.schedMaintPct, sh.unschedMaintPct, dm('meal'), dm('dailyPray'), dm('shiftChange'), dm('refueling'), dm('blasting'), dm('prepareFront'), dm('prepareDisposal'), (sh.rainFreq || [])[0] ?? '', (sh.rainHrs || [])[0] ?? ''] : [p.name]; }))}>↓ Template</button></td><td><button className="iobtn sm amber" onClick={() => pickXlsx('util')}>↑ Upload</button></td></tr>
              </tbody>
            </table>
            <input ref={xlsxRef} type="file" accept=".xlsx,.xls" style={{ display: 'none' }} onChange={onXlsx} />
            <div className="note"><b>Equipment master</b> fully replaces the active scenario's fleet (capex / life / productivity / fuel / R&amp;M are auto-filled from benchmarks where you leave them blank). The others <b>patch</b> the current data, so upload the equipment list first. <b>Productivity</b> lives in the Production &amp; fuel template (BCM/hr column). PM-schedule and manpower-ratio templates download pre-filled with the current values so you can edit and re-upload. Tip: duplicate the scenario (Compare tab) before a big upload so you keep the original.</div>
          </Panel>
        </>)}
        {tab === 'sim' && (() => {
          const base = (scenarios.find(s => s.id === 's1') || scenarios[0]).data;
          const raw = simComputeRaw(simNews);
          const net = simComputeNet(simNews, simOverride);
          let preview = null;
          try { const dd = structuredClone(base); simApplyNet(dd, net); preview = { b: runModel(base).totals, r: runModel(dd).totals }; } catch (e) { preview = null; }
          const fmtVal = (D, v) => D.unit === 'days' ? ((v > 0 ? '+' : '') + Math.round(v) + 'd') : ((v > 0 ? '+' : '') + (Math.round(v * 10) / 10) + '%');
          const patchNews = (id, fn) => setSimNews(p => p.map(x => x.id === id ? fn(x) : x));
          const patchSrc = (id, fn) => setSimSources(p => p.map(x => x.id === id ? fn(x) : x));
          const addNews = () => setSimNews(p => [...p, { id: 'n' + Date.now(), source: 'Manual', headline: 'New headline', date: new Date().toISOString().slice(0, 10), link: '', note: '', include: true, impacts: [] }]);
          const enabledSources = simSources.filter(s => s.enabled).map(s => ({ name: s.name, query: s.query || '', feed: s.feed || '' }));
          const buildSim = () => {
            const dd = structuredClone(base); simApplyNet(dd, net);
            const sid = 'sc' + Date.now(), nm = 'News scenario - ' + new Date().toLocaleDateString();
            setScenarios(p => [...p, { id: sid, name: nm, data: dd }]);
            setActiveId(sid); setCompareBase('s1'); setCompareWith(sid); setTab('compare');
          };
          const fetchNews = async () => {
            setSimBusy(true); setSimMsg('Fetching live headlines from your sources…');
            try {
              const resp = await fetch('/api/news', { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ sources: enabledSources }) });
              if (!resp.ok) throw new Error('HTTP ' + resp.status);
              const dj = await resp.json();
              const items = (dj.items || []).map((it, i) => ({ id: 'h' + Date.now() + i, source: it.source || 'Web', headline: it.headline || '(untitled)', date: (it.date || '').slice(0, 10), link: it.link || '', note: '', include: true, impacts: [] }));
              if (!items.length) throw new Error('no headlines returned — check your source queries');
              setSimNews(items); setSimOverride({}); setSimMsg('Fetched ' + items.length + ' headlines. Click “AI map impacts” to translate them, or map manually below.');
            } catch (e) { setSimMsg('News fetch failed (' + e.message + '). Make sure the dev server is running (npm run dev).'); }
            finally { setSimBusy(false); }
          };
          const mapImpacts = async () => {
            const items = simNews.filter(n => n.include).map(n => ({ headline: n.headline, source: n.source, date: n.date }));
            if (!items.length) { setSimMsg('No included items to map — fetch or add some first.'); return; }
            setSimBusy(true); setSimMsg('Asking OpenAI to translate headlines into impacts…');
            try {
              const resp = await fetch('/api/extract', { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ mode: 'map', items }) });
              if (!resp.ok) throw new Error('HTTP ' + resp.status);
              const dj = await resp.json();
              const mapped = dj.items || [];
              let mi = 0;
              setSimNews(p => p.map(n => { if (!n.include) return n; const m = mapped[mi++] || {}; return { ...n, note: m.note || n.note, impacts: (m.impacts || []).filter(x => SIM_DRIVERS.some(D => D.id === x.driver)).map(x => ({ driver: x.driver, value: +x.value || 0 })) }; }));
              setSimMsg('Mapped impacts for ' + mapped.length + ' items. Review & tune below, then build.');
            } catch (e) { setSimMsg('Mapping failed (' + e.message + '). Is OPENAI_API_KEY set in .env.local?'); }
            finally { setSimBusy(false); }
          };
          const webSearchExtract = async () => {
            setSimBusy(true); setSimMsg('OpenAI is searching the web and mapping impacts…');
            try {
              const resp = await fetch('/api/extract', { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ mode: 'search', prompt: simPrompt, sources: enabledSources }) });
              if (!resp.ok) throw new Error('HTTP ' + resp.status);
              const dj = await resp.json();
              const items = (dj.items || []).map((it, i) => ({ id: 'ai' + Date.now() + i, source: it.source || 'Web', headline: it.headline || '(untitled)', date: (it.date || new Date().toISOString().slice(0, 10)).slice(0, 10), link: it.link || '', note: it.note || '', include: true, impacts: (it.impacts || []).filter(x => SIM_DRIVERS.some(D => D.id === x.driver)).map(x => ({ driver: x.driver, value: +x.value || 0 })) }));
              if (!items.length) throw new Error('no items returned');
              setSimNews(items); setSimOverride({}); setSimMsg('Loaded ' + items.length + ' AI items via web search. Review & tune below.');
            } catch (e) { setSimMsg('Web-search extract failed (' + e.message + '). Ensure the server is running and OPENAI_API_KEY is set.'); }
            finally { setSimBusy(false); }
          };
          return (<>
            <div className="warn" style={{ background: '#23201a', borderColor: '#3a332a', color: '#cdc4b2' }}>
              <b style={{ color: '#f5b21a' }}>News → Impact → Scenario.</b> Pull live market &amp; operational news through the server, translate each item into quantitative levers (manually or with OpenAI), tune the net effect, then push it into the model as a scenario. Everything downstream (Compare, Multi-year, cash flow, options) updates automatically.
            </div>

            <Panel title="1 - Trusted news sources" action={<button className="sbtn" onClick={() => setSimSources(p => [...p, { id: 'src' + Date.now(), name: 'New source', query: '', feed: '', enabled: true }])}>+ Add source</button>}>
              <table className="tbl"><thead><tr><th style={{ width: 34 }}>On</th><th>Name</th><th>Topic query (→ Google News)</th><th>Direct RSS (optional)</th><th style={{ width: 36 }}></th></tr></thead>
                <tbody>{simSources.map(s => (<tr key={s.id}>
                  <td><input type="checkbox" checked={s.enabled} onChange={e => patchSrc(s.id, x => ({ ...x, enabled: e.target.checked }))} /></td>
                  <td><Txt value={s.name} onChange={v => patchSrc(s.id, x => ({ ...x, name: v }))} w={180} /></td>
                  <td><Txt value={s.query} onChange={v => patchSrc(s.id, x => ({ ...x, query: v }))} w={300} /></td>
                  <td><Txt value={s.feed} onChange={v => patchSrc(s.id, x => ({ ...x, feed: v }))} w={260} /></td>
                  <td><button className="del" onClick={() => setSimSources(p => p.filter(x => x.id !== s.id))}>{'×'}</button></td>
                </tr>))}</tbody></table>
              <div className="note">Each source is fetched <b>server-side</b> (no browser CORS). A <b>topic query</b> is turned into a Google News RSS feed; a <b>direct RSS</b> URL is fetched as-is. Add/remove freely — these also steer the AI web-search extractor.</div>
            </Panel>

            <Panel title="2 - Get the latest news & translate to impacts">
              <div className="io" style={{ alignItems: 'center' }}>
                <button className="iobtn amber" disabled={simBusy} onClick={fetchNews}>{simBusy ? 'Working…' : '↓ Fetch live headlines'}</button>
                <button className="iobtn" disabled={simBusy} onClick={mapImpacts}>{'⚙ AI map impacts'}</button>
                <button className="iobtn" disabled={simBusy} onClick={webSearchExtract}>{'⚡ AI web-search extract'}</button>
                <button className="iobtn" onClick={() => { setSimNews(defaultSimNews()); setSimOverride({}); setSimMsg('Loaded the illustrative demo set — edit headlines and impacts as needed.'); }}>{'↻ Demo set'}</button>
                <button className="iobtn" onClick={addNews}>+ Add manually</button>
              </div>
              <div style={{ marginTop: 8 }}><Txt value={simPrompt} onChange={setSimPrompt} w="100%" /></div>
              {simMsg && <div className="note" style={{ borderLeftColor: '#5a4a28', color: '#cdc4b2' }}>{simMsg}</div>}
              <div className="note"><b>Fetch live headlines</b> pulls real RSS items from your sources. <b>AI map impacts</b> asks OpenAI to translate the included headlines into the model’s levers. <b>AI web-search extract</b> lets OpenAI search the web itself (using the topic queries) and return mapped items in one step. The prompt box focuses the search.</div>
            </Panel>

            <Panel title={'3 - News items & mapped impacts (' + simNews.filter(n => n.include).length + ' active of ' + simNews.length + ')'}>
              {simNews.length === 0 && <div className="note">No items yet — fetch headlines, load the demo set, or add one manually.</div>}
              {simNews.map(n => (<div key={n.id} style={{ border: '1px solid #332c22', borderRadius: 6, padding: '10px 12px', marginBottom: 10, opacity: n.include ? 1 : 0.5 }}>
                <div style={{ display: 'flex', gap: 8, alignItems: 'center', flexWrap: 'wrap', marginBottom: 6 }}>
                  <input type="checkbox" checked={n.include} onChange={e => patchNews(n.id, x => ({ ...x, include: e.target.checked }))} title="Include in net impact" />
                  <Txt value={n.headline} onChange={v => patchNews(n.id, x => ({ ...x, headline: v }))} w={420} />
                  <Txt value={n.source} onChange={v => patchNews(n.id, x => ({ ...x, source: v }))} w={150} />
                  <Txt value={n.date} onChange={v => patchNews(n.id, x => ({ ...x, date: v }))} w={100} />
                  {n.link && <a href={n.link} target="_blank" rel="noreferrer" className="linkid" style={{ fontSize: 11 }}>open</a>}
                  <button className="del" style={{ marginLeft: 'auto' }} onClick={() => setSimNews(p => p.filter(x => x.id !== n.id))}>{'×'}</button>
                </div>
                {n.note && <div className="mut" style={{ fontSize: 11.5, marginBottom: 6, fontStyle: 'italic' }}>{n.note}</div>}
                <div style={{ display: 'flex', flexDirection: 'column', gap: 6 }}>
                  {n.impacts.map((im, idx) => { const D = SIM_DRIVERS.find(x => x.id === im.driver) || {}; return (<div key={idx} style={{ display: 'flex', gap: 8, alignItems: 'center', flexWrap: 'wrap' }}>
                    <Sel value={im.driver} onChange={v => patchNews(n.id, x => ({ ...x, impacts: x.impacts.map((y, j) => j === idx ? { ...y, driver: v } : y) }))} options={SIM_DRIVERS.map(D2 => ({ v: D2.id, l: D2.label }))} />
                    <Num value={im.value} onChange={v => patchNews(n.id, x => ({ ...x, impacts: x.impacts.map((y, j) => j === idx ? { ...y, value: v || 0 } : y) }))} w={78} />
                    <span className="mut" style={{ fontSize: 11 }}>{D.unit === 'days' ? 'days' : '%'} {' - '} {D.hint}</span>
                    <button className="del" style={{ marginLeft: 'auto' }} onClick={() => patchNews(n.id, x => ({ ...x, impacts: x.impacts.filter((_, j) => j !== idx) }))}>{'×'}</button>
                  </div>); })}
                  <button className="add" style={{ alignSelf: 'flex-start' }} onClick={() => patchNews(n.id, x => ({ ...x, impacts: [...x.impacts, { driver: 'fuelPrice', value: 0 }] }))}>+ impact</button>
                </div>
              </div>))}
            </Panel>

            <Panel title="4 - Net impact on the model (tune before building)">
              <table className="tbl narrow"><thead><tr><th>Driver</th><th>Group</th><th className="r">From news</th><th className="r">Override</th><th>Net effect</th></tr></thead>
                <tbody>{SIM_DRIVERS.map(D => { const c = raw[D.id]; const ov = simOverride[D.id]; const eff = net[D.id]; const on = eff != null && Math.abs(eff) > 1e-9; return (
                  <tr key={D.id} className={on ? 'activerow' : ''}>
                    <td>{D.label}</td>
                    <td className="mut">{D.group}</td>
                    <td className="r mut">{c != null ? fmtVal(D, c) : '—'}</td>
                    <td className="r"><Num value={ov} onChange={v => setSimOverride(p => ({ ...p, [D.id]: v }))} w={78} /></td>
                    <td className={on ? 'b' : 'mut'}>{on ? fmtVal(D, eff) : 'no change'}</td>
                  </tr>); })}</tbody></table>
              <div className="note">{'“From news” compounds every '}<b>included</b>{' item (percentages multiply, day-deltas add). Type a number in '}<b>Override</b>{' to pin a driver to your own figure; clear it to fall back to the news-implied value.'}</div>
            </Panel>

            <Panel title="5 - Preview & build scenario" action={<button className="sbtn" onClick={buildSim}>{'➜ Build scenario & compare'}</button>}>
              {preview ? (<div className="stats">
                <Stat label="Revenue" big value={usdM(preview.r.revenue)} sub={simFmtDelta(preview.r.revenue, preview.b.revenue)} />
                <Stat label="All-in cost" value={usdM(preview.r.cost)} sub={simFmtDelta(preview.r.cost, preview.b.cost)} />
                <Stat label="Gross profit" value={usdM(preview.r.margin)} sub={simFmtDelta(preview.r.margin, preview.b.margin)} />
                <Stat label="Cost / BCM" value={preview.r.bcm > 0 ? usd2(preview.r.cost / preview.r.bcm) : '—'} sub={preview.b.bcm > 0 ? 'base ' + usd2(preview.b.cost / preview.b.bcm) : ''} />
              </div>) : <div className="note">Preview unavailable for the current inputs.</div>}
              <div className="note">Preview compares the news scenario against the <b>Base case</b>. <b>Build scenario</b> saves it, makes it active, and jumps to Compare with Base vs the new scenario pre-selected — the full variance bridge, management options and multi-year cash flow already in the tool apply unchanged.</div>
            </Panel>
          </>);
        })()}
      </main>
    </div>
  );
}

function Stat({ label, value, sub, big }) { return <div className={'stat' + (big ? ' big' : '')}><div className="slabel">{label}</div><div className="sval">{value}</div><div className="ssub">{sub}</div></div>; }
function Panel({ title, action, children }) { return <section className="panel"><div className="ptitle"><span>{title}</span>{action}</div><div className="pbody">{children}</div></section>; }
function Legenda() { return <div className="legend">{Object.keys(CAT_LABELS).map(k => <span key={k}><i style={{ background: CAT_COLORS[k] }} />{CAT_LABELS[k]}</span>)}</div>; }
function TT({ active, payload, label, money, count }) {
  if (!active || !payload || !payload.length) return null;
  const f = count ? num : (money ? usd : usdM);
  return <div className="tt"><div className="ttl">{label}</div>{payload.map((p, i) => <div key={i} className="ttr"><i style={{ background: p.color || p.fill }} /><span>{p.name}</span><b>{f(p.value)}</b></div>)}</div>;
}

const CSS = `
@import url('https://fonts.googleapis.com/css2?family=Saira+Condensed:wght@500;600;700&family=Archivo:wght@400;500;600&family=JetBrains+Mono:wght@400;500;700&display=swap');
*{box-sizing:border-box}
.app{font-family:'Archivo',sans-serif;background:#16130d;color:#e8e2d6;min-height:100vh;padding:18px;line-height:1.4;overflow-x:hidden;max-width:100%;box-sizing:border-box}
.body,.panel{min-width:0;max-width:100%}
.hdr{display:flex;flex-direction:column;gap:2px;margin-bottom:14px}
.brand{font-family:'Saira Condensed',sans-serif;font-weight:700;font-size:26px;letter-spacing:1.5px;color:#f5b21a;display:flex;align-items:center;gap:10px}
.dot{width:11px;height:11px;background:#f5b21a;display:inline-block;box-shadow:0 0 0 3px #f5b21a33}
.subtitle{font-size:12px;color:#7c7263;letter-spacing:.5px;text-transform:uppercase}
.scenbar{display:flex;align-items:center;gap:8px;flex-wrap:wrap;margin-top:10px;padding-top:10px;border-top:1px solid #2a241b}
.scenlbl{font-family:'Saira Condensed';font-size:12px;letter-spacing:1.2px;color:#7c7263}
.sbtn{font-family:'Saira Condensed';font-size:12px;letter-spacing:.5px;text-transform:uppercase;background:#211c14;border:1px solid #3a332a;color:#cdc4b2;padding:5px 11px;cursor:pointer;border-radius:2px}
.sbtn:hover:not(:disabled){border-color:#f5b21a;color:#f5b21a}
.sbtn:disabled{opacity:.35;cursor:default}
.scencount{font-family:'JetBrains Mono';font-size:11px;color:#6f6657;margin-left:auto}
.tbl tr.activerow td{background:#211a10}
.chips{display:flex;flex-wrap:wrap;gap:6px;margin-bottom:12px}
.chip{font-family:'Saira Condensed';font-size:11px;letter-spacing:.4px;text-transform:uppercase;background:#1a160f;border:1px solid #332c22;color:#7c7263;padding:4px 9px;cursor:pointer;border-radius:11px}
.chip:hover{color:#cdc4b2;border-color:#5a4a28}
.chip.on{background:#2a2114;border-color:#5a4a28;color:#f5b21a}
.tabs{display:flex;gap:2px;flex-wrap:wrap;border-bottom:1px solid #332c22;margin-bottom:16px}
.tab{font-family:'Saira Condensed',sans-serif;font-size:14px;letter-spacing:.8px;text-transform:uppercase;background:none;border:none;color:#8a8070;padding:9px 14px;cursor:pointer;border-bottom:2px solid transparent;transition:.15s}
.tab:hover{color:#cdc4b2}
.tab.on{color:#f5b21a;border-bottom-color:#f5b21a}
.warn{background:#3a1f14;border:1px solid #7a3a22;color:#f0a675;padding:9px 13px;font-size:12.5px;margin-bottom:12px;border-radius:2px}
.rowtop{display:flex;justify-content:flex-end;margin-bottom:12px}
.filter{font-family:'Saira Condensed';font-size:13px;letter-spacing:1px;color:#8a8070;display:flex;align-items:center;gap:8px}
.stats{display:grid;grid-template-columns:repeat(4,1fr);gap:12px;margin-bottom:16px}
.rategrid{display:flex;flex-wrap:wrap;gap:18px;margin-bottom:6px}
.rategrid label{display:flex;align-items:center;gap:8px;font-size:13px;color:#c8bca8}
.stat{background:#211c14;border:1px solid #332c22;border-left:3px solid #3a332a;padding:14px 16px}
.stat.big{border-left-color:#f5b21a}
.slabel{font-size:11px;text-transform:uppercase;letter-spacing:1px;color:#7c7263}
.sval{font-family:'JetBrains Mono';font-weight:700;font-size:23px;color:#f4eee0;margin:4px 0 1px}
.stat.big .sval{color:#f5b21a}
.ssub{font-size:11px;color:#7c7263;font-family:'JetBrains Mono'}
.grid2{display:grid;grid-template-columns:1fr 1fr;gap:12px;margin-bottom:12px}
.panel{background:#1d1810;border:1px solid #332c22;margin-bottom:12px}
.ptitle{font-family:'Saira Condensed';font-weight:600;font-size:15px;letter-spacing:.8px;text-transform:uppercase;color:#cdc4b2;padding:11px 14px;border-bottom:1px solid #332c22;display:flex;justify-content:space-between;align-items:center}
.pbody{padding:14px}
.legend{display:flex;flex-wrap:wrap;gap:14px;margin-top:8px;font-size:11px;color:#968b78}
.legend i,.catname i,.ttr i,.sw{width:10px;height:10px;display:inline-block;margin-right:6px;vertical-align:middle}
.catbars{display:flex;flex-direction:column;gap:11px;padding:6px 0}
.catrow{display:grid;grid-template-columns:128px 1fr 88px 44px 64px;align-items:center;gap:10px;font-size:13px}
.catname{color:#cdc4b2}
.bartrack{height:9px;background:#2a241b}
.barfill{height:100%}
.catval{font-family:'JetBrains Mono';font-size:12px;text-align:right;color:#e8e2d6}
.catpct{font-family:'JetBrains Mono';font-size:12px;text-align:right;color:#7c7263}
.catbcm{font-family:'JetBrains Mono';font-size:12px;text-align:right;color:#b8af9d}
.catrow.hdr{font-size:10px;text-transform:uppercase;letter-spacing:.5px;padding-bottom:2px}
.catrow.hdr .catval,.catrow.hdr .catpct,.catrow.hdr .catbcm,.catrow.hdr .catname{font-family:'Saira Condensed';color:#6f6657}
.catrow.tot{border-top:1px solid #332c22;padding-top:9px;font-weight:600;color:#f5b21a}
.catrow.tot .catval,.catrow.tot .catpct,.catrow.tot .catbcm{color:#f5b21a}
.tbl{width:100%;border-collapse:collapse;font-size:12.5px}
.tbl th{font-family:'Saira Condensed';font-weight:600;text-transform:uppercase;letter-spacing:.5px;font-size:11px;color:#7c7263;text-align:left;padding:7px 8px;border-bottom:1px solid #332c22}
th.sort{cursor:pointer;user-select:none;white-space:nowrap}
th.sort:hover{color:#cdc4b2}
th.sort.on{color:#f5b21a}
.sar{font-size:8px;margin-left:3px;opacity:.35}
th.sort.on .sar{opacity:1;color:#f5b21a}
.pager{display:flex;align-items:center;gap:14px;flex-wrap:wrap;margin-top:12px;font-family:'JetBrains Mono';font-size:11px;color:#7c7263}
.pinfo{margin-right:auto;color:#8a8070;letter-spacing:.3px}
.pgrp{display:flex;align-items:stretch;border:1px solid #3a332a;border-radius:3px;overflow:hidden}
.pgrp .pbtn{font-family:'JetBrains Mono';font-size:14px;background:#211c14;border:none;border-right:1px solid #3a332a;color:#cdc4b2;width:30px;height:26px;line-height:1;cursor:pointer;display:inline-flex;align-items:center;justify-content:center;padding:0}
.pgrp .ppage{display:inline-flex;align-items:center;justify-content:center;min-width:54px;padding:0 10px;background:#1a160f;border-right:1px solid #3a332a;color:#cdc4b2}
.pgrp .pbtn:last-child{border-right:none}
.pgrp .pbtn:hover:not(:disabled){background:#352815;color:#f5b21a}
.pgrp .pbtn:disabled{opacity:.3;cursor:default}
.tbl td{padding:5px 8px;border-bottom:1px solid #251f17;color:#d8d0c0}
.tbl td.r,.tbl th.r{text-align:right}
.tbl td.mut,.mut{color:#7c7263}
.tbl td.b,.b{font-family:'JetBrains Mono';color:#f5b21a;font-weight:500}
.tbl td.cap{text-transform:capitalize;color:#cdc4b2}
.tbl .r{font-family:'JetBrains Mono'}
.totrow td,.tbl tr.tot td{border-top:1px solid #332c22;font-weight:600;color:#f5b21a}
.derived td{color:#8a8070;font-size:11.5px;background:#1a160f}
.tbl td.over{color:#e0884f;font-weight:600}
.util td{padding:3px 4px}
.scrollx{overflow-x:auto;scrollbar-width:thin;scrollbar-color:#6a5e48 #221d15}
.scrollx::-webkit-scrollbar{height:11px}
.scrollx::-webkit-scrollbar-track{background:#221d15;border-radius:6px}
.scrollx::-webkit-scrollbar-thumb{background:#6a5e48;border-radius:6px;border:2px solid #221d15}
.scrollx::-webkit-scrollbar-thumb:hover{background:#8a7c5e}
.cell{background:#16130d;border:1px solid #3a332a;color:#f0eadc;font-family:'JetBrains Mono';font-size:12px;padding:4px 6px;border-radius:2px}
.cell:focus{outline:none;border-color:#f5b21a}
select.cell{font-family:'Archivo'}
.note{font-size:11.5px;color:#6f6657;margin-top:10px;border-left:2px solid #332c22;padding-left:9px;line-height:1.5}
.note b{color:#9a907c;font-weight:600}
.add{font-family:'Saira Condensed';font-size:12px;letter-spacing:.5px;text-transform:uppercase;background:#2a2114;border:1px solid #5a4a28;color:#f5b21a;padding:4px 10px;cursor:pointer}
.add:hover{background:#352815}
.del{background:none;border:none;color:#8a5a4a;font-size:16px;cursor:pointer;line-height:1}
.del:hover{color:#d9694f}
.manctl{display:flex;gap:18px;flex-wrap:wrap;margin-bottom:14px}
.ctl{display:flex;flex-direction:column;gap:4px}
.ctl label{font-size:11px;text-transform:uppercase;letter-spacing:.8px;color:#7c7263}
.subh{font-family:'Saira Condensed';font-weight:600;text-transform:uppercase;letter-spacing:.8px;font-size:13px;color:#f5b21a;margin:16px 0 8px}
.narrow{max-width:520px}
.assump ul{margin:4px 0 14px;padding-left:18px;font-size:12.5px;color:#9a907c;line-height:1.7}
.io{display:flex;gap:10px;flex-wrap:wrap;margin-bottom:6px}
.iobtn{font-family:'Saira Condensed';font-size:13px;letter-spacing:.6px;text-transform:uppercase;background:#211c14;border:1px solid #3a332a;color:#cdc4b2;padding:10px 16px;cursor:pointer}
.iobtn:hover{border-color:#f5b21a;color:#f5b21a}
.iobtn.amber{background:#2a2114;border-color:#5a4a28;color:#f5b21a}
.iobtn.sm{padding:5px 12px;font-size:12px}
.linkid{background:none;border:none;color:#f5b21a;font-family:inherit;font-size:inherit;cursor:pointer;padding:0;text-decoration:underline dotted;text-underline-offset:2px}
.linkid:hover{color:#ffd56a}
.dgrid{display:grid;grid-template-columns:repeat(auto-fit,minmax(180px,1fr));gap:14px}
.dgrid>div{display:flex;flex-direction:column;gap:3px}
.dlabel{font-size:11px;text-transform:uppercase;letter-spacing:.5px;color:#8a8170}
.dval{font-size:15px;color:#e8e0cf}
.tbl tfoot .ftot td{border-top:1px solid #5a4a28;font-weight:600;color:#e8e0cf}
.tbl tfoot td{padding-top:6px}
.tbl td.amber,.amber{color:#f5b21a}
.tt{background:#0f0d09;border:1px solid #3a332a;padding:9px 11px;font-size:11.5px}
.ttl{font-family:'Saira Condensed';text-transform:uppercase;letter-spacing:.8px;color:#cdc4b2;margin-bottom:6px;font-size:12px}
.ttr{display:flex;align-items:center;gap:6px;margin:2px 0;color:#b8af9d}
.ttr span{flex:1}
.ttr b{font-family:'JetBrains Mono';color:#f0eadc;font-weight:500}
@media(max-width:820px){.stats{grid-template-columns:repeat(2,1fr)}.grid2{grid-template-columns:1fr}}
`;
