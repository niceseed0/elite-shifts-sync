// Elite Global Portal – Shifts → SharePoint automatic sync (Node 20+, no packages).
// Every run: read Shifts (shifts, clock-ins, time off) with an app-only Graph token, work out late / absent days for this month
// (and last month when needed), and write them to the SharePoint list "HR Attendance Adjustments" (Type ShDay / ShMeta) —
// exactly the rows the portal already reads for the Home check and the manager "Team attendance" view.
// Logs contain counts only (no names), because the repository may be public.
const TZ_MIN = 480, MAX_LATE = 240;
const E = process.env;
const need = k => { if (!E[k]) throw new Error("Missing setting: " + k); return E[k]; };
const GRACE = Number(E.GRACE_MIN || 0), DRY = E.DRY_RUN === "1", FORCE = E.FORCE === "1";
const pht = iso => new Date(Date.parse(iso) + TZ_MIN * 60000).toISOString();
const ymdOf = iso => pht(iso).slice(0, 10), hmOf = iso => pht(iso).slice(11, 16);
const ymdAdd = (y, n) => { const d = new Date(y + "T00:00:00Z"); d.setUTCDate(d.getUTCDate() + n); return d.toISOString().slice(0, 10); };
const hmToMin = h => { const m = /^(\d\d):(\d\d)$/.exec(h || ""); return m ? +m[1] * 60 + +m[2] : null; };
const monthEnd = m => { const [y, mo] = m.split("-").map(Number); return `${m}-${String(new Date(Date.UTC(y, mo, 0)).getUTCDate()).padStart(2, "0")}`; };
const isRest = n => { const t = String(n || ""); return !/holiday/i.test(t) && /\brest\b|day\s*off|dayoff|weekly\s*off|^\s*(off|rd)\s*$/i.test(t); };
const category = r => { r = String(r || ""); return /sick|\bsl\b|medical/i.test(r) ? "sick" : /holiday|\bph\b/i.test(r) ? "holiday" : isRest(r) ? "rest" : "leave"; };
const log = (...a) => console.log(new Date().toISOString().slice(11, 19), ...a);

let token = "", tokenAt = 0;
async function getToken() {
  const body = new URLSearchParams({ client_id: need("CLIENT_ID"), client_secret: need("CLIENT_SECRET"), scope: "https://graph.microsoft.com/.default", grant_type: "client_credentials" });
  const r = await fetch(`https://login.microsoftonline.com/${need("TENANT_ID")}/oauth2/v2.0/token`, { method: "POST", body });
  const j = await r.json(); if (!r.ok) throw new Error("Token: " + (j.error_description || j.error || r.status));
  token = j.access_token; tokenAt = Date.now();
}
async function G(path, o = {}) {
  if (!token || Date.now() - tokenAt > 45 * 60000) await getToken();
  const url = path.startsWith("http") ? path : "https://graph.microsoft.com/v1.0" + path;
  for (let i = 0; i < 6; i++) {
    const h = { Authorization: "Bearer " + token }; if (o.acts) h["MS-APP-ACTS-AS"] = need("ACTS_AS_USER_ID"); if (o.body) h["Content-Type"] = "application/json";
    const r = await fetch(url, { method: o.method || "GET", headers: h, body: o.body });
    if (r.status === 429 || r.status >= 502 && r.status <= 504) { await new Promise(s => setTimeout(s, (Number(r.headers.get("retry-after")) || 2 ** i) * 1000)); continue; }
    if (r.status === 401 && i < 2) { await getToken(); continue; }
    if (r.status === 204) return {};
    let j = null; try { j = await r.json(); } catch (e) {}
    if (!r.ok) { const err = new Error((j && j.error ? j.error.code + ": " + j.error.message : "HTTP " + r.status)); err.status = r.status; throw err; }
    return j;
  }
  throw new Error("Graph kept failing: " + path.slice(0, 60));
}
async function pageAll(path) { let url = path, out = []; while (url) { const d = await G(url); out = out.concat(d.value || []); url = d["@odata.nextLink"] || ""; } return out; }
const noFilter = new Set();
async function getAll(path, filter, cap) {
  const kind = path.split("/").pop();
  for (const useFilter of filter && !noFilter.has(kind) ? [true, false] : [false]) {
    const out = []; let url = path + (path.includes("?") ? "&" : "?") + "$top=100" + (useFilter ? "&$filter=" + encodeURIComponent(filter) : ""), pages = 0;
    try {
      while (url) { const r = await G(url, { acts: true }); (r.value || []).forEach(x => out.push(x)); url = r["@odata.nextLink"] || ""; if (url && ++pages >= cap) throw new Error("too many pages: " + kind); }
      return out;
    } catch (e) { if (useFilter) { noFilter.add(kind); log(`filter refused for ${kind} (${e.message.slice(0, 60)}) → reading without filter`); continue; } throw e; }
  }
}
async function pool(items, n, fn) { let i = 0; const errs = []; await Promise.all(Array.from({ length: n }, async () => { while (i < items.length) { const it = items[i++]; try { await fn(it); } catch (e) { errs.push(e.message); } } })); return errs; }

async function main() {
  const now = new Date(), nowIso = now.toISOString(), today = ymdOf(nowIso), cur = today.slice(0, 7);
  const prev = ymdAdd(cur + "-01", -1).slice(0, 7), hourPht = Number(pht(nowIso).slice(11, 13)), minute = now.getUTCMinutes();
  const months = [cur]; if (Number(today.slice(8)) <= 5 || (hourPht === 0 && minute < 10) || E.INCLUDE_PREV === "1") months.push(prev);
  months.sort();
  const site = await G(`/sites/${need("SP_HOST")}:${need("SP_SITE_PATH")}`);
  const lists = await pageAll(`/sites/${site.id}/lists?$select=id,displayName`);
  const L = n => { const x = lists.find(l => l.displayName === n); if (!x) throw new Error("List not found: " + n); return x.id; };
  const empList = L("HR Employees"), adjList = L("HR Attendance Adjustments"), setList = lists.find(l => l.displayName === "HR Recurring Task Settings");
  // settings: Shifts team links + people who do not clock in
  let map = {}, noclock = [];
  if (setList) { const it = await pageAll(`/sites/${site.id}/lists/${setList.id}/items?$expand=fields&$top=200`); for (const x of it) { try { const q = JSON.parse(x.fields.QuarterlyDeadlines || "{}"); if (q.shiftsmap && Object.keys(q.shiftsmap).length) { map = q.shiftsmap; noclock = (q.noclock || []).map(String); break; } } catch (e) {} } }
  if (!Object.keys(map).length) throw new Error("No Shifts teams are linked in the portal (Team connections). Nothing to do.");
  const emps = (await pageAll(`/sites/${site.id}/lists/${empList}/items?$expand=fields&$top=2000`)).map(it => ({ id: String(it.id), name: String(it.fields.Title || "").trim(), team: it.fields.Team || "", cluster: it.fields.Cluster || "", status: it.fields.Status || "", emails: [it.fields.Email, it.fields.TeamsEmail].filter(Boolean).map(x => String(x).toLowerCase()) })).filter(e => e.name && e.status !== "Resigned");
  const empById = new Map(emps.map(e => [e.id, e]));
  // portal working schedules: used for people whose Shifts team has no schedule (late only, never absent)
  const schedL = lists.find(l => l.displayName === "HR Work Schedules"), sched = new Map();
  if (schedL) (await pageAll(`/sites/${site.id}/lists/${schedL.id}/items?$expand=fields&$top=2000`)).forEach(it => { const f = it.fields || {}; if (!f.EmployeeId) return; let weekly = {}, exceptions = {}; try { weekly = JSON.parse(f.Weekly || "{}") || {}; } catch (e) {} try { exceptions = JSON.parse(f.Exceptions || "{}") || {}; } catch (e) {} sched.set(String(f.EmployeeId), { weekly, exceptions }); });
  const byMail = new Map(); emps.forEach(e => e.emails.forEach(m => byMail.set(m, e)));
  const toPortal = new Map(); Object.entries(map).forEach(([pt, arr]) => (arr || []).forEach(x => { if (!toPortal.has(x.id)) toPortal.set(x.id, { name: x.name, portal: new Set() }); toPortal.get(x.id).portal.add(pt); }));
  log(`months ${months.join(",")} · ${emps.length} employees · ${toPortal.size} Shifts teams`);
  // read Shifts
  const from0 = months[0] + "-01", lo = Date.parse(ymdAdd(from0, -1) + "T00:00:00Z") - TZ_MIN * 60000, hi = Date.parse(ymdAdd(today, 2) + "T00:00:00Z") - TZ_MIN * 60000;
  const fLo = new Date(lo).toISOString(), fHi = new Date(hi).toISOString(), inWin = iso => { const t = Date.parse(iso); return !isNaN(t) && t >= lo && t < hi; };
  const shifts = [], cards = [], offs = [], reasonName = new Map(), failedTeams = [], clockTeams = new Set();
  const readTeam = async ([tid, t]) => {
    try {
      const sch = await G(`/teams/${tid}/schedule`, { acts: true });
      if (!sch || sch.enabled === false) { failedTeams.push(tid); log("Shifts not enabled for one team"); return; }
      if (sch.timeClockEnabled !== false) clockTeams.add(tid);
      const [a, b, c, rs] = await Promise.all([
        getAll(`/teams/${tid}/schedule/shifts`, `sharedShift/startDateTime ge ${fLo}`, 400),
        getAll(`/teams/${tid}/schedule/timeCards`, `clockInEvent/dateTime ge ${fLo}`, 800),
        getAll(`/teams/${tid}/schedule/timesOff`, `sharedTimeOff/startDateTime ge ${fLo}`, 400),
        G(`/teams/${tid}/schedule/timeOffReasons`, { acts: true }).catch(() => ({ value: [] }))
      ]);
      (rs.value || []).forEach(x => reasonName.set(tid + "|" + x.id, x.displayName));
      a.forEach(x => { const s = x.sharedShift; if (s && s.startDateTime && inWin(s.startDateTime)) shifts.push({ tid, userId: x.userId, start: s.startDateTime, end: s.endDateTime || "", label: s.displayName || s.notes || "" }); });
      b.forEach(x => { if (x.clockInEvent && x.clockInEvent.dateTime && inWin(x.clockInEvent.dateTime)) cards.push({ tid, userId: x.userId, inAt: x.clockInEvent.dateTime, outAt: x.clockOutEvent && x.clockOutEvent.dateTime || "" }); });
      c.forEach(x => { const o = x.sharedTimeOff; if (o && o.startDateTime && inWin(o.startDateTime)) offs.push({ tid, userId: x.userId, start: o.startDateTime, end: o.endDateTime, reasonId: o.timeOffReasonId }); });
      log(`team read: ${a.length} shifts, ${b.length} clock-ins, ${c.length} time off`);
    } catch (e) { failedTeams.push(tid); log("team failed: " + e.message.slice(0, 120)); }
  };
  const teamList = [...toPortal]; await readTeam(teamList[0]); await pool(teamList.slice(1), 4, readTeam); // first team alone (learns whether the date filter works), the rest 4 at a time
  if (!shifts.length && !cards.length) throw new Error("Shifts returned no data at all — stopping without changing anything.");
  // who is who
  const ids = [...new Set([...shifts, ...cards, ...offs].map(x => x.userId).filter(Boolean))], users = new Map();
  await pool(ids, 6, async id => { try { const u = await G(`/users/${id}?$select=id,mail,userPrincipalName`); users.set(id, [u.mail, u.userPrincipalName].filter(Boolean).map(x => x.toLowerCase())); } catch (e) { users.set(id, null); } });
  if (ids.length && [...users.values()].every(v => v === null)) throw new Error("User lookup failed for everyone — check the User.Read.All permission.");
  const empOf = id => { const m = users.get(id); return m ? m.map(x => byMail.get(x)).find(Boolean) || null : null; };
  const keep = r => { const e = empOf(r.userId); return !!e && (toPortal.get(r.tid).portal.has(e.team)); };
  const S = shifts.filter(keep), C = cards.filter(keep), O = offs.filter(keep);
  const rest = S.filter(x => isRest(x.label)), work = S.filter(x => !isRest(x.label));
  const byUser = (arr, f) => { const m = new Map(); arr.forEach(x => { const k = f(x); (m.get(k) || m.set(k, []).get(k)).push(x); }); return m; };
  const workBy = byUser(work, x => x.userId), cardsBy = byUser(C, x => x.userId);
  // per person-day facts
  const want = new Map(); // "empId|ymd" -> { e, kind, ss, se, in }
  const offDays = new Map(); // empId -> Set(ymd)
  const addOff = (e, d) => (offDays.get(e.id) || offDays.set(e.id, new Set()).get(e.id)).add(d);
  O.forEach(o => { const e = empOf(o.userId), cat = category(reasonName.get(o.tid + "|" + o.reasonId)); void cat; const a = ymdOf(o.start), z = ymdOf(new Date(Date.parse(o.end) - 60000).toISOString()); for (let d = a, g = 0; d <= z && g < 62; d = ymdAdd(d, 1), g++) addOff(e, d); });
  rest.forEach(x => addOff(empOf(x.userId), ymdOf(x.start)));
  const matchedStarts = new Set(); // userId|shiftStartMs that have a clock-in
  const firstBy = new Map();
  C.forEach(c => {
    const t = Date.parse(c.inAt); let best = null; (workBy.get(c.userId) || []).forEach(s => { const st = Date.parse(s.start), d = Math.abs(st - t); if (d <= 12 * 3600000 && (best === null || d < Math.abs(Date.parse(best.start) - t))) best = s; });
    const key = c.userId + "|" + (best ? "S" + best.start : "D" + ymdOf(c.inAt)), cur0 = firstBy.get(key);
    if (!cur0 || t < Date.parse(cur0.c.inAt)) firstBy.set(key, { c, s: best });
    if (best) matchedStarts.add(c.userId + "|" + best.start);
  });
  firstBy.forEach(({ c, s }) => {
    const e = empOf(c.userId); if (!e || !s) return;
    const ymd = ymdOf(s.start), month = ymd.slice(0, 7); if (!months.includes(month)) return;
    if ((offDays.get(e.id) || new Set()).has(ymd)) return;
    const dur = c.outAt ? Date.parse(c.outAt) - Date.parse(c.inAt) : 0;
    if ((c.outAt && Math.abs(dur) < 60000) || dur > 14 * 3600000) return;
    const late = Math.round((Date.parse(c.inAt) - Date.parse(s.start)) / 60000);
    if (late > GRACE && late <= MAX_LATE) want.set(e.id + "|" + ymd, { e, kind: "late", ss: hmOf(s.start), se: s.end ? hmOf(s.end) : "", in: hmOf(c.inAt) });
  });
  // no Shifts shift that day: use the portal schedule (late only)
  const dow = y => new Date(y + "T00:00:00Z").getUTCDay();
  const wOf = (sc, y) => { if (!sc) return null; const ok = w => w && hmToMin(w.s) != null && hmToMin(w.e) != null && !w.off ? { s: w.s, e: w.e } : null; const ex = sc.exceptions && sc.exceptions[y]; return ex ? ok(ex) : ok(sc.weekly && sc.weekly[String(dow(y))]); };
  const shiftDays = new Map(); work.forEach(s => { const e = empOf(s.userId); if (e) (shiftDays.get(e.id) || shiftDays.set(e.id, new Set()).get(e.id)).add(ymdOf(s.start)); });
  const dayFirst = new Map();
  C.forEach(c => { const e = empOf(c.userId); if (!e) return; const y = ymdOf(c.inAt); if (!months.includes(y.slice(0, 7))) return; const k = e.id + "|" + y, cur0 = dayFirst.get(k); if (!cur0 || Date.parse(c.inAt) < Date.parse(cur0.inAt)) dayFirst.set(k, c); });
  dayFirst.forEach((c, k) => {
    const [id, y] = k.split("|"), e = empById.get(id);
    if ((shiftDays.get(id) || new Set()).has(y) || (offDays.get(id) || new Set()).has(y) || want.has(k)) return;
    const w = wOf(sched.get(id), y); if (!w) return;
    const dur = c.outAt ? Date.parse(c.outAt) - Date.parse(c.inAt) : 0; if ((c.outAt && Math.abs(dur) < 60000) || dur > 14 * 3600000) return;
    const late = Math.round((Date.parse(c.inAt) - (Date.parse(y + "T00:00:00Z") - TZ_MIN * 60000 + hmToMin(w.s) * 60000)) / 60000);
    if (late > GRACE && late <= MAX_LATE) want.set(k, { e, kind: "late", ss: w.s, se: w.e, in: hmOf(c.inAt) });
  });
  // absent: a work shift that is over, nobody clocked in for it, no time off, and the person does clock in this month
  work.forEach(s => {
    const e = empOf(s.userId); if (!e || !clockTeams.has(s.tid) || noclock.includes(e.id)) return;
    const ymd = ymdOf(s.start); if (!months.includes(ymd.slice(0, 7))) return;
    const endMs = s.end ? Date.parse(s.end) : Date.parse(s.start) + 9 * 3600000; if (endMs > now.getTime()) return;
    if (matchedStarts.has(s.userId + "|" + s.start) || (offDays.get(e.id) || new Set()).has(ymd) || want.has(e.id + "|" + ymd)) return;
    if (!(cardsBy.get(s.userId) || []).length) return; // never clocked in: probably not using the time clock
    want.set(e.id + "|" + ymd, { e, kind: "absent", ss: hmOf(s.start), se: s.end ? hmOf(s.end) : "", in: "" });
  });
  log(`computed: ${[...want.values()].filter(w => w.kind === "late").length} late, ${[...want.values()].filter(w => w.kind === "absent").length} absent`);
  // publish
  const items = await pageAll(`/sites/${site.id}/lists/${adjList}/items?$expand=fields($select=Title,Type,EmployeeId,WorkDate,Kind,ShiftStart,CorrectIn,CorrectOut,Status,RequestedAt,Note)&$top=999`);
  const have = new Map(), metas = new Map(), oldRows = [], keepFrom = prev;
  items.forEach(it => { const f = it.fields || {}; if (f.Type === "ShDay") { const d = String(f.WorkDate || "").slice(0, 10), k = String(f.EmployeeId) + "|" + d; if (months.includes(d.slice(0, 7))) have.set(k, { id: it.id, f, d }); if (d.slice(0, 7) < keepFrom) oldRows.push(it.id); } else if (f.Type === "ShMeta") { metas.set(String(f.Kind), it.id); if (String(f.Kind) < keepFrom) oldRows.push(it.id); } });
  const jobs = []; let created = 0, changed = 0, cleared = 0;
  want.forEach((w, k) => {
    const [empId, d] = k.split("|"), f = { Kind: w.kind, ShiftStart: w.ss, CorrectIn: w.in, CorrectOut: w.se, Status: "Active", RequestedAt: nowIso }, ex = have.get(k);
    if (!ex) { created++; jobs.push(() => G(`/sites/${site.id}/lists/${adjList}/items`, { method: "POST", body: JSON.stringify({ fields: { Title: "SHDAY|" + k, Type: "ShDay", EmployeeId: empId, EmployeeName: w.e.name, Team: w.e.team, Cluster: w.e.cluster, WorkDate: d, ...f } }) })); }
    else if (ex.f.Kind !== f.Kind || (ex.f.ShiftStart || "") !== f.ShiftStart || (ex.f.CorrectIn || "") !== f.CorrectIn || (ex.f.CorrectOut || "") !== f.CorrectOut || ex.f.Status !== "Active") { changed++; jobs.push(() => G(`/sites/${site.id}/lists/${adjList}/items/${ex.id}/fields`, { method: "PATCH", body: JSON.stringify(f) })); }
  });
  const activeOld = [...have.values()].filter(x => x.f.Status === "Active").length;
  const toClear = failedTeams.length ? [] : [...have].filter(([k, x]) => !want.has(k) && x.f.Status === "Active");
  if (failedTeams.length) log(`${failedTeams.length} team(s) failed → nothing is cleared this run`);
  if (!FORCE && activeOld >= 20 && toClear.length > activeOld * 0.4) throw new Error(`Safety stop: this run would clear ${toClear.length} of ${activeOld} active rows. Run again with FORCE=1 if that is expected.`);
  toClear.forEach(([k, x]) => { cleared++; jobs.push(() => G(`/sites/${site.id}/lists/${adjList}/items/${x.id}/fields`, { method: "PATCH", body: JSON.stringify({ Status: "Cleared", RequestedAt: nowIso }) })); });
  oldRows.forEach(id => jobs.push(() => G(`/sites/${site.id}/lists/${adjList}/items/${id}`, { method: "DELETE" })));
  log(`rows: ${created} new, ${changed} changed, ${cleared} cleared, ${oldRows.length} old removed${DRY ? " (DRY RUN – nothing written)" : ""}`);
  if (DRY) return;
  const errs = await pool(jobs, 4, j => j());
  if (errs.length) throw new Error(errs.length + " row(s) failed: " + errs[0]);
  for (const m of months) {
    const f = { Kind: m, Detected: String(new Set([...want.values()].map(w => w.e.id)).size), Note: JSON.stringify({ upto: today, src: "server" }), Status: "Active", RequestedAt: nowIso };
    if (metas.has(m)) await G(`/sites/${site.id}/lists/${adjList}/items/${metas.get(m)}/fields`, { method: "PATCH", body: JSON.stringify(f) });
    else await G(`/sites/${site.id}/lists/${adjList}/items`, { method: "POST", body: JSON.stringify({ fields: { Title: "SHMETA|" + m, Type: "ShMeta", EmployeeId: "", EmployeeName: "", WorkDate: m + "-01", ...f } }) });
  }
  log("done");
}
export { main };
import { pathToFileURL } from "node:url";
if (process.argv[1] && import.meta.url === pathToFileURL(process.argv[1]).href) main().catch(e => { console.error("FAILED: " + e.message); process.exit(1); });
