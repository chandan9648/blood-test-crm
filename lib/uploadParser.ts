import * as XLSX from "xlsx";
import { CALL_STATUSES, normalizeCallStatus, PACKAGES } from "./types";
import type { BookingStatus, Client, TestBooking, TestType } from "./types";

/* Excel → CareTrack parser for the "Blood and Tele GP test" sheet. Pure functions, no React/Firebase. */
export type DateOrder = "dmy" | "mdy";

export type ParsedRow = {
  line: number;
  clientName: string; mobile: string; clientKey: string; pinCode: string; agentRaw: string; agentKey: string; pkg: string;
  nonServiceable: boolean; callStatus: string; feedback: string;
  serviceRaw: string; hasTest: boolean; testType: TestType; testName: string; platform: string;
  bookingDate: string; bookingTime: string; testDate: string; testTime: string; completionDate: string; completionTime: string;
  status: BookingStatus; testDone: boolean; testFeedback: string;
  warnings: string[]; error?: string; clientState?: "new" | "existing" | "repeat"; testState?: "new" | "duplicate" | "none";
};

/* ------------------------------------------------------------------ */
/* Template — same columns & order as the team's working sheet          */
/* ------------------------------------------------------------------ */
export const TEMPLATE_HEADERS = [
  "S.no", "Client Name", "Client Mobile no", "Manager", "Non serviceable", "Current Pincode", "Blood Test / Tele Consult",
  "Test Booking Date", "Test Booking Timing", "Test Date Completed", "Test Done Timing", "Status", "Test Done By Clients",
  "Test Platform", "Call Status", "Feedback",
];

/* Header → field. Headers are compared lower-case without spaces/punctuation, and partial names (e.g. "Current Pi") work. */
export type Field = "sno" | "clientName" | "mobile" | "agent" | "nonServiceable" | "pinCode" | "service" | "package" | "testType" | "bookingDate" | "bookingTime"
  | "doneDate" | "doneTime" | "status" | "testDone" | "platform" | "callStatus" | "feedback";
export function fieldOf(header: string): Field | null {
  const n = header.toLowerCase().replace(/[^a-z0-9]/g, "");
  if (!n) return null;
  if (n === "sno" || n === "srno" || n === "serialno" || n === "no") return "sno";
  if (n.includes("callstatus")) return "callStatus";
  if (n.includes("feedback") || n.includes("remark")) return "feedback";
  if (n.includes("mobile") || n.includes("phone") || n.includes("contact")) return "mobile";
  if (n.includes("manager") || n.includes("agent")) return "agent";
  if (n.includes("serviceab") || n.includes("servicab")) return "nonServiceable";
  if (n.includes("pin") || n.includes("currentpi") || n.includes("postal")) return "pinCode";
  if (n.includes("platform") || n === "lab") return "platform";
  if (n.includes("booking") && n.includes("date")) return "bookingDate";
  if (n.includes("booking") && (n.includes("tim"))) return "bookingTime";
  if ((n.includes("done") || n.includes("complet")) && n.includes("tim")) return "doneTime";
  if (n.includes("datecomplet") || n.includes("completiondate") || n.includes("completeddate") || n.includes("donedate") || n === "testdate") return "doneDate";
  if (n.includes("testdone")) return "testDone";
  if (n === "status" || n === "teststatus") return "status";
  if (n === "testtype" || n === "type") return "testType";
  if (n === "package" || n === "packagename") return "package";
  if (n.includes("bloodtest") || n.includes("tele") || n.includes("service") || n === "testname" || n === "test") return "service";
  if (n.includes("name") || n === "client") return "clientName";
  return null;
}

/* ------------------------------------------------------------------ */
/* Value parsers                                                       */
/* ------------------------------------------------------------------ */
const pad = (n: number) => String(n).padStart(2, "0");
const cleanName = (s: string) => s.replace(/\s+/g, " ").trim();
export const keyOf = (s: string) => cleanName(s).toLowerCase();
const isNA = (s: string) => /^(n\/?a|na|-|—|nil|none)$/i.test(s.trim());
/** 10-digit mobile: strips +91 / leading 0. */
export const normMobile = (m: string) => { let d = String(m || "").replace(/\D/g, ""); if (d.length === 12 && d.startsWith("91")) d = d.slice(2); if (d.length === 11 && d.startsWith("0")) d = d.slice(1); return d; };

/**
 * Possible meanings of a date as the cell shows it ("9/25/2026", "26/10/2026", "7/10/2026", "2026-10-26").
 * Returns [] for blank, null when unreadable, one value when unambiguous, or two (preferred order first) when
 * both parts are ≤ 12 — the row resolver then picks the one that fits the other dates best.
 */
function dateCandidates(raw: string, order: DateOrder): string[] | null {
  const s = raw.trim();
  if (!s || isNA(s)) return [];
  const mk = (y: number, mo: number, d: number) => (mo < 1 || mo > 12 || d < 1 || d > 31 || y < 2000 || y > 2100) ? null : `${y}-${pad(mo)}-${pad(d)}`;
  let m = s.match(/^(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})/);
  if (m) { const v = mk(+m[1], +m[2], +m[3]); return v ? [v] : null; }
  m = s.match(/^(\d{1,2})[-/.](\d{1,2})[-/.](\d{2,4})(?!\d)/);
  if (m) {
    const a = +m[1], b = +m[2], y = m[3].length === 2 ? 2000 + +m[3] : +m[3];
    const dmy = mk(y, b, a), mdy = mk(y, a, b);
    if (a === b) return dmy ? [dmy] : null;
    const list = (order === "dmy" ? [dmy, mdy] : [mdy, dmy]).filter(Boolean) as string[];
    return list.length ? list : null;
  }
  const d = new Date(s);
  if (/[a-z]{3}/i.test(s) && !Number.isNaN(d.getTime())) { const v = mk(d.getFullYear(), d.getMonth() + 1, d.getDate()); return v ? [v] : null; }
  return null;
}
const dayNum = (iso: string) => Math.round(new Date(iso + "T00:00:00").getTime() / 86400000);
/** Picks booking/completion dates: completion on/after booking and close to it, near the sheet's typical dates, preferred order as tie-break. */
function resolvePair(book: string[], done: string[], anchor: number): [string, string] {
  const B = book.length ? book : [""], D = done.length ? done : [""];
  let best: [string, string] = [B[0], D[0]]; let bestScore = Infinity;
  B.forEach((b, bi) => D.forEach((d, di) => {
    let score = (bi + di) * 2;
    if (b) score += Math.abs(dayNum(b) - anchor) * 0.05;
    if (d) score += Math.abs(dayNum(d) - anchor) * 0.05;
    if (b && d) { const gap = dayNum(d) - dayNum(b); score += gap < 0 ? 500 : gap; }
    if (score < bestScore) { bestScore = score; best = [b, d]; }
  }));
  return best;
}
/** "14:54", "8:30 AM", "09:AM", "11:00:am", "10:6", "14:34:00" → "HH:MM". Returns "" when blank, null when unreadable. */
function parseTime(raw: string): string | null {
  const s = raw.trim();
  if (!s || isNA(s)) return "";
  const m = s.match(/^(\d{1,2})(?:[:.](\d{1,2}))?(?:[:.]\d{1,2})?\s*:?\s*([ap])?\.?\s*m?\.?$/i);
  if (!m || (!m[2] && !m[3])) return null;
  let h = +m[1]; const min = +(m[2] || 0); const ap = m[3]?.toLowerCase();
  if (ap === "p" && h < 12) h += 12; if (ap === "a" && h === 12) h = 0;
  if (h > 23 || min > 59) return null;
  return `${pad(h)}:${pad(min)}`;
}
/** "tele gp" / "cbc blood test" / "Package 1 - 560" … */
function parseService(raw: string): { kind: "gp" | "blood" | "unknown" | "none"; testName: string; pkg: string } {
  const s = cleanName(raw); const l = s.toLowerCase();
  if (!s || isNA(s)) return { kind: "none", testName: "", pkg: "" };
  const p = l.match(/package\s*-?\s*(\d)/);
  if (p) return { kind: "blood", testName: s, pkg: PACKAGES.find(x => x === `Package ${p[1]}`) || `Package ${p[1]}` };
  if (/\bcbc\b/.test(l)) return { kind: "blood", testName: "CBC Blood Test", pkg: "CBC" };
  if (/tele|\bgp\b|consult|doctor/.test(l)) return { kind: "gp", testName: "Tele GP Consultation", pkg: "" };
  if (/blood/.test(l)) return { kind: "blood", testName: s, pkg: "" };
  return { kind: "unknown", testName: s, pkg: "" };
}
/** Call status column: known values become the standard label; free text goes to feedback. */
function parseCall(raw: string): { status: string; note: string } {
  const s = cleanName(raw);
  if (!s) return { status: "", note: "" };
  const n = normalizeCallStatus(s);
  if (CALL_STATUSES.includes(n)) return { status: n, note: "" };
  const l = s.toLowerCase();
  if (/not\s*(answ|availab|pick)/.test(l)) return { status: "Not Answered", note: s };
  if (/call\s*back/.test(l)) return { status: "Call back", note: s };
  if (/not\s*interest/.test(l)) return { status: "Not interested", note: s };
  return { status: "", note: s };
}
/** Dice similarity on letter pairs — used to suggest that "Meenu Bhist" is the same agent as "meenu Bisht". */
export function similar(a: string, b: string) {
  const pairs = (s: string) => { const x = s.replace(/[^a-z]/g, ""); const out: string[] = []; for (let i = 0; i < x.length - 1; i++) out.push(x.slice(i, i + 2)); return out; };
  const A = pairs(a), B = pairs(b); if (!A.length || !B.length) return 0;
  const pool = [...B]; let hit = 0;
  for (const p of A) { const i = pool.indexOf(p); if (i >= 0) { hit++; pool.splice(i, 1); } }
  return (2 * hit) / (A.length + B.length);
}


export function parseSheet(ws: XLSX.WorkSheet, clients: Client[], bookings: TestBooking[], dateOrder: DateOrder): { rows: ParsedRow[]; columns: string[]; unknownCols: string[] } {
    const empty = { rows: [] as ParsedRow[], columns: [] as string[], unknownCols: [] as string[] };
    // raw:false → every cell as the text Excel displays, so dates/times are read exactly as typed.
    const grid = XLSX.utils.sheet_to_json<string[]>(ws, { header: 1, raw: false, defval: "", blankrows: false });
    const headerIdx = grid.findIndex(r => r.map(String).some(c => fieldOf(c) === "clientName") && r.map(String).some(c => fieldOf(c) === "mobile"));
    if (headerIdx < 0) return empty;
    const header = grid[headerIdx].map(String);
    const col: Partial<Record<Field, number>> = {}; const unknown: string[] = [];
    header.forEach((h, i) => { const f = fieldOf(h); if (f && col[f] === undefined) col[f] = i; else if (h.trim() && !f) unknown.push(h.trim()); });
    const cell = (r: string[], f: Field) => (col[f] === undefined ? "" : String(r[col[f]!] ?? "").trim());

    const existingByKey = new Map(clients.map(c => [`${normMobile(c.mobile)}|${keyOf(c.clientName)}`, c]));
    const testKey = (clientRef: string, t: { testType: string; testName: string; testDate: string; testTime: string }) => `${clientRef}|${t.testType}|${t.testName.toLowerCase()}|${t.testDate}|${t.testTime}`;
    const existingTests = new Set(bookings.map(b => testKey(b.clientId, { testType: b.testType || "Blood Test", testName: b.testName || "", testDate: b.testDate || "", testTime: b.testTime || "" })));
    const seenClients = new Set<string>(); const seenTests = new Set<string>();

    // Typical date of the sheet (median of unambiguous dates) — helps decide 7/10 = 7 Oct vs 10 Jul.
    const sure: number[] = [];
    grid.slice(headerIdx + 1).forEach(r => (["bookingDate", "doneDate"] as Field[]).forEach(f => { const c = dateCandidates(cell(r, f), dateOrder); if (c && c.length === 1) sure.push(dayNum(c[0])); }));
    sure.sort((x, y) => x - y);
    const anchor = sure.length ? sure[Math.floor(sure.length / 2)] : dayNum(new Date().toISOString().slice(0, 10));

    const out: ParsedRow[] = [];
    grid.slice(headerIdx + 1).forEach((r, i) => {
      const line = headerIdx + i + 2;
      const name = cleanName(cell(r, "clientName"));
      const mobRaw = cell(r, "mobile");
      if (!name && !mobRaw) return; // empty / separator row
      const warnings: string[] = [];
      const feedbackParts: string[] = [];
      const testNotes: string[] = [];

      // service / package
      const svcRaw = cell(r, "service");
      const svc = parseService(svcRaw);
      const pkgCol = cell(r, "package");
      const typeCol = cell(r, "testType").toLowerCase();
      // dates & times
      let cancelled = false;
      const rd = (f: Field) => { const v = cell(r, f); const c = dateCandidates(v, dateOrder); if (c === null) { if (/cancel/i.test(v)) cancelled = true; else if (!/confirm/i.test(v)) warnings.push(`Unreadable date "${v}" left blank`); return []; } return c; };
      const rt = (f: Field) => { const v = cell(r, f); const t = parseTime(v); if (t === null) { warnings.push(`Unreadable time "${v}" left blank`); return ""; } return t; };
      const [bookingDate, doneDate] = resolvePair(rd("bookingDate"), rd("doneDate"), anchor);
      const bookingTime = rt("bookingTime"); const doneTime = rt("doneTime");
      // status
      const stRaw = cell(r, "status"); const st = stRaw.toLowerCase();
      const doneRaw = cell(r, "testDone");
      const testDoneYes = /^y/i.test(doneRaw);
      let status: BookingStatus = "Pending";
      if (cancelled || /cancel/.test(st)) status = "Cancelled";
      else if (/resched/.test(st)) status = "Rescheduled";
      else if (/^sched/.test(st)) status = "Scheduled";
      else if (/complet|^done/.test(st) || (!st && testDoneYes && doneDate)) status = "Completed";
      if (stRaw && !/complet|cancel|sched|pending|^done/.test(st)) testNotes.push(stRaw);
      if (/report\s*pending/.test(st)) testNotes.push("Report pending");
      // platform (long text in this column is really a remark)
      let platform = cell(r, "platform");
      if (platform.length > 30 || isNA(platform)) { if (!isNA(platform)) testNotes.push(platform); platform = ""; }
      // call status
      const call = parseCall(cell(r, "callStatus"));
      if (call.note) feedbackParts.push(call.note);
      const fb = cell(r, "feedback"); if (fb && !isNA(fb)) feedbackParts.push(fb);
      // non-serviceable
      const nsRaw = cell(r, "nonServiceable");
      const nonServiceable = /(non|not)\s*-?\s*servi/i.test(nsRaw) || /^(yes|y|true|1)$/i.test(nsRaw);
      if (nsRaw && !nonServiceable && !/^(no|n|false|0)$/i.test(nsRaw)) feedbackParts.push(nsRaw);
      // pin
      let pinCode = cell(r, "pinCode"); if (isNA(pinCode)) pinCode = "";
      // agent
      const agentRaw = cleanName(cell(r, "agent"));
      // test?
      if (svc.kind === "unknown" && !(bookingDate || doneDate)) feedbackParts.push(svc.testName); // e.g. "call", "rebooking" with no dates
      const hasTest = svc.kind === "gp" || svc.kind === "blood" || !!(bookingDate || doneDate || stRaw || testDoneYes || cancelled);
      const testType: TestType = svc.kind === "gp" || /tele|gp/.test(typeCol) ? "Tele GP" : "Blood Test";
      const testName = svc.kind === "none" ? "" : svc.testName;

      const row: ParsedRow = {
        line, clientName: name, mobile: mobRaw, clientKey: "", pinCode, agentRaw, agentKey: keyOf(agentRaw),
        pkg: pkgCol ? (PACKAGES.find(p => p.toLowerCase() === pkgCol.toLowerCase()) || pkgCol) : svc.pkg,
        nonServiceable, callStatus: call.status, feedback: feedbackParts.join(" | "),
        serviceRaw: svcRaw, hasTest, testType, testName, platform,
        bookingDate, bookingTime, completionDate: doneDate, completionTime: doneTime,
        testDate: doneDate || bookingDate, testTime: doneDate ? doneTime : bookingTime,
        status, testDone: status === "Completed" || testDoneYes, testFeedback: testNotes.join(" | "), warnings,
      };
      const mob = normMobile(mobRaw);
      if (!name) row.error = "Client name missing";
      else if (mob.length !== 10) row.error = mobRaw ? "Mobile must be 10 digits" : "Mobile missing";
      if (row.error) { out.push(row); return; }
      row.mobile = mob;
      row.clientKey = `${mob}|${keyOf(name)}`;
      const existing = existingByKey.get(row.clientKey);
      row.clientState = existing ? "existing" : seenClients.has(row.clientKey) ? "repeat" : "new";
      seenClients.add(row.clientKey);
      if (!hasTest) row.testState = "none";
      else {
        const k = testKey(row.clientKey, row);
        const dupDb = existing && existingTests.has(testKey(existing.id, row));
        row.testState = dupDb || seenTests.has(k) ? "duplicate" : "new";
        seenTests.add(k);
      }
      out.push(row);
    });
    return { rows: out, columns: Object.keys(col).filter(f => f !== "sno"), unknownCols: unknown };
}
