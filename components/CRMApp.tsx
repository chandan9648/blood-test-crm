'use client';

import { useEffect, useMemo, useRef, useState } from "react";
import {
  addDoc, arrayRemove, arrayUnion, collection, deleteDoc, doc, getDoc, onSnapshot, orderBy,
  query, updateDoc, where, writeBatch
} from "firebase/firestore";
import {
  browserLocalPersistence, browserSessionPersistence, onAuthStateChanged,
  setPersistence, signInWithEmailAndPassword, signOut, User
} from "firebase/auth";
import Icon from "@/components/Icon";
import { Bar, BarChart, CartesianGrid, LabelList, Legend, ResponsiveContainer, Tooltip, XAxis, YAxis } from "recharts";
import * as XLSX from "xlsx";
import { auth, db, firebaseConfigured } from "@/lib/firebase";
import { Agent, BookingStatus, CALL_STATUSES, Client, CRMUser, FamilyMember, RELATIONS, normalizeCallStatus, PACKAGES, PLATFORMS, TestBooking, TestType } from "@/lib/types";
import { formatDate, todayISO } from "@/lib/date";
import { downloadStyledExcel } from "@/lib/exportExcel";
import UploadPage from "@/components/UploadPage";
import { useTheme } from "@/lib/theme";

/* ------------------------------------------------------------------ */
/* Constants & helpers                                                 */
/* ------------------------------------------------------------------ */
type Tab = "dashboard" | "clients" | "bookings" | "calendar" | "upload" | "agents" | "team";
const TABS: Tab[] = ["dashboard", "clients", "bookings", "calendar", "upload", "agents", "team"];
const ADMIN_TABS: Tab[] = ["agents", "team"];
type NavState = { tab: Tab; idx: number };
const navState = (): NavState | null => { const st = window.history.state as Partial<NavState> | null; return st && st.tab && TABS.includes(st.tab) ? { tab: st.tab, idx: st.idx ?? 0 } : null; };
type Toast = { id: number; text: string; kind: "success" | "error" | "info" };
type Ops = ((b: ReturnType<typeof writeBatch>) => void)[];

const emptyFamily = { name: "", dob: "", mobile: "", email: "", relation: "" };
const emptyClient = { clientName: "", mobile: "", managerUid: "", managerName: "", agentId: "", agentName: "", package: "", nonServiceable: false, dob: "", email: "", pinCode: "", callStatus: "", feedback: "" };
const emptyAgent = { name: "", mobile: "", email: "", area: "", notes: "", active: true };
const TEST_TYPES: TestType[] = ["Blood Test", "Tele GP"];
const STATUSES: BookingStatus[] = ["Pending", "Scheduled", "Completed", "Cancelled", "Rescheduled"];
const csClass = (v?: string) => "cs-" + normalizeCallStatus(v).replace(/[^a-z]/gi, "").toLowerCase();
// Chart palettes — validated (dataviz validate_palette.js) for light (#fff) and dark (#131c2e) surfaces
const CHARTS = {
  light: { blood: "#e32829", gp: "#1a88d8", single: "#0a4a99", grid: "#e8edf4", axis: "#7c8aa0", label: "#41526b", surface: "#ffffff", cursor: "rgba(10,74,153,.06)" },
  dark: { blood: "#f0524f", gp: "#3ba1ec", single: "#3ba1ec", grid: "#24314a", axis: "#8c9ab3", label: "#c3cde0", surface: "#131c2e", cursor: "rgba(255,255,255,.05)" },
};
const PAGE_SIZE = 25;

type BookingItem = { key: number; testType: TestType; testName: string; bookingDate: string; bookingTime: string; testDate: string; testTime: string; completionDate: string; completionTime: string; status: BookingStatus; testDone: boolean; platform: string; feedback: string };
let itemKey = 0;
const newItem = (prev?: Partial<BookingItem>): BookingItem => ({ key: ++itemKey, testType: "Blood Test", testName: "", bookingDate: todayISO(), bookingTime: "", testDate: todayISO(), testTime: "", completionDate: "", completionTime: "", status: "Pending", testDone: false, platform: "HealthAssure", feedback: "", ...prev });

const typeOf = (b: TestBooking): TestType => b.testType || "Blood Test";
const isOpen = (b: TestBooking) => b.status === "Pending" || b.status === "Scheduled" || b.status === "Rescheduled";
const isOverdue = (b: TestBooking, today = todayISO()) => isOpen(b) && !!b.testDate && b.testDate < today;
const addDays = (iso: string, n: number) => { const d = new Date(iso + "T00:00:00"); d.setDate(d.getDate() + n); const p = (x: number) => String(x).padStart(2, "0"); return `${d.getFullYear()}-${p(d.getMonth() + 1)}-${p(d.getDate())}`; };
const fmtTime = (t?: string) => { if (!t) return ""; const [h, m] = t.split(":").map(Number); if (Number.isNaN(h)) return t; return `${h % 12 || 12}:${String(m || 0).padStart(2, "0")} ${h < 12 ? "AM" : "PM"}`; };
const digits = (m: string) => (m || "").replace(/\D/g, "");
/** Keep only the 10-digit Indian mobile (drops +91 / leading 0). */
const mobile10 = (m: string) => { let d = digits(m); if (d.length > 10 && d.startsWith("91")) d = d.slice(2); if (d.length > 10 && d.startsWith("0")) d = d.slice(1); return d.slice(0, 10); };
const initials = (n?: string) => (n || "?").trim().split(/\s+/).slice(0, 2).map(w => w[0]).join("").toUpperCase();
const dayLabel = (iso: string, today = todayISO()) => {
  if (iso === today) return "Today";
  if (iso === addDays(today, 1)) return "Tomorrow";
  if (iso === addDays(today, -1)) return "Yesterday";
  return new Date(iso + "T00:00:00").toLocaleDateString("en-IN", { weekday: "long" });
};
const greeting = () => { const h = new Date().getHours(); return h < 12 ? "Good morning" : h < 17 ? "Good afternoon" : "Good evening"; };
function authMessage(code: string) {
  if (["auth/invalid-credential", "auth/wrong-password", "auth/user-not-found", "auth/invalid-email"].includes(code)) return "Incorrect email or password. Please try again.";
  if (code === "auth/too-many-requests") return "Too many attempts. Please wait a few minutes and try again.";
  if (code === "auth/user-disabled") return "This account has been disabled. Contact your administrator.";
  if (code === "auth/network-request-failed") return "Network error. Check your internet connection.";
  return "Sign in failed. Please try again.";
}

/* ------------------------------------------------------------------ */
/* Main app                                                            */
/* ------------------------------------------------------------------ */
export default function CRMApp() {
  const [user, setUser] = useState<User | null>(null);
  const [profile, setProfile] = useState<CRMUser | null>(null);
  const [authLoading, setAuthLoading] = useState(true);
  const [profileError, setProfileError] = useState(false);
  const [tab, setTab] = useState<Tab>("dashboard");
  const [navOpen, setNavOpen] = useState(false);
  const [clients, setClients] = useState<Client[]>([]);
  const [bookings, setBookings] = useState<TestBooking[]>([]);
  const [team, setTeam] = useState<CRMUser[]>([]);
  const [agents, setAgents] = useState<Agent[]>([]);
  const [loading, setLoading] = useState(true);
  const [toasts, setToasts] = useState<Toast[]>([]);
  const [saving, setSaving] = useState(false);
  const [askSignOut, setAskSignOut] = useState(false);
  const [selectedIds, setSelectedIds] = useState<Set<string>>(new Set());
  const [bulkDelete, setBulkDelete] = useState<Client[] | null>(null);
  const [bulkConfirm, setBulkConfirm] = useState("");
  const [bulkProgress, setBulkProgress] = useState<number | null>(null);
  const { theme, toggle: toggleTheme } = useTheme();
  const CHART = CHARTS[theme];

  // filters
  const [search, setSearch] = useState("");
  const [statusFilter, setStatusFilter] = useState("All");
  const [typeFilter, setTypeFilter] = useState("All");
  const [dateFilter, setDateFilter] = useState("All");
  const [agentFilter, setAgentFilter] = useState("All");
  const [packageFilter, setPackageFilter] = useState("All");
  const [callFilter, setCallFilter] = useState("All");
  const [testFilter, setTestFilter] = useState("All");
  const [page, setPage] = useState(1);
  const [schedulePast, setSchedulePast] = useState(false);

  // modals
  const [showClient, setShowClient] = useState(false);
  const [editingClient, setEditingClient] = useState<Client | null>(null);
  const [clientForm, setClientForm] = useState(emptyClient);
  const [showBooking, setShowBooking] = useState(false);
  const [editingBooking, setEditingBooking] = useState<TestBooking | null>(null);
  const [selectedClient, setSelectedClient] = useState<Client | null>(null);
  const [bookingItems, setBookingItems] = useState<BookingItem[]>([newItem()]);
  const [profileClient, setProfileClient] = useState<Client | null>(null);
  const [showAgent, setShowAgent] = useState(false);
  const [familyFor, setFamilyFor] = useState<Client | null>(null);
  const [familyForm, setFamilyForm] = useState(emptyFamily);
  const [editingAgent, setEditingAgent] = useState<Agent | null>(null);
  const [agentForm, setAgentForm] = useState(emptyAgent);

  const notify = (text: string, kind: Toast["kind"] = "success") => {
    const id = Date.now() + Math.random();
    setToasts(t => [...t, { id, text, kind }]);
    setTimeout(() => setToasts(t => t.filter(x => x.id !== id)), 4500);
  };
  const fail = (prefix: string, e: unknown) => notify(`${prefix}: ${(e as Error).message}`, "error");

  /* ---------- auth & data ---------- */
  /** Load Admins/{uid}. Retries a few times: right after sign-in the first read can fail while the auth token propagates. */
  async function loadProfile(u: User) {
    setAuthLoading(true); setProfileError(false);
    for (let attempt = 0; attempt < 4; attempt++) {
      try {
        const snap = await getDoc(doc(db, "Admins", u.uid));
        setProfile(snap.exists() ? ({ uid: u.uid, ...snap.data() } as CRMUser) : null);
        setUser(u); setAuthLoading(false);
        return;
      } catch {
        await new Promise(r => setTimeout(r, 600 * (attempt + 1)));
      }
    }
    setProfile(null); setProfileError(true); setUser(u); setAuthLoading(false);
  }
  useEffect(() => onAuthStateChanged(auth, (u) => {
    if (u) { loadProfile(u); return; }
    setUser(null); setProfile(null); setProfileError(false); setAuthLoading(false);
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }), []);

  useEffect(() => {
    if (!user || !profile || profile.active === false) return;
    setLoading(true);
    const admin = profile.role === "admin";
    const cQuery = admin ? query(collection(db, "clients"), orderBy("createdAt", "desc")) : query(collection(db, "clients"), where("managerUid", "==", user.uid));
    const bQuery = admin ? query(collection(db, "testBookings"), orderBy("testDate", "asc")) : query(collection(db, "testBookings"), where("createdBy", "==", user.uid));
    const unsubC = onSnapshot(cQuery, s => setClients(s.docs.map(d => ({ id: d.id, ...d.data() } as Client))), e => notify(e.message, "error"));
    const unsubB = onSnapshot(bQuery, s => { setBookings(s.docs.map(d => ({ id: d.id, ...d.data() } as TestBooking))); setLoading(false); }, e => { notify(e.message, "error"); setLoading(false); });
    const unsubT = admin ? onSnapshot(collection(db, "Admins"), s => setTeam(s.docs.map(d => ({ uid: d.id, ...d.data() } as CRMUser)))) : () => {};
    const unsubA = onSnapshot(collection(db, "agents"), s => setAgents(s.docs.map(d => ({ id: d.id, ...d.data() } as Agent)).sort((a, b) => a.name.localeCompare(b.name))), () => setAgents([]));
    return () => { unsubC(); unsubB(); unsubT(); unsubA(); };
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [user, profile]);

  useEffect(() => { setPage(1); }, [tab, search, statusFilter, typeFilter, dateFilter, agentFilter, packageFilter, callFilter, testFilter]);
  useEffect(() => { setSelectedIds(new Set()); }, [tab, search, agentFilter, packageFilter, callFilter, testFilter]);
  useEffect(() => { setNavOpen(false); }, [tab]);

  const isAdmin = profile?.role === "admin";
  const today = todayISO();

  /* ---------- browser history: each section is its own history entry, so Back goes one section back ---------- */
  // "init" until the init effect has run; then the tab we are still switching to on load (no push for it), or null.
  const syncTo = useRef<Tab | "init" | null>("init");
  useEffect(() => {
    if (syncTo.current === "init") return;
    if (syncTo.current) { if (tab !== syncTo.current) return; syncTo.current = null; }
    if (navState()?.tab === tab) return;
    window.history.pushState({ tab, idx: (navState()?.idx ?? 0) + 1 } satisfies NavState, "", `#${tab}`);
  }, [tab]);
  useEffect(() => {
    const hash = window.location.hash.slice(1) as Tab;
    const start = navState()?.tab ?? (TABS.includes(hash) ? hash : "dashboard");
    window.history.replaceState({ tab: start, idx: navState()?.idx ?? 0 } satisfies NavState, "", `#${start}`);
    syncTo.current = start === tab ? null : start; // `tab` here is the first-render value
    setTab(start);
    const onPop = () => { setTab(navState()?.tab ?? "dashboard"); setNavOpen(false); };
    window.addEventListener("popstate", onPop);
    return () => window.removeEventListener("popstate", onPop);
  }, []);
  // Managers cannot open admin-only sections (e.g. from an old #agents link).
  useEffect(() => { if (profile && !isAdmin && ADMIN_TABS.includes(tab)) setTab("dashboard"); }, [profile, isAdmin, tab]);
  /** In-page Back: one step back in this app's history, or to the dashboard when there is nothing to go back to. */
  function goBack() {
    if ((navState()?.idx ?? 0) > 0) window.history.back();
    else setTab("dashboard");
  }

  /* ---------- derived data ---------- */
  const bookingsByClient = useMemo(() => {
    const m = new Map<string, TestBooking[]>();
    bookings.forEach(b => { const l = m.get(b.clientId) || []; l.push(b); m.set(b.clientId, l); });
    return m;
  }, [bookings]);

  /** Family members = members added on a client's profile, plus clients sharing one mobile number
   *  (same mobile, different name; see the Excel upload guide). A family = one such client or one shared mobile. */
  function familyStats(list: Client[]) {
    const byMobile = new Map<string, number>();
    list.forEach(c => { const m = mobile10(c.mobile || ""); if (m) byMobile.set(m, (byMobile.get(m) || 0) + 1); });
    const sizes = [...byMobile.values()].filter(n => n > 1);
    const withAdded = list.filter(c => c.familyMembers?.length);
    return {
      nonServiceable: list.filter(c => c.nonServiceable).length,
      familyMembers: sizes.reduce((a, n) => a + n, 0) + withAdded.reduce((a, c) => a + (c.familyMembers?.length || 0), 0),
      families: sizes.length + withAdded.length,
    };
  }

  const stats = useMemo(() => {
    const week = addDays(today, 7);
    const weekAgo = addDays(today, -7);
    const todays = bookings.filter(b => b.testDate === today && b.status !== "Cancelled");
    const completed = bookings.filter(b => b.status === "Completed").length;
    const closed = bookings.filter(b => !isOpen(b)).length;
    return {
      todays,
      todayBlood: todays.filter(b => typeOf(b) === "Blood Test").length,
      upcoming: bookings.filter(b => isOpen(b) && b.testDate > today && b.testDate <= week).length,
      pending: bookings.filter(isOpen).length,
      overdue: bookings.filter(b => isOverdue(b, today)),
      completed,
      completionRate: closed ? Math.round((completed / closed) * 100) : 0,
      newClients: clients.filter(c => (c.createdAt || "").slice(0, 10) >= weekAgo).length,
      teleGp: bookings.filter(b => typeOf(b) === "Tele GP").length,
      ...familyStats(clients),
    };
  }, [bookings, clients, today]);

  const weekChart = useMemo(() => Array.from({ length: 7 }, (_, i) => {
    const d = addDays(today, i);
    const list = bookings.filter(b => b.testDate === d && b.status !== "Cancelled");
    const blood = list.filter(b => typeOf(b) === "Blood Test").length;
    return { day: i === 0 ? "Today" : new Date(d + "T00:00:00").toLocaleDateString("en-IN", { weekday: "short", day: "numeric" }), "Blood Test": blood, "Tele GP": list.length - blood };
  }), [bookings, today]);

  const packageChart = useMemo(() => {
    const rows = PACKAGES.map(p => ({ name: p, clients: clients.filter(c => c.package === p).length }));
    const none = clients.filter(c => !c.package).length;
    return none ? [...rows, { name: "Not set", clients: none }] : rows;
  }, [clients]);

  const agentPerf = useMemo(() => agents.map(a => {
    const ids = new Set(clients.filter(c => c.agentId === a.id).map(c => c.id));
    const tests = bookings.filter(b => ids.has(b.clientId));
    const done = tests.filter(b => b.status === "Completed").length;
    const pending = new Set(tests.filter(isOpen).map(b => b.clientId)).size; // clients with an open (pending/scheduled/rescheduled) test
    return { agent: a, clients: ids.size, tests: tests.length, done, pending, rate: tests.length ? Math.round(done / tests.length * 100) : 0 };
  }).sort((x, y) => y.tests - x.tests || y.clients - x.clients), [agents, clients, bookings]);

  const filteredClients = useMemo(() => {
    const q = search.toLowerCase();
    return clients.filter(c =>
      `${c.clientName} ${c.mobile} ${c.pinCode} ${c.agentName || ""} ${c.package || ""}`.toLowerCase().includes(q) &&
      (agentFilter === "All" || (agentFilter === "none" ? !c.agentId : c.agentId === agentFilter)) &&
      (packageFilter === "All" || (packageFilter === "none" ? !c.package : c.package === packageFilter)) &&
      (callFilter === "All" || normalizeCallStatus(c.callStatus) === callFilter) &&
      (testFilter === "All" || (bookingsByClient.get(c.id) || []).some(isOpen)));
  }, [clients, search, agentFilter, packageFilter, callFilter, testFilter, bookingsByClient]);

  const filteredBookings = useMemo(() => {
    const q = search.toLowerCase();
    const tomorrow = addDays(today, 1), week = addDays(today, 7);
    return bookings.filter(b => {
      if (selectedClient && b.clientId !== selectedClient.id) return false;
      if (!`${b.clientName} ${b.testName} ${b.platform} ${typeOf(b)}`.toLowerCase().includes(q)) return false;
      if (statusFilter !== "All" && b.status !== statusFilter) return false;
      if (typeFilter !== "All" && typeOf(b) !== typeFilter) return false;
      switch (dateFilter) {
        case "Today": return b.testDate === today;
        case "Tomorrow": return b.testDate === tomorrow;
        case "Next 7 days": return b.testDate >= today && b.testDate <= week;
        case "Overdue": return isOverdue(b, today);
        case "Past": return b.testDate < today;
        default: return true;
      }
    }).sort((a, b) => dateFilter === "Past" ? (b.testDate + b.testTime).localeCompare(a.testDate + a.testTime) : (a.testDate + a.testTime).localeCompare(b.testDate + b.testTime));
  }, [bookings, search, statusFilter, typeFilter, dateFilter, selectedClient, today]);

  /* ---------- actions ---------- */
  async function commitOps(ops: Ops) {
    for (let i = 0; i < ops.length; i += 400) { const b = writeBatch(db); ops.slice(i, i + 400).forEach(op => op(b)); await b.commit(); }
  }
  function openNewClient() {
    setEditingClient(null); setClientForm({ ...emptyClient, managerUid: isAdmin ? "" : user!.uid }); setShowClient(true);
  }
  function openEdit(c: Client) {
    setEditingClient(c);
    setClientForm({ clientName: c.clientName, mobile: mobile10(c.mobile), managerUid: c.managerUid || "", managerName: c.managerName || "", agentId: c.agentId || "", agentName: c.agentName || "", package: c.package || "", nonServiceable: c.nonServiceable || false, dob: c.dob || "", email: c.email || "", pinCode: c.pinCode || "", callStatus: normalizeCallStatus(c.callStatus), feedback: c.feedback || "" });
    setShowClient(true);
  }
  const duplicateClient = useMemo(() => {
    const m = digits(clientForm.mobile).slice(-10);
    if (m.length < 10) return null;
    return clients.find(c => c.id !== editingClient?.id && digits(c.mobile).slice(-10) === m) || null;
  }, [clientForm.mobile, clients, editingClient]);

  /* ---------- family members (stored on the client document) ---------- */
  function openFamily(c: Client) { setFamilyFor(c); setFamilyForm(emptyFamily); }
  async function saveFamily(e: React.FormEvent) {
    e.preventDefault(); if (!familyFor) return;
    setSaving(true);
    try {
      const m: FamilyMember = { id: crypto.randomUUID(), name: familyForm.name.trim(), dob: familyForm.dob, mobile: mobile10(familyForm.mobile), email: familyForm.email.trim(), relation: familyForm.relation, createdAt: new Date().toISOString() };
      await updateDoc(doc(db, "clients", familyFor.id), { familyMembers: arrayUnion(m), updatedAt: new Date().toISOString() });
      notify(`${m.name} added to ${familyFor.clientName}'s family.`);
      setFamilyFor(null); setFamilyForm(emptyFamily);
    } catch (e) { fail("Could not add family member", e); }
    setSaving(false);
  }
  async function removeFamily(c: Client, m: FamilyMember) {
    if (!confirm(`Remove ${m.name} (${m.relation}) from ${c.clientName}'s family?`)) return;
    try { await updateDoc(doc(db, "clients", c.id), { familyMembers: arrayRemove(m), updatedAt: new Date().toISOString() }); notify("Family member removed.", "info"); }
    catch (e) { fail("Could not remove family member", e); }
  }

  async function saveClient(e: React.FormEvent) {
    e.preventDefault(); if (!user || !profile) return;
    if (duplicateClient && !confirm(`A client with this mobile already exists (${duplicateClient.clientName}). Save anyway?`)) return;
    setSaving(true);
    try {
      const manager = team.find(t => t.uid === clientForm.managerUid);
      const agent = agents.find(a => a.id === clientForm.agentId);
      const payload = { ...clientForm, clientName: clientForm.clientName.trim(), mobile: mobile10(clientForm.mobile), agentId: agent?.id || "", agentName: agent?.name || "", managerName: manager?.name || (isAdmin ? (clientForm.managerName || "Unassigned") : profile.name), managerUid: isAdmin ? (clientForm.managerUid || "") : user.uid, updatedAt: new Date().toISOString() };
      if (editingClient) await updateDoc(doc(db, "clients", editingClient.id), payload);
      else await addDoc(collection(db, "clients"), { ...payload, createdAt: new Date().toISOString() });
      setShowClient(false); setEditingClient(null); setClientForm(emptyClient);
      notify(editingClient ? "Client updated." : `Client "${payload.clientName}" added.`);
    } catch (e) { fail("Could not save client", e); }
    setSaving(false);
  }
  async function removeClient(c: Client) {
    const cb = bookingsByClient.get(c.id) || [];
    if (!confirm(`Delete client "${c.clientName}"${cb.length ? ` and all ${cb.length} test booking${cb.length > 1 ? "s" : ""}` : ""}? This cannot be undone.`)) return;
    try {
      await commitOps([...cb.map(b => (x: ReturnType<typeof writeBatch>) => x.delete(doc(db, "testBookings", b.id))), x => x.delete(doc(db, "clients", c.id))]);
      if (profileClient?.id === c.id) setProfileClient(null);
      if (selectedClient?.id === c.id) setSelectedClient(null);
      notify(`Client "${c.clientName}" deleted.`);
    } catch (e) { fail("Could not delete client", e); }
  }
  function toggleSelect(id: string) {
    setSelectedIds(s => { const n = new Set(s); if (n.has(id)) n.delete(id); else n.add(id); return n; });
  }
  function askDelete(list: Client[]) {
    if (!list.length) return;
    setBulkConfirm(""); setBulkDelete(list);
  }
  async function runBulkDelete() {
    if (!bulkDelete || bulkConfirm.trim().toUpperCase() !== "DELETE") return;
    const list = bulkDelete;
    const ops: Ops = [];
    list.forEach(c => {
      (bookingsByClient.get(c.id) || []).forEach(b => ops.push(x => x.delete(doc(db, "testBookings", b.id))));
      ops.push(x => x.delete(doc(db, "clients", c.id)));
    });
    setBulkProgress(0);
    try {
      for (let i = 0; i < ops.length; i += 400) {
        const b = writeBatch(db); ops.slice(i, i + 400).forEach(op => op(b)); await b.commit();
        setBulkProgress(Math.round(Math.min(i + 400, ops.length) / ops.length * 100));
      }
      const gone = new Set(list.map(c => c.id));
      if (profileClient && gone.has(profileClient.id)) setProfileClient(null);
      if (selectedClient && gone.has(selectedClient.id)) setSelectedClient(null);
      setSelectedIds(new Set()); setBulkDelete(null);
      notify(`${list.length} client${list.length > 1 ? "s" : ""} deleted.`);
    } catch (e) { fail("Bulk delete stopped midway — some clients may remain", e); }
    setBulkProgress(null);
  }
  async function quickCallStatus(c: Client, callStatus: string) {
    try { await updateDoc(doc(db, "clients", c.id), { callStatus, updatedAt: new Date().toISOString() }); }
    catch (e) { fail("Update failed", e); }
  }

  function openBooking(c: Client | null, preset?: Partial<BookingItem>) {
    setEditingBooking(null); setSelectedClient(c); setBookingItems([newItem(preset)]); setShowBooking(true);
  }
  function openEditBooking(b: TestBooking) {
    setEditingBooking(b);
    setSelectedClient(clients.find(c => c.id === b.clientId) || null);
    setBookingItems([newItem({ testType: typeOf(b), testName: b.testName, bookingDate: b.bookingDate || "", bookingTime: b.bookingTime || "", testDate: b.testDate || "", testTime: b.testTime || "", completionDate: b.completionDate || "", completionTime: b.completionTime || "", status: b.status, testDone: b.testDone, platform: b.platform || "", feedback: b.feedback || "" })]);
    setShowBooking(true);
  }
  const updateItem = (key: number, patch: Partial<BookingItem>) => setBookingItems(items => items.map(i => i.key === key ? { ...i, ...patch } : i));
  const addMoreItem = () => setBookingItems(items => { const last = items[items.length - 1]; return [...items, newItem({ platform: last?.platform, bookingDate: last?.bookingDate, bookingTime: last?.bookingTime })]; });

  async function saveBooking(e: React.FormEvent) {
    e.preventDefault(); if (!user || !selectedClient) return;
    setSaving(true);
    try {
      const now = new Date().toISOString();
      const nowDate = todayISO(), nowTime = new Date().toTimeString().slice(0, 5); // booking date/time = when it was booked
      if (editingBooking) {
        const { key, ...item } = bookingItems[0];
        await updateDoc(doc(db, "testBookings", editingBooking.id), { ...item, clientId: selectedClient.id, clientName: selectedClient.clientName, updatedAt: now });
        notify("Test booking updated.");
      } else {
        await commitOps(bookingItems.map(({ key, ...item }) => (b: ReturnType<typeof writeBatch>) => b.set(doc(collection(db, "testBookings")), { ...item, bookingDate: nowDate, bookingTime: nowTime, clientId: selectedClient.id, clientName: selectedClient.clientName, createdBy: user.uid, createdAt: now, updatedAt: now })));
        notify(`${bookingItems.length} test${bookingItems.length > 1 ? "s" : ""} booked for ${selectedClient.clientName}.`);
      }
      setShowBooking(false); setEditingBooking(null); setBookingItems([newItem()]);
    } catch (e) { fail("Could not save booking", e); }
    setSaving(false);
  }
  async function changeBooking(b: TestBooking, patch: Partial<TestBooking>) {
    const extra: Partial<TestBooking> = {};
    if (patch.status === "Completed" && !b.completionDate) {
      const d = new Date();
      extra.completionDate = today; extra.completionTime = `${String(d.getHours()).padStart(2, "0")}:${String(d.getMinutes()).padStart(2, "0")}`;
    }
    try {
      await updateDoc(doc(db, "testBookings", b.id), { ...patch, ...extra, updatedAt: new Date().toISOString() });
      if (patch.status) notify(`${b.testName} marked ${patch.status}.`, "info");
    } catch (e) { fail("Update failed", e); }
  }
  async function removeBooking(b: TestBooking) {
    if (!confirm(`Delete ${typeOf(b)} "${b.testName}" for ${b.clientName} on ${formatDate(b.testDate)}? This cannot be undone.`)) return;
    try { await deleteDoc(doc(db, "testBookings", b.id)); notify("Test booking deleted."); }
    catch (e) { fail("Could not delete test", e); }
  }

  function openAgent(a: Agent | null) {
    setEditingAgent(a);
    setAgentForm(a ? { name: a.name, mobile: mobile10(a.mobile), email: a.email || "", area: a.area || "", notes: a.notes || "", active: a.active !== false } : emptyAgent);
    setShowAgent(true);
  }
  async function saveAgent(e: React.FormEvent) {
    e.preventDefault(); setSaving(true);
    try {
      const now = new Date().toISOString();
      const data = { ...agentForm, name: agentForm.name.trim(), mobile: mobile10(agentForm.mobile), updatedAt: now };
      if (editingAgent) {
        const ops: Ops = [b => b.update(doc(db, "agents", editingAgent.id), data)];
        if (data.name !== editingAgent.name) clients.filter(c => c.agentId === editingAgent.id).forEach(c => ops.push(b => b.update(doc(db, "clients", c.id), { agentName: data.name, updatedAt: now })));
        await commitOps(ops);
      } else await addDoc(collection(db, "agents"), { ...data, createdAt: now });
      setShowAgent(false); setEditingAgent(null); notify(`Agent "${data.name}" saved.`);
    } catch (e) { fail("Could not save agent", e); }
    setSaving(false);
  }
  async function toggleAgent(a: Agent) {
    try { await updateDoc(doc(db, "agents", a.id), { active: a.active === false, updatedAt: new Date().toISOString() }); notify(`${a.name} ${a.active === false ? "activated" : "deactivated"}.`, "info"); }
    catch (e) { fail("Update failed", e); }
  }
  async function removeAgent(a: Agent) {
    const linked = clients.filter(c => c.agentId === a.id);
    if (!confirm(`Delete agent "${a.name}"?${linked.length ? ` ${linked.length} client${linked.length > 1 ? "s" : ""} will become unassigned.` : ""}`)) return;
    try {
      const now = new Date().toISOString();
      await commitOps([...linked.map(c => (b: ReturnType<typeof writeBatch>) => b.update(doc(db, "clients", c.id), { agentId: "", agentName: "", updatedAt: now })), b => b.delete(doc(db, "agents", a.id))]);
      notify(`Agent "${a.name}" deleted.`);
    } catch (e) { fail("Could not delete agent", e); }
  }

  /* ---------- client Excel export: readable columns, no internal IDs, green header ---------- */
  /** "2026-12-08" (or an ISO timestamp) -> "08/12/2026" */
  const dmy = (iso: string) => { const [y, m, d] = iso.slice(0, 10).split("-"); return y && m && d ? `${d}/${m}/${y}` : iso; };
  const CLIENT_COLS = ["Client name", "Mobile", "Email", "Date of birth", "Agent", "Manager", "PIN code", "Serviceable", "Package", "Call status", "Total tests", "Completed", "Open tests", "Family members", "Created date", "Feedback"];
  const FAMILY_COLS = ["Client name", "Client mobile", "Member name", "Relation", "Date of birth", "Mobile", "Email"];
  async function exportClients(list: Client[]) {
    try {
      const rows = list.map(c => {
        const cb = bookingsByClient.get(c.id) || [];
        return {
          "Client name": c.clientName, Mobile: c.mobile, Email: c.email || "", "Date of birth": c.dob ? dmy(c.dob) : "",
          Agent: c.agentName || "", Manager: c.managerName || "", "PIN code": c.pinCode || "", Serviceable: c.nonServiceable ? "No" : "Yes",
          Package: c.package || "", "Call status": normalizeCallStatus(c.callStatus), "Total tests": cb.length,
          Completed: cb.filter(b => b.status === "Completed").length, "Open tests": cb.filter(isOpen).length,
          "Family members": c.familyMembers?.length || 0, "Created date": c.createdAt ? dmy(c.createdAt.slice(0, 10)) : "",
          Feedback: c.feedback || "",
        } as Record<string, string | number>;
      });
      const family = list.flatMap(c => (c.familyMembers || []).map(m => ({ "Client name": c.clientName, "Client mobile": c.mobile, "Member name": m.name, Relation: m.relation, "Date of birth": m.dob ? dmy(m.dob) : "", Mobile: m.mobile, Email: m.email } as Record<string, string | number>)));
      const sheets = [{ name: "Clients", rows, columns: CLIENT_COLS, wrap: ["Feedback"] }];
      if (family.length) sheets.push({ name: "Family members", rows: family, columns: FAMILY_COLS, wrap: [] });
      const filename = `allclients_data_${dmy(today).replace(/\//g, "-")}.xlsx`; // "/" is not allowed in file names
      await downloadStyledExcel(sheets, filename);
      notify(`Exported ${list.length} clients to ${filename}.`, "info");
    } catch (e) { fail("Could not export clients", e); }
  }

  function exportRows(rows: object[], filename: string) {
    const ws = XLSX.utils.json_to_sheet(rows);
    const wb = XLSX.utils.book_new(); XLSX.utils.book_append_sheet(wb, ws, "Data"); XLSX.writeFile(wb, filename);
    notify(`Exported ${rows.length} rows to ${filename}.`, "info");
  }
  function goTests(filter: string) { setSelectedClient(null); setSearch(""); setStatusFilter("All"); setTypeFilter("All"); setDateFilter(filter); setTab("bookings"); }

  /* ---------- gate screens ---------- */
  if (authLoading) return <div className="center-screen"><div className="loader"><img src="/logo-mark.png" alt="" /><div className="spinner" /><span>Loading CareTrack…</span></div></div>;
  if (!firebaseConfigured) return <SetupScreen />;
  if (!user) return <LoginScreen />;
  if (profileError) return <div className="center-screen"><div className="gate-card"><span className="logo-plate"><img src="/logo.png" alt="CareTrack" className="gate-logo" /></span><div className="gate-icon"><Icon name="wifi_off" size={22} /></div><h2>Could not load your profile</h2><p className="muted">Please check your internet connection and try again.</p><button className="primary full" onClick={() => loadProfile(user)}><Icon name="refresh" size={17} /> Try again</button><button className="secondary full" onClick={() => signOut(auth)}><Icon name="logout" size={16} /> Sign out</button></div></div>;
  if (!profile || profile.active === false) return <div className="center-screen"><div className="gate-card"><img src="/logo.png" alt="CareTrack" className="gate-logo" /><div className="gate-icon"><Icon name="warning" size={22} /></div><h2>{profile ? "Account deactivated" : "Profile not configured"}</h2><p className="muted">{profile ? "Your CareTrack account has been deactivated. Please contact your administrator." : <>You are signed in as <b>{user.email}</b>, but no matching profile was found in <code>Admins/{user.uid}</code>. Ask your administrator to create your profile with role admin or manager.</>}</p><button className="secondary full" onClick={() => signOut(auth)}><Icon name="logout" size={16} /> Sign out</button></div></div>;

  /* ---------- layout ---------- */
  const nav: { group: string; items: { id: Tab; label: string; icon: string; badge?: number; tone?: string }[] }[] = [
    { group: "Overview", items: [
      { id: "dashboard", label: "Dashboard", icon: "dashboard" },
      { id: "calendar", label: "Schedule", icon: "calendar_month", badge: stats.todays.length || undefined },
    ] },
    { group: "Manage", items: [
      { id: "clients", label: "Clients", icon: "group" },
      { id: "bookings", label: "Tests", icon: "science", badge: stats.overdue.length || undefined, tone: "alert" },
      { id: "upload", label: "Upload", icon: "upload" },
    ] },
    ...(isAdmin ? [{ group: "Admin", items: [
      { id: "agents" as Tab, label: "Agents", icon: "how_to_reg" },
      { id: "team" as Tab, label: "Team", icon: "verified_user" },
    ] }] : []),
  ];
  const titles: Record<Tab, [string, string]> = {
    dashboard: ["Dashboard", "Overview of clients, tests and follow-ups"],
    clients: ["Clients", `${clients.length} clients in your workspace`],
    bookings: ["Tests", "Blood tests and Tele GP consultations"],
    calendar: ["Schedule", "Day-wise test and consultation plan"],
    upload: ["Upload from Excel", "Bulk import clients and tests"],
    agents: ["Agents", "Field agents and their performance"],
    team: ["Team", "CRM user accounts and roles"],
  };
  const todayLong = new Date().toLocaleDateString("en-IN", { weekday: "long", day: "numeric", month: "long", year: "numeric" });

  return <div className={`app-shell ${navOpen ? "nav-open" : ""}`}>
    <aside className="sidebar">
      <div className="logo-row"><span className="logo-plate"><img src="/logo.png" alt="CareTrack – Blood Test | Tele GP Test" className="sidebar-logo" /></span><button className="icon-btn close-nav" onClick={() => setNavOpen(false)} aria-label="Close menu"><Icon name="close" size={18} /></button></div>
      <nav className="nav-scroll">
        {nav.map(g => <div key={g.group} className="nav-group"><div className="nav-label">{g.group}</div>
          {g.items.map(n => <button key={n.id} className={`nav-item ${tab === n.id ? "active" : ""}`} onClick={() => { if (n.id === "bookings") setDateFilter("All"); setTab(n.id); }}>
            <Icon name={n.icon} size={20} /><span>{n.label}</span>{n.badge ? <em className={`nav-badge ${n.tone || ""}`}>{n.badge}</em> : null}
          </button>)}
        </div>)}
      </nav>
      <div className="sidebar-bottom">
        <div className="profile-card"><div className="avatar">{initials(profile.name || profile.email)}</div><div className="grow"><b>{profile.name || profile.email}</b><small>{profile.email}</small></div></div>
        <button className="nav-item signout" onClick={() => setAskSignOut(true)}><Icon name="logout" size={18} /><span>Sign out</span></button>
      </div>
    </aside>
    <div className="nav-overlay" onClick={() => setNavOpen(false)} />

    <main className="main-area">
      <header className="topbar">
        <button className="icon-btn menu-btn" onClick={() => setNavOpen(true)} aria-label="Open menu"><Icon name="menu" size={20} /></button>
        {tab !== "dashboard" && <button className="icon-btn back-btn" onClick={goBack} aria-label="Go back" title="Back"><Icon name="arrow_back" size={20} /></button>}
        <div className="grow"><h1>{titles[tab][0]}</h1><p className="muted">{titles[tab][1]}</p></div>
        <div className="top-actions">
          <span className="date-pill"><Icon name="calendar_month" size={14} />{new Date().toLocaleDateString("en-IN", { weekday: "short", day: "numeric", month: "short" })}</span>
          <button className="secondary hide-sm" onClick={openNewClient}><Icon name="add" size={16} /> Client</button>
          <button className="primary" onClick={() => openBooking(null)}><Icon name="add" size={16} /> <span className="hide-sm">Book </span>Test</button>
          <ThemeToggle theme={theme} onToggle={toggleTheme} />
          <button className="user-chip" onClick={() => setAskSignOut(true)} title="Account"><div className="avatar">{initials(profile.name || "U")}</div><div className="hide-md"><b>{profile.name?.split(" ")[0] || "User"}</b><small>{isAdmin ? "Administrator" : "Manager"}</small></div></button>
        </div>
      </header>

      {loading && tab !== "upload" ? <div className="page-content"><div className="skeleton-grid">{Array.from({ length: 6 }).map((_, i) => <div key={i} className="skeleton" />)}</div></div> : <>

      {/* ============ DASHBOARD ============ */}
      {tab === "dashboard" && <section className="page-content">
        <div className="hero">
          <div><p className="hero-date">{todayLong}</p><h2>{greeting()}, {profile.name?.split(" ")[0] || "there"} 👋</h2>
            <p>You have <b>{stats.todays.length}</b> test{stats.todays.length === 1 ? "" : "s"} scheduled today{stats.overdue.length ? <> and <b className="hero-alert">{stats.overdue.length} overdue</b> follow-up{stats.overdue.length === 1 ? "" : "s"}</> : ""}.</p></div>
          <div className="hero-actions"><button className="hero-btn" onClick={openNewClient}><Icon name="add" size={16} /> Add client</button><button className="hero-btn solid" onClick={() => openBooking(null)}><Icon name="water_drop" size={16} /> Book test</button></div>
        </div>

        <div className="kpi-grid">
          <Kpi icon="group" tone="blue" label="Total clients" value={clients.length} sub={`+${stats.newClients} this week`} onClick={() => setTab("clients")} />
          <Kpi icon="event_available" tone="sky" label="Today's tests" value={stats.todays.length} sub={`${stats.todayBlood} blood · ${stats.todays.length - stats.todayBlood} Tele GP`} onClick={() => goTests("Today")} />
          <Kpi icon="trending_up" tone="indigo" label="Next 7 days" value={stats.upcoming} sub="upcoming open tests" onClick={() => goTests("Next 7 days")} />
          <Kpi icon="schedule" tone="amber" label="Pending" value={stats.pending} sub="pending, scheduled, rescheduled" onClick={() => { goTests("All"); setStatusFilter("Pending"); }} />
          <Kpi icon="warning" tone="red" label="Overdue" value={stats.overdue.length} sub="past date, still open" onClick={() => goTests("Overdue")} />
          <Kpi icon="check_circle" tone="green" label="Completed" value={stats.completed} sub={`${stats.completionRate}% completion rate`} onClick={() => { goTests("All"); setStatusFilter("Completed"); }} />
          <Kpi icon="location_off" tone="red" label="Non-serviceable" value={stats.nonServiceable} sub={`${clients.length ? Math.round((stats.nonServiceable / clients.length) * 100) : 0}% of all clients`} />
          <Kpi icon="family_restroom" tone="indigo" label="Family members" value={stats.familyMembers} sub={`in ${stats.families} famil${stats.families === 1 ? "y" : "ies"}`} />
        </div>

        <div className="dash-grid">
          <div className="panel span-2">
            <div className="panel-head"><div><h3>Next 7 days workload</h3><p className="muted">Scheduled tests per day, by type</p></div><button className="text-btn" onClick={() => setTab("calendar")}>Open schedule <Icon name="arrow_forward" size={14} /></button></div>
            <div className="chart-box">
              <ResponsiveContainer width="100%" height={260}>
                <BarChart data={weekChart} margin={{ top: 16, right: 12, left: -18, bottom: 0 }} barCategoryGap="30%">
                  <CartesianGrid vertical={false} stroke={CHART.grid} />
                  <XAxis dataKey="day" tickLine={false} axisLine={{ stroke: CHART.grid }} tick={{ fill: CHART.axis, fontSize: 11 }} />
                  <YAxis allowDecimals={false} tickLine={false} axisLine={false} tick={{ fill: CHART.axis, fontSize: 11 }} />
                  <Tooltip cursor={{ fill: CHART.cursor }} content={<ChartTip />} />
                  <Legend iconType="circle" iconSize={9} wrapperStyle={{ fontSize: 12, paddingTop: 6 }} />
                  <Bar dataKey="Blood Test" stackId="a" fill={CHART.blood} maxBarSize={24} stroke={CHART.surface} strokeWidth={2} />
                  <Bar dataKey="Tele GP" stackId="a" fill={CHART.gp} maxBarSize={24} radius={[4, 4, 0, 0]} stroke={CHART.surface} strokeWidth={2} />
                </BarChart>
              </ResponsiveContainer>
            </div>
          </div>

          <div className="panel">
            <div className="panel-head"><div><h3>Today&apos;s tests</h3><p className="muted">{stats.todays.length} scheduled</p></div><button className="text-btn" onClick={() => goTests("Today")}>View all <Icon name="arrow_forward" size={14} /></button></div>
            <div className="list">
              {[...stats.todays].sort((a, b) => (a.testTime || "99").localeCompare(b.testTime || "99")).slice(0, 6).map(b => {
                const c = clients.find(x => x.id === b.clientId);
                return <div className="list-row" key={b.id}>
                  <div className={`time-chip ${typeOf(b) === "Tele GP" ? "gp" : "blood"}`}>{typeOf(b) === "Tele GP" ? <Icon name="stethoscope" size={15} /> : <Icon name="water_drop" size={15} />}<small>{fmtTime(b.testTime) || "—"}</small></div>
                  <div className="grow"><b>{b.clientName}</b><small>{b.testName} · {b.platform}</small></div>
                  
                  {b.status === "Completed" ? <Status status={b.status} /> : <button className="mini-btn" onClick={() => changeBooking(b, { status: "Completed", testDone: true })}><Icon name="check_circle" size={14} /> Done</button>}
                </div>;
              })}
              {!stats.todays.length && <Empty icon="event_available" text="No tests scheduled for today." />}
            </div>
          </div>

          <div className="panel">
            <div className="panel-head"><div><h3>Overdue follow-ups</h3><p className="muted">Open tests whose date has passed</p></div>{stats.overdue.length > 0 && <button className="text-btn" onClick={() => goTests("Overdue")}>View all <Icon name="arrow_forward" size={14} /></button>}</div>
            <div className="list">
              {[...stats.overdue].sort((a, b) => a.testDate.localeCompare(b.testDate)).slice(0, 5).map(b => <div className="list-row" key={b.id}>
                <div className="date-chip overdue"><b>{new Date(b.testDate + "T00:00:00").getDate()}</b><small>{new Date(b.testDate + "T00:00:00").toLocaleDateString("en-IN", { month: "short" })}</small></div>
                <div className="grow"><b>{b.clientName}</b><small>{b.testName} · <TypeBadge type={typeOf(b)} small /></small></div>
                <button className="mini-btn ghost" onClick={() => openEditBooking(b)} title="Reschedule"><Icon name="event_repeat" size={14} /></button>
                <button className="mini-btn" onClick={() => changeBooking(b, { status: "Completed", testDone: true })}><Icon name="check_circle" size={14} /> Done</button>
              </div>)}
              {!stats.overdue.length && <Empty icon="check_circle" text="All caught up — no overdue tests." />}
            </div>
          </div>

          <div className="panel">
            <div className="panel-head"><div><h3>Clients by package</h3><p className="muted">Number of clients per package</p></div></div>
            <div className="chart-box">
              <ResponsiveContainer width="100%" height={Math.max(180, packageChart.length * 34)}>
                <BarChart data={packageChart} layout="vertical" margin={{ top: 4, right: 36, left: 8, bottom: 4 }}>
                  <CartesianGrid horizontal={false} stroke={CHART.grid} />
                  <XAxis type="number" allowDecimals={false} hide />
                  <YAxis type="category" dataKey="name" width={78} tickLine={false} axisLine={false} tick={{ fill: CHART.label, fontSize: 12 }} />
                  <Tooltip cursor={{ fill: CHART.cursor }} content={<ChartTip />} />
                  <Bar dataKey="clients" name="Clients" fill={CHART.single} maxBarSize={18} radius={[0, 4, 4, 0]}>
                    <LabelList dataKey="clients" position="right" style={{ fill: CHART.label, fontSize: 11, fontWeight: 600 }} />
                  </Bar>
                </BarChart>
              </ResponsiveContainer>
            </div>
          </div>

          <div className="panel">
            <div className="panel-head"><div><h3>{isAdmin ? "Top agents" : "Recent bookings"}</h3><p className="muted">{isAdmin ? "By number of tests" : "Latest test activity"}</p></div>{isAdmin && <button className="text-btn" onClick={() => setTab("agents")}>All agents ({agents.length}) <Icon name="arrow_forward" size={14} /></button>}</div>
            <div className="list">
              {isAdmin ? <>
                {agentPerf.slice(0, 5).map((p, i) => <div className="list-row" key={p.agent.id}>
                  <span className="rank">{i + 1}</span><div className="avatar sm">{initials(p.agent.name)}</div>
                  <div className="grow"><b>{p.agent.name}</b><small>{p.clients} clients · {p.tests} tests</small><div className="progress"><span style={{ width: `${p.rate}%` }} /></div></div>
                  <span className="rate">{p.rate}%</span>
                </div>)}
                {!agents.length && <Empty icon="how_to_reg" text="No agents yet." action={<button className="text-btn" onClick={() => { setTab("agents"); openAgent(null); }}>Add agent</button>} />}
              </> : <>
                {[...bookings].sort((a, b) => (b.createdAt || "").localeCompare(a.createdAt || "")).slice(0, 5).map(b => <div className="list-row" key={b.id}>
                  <div className={`time-chip ${typeOf(b) === "Tele GP" ? "gp" : "blood"}`}>{typeOf(b) === "Tele GP" ? <Icon name="stethoscope" size={15} /> : <Icon name="water_drop" size={15} />}</div>
                  <div className="grow"><b>{b.clientName}</b><small>{b.testName} · {formatDate(b.testDate)}</small></div><Status status={b.status} />
                </div>)}
                {!bookings.length && <Empty icon="science" text="No bookings yet." />}
              </>}
            </div>
          </div>
        </div>
      </section>}

      {/* ============ CLIENTS ============ */}
      {tab === "clients" && <section className="page-content">
        <div className="toolbar">
          <div className="searchbox"><Icon name="search" size={17} /><input placeholder="Search name, mobile, PIN, agent or package…" value={search} onChange={e => setSearch(e.target.value)} />{search && <button className="clear" onClick={() => setSearch("")}><Icon name="close" size={14} /></button>}</div>
          <div className="toolbar-actions">
            <button className="secondary" onClick={() => setTab("upload")}><Icon name="upload" size={16} /> Import</button>
            <button className="secondary" onClick={() => exportClients(filteredClients)}><Icon name="download" size={16} /> Export</button>
            <button className="primary" onClick={openNewClient}><Icon name="add" size={17} /> Add client</button>
          </div>
        </div>
        <div className="filter-row">
          <FilterSelect label="Agent" value={agentFilter} onChange={setAgentFilter} options={[["All", "All agents"], ["none", "Unassigned"], ...agents.map(a => [a.id, a.name] as [string, string])]} />
          <FilterSelect label="Package" value={packageFilter} onChange={setPackageFilter} options={[["All", "All packages"], ["none", "Not set"], ...PACKAGES.map(p => [p, p] as [string, string])]} />
          <FilterSelect label="Call status" value={callFilter} onChange={setCallFilter} options={[["All", "Any"], ["", "Not set"], ...CALL_STATUSES.map(s => [s, s] as [string, string])]} />
          <FilterSelect label="Tests" value={testFilter} onChange={setTestFilter} options={[["All", "All clients"], ["pending", "Pending tests"]]} />
          {(agentFilter !== "All" || packageFilter !== "All" || callFilter !== "All" || testFilter !== "All" || search) && <button className="text-btn" onClick={() => { setAgentFilter("All"); setPackageFilter("All"); setCallFilter("All"); setTestFilter("All"); setSearch(""); }}>Clear filters</button>}
          <span className="result-count">{filteredClients.length} of {clients.length} clients</span>
        </div>
        {isAdmin && filteredClients.length > 0 && (() => {
          const sel = filteredClients.filter(c => selectedIds.has(c.id));
          const filtered = filteredClients.length !== clients.length;
          return <div className={`bulk-bar ${sel.length ? "active" : ""}`}>
            {sel.length
              ? <><span><b>{sel.length}</b> selected</span><button className="text-btn" onClick={() => setSelectedIds(new Set())}>Clear selection</button>
                <button className="danger-outline" onClick={() => askDelete(sel)}><Icon name="delete" size={16} /> Delete selected ({sel.length})</button></>
              : <span className="muted">Tick clients to delete them together.</span>}
            <button className="danger-outline" onClick={() => askDelete(filteredClients)}><Icon name="delete_sweep" size={16} /> {filtered ? `Delete all ${filteredClients.length} filtered` : `Delete all ${clients.length} clients`}</button>
          </div>;
        })()}
        <div className="panel"><div className="table-wrap"><table>
          <thead><tr>{isAdmin && <th className="check-col"><input type="checkbox" aria-label="Select all clients"
            checked={filteredClients.length > 0 && filteredClients.every(c => selectedIds.has(c.id))}
            ref={el => { if (el) { const n = filteredClients.filter(c => selectedIds.has(c.id)).length; el.indeterminate = n > 0 && n < filteredClients.length; } }}
            onChange={e => setSelectedIds(e.target.checked ? new Set(filteredClients.map(c => c.id)) : new Set())} /></th>}<th>Client</th><th>Contact</th><th>Agent</th><th>Package</th><th>Tests</th><th>Next test</th><th>Call status</th><th className="th-action">Action</th></tr></thead>
          <tbody>{filteredClients.slice((page - 1) * PAGE_SIZE, page * PAGE_SIZE).map(c => {
            const cb = bookingsByClient.get(c.id) || [];
            const bt = cb.filter(b => typeOf(b) === "Blood Test").length;
            const next = cb.filter(b => isOpen(b) && b.testDate >= today).sort((a, b) => a.testDate.localeCompare(b.testDate))[0];
            const od = cb.some(b => isOverdue(b, today));
            return <tr key={c.id} className={selectedIds.has(c.id) ? "row-selected" : ""}>
              {isAdmin && <td className="check-col"><input type="checkbox" aria-label={`Select ${c.clientName}`} checked={selectedIds.has(c.id)} onChange={() => toggleSelect(c.id)} /></td>}
              <td><div className="client-cell"><div className="avatar">{initials(c.clientName)}</div><div><button className="link-name" onClick={() => setProfileClient(c)}>{c.clientName}</button><small className="cell-sub">{c.pinCode ? <><Icon name="location_on" size={10} /> {c.pinCode}</> : "No PIN"}{c.nonServiceable && <span className="tag-red">Non-serviceable</span>}</small></div></div></td>
              <td><div className="contact-cell"><span>{c.mobile}</span></div></td>
              <td>{c.agentName || <span className="muted">Unassigned</span>}</td>
              <td>{c.package ? <span className="pkg-badge">{c.package}</span> : <span className="muted">—</span>}</td>
              <td><b>{cb.length}</b><small className="cell-sub">{bt} Blood · {cb.length - bt} GP</small></td>
              <td>{next ? <>{formatDate(next.testDate)}<small className="cell-sub">{dayLabel(next.testDate, today)}{next.testTime ? ` · ${fmtTime(next.testTime)}` : ""}</small></> : od ? <span className="tag-red">Overdue</span> : <span className="muted">—</span>}</td>
              <td><select className={`chip-select ${csClass(c.callStatus)}`} value={normalizeCallStatus(c.callStatus)} onChange={e => quickCallStatus(c, e.target.value)}><option value="">—</option>{CALL_STATUSES.map(s => <option key={s}>{s}</option>)}</select></td>
              <td><div className="action-row">
                <button title="Book test" onClick={() => openBooking(c)}><Icon name="add" size={16} /></button>
                <button title="Profile" onClick={() => setProfileClient(c)}><Icon name="person" size={16} /></button>
                <button title="Edit" onClick={() => openEdit(c)}><Icon name="edit" size={16} /></button>
                {isAdmin && <button title="Delete client" className="danger-icon" onClick={() => removeClient(c)}><Icon name="delete" size={16} /></button>}
              </div></td>
            </tr>;
          })}</tbody></table>
          {!filteredClients.length && <Empty icon="group" text={clients.length ? "No clients match these filters." : "No clients yet. Add a client or import your Excel sheet."} action={!clients.length ? <button className="primary" onClick={openNewClient}><Icon name="add" size={16} /> Add first client</button> : undefined} />}
        </div><Pager page={page} total={filteredClients.length} onPage={setPage} /></div>
      </section>}

      {/* ============ TESTS ============ */}
      {tab === "bookings" && <section className="page-content">
        <div className="toolbar">
          <div className="searchbox"><Icon name="search" size={17} /><input placeholder="Search client, test or platform…" value={search} onChange={e => setSearch(e.target.value)} />{search && <button className="clear" onClick={() => setSearch("")}><Icon name="close" size={14} /></button>}</div>
          <div className="toolbar-actions">
            <button className="secondary" onClick={() => exportRows(filteredBookings.map(({ id, ...r }) => ({ ...r, testType: typeOf(r as TestBooking) })), "test-bookings.xlsx")}><Icon name="download" size={16} /> Export</button>
            <button className="primary" onClick={() => openBooking(selectedClient)}><Icon name="add" size={17} /> Book test</button>
          </div>
        </div>
        <div className="chip-row">
          {["All", "Today", "Tomorrow", "Next 7 days", "Overdue", "Past"].map(f => <button key={f} className={`chip ${dateFilter === f ? "active" : ""} ${f === "Overdue" ? "alert" : ""}`} onClick={() => setDateFilter(f)}>{f}{f === "Overdue" && stats.overdue.length ? <em>{stats.overdue.length}</em> : null}</button>)}
          <span className="chip-sep" />
          <FilterSelect label="Type" value={typeFilter} onChange={setTypeFilter} options={[["All", "All types"], ...TEST_TYPES.map(t => [t, t] as [string, string])]} />
          <FilterSelect label="Status" value={statusFilter} onChange={setStatusFilter} options={[["All", "All"], ...STATUSES.map(s => [s, s] as [string, string])]} />
          <span className="result-count">{filteredBookings.length} tests</span>
        </div>
        {selectedClient && <div className="selected-banner"><Icon name="person" size={15} /> Showing tests for <b>{selectedClient.clientName}</b><button onClick={() => setSelectedClient(null)}>Show all clients</button></div>}
        <div className="panel"><BookingTable rows={filteredBookings.slice((page - 1) * PAGE_SIZE, page * PAGE_SIZE)} today={today} onStatus={changeBooking} onEdit={openEditBooking} onDelete={isAdmin ? removeBooking : undefined} onClient={id => { const c = clients.find(x => x.id === id); if (c) setProfileClient(c); }} /><Pager page={page} total={filteredBookings.length} onPage={setPage} /></div>
      </section>}

      {/* ============ SCHEDULE ============ */}
      {tab === "calendar" && <section className="page-content">
        <div className="chip-row">
          <button className={`chip ${!schedulePast ? "active" : ""}`} onClick={() => setSchedulePast(false)}>Upcoming</button>
          <button className={`chip ${schedulePast ? "active" : ""}`} onClick={() => setSchedulePast(true)}>Past 30 days</button>
          <span className="chip-sep" />
          <FilterSelect label="Type" value={typeFilter} onChange={setTypeFilter} options={[["All", "All types"], ...TEST_TYPES.map(t => [t, t] as [string, string])]} />
        </div>
        {(() => {
          const from = schedulePast ? addDays(today, -30) : today;
          const list = bookings.filter(b => b.status !== "Cancelled" && (typeFilter === "All" || typeOf(b) === typeFilter) && (schedulePast ? b.testDate >= from && b.testDate < today : b.testDate >= today))
            .sort((a, b) => schedulePast ? (b.testDate + b.testTime).localeCompare(a.testDate + a.testTime) : (a.testDate + (a.testTime || "99")).localeCompare(b.testDate + (b.testTime || "99")));
          const groups = new Map<string, TestBooking[]>();
          list.forEach(b => { const l = groups.get(b.testDate) || []; l.push(b); groups.set(b.testDate, l); });
          if (!list.length) return <div className="panel"><Empty icon="calendar_month" text={schedulePast ? "No tests in the past 30 days." : "Nothing scheduled ahead. Book a test to fill the schedule."} /></div>;
          return [...groups.entries()].map(([date, items]) => <div className="day-group" key={date}>
            <div className="day-head"><div className={`day-badge ${date === today ? "today" : ""}`}><b>{new Date(date + "T00:00:00").getDate()}</b><small>{new Date(date + "T00:00:00").toLocaleDateString("en-IN", { month: "short" })}</small></div><div><h3>{dayLabel(date, today)}</h3><p className="muted">{formatDate(date)} · {items.length} test{items.length > 1 ? "s" : ""}</p></div></div>
            <div className="panel">{items.map(b => { const c = clients.find(x => x.id === b.clientId); return <div className={`sched-row ${isOverdue(b, today) ? "overdue" : ""}`} key={b.id}>
              <div className="sched-time">{fmtTime(b.testTime) || "Any time"}</div>
              <div className={`type-dot ${typeOf(b) === "Tele GP" ? "gp" : "blood"}`} />
              <div className="grow"><b>{b.testName} <TypeBadge type={typeOf(b)} small /></b><small><button className="link-inline" onClick={() => c && setProfileClient(c)}>{b.clientName}</button> · {b.platform}{c?.agentName ? ` · Agent: ${c.agentName}` : ""}</small></div>
              
              <button className="icon-btn" title="Edit / reschedule" onClick={() => openEditBooking(b)}><Icon name="edit" size={15} /></button>
              <StatusSelect value={b.status} onChange={s => changeBooking(b, { status: s, testDone: s === "Completed" })} />
            </div>; })}</div>
          </div>);
        })()}
      </section>}

      {/* ============ UPLOAD ============ */}
      {tab === "upload" && <UploadPage uid={user.uid} profile={profile} isAdmin={isAdmin} clients={clients} bookings={bookings} team={team} agents={agents} onDone={msg => notify(msg)} />}

      {/* ============ AGENTS ============ */}
      {tab === "agents" && isAdmin && <section className="page-content">
        <div className="toolbar"><div className="searchbox"><Icon name="search" size={17} /><input placeholder="Search agent name, mobile or area…" value={search} onChange={e => setSearch(e.target.value)} /></div><div className="toolbar-actions"><button className="secondary" onClick={() => exportRows(agentPerf.map(p => ({ Name: p.agent.name, Mobile: p.agent.mobile, Email: p.agent.email || "", Area: p.agent.area || "", Active: p.agent.active !== false ? "Yes" : "No", Clients: p.clients, Tests: p.tests, Completed: p.done, "Pending clients": p.pending, "Completion %": p.rate })), "agents.xlsx")}><Icon name="download" size={16} /> Export</button><button className="primary" onClick={() => openAgent(null)}><Icon name="add" size={17} /> Add agent</button></div></div>
        <div className="kpi-grid four">
          <Kpi icon="how_to_reg" tone="blue" label="Total agents" value={agents.length} />
          <Kpi icon="check_circle" tone="green" label="Active agents" value={agents.filter(a => a.active !== false).length} />
          <Kpi icon="group" tone="sky" label="Clients assigned" value={clients.filter(c => c.agentId).length} />
          <Kpi icon="schedule" tone="amber" label="Unassigned clients" value={clients.filter(c => !c.agentId).length} onClick={() => { setAgentFilter("none"); setTestFilter("All"); setTab("clients"); }} />
        </div>
        <div className="agent-grid">
          {agentPerf.filter(p => `${p.agent.name} ${p.agent.mobile} ${p.agent.area || ""} ${p.agent.email || ""}`.toLowerCase().includes(search.toLowerCase())).map(({ agent: a, clients: cc, tests, done, pending, rate }) => <div className={`agent-card ${a.active === false ? "inactive" : ""}`} key={a.id}>
            <div className="agent-top"><div className="avatar lg">{initials(a.name)}</div><div className="grow"><b>{a.name}</b><small>{a.area || "No area set"}</small></div><span className={`status ${a.active === false ? "cancelled" : "completed"}`}>{a.active === false ? "Inactive" : "Active"}</span></div>
            <div className="agent-contact">{a.mobile && <span>{a.mobile}</span>}{a.email && <a href={`mailto:${a.email}`}><Icon name="mail" size={13} /> {a.email}</a>}</div>
            <div className="agent-stats"><button onClick={() => { setAgentFilter(a.id); setTestFilter("All"); setSearch(""); setTab("clients"); }}><b>{cc}</b><small>Clients</small></button><div><b>{tests}</b><small>Tests</small></div><div><b>{done}</b><small>Completed</small></div><button onClick={() => { setAgentFilter(a.id); setTestFilter("pending"); setSearch(""); setTab("clients"); }} title="Show this agent's clients with pending tests"><b className={pending ? "c-amber" : ""}>{pending}</b><small>Pending clients</small></button></div>
            <div className="progress"><span style={{ width: `${rate}%` }} /></div><small className="muted">{rate}% completion rate</small>
            {a.notes && <p className="agent-notes">{a.notes}</p>}
            <div className="agent-actions"><button className="secondary sm" onClick={() => openAgent(a)}><Icon name="edit" size={14} /> Edit</button><button className="secondary sm" onClick={() => toggleAgent(a)}><Icon name="power_settings_new" size={14} /> {a.active === false ? "Activate" : "Deactivate"}</button><button className="secondary sm danger" onClick={() => removeAgent(a)}><Icon name="delete" size={14} /></button></div>
          </div>)}
        </div>
        {!agents.length && <div className="panel"><Empty icon="how_to_reg" text="No agents yet. Create agent profiles to assign them to clients." action={<button className="primary" onClick={() => openAgent(null)}><Icon name="add" size={16} /> Add first agent</button>} /></div>}
      </section>}

      {/* ============ TEAM ============ */}
      {tab === "team" && isAdmin && <section className="page-content"><div className="panel">
        <div className="panel-head"><div><h3>CRM users</h3><p className="muted">Create login accounts in Firebase Authentication, then add a profile document in the Admins collection with the same UID.</p></div></div>
        <div className="table-wrap"><table><thead><tr><th>User</th><th>Role</th><th>Status</th><th>User ID</th></tr></thead><tbody>{team.map(t => <tr key={t.uid}><td><div className="client-cell"><div className="avatar">{initials(t.name || t.email)}</div><div><b>{t.name || "—"}</b><small className="cell-sub">{t.email}</small></div></div></td><td><span className="role-pill">{t.role}</span></td><td><span className={`status ${t.active === false ? "cancelled" : "completed"}`}>{t.active === false ? "Inactive" : "Active"}</span></td><td className="mono">{t.uid}</td></tr>)}</tbody></table></div>
      </div></section>}
      </>}
    </main>

    {/* ============ CLIENT PROFILE ============ */}
    {profileClient && (() => {
      const c = clients.find(x => x.id === profileClient.id) || profileClient;
      const cb = [...(bookingsByClient.get(c.id) || [])].sort((a, b) => (b.testDate + b.testTime).localeCompare(a.testDate + a.testTime));
      const bt = cb.filter(b => typeOf(b) === "Blood Test").length;
      const done = cb.filter(b => b.status === "Completed").length;
      const next = [...cb].reverse().find(b => b.testDate >= today && isOpen(b));
      return <Modal wide title="Client profile" close={() => setProfileClient(null)}><div className="profile-body">
        <div className="profile-hero">
          <div className="avatar xl">{initials(c.clientName)}</div>
          <div className="grow"><h2>{c.clientName}</h2>
            <div className="profile-meta"><span><Icon name="call" size={13} />{c.mobile}</span><span><Icon name="location_on" size={13} />{c.pinCode || "PIN —"}</span>{c.dob && <span><Icon name="cake" size={13} />{formatDate(c.dob)}</span>}<span><Icon name="how_to_reg" size={13} />{c.agentName || "No agent"}</span>{c.package && <span className="pkg-badge"><Icon name="inventory_2" size={11} /> {c.package}</span>}<span className={`status ${c.nonServiceable ? "cancelled" : "completed"}`}>{c.nonServiceable ? "Non-serviceable" : "Serviceable"}</span></div>
          </div>
          <div className="profile-actions">
            <button className="secondary" onClick={() => openEdit(c)}><Icon name="edit" size={15} /> Edit</button>
            {isAdmin && <button className="secondary danger" onClick={() => removeClient(c)}><Icon name="delete" size={15} /></button>}
          </div>
        </div>
        <div className="profile-stats">
          <div><small>Total tests</small><b>{cb.length}</b></div><div><small>Blood tests</small><b className="c-blood">{bt}</b></div><div><small>Tele GP</small><b className="c-gp">{cb.length - bt}</b></div>
          <div><small>Completed</small><b className="c-green">{done}</b></div><div><small>Next test</small><b className="next">{next ? `${formatDate(next.testDate)}${next.testTime ? " · " + fmtTime(next.testTime) : ""}` : "—"}</b></div>
        </div>
        <div className="profile-info"><div><small>Call status</small><select className={`chip-select ${csClass(c.callStatus)}`} value={normalizeCallStatus(c.callStatus)} onChange={e => quickCallStatus(c, e.target.value)}><option value="">—</option>{CALL_STATUSES.map(s => <option key={s}>{s}</option>)}</select></div><div><small>Client created date</small><span>{c.createdAt ? formatDate(c.createdAt.slice(0, 10)) : "—"}</span></div><div className="wide"><small>Feedback</small><span>{c.feedback || "No feedback yet"}</span></div></div>
        <div className="section-head"><h3>Family members{c.familyMembers?.length ? ` (${c.familyMembers.length})` : ""}</h3><button className="secondary sm" onClick={() => openFamily(c)}><Icon name="group_add" size={14} /> Add family member</button></div>
        <div className="panel"><div className="table-wrap"><table>
          <thead><tr><th>Name</th><th>Relation</th><th>Date of birth</th><th>Mobile</th><th>Email</th><th className="th-action">Action</th></tr></thead>
          <tbody>{(c.familyMembers || []).map(m => <tr key={m.id}>
            <td><b>{m.name}</b></td><td>{m.relation || "—"}</td><td>{m.dob ? formatDate(m.dob) : "—"}</td><td>{m.mobile || "—"}</td>
            <td>{m.email ? <a href={`mailto:${m.email}`}>{m.email}</a> : "—"}</td>
            <td><div className="action-row"><button title="Remove family member" className="danger-icon" onClick={() => removeFamily(c, m)}><Icon name="delete" size={15} /></button></div></td>
          </tr>)}</tbody>
        </table>{!c.familyMembers?.length && <Empty icon="family_restroom" text="No family members added yet." />}</div></div>
        <div className="section-head"><h3>Test history</h3><div className="toolbar-actions"><button className="secondary sm" onClick={() => openBooking(c, { testType: "Tele GP" })}><Icon name="stethoscope" size={14} /> Tele GP</button><button className="primary sm" onClick={() => openBooking(c)}><Icon name="add" size={14} /> Add test</button></div></div>
        <div className="panel"><BookingTable rows={cb} today={today} hideClient hideBooked onStatus={changeBooking} onEdit={openEditBooking} onDelete={isAdmin ? removeBooking : undefined} onRepeat={b => openBooking(c, { testType: typeOf(b), testName: b.testName, platform: b.platform })} /></div>
      </div></Modal>;
    })()}

    {/* ============ CLIENT FORM ============ */}
    {showClient && <Modal title={editingClient ? "Edit client" : "Add new client"} subtitle={editingClient ? editingClient.clientName : "Basic details and agent"} close={() => setShowClient(false)}><form className="form-grid" onSubmit={saveClient}>
      <div className="form-section">Client details</div>
      <Field label="Client name *"><input required autoFocus value={clientForm.clientName} onChange={e => setClientForm({ ...clientForm, clientName: e.target.value })} placeholder="Full name" /></Field>
      <Field label="Mobile number *"><input required type="tel" inputMode="numeric" pattern="[0-9]{10}" maxLength={10} title="Enter a 10-digit mobile number" value={clientForm.mobile} onChange={e => setClientForm({ ...clientForm, mobile: e.target.value.replace(/\D/g, "").slice(0, 10) })} placeholder="10-digit mobile" />{clientForm.mobile && clientForm.mobile.length < 10 && <small className="hint">{10 - clientForm.mobile.length} more digit{10 - clientForm.mobile.length > 1 ? "s" : ""}</small>}{duplicateClient && <small className="warn-text"><Icon name="warning" size={12} /> Already exists: {duplicateClient.clientName}</small>}</Field>
      <Field label="Current PIN code"><input inputMode="numeric" maxLength={6} value={clientForm.pinCode} onChange={e => setClientForm({ ...clientForm, pinCode: e.target.value })} placeholder="6-digit PIN" /></Field>
      <Field label="Serviceable"><select value={clientForm.nonServiceable ? "no" : "yes"} onChange={e => setClientForm({ ...clientForm, nonServiceable: e.target.value === "no" })}><option value="yes">Yes</option><option value="no">No</option></select></Field>
      <Field label="Email"><input type="email" value={clientForm.email} onChange={e => setClientForm({ ...clientForm, email: e.target.value.trim() })} placeholder="name@example.com" /></Field>
      <Field label="Date of birth"><input type="date" max={today} value={clientForm.dob} onChange={e => setClientForm({ ...clientForm, dob: e.target.value })} /></Field>
      <Field label="Agent"><select value={clientForm.agentId} onChange={e => setClientForm({ ...clientForm, agentId: e.target.value })}><option value="">Unassigned</option>{agents.filter(a => a.active !== false || a.id === clientForm.agentId).map(a => <option key={a.id} value={a.id}>{a.name}{a.mobile ? ` — ${a.mobile}` : ""}{a.active === false ? " (inactive)" : ""}</option>)}</select>{!agents.length && <small className="muted">{isAdmin ? <>No agents yet. <button type="button" className="text-btn" onClick={() => { setShowClient(false); setTab("agents"); openAgent(null); }}>Create agent</button></> : "No agents yet. Ask admin to add agents."}</small>}</Field>
      <Field label="Feedback / notes" wide><textarea rows={3} value={clientForm.feedback} onChange={e => setClientForm({ ...clientForm, feedback: e.target.value })} placeholder="Call notes, preferences…" /></Field>
      <div className="modal-actions"><button type="button" className="secondary" onClick={() => setShowClient(false)}>Cancel</button><button className="primary" disabled={saving}>{saving ? "Saving…" : editingClient ? "Update client" : "Save client"}</button></div>
    </form></Modal>}

    {/* ============ AGENT FORM ============ */}
    {familyFor && <Modal title="Add family member" subtitle={`Family of ${familyFor.clientName}`} close={() => setFamilyFor(null)}><form className="form-grid" onSubmit={saveFamily}>
      <Field label="Name *"><input required autoFocus value={familyForm.name} onChange={e => setFamilyForm({ ...familyForm, name: e.target.value })} placeholder="Full name" /></Field>
      <Field label="Relation to client *"><select required value={familyForm.relation} onChange={e => setFamilyForm({ ...familyForm, relation: e.target.value })}><option value="">Select relation</option>{RELATIONS.map(r => <option key={r}>{r}</option>)}</select></Field>
      <Field label="Date of birth"><input type="date" max={today} value={familyForm.dob} onChange={e => setFamilyForm({ ...familyForm, dob: e.target.value })} /></Field>
      <Field label="Mobile number"><input type="tel" inputMode="numeric" pattern="[0-9]{10}" maxLength={10} title="Enter a 10-digit mobile number" value={familyForm.mobile} onChange={e => setFamilyForm({ ...familyForm, mobile: e.target.value.replace(/\D/g, "").slice(0, 10) })} placeholder="10-digit mobile" /></Field>
      <Field label="Email" wide><input type="email" value={familyForm.email} onChange={e => setFamilyForm({ ...familyForm, email: e.target.value })} placeholder="name@example.com" /></Field>
      <div className="modal-actions"><button type="button" className="secondary" onClick={() => setFamilyFor(null)}>Cancel</button><button className="primary" disabled={saving}>{saving ? "Saving…" : "Add member"}</button></div>
    </form></Modal>}
    {showAgent && <Modal title={editingAgent ? "Edit agent" : "Add new agent"} subtitle="Agent profile shown in the client agent dropdown" close={() => setShowAgent(false)}><form className="form-grid" onSubmit={saveAgent}>
      <Field label="Agent name *"><input required autoFocus value={agentForm.name} onChange={e => setAgentForm({ ...agentForm, name: e.target.value })} placeholder="e.g. Amit Kumar" /></Field>
      <Field label="Mobile number *"><input required type="tel" inputMode="numeric" pattern="[0-9]{10}" maxLength={10} title="Enter a 10-digit mobile number" value={agentForm.mobile} onChange={e => setAgentForm({ ...agentForm, mobile: e.target.value.replace(/\D/g, "").slice(0, 10) })} placeholder="10-digit mobile" />{agentForm.mobile && agentForm.mobile.length < 10 && <small className="hint">{10 - agentForm.mobile.length} more digit{10 - agentForm.mobile.length > 1 ? "s" : ""}</small>}</Field>
      <Field label="Email"><input type="email" value={agentForm.email} onChange={e => setAgentForm({ ...agentForm, email: e.target.value })} placeholder="Optional" /></Field>
      <Field label="Area / City"><input value={agentForm.area} onChange={e => setAgentForm({ ...agentForm, area: e.target.value })} placeholder="Optional" /></Field>
      <Field label="Notes" wide><textarea rows={2} value={agentForm.notes} onChange={e => setAgentForm({ ...agentForm, notes: e.target.value })} /></Field>
      <label className="check-field"><input type="checkbox" checked={agentForm.active} onChange={e => setAgentForm({ ...agentForm, active: e.target.checked })} /> Active (shows in the client agent dropdown)</label>
      <div className="modal-actions"><button type="button" className="secondary" onClick={() => setShowAgent(false)}>Cancel</button><button className="primary" disabled={saving}>{saving ? "Saving…" : "Save agent"}</button></div>
    </form></Modal>}

    {/* ============ BOOKING FORM ============ */}
    {showBooking && <Modal wide title={editingBooking ? "Edit test booking" : "Book tests"} subtitle={editingBooking ? "Update details or reschedule" : "Add one or more Blood Tests / Tele GP consultations"} close={() => setShowBooking(false)}><form className="form-grid" onSubmit={saveBooking}>
      <Field label="Client *" wide><select required disabled={!!editingBooking} value={selectedClient?.id || ""} onChange={e => setSelectedClient(clients.find(c => c.id === e.target.value) || null)}><option value="">Choose a client</option>{clients.map(c => <option key={c.id} value={c.id}>{c.clientName} — {c.mobile}{c.package ? ` · ${c.package}` : ""}</option>)}</select></Field>
      {bookingItems.map((it, idx) => <div className={`test-item ${it.testType === "Tele GP" ? "gp" : "blood"}`} key={it.key}>
        <div className="test-item-head"><b>{editingBooking ? "Test details" : `Test #${idx + 1}`}</b>
          <div className="seg">{TEST_TYPES.map(t => <button type="button" key={t} className={it.testType === t ? "active" : ""} onClick={() => updateItem(it.key, t === it.testType ? { testType: t } : { testType: t, testName: "" })}>{t === "Tele GP" ? <Icon name="stethoscope" size={13} /> : <Icon name="water_drop" size={13} />}{t}</button>)}</div>
          {bookingItems.length > 1 && <button type="button" className="icon-btn danger-icon" title="Remove" onClick={() => setBookingItems(items => items.filter(i => i.key !== it.key))}><Icon name="delete" size={15} /></button>}
        </div>
        <div className="test-item-grid">
          <Field label={it.testType === "Tele GP" ? "Consultation / doctor *" : "Blood test name *"} wide2>{it.testType === "Tele GP"
            ? <input required list="test-names" placeholder="e.g. GP Consultation" value={it.testName} onChange={e => updateItem(it.key, { testName: e.target.value })} />
            : <select required value={it.testName} onChange={e => updateItem(it.key, { testName: e.target.value })}><option value="">Select test / package</option>{PACKAGES.map(p => <option key={p}>{p}</option>)}{it.testName && !PACKAGES.includes(it.testName) && <option value={it.testName}>{it.testName}</option>}</select>}</Field>
          <Field label="Platform"><select value={it.platform} onChange={e => updateItem(it.key, { platform: e.target.value })}><option value="">Select platform</option>{PLATFORMS.map(p => <option key={p}>{p}</option>)}{it.platform && !PLATFORMS.includes(it.platform) && <option value={it.platform}>{it.platform}</option>}</select></Field>
          <Field label="Status"><select value={it.status} onChange={e => updateItem(it.key, { status: e.target.value as BookingStatus, testDone: e.target.value === "Completed" })}>{STATUSES.map(s => <option key={s}>{s}</option>)}</select></Field>
          <Field label={it.testType === "Tele GP" ? "Consultation scheduled date & time *" : "Test scheduled date & time *"} wide2><div className="dt-pair">
            <input type="date" required aria-label="Scheduled date" value={it.testDate} onChange={e => updateItem(it.key, { testDate: e.target.value })} />
            <input type="time" aria-label="Scheduled time" value={it.testTime} onChange={e => updateItem(it.key, { testTime: e.target.value })} />
          </div></Field>
          {it.status === "Completed" && <><Field label="Completion date"><input type="date" value={it.completionDate} onChange={e => updateItem(it.key, { completionDate: e.target.value })} /></Field><Field label="Completion time"><input type="time" value={it.completionTime} onChange={e => updateItem(it.key, { completionTime: e.target.value })} /></Field></>}
          <Field label="Feedback" wide><textarea rows={2} value={it.feedback} onChange={e => updateItem(it.key, { feedback: e.target.value })} /></Field>
        </div>
      </div>)}
      <datalist id="test-names">{[...new Set(bookings.map(b => b.testName).filter(Boolean))].slice(0, 50).map(n => <option key={n} value={n} />)}</datalist>
      {!editingBooking && <button type="button" className="add-more" onClick={addMoreItem}><Icon name="add" size={16} /> Add more test</button>}
      <div className="modal-actions"><button type="button" className="secondary" onClick={() => setShowBooking(false)}>Cancel</button><button className="primary" disabled={saving || !selectedClient}>{saving ? "Saving…" : editingBooking ? "Update booking" : `Save ${bookingItems.length} booking${bookingItems.length > 1 ? "s" : ""}`}</button></div>
    </form></Modal>}

    {bulkDelete && (() => {
      const tests = bulkDelete.reduce((n, c) => n + (bookingsByClient.get(c.id)?.length || 0), 0);
      const busy = bulkProgress !== null;
      const ok = bulkConfirm.trim().toUpperCase() === "DELETE";
      return <Modal small title={`Delete ${bulkDelete.length} client${bulkDelete.length > 1 ? "s" : ""}?`} close={() => { if (!busy) setBulkDelete(null); }}><div className="confirm-body">
        <div className="confirm-icon"><Icon name="delete_forever" size={28} /></div>
        <p>This permanently deletes <b>{bulkDelete.length} client{bulkDelete.length > 1 ? "s" : ""}</b>{tests ? <> and their <b>{tests} test booking{tests > 1 ? "s" : ""}</b></> : null}. It cannot be undone.<br />Tip: use <b>Export</b> first to keep a backup.</p>
        <label className="confirm-type">Type <b>DELETE</b> to confirm<input autoFocus value={bulkConfirm} disabled={busy} onChange={e => setBulkConfirm(e.target.value)} onKeyDown={e => { if (e.key === "Enter" && ok) runBulkDelete(); }} placeholder="DELETE" /></label>
        {busy && <div className="progress bulk-progress"><span style={{ width: `${bulkProgress}%` }} /></div>}
        <div className="confirm-actions"><button className="secondary" disabled={busy} onClick={() => setBulkDelete(null)}>Cancel</button><button className="primary danger-fill" disabled={!ok || busy} onClick={runBulkDelete}><Icon name="delete" size={17} /> {busy ? `Deleting… ${bulkProgress}%` : "Delete permanently"}</button></div>
      </div></Modal>;
    })()}
    {askSignOut && <Modal small title="Sign out?" close={() => setAskSignOut(false)}><div className="confirm-body">
      <div className="confirm-icon"><Icon name="logout" size={28} /></div>
      <p>You are signed in as <b>{profile.name || profile.email}</b>.<br />Are you sure you want to sign out of CareTrack?</p>
      <div className="confirm-actions"><button className="secondary" onClick={() => setAskSignOut(false)}>Stay signed in</button><button className="primary danger-fill" autoFocus onClick={() => { setAskSignOut(false); signOut(auth); }}><Icon name="logout" size={17} /> Sign out</button></div>
    </div></Modal>}
    <div className="toast-stack">{toasts.map(t => <div key={t.id} className={`toast ${t.kind}`}>{t.kind === "error" ? <Icon name="warning" size={17} /> : <Icon name="check_circle" size={17} />}<span>{t.text}</span><button onClick={() => setToasts(x => x.filter(y => y.id !== t.id))}><Icon name="close" size={14} /></button></div>)}</div>
  </div>;
}

/* ------------------------------------------------------------------ */
/* Login                                                               */
/* ------------------------------------------------------------------ */
/** Login throttle: after MAX_LOGIN_ATTEMPTS failed sign-ins, the form is locked for LOGIN_LOCK_MS.
 *  Stored in localStorage so a page reload does not reset it. This is a UX guard on this browser;
 *  Firebase Auth's own server-side throttling (auth/too-many-requests) still applies on top. */
const MAX_LOGIN_ATTEMPTS = 5;
const LOGIN_LOCK_MS = 15 * 60 * 1000;
const LOGIN_THROTTLE_KEY = "caretrack-login-throttle";
type LoginThrottle = { fails: number; lockUntil: number };
function readThrottle(): LoginThrottle {
  try {
    const t = JSON.parse(localStorage.getItem(LOGIN_THROTTLE_KEY) || "null") as LoginThrottle | null;
    if (t && typeof t.fails === "number" && typeof t.lockUntil === "number") {
      if (t.lockUntil && t.lockUntil <= Date.now()) return { fails: 0, lockUntil: 0 }; // lock expired
      return t;
    }
  } catch {}
  return { fails: 0, lockUntil: 0 };
}
function writeThrottle(t: LoginThrottle) {
  try { if (t.fails || t.lockUntil) localStorage.setItem(LOGIN_THROTTLE_KEY, JSON.stringify(t)); else localStorage.removeItem(LOGIN_THROTTLE_KEY); } catch {}
}
const fmtWait = (ms: number) => { const s = Math.ceil(ms / 1000); return `${Math.floor(s / 60)}:${String(s % 60).padStart(2, "0")}`; };

function LoginScreen() {
  const { theme, toggle } = useTheme();
  const [email, setEmail] = useState("");
  const [password, setPassword] = useState("");
  const [showPassword, setShowPassword] = useState(false);
  const [remember, setRemember] = useState(true);
  const [busy, setBusy] = useState(false);
  const [error, setError] = useState("");
  const [caps, setCaps] = useState(false);
  const [throttle, setThrottle] = useState<LoginThrottle>({ fails: 0, lockUntil: 0 });
  const [now, setNow] = useState(() => Date.now());
  const lockedMs = Math.max(0, throttle.lockUntil - now);
  const locked = lockedMs > 0;

  useEffect(() => { setThrottle(readThrottle()); }, []);
  useEffect(() => {
    if (!throttle.lockUntil) return;
    const id = setInterval(() => {
      const t = Date.now(); setNow(t);
      if (t >= throttle.lockUntil) { const reset = { fails: 0, lockUntil: 0 }; writeThrottle(reset); setThrottle(reset); setError(""); }
    }, 1000);
    return () => clearInterval(id);
  }, [throttle.lockUntil]);

  async function login(e: React.FormEvent) {
    e.preventDefault();
    const current = readThrottle(); setThrottle(current); setNow(Date.now());
    if (current.lockUntil > Date.now()) return;
    setError(""); setBusy(true);
    try {
      await setPersistence(auth, remember ? browserLocalPersistence : browserSessionPersistence);
      await signInWithEmailAndPassword(auth, email.trim(), password);
      writeThrottle({ fails: 0, lockUntil: 0 });
    } catch (err) {
      const code = (err as { code?: string }).code || "";
      // Only wrong-credential failures count; network errors etc. do not lock the user out.
      if (["auth/invalid-credential", "auth/wrong-password", "auth/user-not-found", "auth/invalid-email", "auth/too-many-requests"].includes(code)) {
        const fails = readThrottle().fails + 1;
        const next = fails >= MAX_LOGIN_ATTEMPTS ? { fails, lockUntil: Date.now() + LOGIN_LOCK_MS } : { fails, lockUntil: 0 };
        writeThrottle(next); setThrottle(next); setNow(Date.now());
        if (next.lockUntil) setError(`Too many failed attempts. Sign-in is locked for ${LOGIN_LOCK_MS / 60000} minutes.`);
        else { const left = MAX_LOGIN_ATTEMPTS - fails; setError(`${authMessage(code)} ${left} attempt${left === 1 ? "" : "s"} left.`); }
      } else setError(authMessage(code));
      setPassword(""); setBusy(false);
    }
  }

  return <div className="login-page">
    <div className="login-theme"><ThemeToggle theme={theme} onToggle={toggle} /></div>
    <div className="login-brand">
      <div className="brand-glow" />
      <img src="/logo-mark.png" alt="" className="brand-mark-img" />
      <h1>Care that never <br />misses a <span>follow-up</span>.</h1>
      <p>One workspace to manage clients, blood tests and Tele GP consultations — from booking to completion.</p>
      <ul className="brand-features">
        <li><span className="f-ico blood"><Icon name="water_drop" size={16} /></span><div><b>Blood Tests</b><small>Book, schedule and track every sample</small></div></li>
        <li><span className="f-ico gp"><Icon name="stethoscope" size={16} /></span><div><b>Tele GP Consultations</b><small>Multiple consultations per client</small></div></li>
        <li><span className="f-ico orange"><Icon name="upload" size={16} /></span><div><b>Excel Upload</b><small>Import clients and tests in bulk</small></div></li>
        <li><span className="f-ico green"><Icon name="how_to_reg" size={16} /></span><div><b>Agents & Packages</b><small>Assign agents, track performance</small></div></li>
      </ul>
      <p className="brand-foot">© {new Date().getFullYear()} CareTrack · Secure access for authorised staff only</p>
    </div>
    <div className="login-panel">
      <div className="login-box">
        <span className="logo-plate login"><img src="/logo.png" alt="CareTrack – Blood Test | Tele GP Test" className="login-logo" /></span>
        <>
          <h2>Welcome back</h2><p className="muted">Sign in to your CareTrack workspace</p>
          <form onSubmit={login} className="login-form">
            <label className="input-label">Email address<div className="input-icon"><Icon name="mail" size={17} /><input type="email" required autoComplete="email" autoFocus value={email} onChange={e => setEmail(e.target.value)} placeholder="you@company.com" /></div></label>
            <label className="input-label">Password<div className="input-icon"><Icon name="lock" size={17} /><input type={showPassword ? "text" : "password"} required autoComplete="current-password" value={password} onChange={e => setPassword(e.target.value)} onKeyUp={e => setCaps(e.getModifierState("CapsLock"))} placeholder="Your password" /><button type="button" className="eye-btn" onClick={() => setShowPassword(v => !v)} aria-label={showPassword ? "Hide password" : "Show password"} title={showPassword ? "Hide password" : "Show password"}>{showPassword ? <Icon name="visibility_off" size={18} /> : <Icon name="visibility" size={18} />}</button></div></label>
            {caps && <p className="caps-warn"><Icon name="warning" size={13} /> Caps Lock is on</p>}
            <div className="login-row"><label className="remember"><input type="checkbox" checked={remember} onChange={e => setRemember(e.target.checked)} /> Keep me signed in</label></div>
            {error && <div className="form-alert error"><Icon name="warning" size={15} />{error}</div>}
            {locked && <div className="form-alert error"><Icon name="lock" size={15} />Try again in {fmtWait(lockedMs)}</div>}
            <button className="primary full lg" disabled={busy || locked}>{busy ? <><span className="btn-spin" /> Signing in…</> : <>Sign in <Icon name="arrow_forward" size={17} /></>}</button>
          </form>
        </>
        <div className="login-secure"><Icon name="verified_user" size={15} /> Accounts are created by your CRM administrator.</div>
      </div>
    </div>
  </div>;
}

/* ------------------------------------------------------------------ */
/* Small components                                                    */
/* ------------------------------------------------------------------ */
function SetupScreen() {
  return <div className="center-screen"><div className="gate-card"><img src="/logo.png" alt="CareTrack" className="gate-logo" /><h2>Connect Firebase</h2><p className="muted">Create <code>.env.local</code> from <code>.env.example</code>, add your Firebase Web App config, then restart the dev server.</p><ol className="setup-list"><li>Create a Firebase project.</li><li>Enable Authentication → Email/Password.</li><li>Create a Cloud Firestore database.</li><li>Copy the web app config into <code>.env.local</code>.</li><li>Deploy the Firestore rules included in this project.</li></ol></div></div>;
}
function ThemeToggle({ theme, onToggle }: { theme: "light" | "dark"; onToggle: () => void }) {
  const dark = theme === "dark";
  return <button type="button" className={`theme-toggle ${dark ? "dark" : ""}`} onClick={onToggle} aria-label={dark ? "Switch to light mode" : "Switch to dark mode"} title={dark ? "Light mode" : "Dark mode"}>
    <span className="tt-track"><Icon name="light_mode" size={15} className="tt-sun" /><Icon name="dark_mode" size={15} className="tt-moon" /><span className="tt-thumb"><Icon name={dark ? "dark_mode" : "light_mode"} size={15} fill /></span></span>
  </button>;
}
function Kpi({ icon, label, value, sub, tone, onClick }: { icon: string; label: string; value: number; sub?: string; tone: string; onClick?: () => void }) {
  return <button type="button" className={`kpi ${onClick ? "clickable" : ""}`} onClick={onClick} disabled={!onClick}>
    <div className={`kpi-icon ${tone}`}><Icon name={icon} size={22} /></div>
    <div className="kpi-body"><small>{label}</small><strong>{value.toLocaleString("en-IN")}</strong>{sub && <span>{sub}</span>}</div>
  </button>;
}
function ChartTip({ active, payload, label }: { active?: boolean; payload?: { name: string; value: number; color?: string; fill?: string; payload?: { name?: string } }[]; label?: string }) {
  if (!active || !payload?.length) return null;
  return <div className="chart-tip"><b>{label || payload[0].payload?.name}</b>{payload.map(p => <div key={p.name}><i style={{ background: p.fill || p.color }} />{p.name}<strong>{p.value}</strong></div>)}</div>;
}
function Status({ status }: { status: BookingStatus }) { return <span className={`status ${status.toLowerCase()}`}>{status}</span>; }
function StatusSelect({ value, onChange }: { value: BookingStatus; onChange: (s: BookingStatus) => void }) {
  return <select className={`status-select st-${value.toLowerCase()}`} value={value} onChange={e => onChange(e.target.value as BookingStatus)}>{STATUSES.map(s => <option key={s}>{s}</option>)}</select>;
}
function TypeBadge({ type, small = false }: { type: TestType; small?: boolean }) {
  return <span className={`type-badge ${type === "Tele GP" ? "gp" : "blood"} ${small ? "sm" : ""}`}>{type === "Tele GP" ? <Icon name="stethoscope" size={small ? 10 : 11} /> : <Icon name="water_drop" size={small ? 10 : 11} />}{type}</span>;
}
function FilterSelect({ label, value, onChange, options }: { label: string; value: string; onChange: (v: string) => void; options: [string, string][] }) {
  return <label className={`filter-select ${value !== "All" ? "on" : ""}`}><span>{label}</span><select value={value} onChange={e => onChange(e.target.value)}>{options.map(([v, l]) => <option key={v} value={v}>{l}</option>)}</select></label>;
}
function Pager({ page, total, onPage }: { page: number; total: number; onPage: (p: number) => void }) {
  const pages = Math.ceil(total / PAGE_SIZE);
  if (pages <= 1) return null;
  return <div className="pager"><span className="muted">Showing {(page - 1) * PAGE_SIZE + 1}–{Math.min(page * PAGE_SIZE, total)} of {total}</span><div><button className="icon-btn" disabled={page <= 1} onClick={() => onPage(page - 1)}><Icon name="chevron_left" size={16} /></button><span className="page-num">{page} / {pages}</span><button className="icon-btn" disabled={page >= pages} onClick={() => onPage(page + 1)}><Icon name="chevron_right" size={16} /></button></div></div>;
}
function BookingTable({ rows, today, onStatus, onEdit, onDelete, onRepeat, onClient, hideClient = false, hideBooked = false }: { rows: TestBooking[]; today: string; onStatus: (b: TestBooking, p: Partial<TestBooking>) => void; onEdit?: (b: TestBooking) => void; onDelete?: (b: TestBooking) => void; onRepeat?: (b: TestBooking) => void; onClient?: (id: string) => void; hideClient?: boolean; hideBooked?: boolean }) {
  return <div className="table-wrap"><table>
    <thead><tr><th>{hideClient ? "Test" : "Client / Test"}</th><th>Type</th><th>{hideBooked ? "Booking date & time" : "Test date & time"}</th>{!hideBooked && <th>Booked on</th>}<th>Platform</th><th>Status</th><th>Completed</th><th className="th-action">Action</th></tr></thead>
    <tbody>{rows.map(b => {
      const od = isOverdue(b, today);
      return <tr key={b.id} className={od ? "row-overdue" : ""}>
        <td>{hideClient ? <b>{b.testName}</b> : <><button className="link-name" onClick={() => onClient?.(b.clientId)}>{b.clientName}</button><small className="cell-sub">{b.testName}</small></>}{b.feedback && <small className="cell-sub note" title={b.feedback}>{b.feedback}</small>}</td>
        <td><TypeBadge type={typeOf(b)} /></td>
        <td><b className="date-strong">{formatDate(b.testDate)}</b><small className="cell-sub">{od ? <span className="tag-red">Overdue</span> : dayLabel(b.testDate, today)}{b.testTime ? ` · ${fmtTime(b.testTime)}` : ""}</small></td>
        {!hideBooked && <td>{formatDate(b.bookingDate)}<small className="cell-sub">{fmtTime(b.bookingTime) || "—"}</small></td>}
        <td>{b.platform || "—"}</td>
        <td><StatusSelect value={b.status} onChange={s => onStatus(b, { status: s, testDone: s === "Completed" })} /></td>
        <td>{b.completionDate ? <>{formatDate(b.completionDate)}<small className="cell-sub">{fmtTime(b.completionTime) || ""}</small></> : <span className="muted">—</span>}</td>
        <td><div className="action-row">
          {onRepeat && <button title="Book again" onClick={() => onRepeat(b)}><Icon name="event_repeat" size={15} /></button>}
          {onEdit && <button title="Edit / reschedule" onClick={() => onEdit(b)}><Icon name="edit" size={15} /></button>}
          {onDelete && <button title="Delete test" className="danger-icon" onClick={() => onDelete(b)}><Icon name="delete" size={15} /></button>}
        </div></td>
      </tr>;
    })}</tbody>
  </table>{!rows.length && <Empty icon="science" text="No test bookings found." />}</div>;
}
function Empty({ text, icon = "assignment", action }: { text: string; icon?: string; action?: React.ReactNode }) {
  return <div className="empty-state"><div className="empty-icon"><Icon name={icon} size={26} /></div><p>{text}</p>{action}</div>;
}
function Modal({ title, subtitle, close, children, wide = false, small = false }: { title: string; subtitle?: string; close: () => void; children: React.ReactNode; wide?: boolean; small?: boolean }) {
  useEffect(() => {
    const onKey = (e: KeyboardEvent) => { if (e.key === "Escape") close(); };
    window.addEventListener("keydown", onKey);
    return () => window.removeEventListener("keydown", onKey);
  }, [close]);
  return <div className="modal-backdrop" onMouseDown={e => { if (e.target === e.currentTarget) close(); }}><div className={`modal ${wide ? "wide" : ""} ${small ? "small" : ""}`} role="dialog" aria-modal="true">
    <div className="modal-head"><div><h2>{title}</h2>{subtitle && <p className="muted">{subtitle}</p>}</div><button className="icon-btn" onClick={close} aria-label="Close"><Icon name="close" size={18} /></button></div>{children}
  </div></div>;
}
function Field({ label, wide = false, wide2 = false, children }: { label: string; wide?: boolean; wide2?: boolean; children: React.ReactNode }) {
  return <label className={`field ${wide ? "wide" : ""} ${wide2 ? "wide2" : ""}`}><span className="field-label">{label}</span>{children}</label>;
}
