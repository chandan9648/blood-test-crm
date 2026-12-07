'use client';

import { useEffect, useMemo, useState } from "react";
import {
  addDoc, collection, deleteDoc, doc, getDoc, getDocs, onSnapshot, orderBy,
  query, serverTimestamp, setDoc, updateDoc, where
} from "firebase/firestore";
import { onAuthStateChanged, signInWithEmailAndPassword, signOut, User } from "firebase/auth";
import {
  Activity, CalendarDays, CheckCircle2, ChevronDown, ClipboardList, Download,
  FileSpreadsheet, LayoutDashboard, LogOut, Menu, Plus, Search, Settings, TestTube2,
  Users, X, Phone, Pencil, Trash2, Clock3, Upload, RefreshCw
} from "lucide-react";
import * as XLSX from "xlsx";
import { auth, db, firebaseConfigured } from "@/lib/firebase";
import { Client, CRMUser, TestBooking, BookingStatus } from "@/lib/types";
import { formatDate, todayISO } from "@/lib/date";

type Tab = "dashboard" | "clients" | "bookings" | "calendar" | "team";
const emptyClient = { clientName: "", mobile: "", managerUid: "", managerName: "", nonServiceable: false, pinCode: "", callStatus: "A", feedback: "" };
const emptyBooking = { testName: "", bookingDate: todayISO(), bookingTime: "", testDate: todayISO(), testTime: "", completionDate: "", completionTime: "", status: "Pending" as BookingStatus, testDone: false, platform: "HealthAssure", feedback: "" };

export default function CRMApp() {
  const [user, setUser] = useState<User | null>(null);
  const [profile, setProfile] = useState<CRMUser | null>(null);
  const [authLoading, setAuthLoading] = useState(true);
  const [email, setEmail] = useState("");
  const [password, setPassword] = useState("");
  const [loginError, setLoginError] = useState("");
  const [tab, setTab] = useState<Tab>("dashboard");
  const [clients, setClients] = useState<Client[]>([]);
  const [bookings, setBookings] = useState<TestBooking[]>([]);
  const [team, setTeam] = useState<CRMUser[]>([]);
  const [loading, setLoading] = useState(false);
  const [search, setSearch] = useState("");
  const [statusFilter, setStatusFilter] = useState("All");
  const [showClient, setShowClient] = useState(false);
  const [showBooking, setShowBooking] = useState(false);
  const [editingClient, setEditingClient] = useState<Client | null>(null);
  const [selectedClient, setSelectedClient] = useState<Client | null>(null);
  const [clientForm, setClientForm] = useState(emptyClient);
  const [bookingForm, setBookingForm] = useState(emptyBooking);
  const [saving, setSaving] = useState(false);
  const [notice, setNotice] = useState("");

  useEffect(() => onAuthStateChanged(auth, async (u) => {
    setUser(u);
    if (u) {
      try {
        const snap = await getDoc(doc(db, "Admins", u.uid));
        if (snap.exists()) setProfile({ uid: u.uid, ...snap.data() } as CRMUser);
        else setProfile(null);
      } catch { setProfile(null); }
    } else setProfile(null);
    setAuthLoading(false);
  }), []);

  useEffect(() => {
    if (!user || !profile) return;
    setLoading(true);
    const cQuery = profile.role === "admin"
      ? query(collection(db, "clients"), orderBy("createdAt", "desc"))
      : query(collection(db, "clients"), where("managerUid", "==", user.uid));
    const bQuery = profile.role === "admin"
      ? query(collection(db, "testBookings"), orderBy("testDate", "asc"))
      : query(collection(db, "testBookings"), where("createdBy", "==", user.uid));
    const unsubC = onSnapshot(cQuery, s => setClients(s.docs.map(d => ({ id: d.id, ...d.data() } as Client))), e => setNotice(e.message));
    const unsubB = onSnapshot(bQuery, s => { setBookings(s.docs.map(d => ({ id: d.id, ...d.data() } as TestBooking))); setLoading(false); }, e => { setNotice(e.message); setLoading(false); });
    const unsubT = profile.role === "admin"
      ? onSnapshot(collection(db, "Admins"), s => setTeam(s.docs.map(d => ({ uid: d.id, ...d.data() } as CRMUser))))
      : () => {};
    return () => { unsubC(); unsubB(); unsubT(); };
  }, [user, profile]);

  const isAdmin = profile?.role === "admin";
  const filteredClients = useMemo(() => clients.filter(c => {
    const q = search.toLowerCase();
    return `${c.clientName} ${c.mobile} ${c.pinCode} ${c.managerName}`.toLowerCase().includes(q);
  }), [clients, search]);
  const filteredBookings = useMemo(() => bookings.filter(b => {
    const q = search.toLowerCase();
    return `${b.clientName} ${b.testName} ${b.platform}`.toLowerCase().includes(q) && (statusFilter === "All" || b.status === statusFilter);
  }), [bookings, search, statusFilter]);
  const pending = bookings.filter(b => b.status === "Pending" || b.status === "Rescheduled").length;
  const completed = bookings.filter(b => b.status === "Completed").length;
  const today = bookings.filter(b => b.testDate === todayISO()).length;

  async function login(e: React.FormEvent) {
    e.preventDefault(); setLoginError("");
    try { await signInWithEmailAndPassword(auth, email, password); }
    catch { setLoginError("Login failed. Check your email and password, and confirm your Firebase user is enabled."); }
  }
  async function saveClient(e: React.FormEvent) {
    e.preventDefault(); if (!user || !profile) return;
    setSaving(true);
    try {
      const manager = team.find(t => t.uid === clientForm.managerUid);
      const payload = { ...clientForm, managerName: manager?.name || (isAdmin ? "Unassigned" : profile.name), managerUid: isAdmin ? (clientForm.managerUid || "") : user.uid, updatedAt: new Date().toISOString() };
      if (editingClient) await updateDoc(doc(db, "clients", editingClient.id), payload);
      else await addDoc(collection(db, "clients"), { ...payload, createdAt: new Date().toISOString() });
      setShowClient(false); setEditingClient(null); setClientForm(emptyClient); setNotice("Client saved successfully.");
    } catch (e) { setNotice("Could not save client: " + (e as Error).message); }
    setSaving(false);
  }
  async function saveBooking(e: React.FormEvent) {
    e.preventDefault(); if (!user || !selectedClient) return;
    setSaving(true);
    try {
      const payload = { ...bookingForm, clientId: selectedClient.id, clientName: selectedClient.clientName, createdBy: user.uid, updatedAt: new Date().toISOString() };
      await addDoc(collection(db, "testBookings"), { ...payload, createdAt: new Date().toISOString() });
      setShowBooking(false); setBookingForm(emptyBooking); setNotice("Blood test booking added.");
    } catch (e) { setNotice("Could not save booking: " + (e as Error).message); }
    setSaving(false);
  }
  async function changeBooking(b: TestBooking, patch: Partial<TestBooking>) {
    try { await updateDoc(doc(db, "testBookings", b.id), { ...patch, updatedAt: new Date().toISOString() }); }
    catch (e) { setNotice("Update failed: " + (e as Error).message); }
  }
  async function removeClient(c: Client) {
    if (!confirm(`Delete ${c.clientName}? This does not automatically delete booking history.`)) return;
    await deleteDoc(doc(db, "clients", c.id)); setNotice("Client deleted.");
  }
  function openEdit(c: Client) {
    setEditingClient(c);
    setClientForm({ clientName: c.clientName, mobile: c.mobile, managerUid: c.managerUid || "", managerName: c.managerName || "", nonServiceable: c.nonServiceable || false, pinCode: c.pinCode || "", callStatus: c.callStatus || "A", feedback: c.feedback || "" });
    setShowClient(true);
  }
  function exportRows(rows: object[], filename: string) {
    const ws = XLSX.utils.json_to_sheet(rows);
    const wb = XLSX.utils.book_new(); XLSX.utils.book_append_sheet(wb, ws, "Data"); XLSX.writeFile(wb, filename);
  }
  async function importClients(file?: File) {
    if (!file || !user || !profile) return;
    const data = await file.arrayBuffer(); const wb = XLSX.read(data); const rows = XLSX.utils.sheet_to_json<Record<string, unknown>>(wb.Sheets[wb.SheetNames[0]]);
    let count = 0;
    for (const r of rows) {
      const name = String(r["Client Name"] || r["clientName"] || r["Client"] || "").trim();
      const mobile = String(r["Client Mobile"] || r["Mobile"] || r["mobile"] || "").trim();
      if (!name || !mobile) continue;
      const managerName = String(r["manager"] || r["Manager Name"] || profile.name || "");
      const manager = team.find(t => t.name.toLowerCase() === managerName.toLowerCase());
      await addDoc(collection(db, "clients"), { ...emptyClient, clientName: name, mobile, pinCode: String(r["Current Pi"] || r["PIN"] || ""), managerName, managerUid: manager?.uid || (isAdmin ? "" : user.uid), nonServiceable: String(r["Non serviceable"] || "").toLowerCase() === "yes", callStatus: String(r["Call Status"] || "A"), feedback: String(r["feedback"] || ""), createdAt: new Date().toISOString(), updatedAt: new Date().toISOString() });
      count++;
    }
    setNotice(`${count} client rows imported. Import bookings separately from the Bookings tab if needed.`);
  }
  if (authLoading) return <div className="center-screen"><div className="spinner" />Loading CareTrack…</div>;
  if (!firebaseConfigured) return <SetupScreen />;
  if (!user) return <div className="login-wrap"><div className="login-card"><div className="brand-mark"><Activity size={26}/></div><p className="eyebrow">CLIENT & LAB BOOKING MANAGEMENT</p><h1>Welcome to CareTrack</h1><p className="muted">Sign in to manage clients, blood tests and follow-ups.</p><form onSubmit={login} className="stack"><label>Email address<input type="email" required value={email} onChange={e=>setEmail(e.target.value)} placeholder="you@company.com"/></label><label>Password<input type="password" required value={password} onChange={e=>setPassword(e.target.value)} placeholder="Your password"/></label>{loginError && <p className="error">{loginError}</p>}<button className="primary full">Sign in</button></form><p className="tiny muted">Accounts are created by your CRM administrator in Firebase Authentication.</p></div></div>;
  if (!profile) return <div className="center-screen"><div className="login-card"><h2>Profile not configured</h2><p className="muted">Your Firebase Auth account exists, but no matching Admins/{user.uid} profile was found. Ask your administrator to create the user profile with role admin or manager.</p><button className="secondary" onClick={()=>signOut(auth)}>Sign out</button></div></div>;

  const nav = [{ id:"dashboard" as Tab, label:"Dashboard", icon:LayoutDashboard },{ id:"clients" as Tab, label:"Clients", icon:Users },{ id:"bookings" as Tab, label:"Blood Tests", icon:TestTube2 },{ id:"calendar" as Tab, label:"Schedule", icon:CalendarDays }, ...(isAdmin ? [{ id:"team" as Tab, label:"Team", icon:ClipboardList }] : [])];
  return <div className="app-shell">
    <aside className="sidebar"><div className="logo-row"><div className="brand-mark small"><Activity size={20}/></div><div><b>CareTrack</b><small>CRM WORKSPACE</small></div></div><div className="nav-label">WORKSPACE</div>{nav.map(n=><button key={n.id} className={`nav-item ${tab===n.id?"active":""}`} onClick={()=>setTab(n.id)}><n.icon size={18}/>{n.label}</button>)}<div className="sidebar-bottom"><div className="profile-mini"><div className="avatar">{(profile.name||profile.email).slice(0,1).toUpperCase()}</div><div><b>{profile.name || profile.email}</b><small>{profile.role}</small></div></div><button className="nav-item" onClick={()=>signOut(auth)}><LogOut size={18}/>Sign out</button></div></aside>
    <main className="main-area"><header className="topbar"><div><p className="eyebrow">CARETRACK / {tab.toUpperCase()}</p><h1>{tab==="dashboard"?"Dashboard":tab==="clients"?"Client Management":tab==="bookings"?"Blood Test Bookings":tab==="calendar"?"Booking Schedule":"Team Management"}</h1></div><div className="top-actions"><span className="role-pill">{isAdmin?"Administrator":"Manager"}</span><div className="avatar">{(profile.name||"U").slice(0,1).toUpperCase()}</div></div></header>
      {notice && <div className="notice"><span>{notice}</span><button onClick={()=>setNotice("")}><X size={16}/></button></div>}
      {tab==="dashboard" && <section className="page-content">
        <div className="welcome-row"><div><h2>Good day, {profile.name?.split(" ")[0] || "there"} 👋</h2><p className="muted">Here’s what’s happening with your client bookings.</p></div><button className="primary" onClick={()=>{setEditingClient(null);setClientForm({...emptyClient,managerUid:isAdmin?"":user.uid});setShowClient(true)}}><Plus size={17}/> Add client</button></div>
        <div className="stats-grid"><Stat icon={Users} label="Total Clients" value={clients.length} tint="teal"/><Stat icon={CalendarDays} label="Today's Tests" value={today} tint="blue"/><Stat icon={Clock3} label="Pending Tests" value={pending} tint="amber"/><Stat icon={CheckCircle2} label="Completed Tests" value={completed} tint="green"/></div>
        <div className="two-col"><div className="panel"><div className="panel-head"><div><h3>Recent bookings</h3><p className="muted">Latest client test activity</p></div><button className="text-btn" onClick={()=>setTab("bookings")}>View all</button></div><BookingTable rows={[...bookings].sort((a,b)=>(b.createdAt||"").localeCompare(a.createdAt||"")).slice(0,6)} onStatus={changeBooking}/></div><div className="panel"><div className="panel-head"><div><h3>Upcoming schedule</h3><p className="muted">Next scheduled tests</p></div></div>{bookings.filter(b=>b.testDate>=todayISO()&&b.status!=="Cancelled").sort((a,b)=>a.testDate.localeCompare(b.testDate)).slice(0,6).map(b=><div className="schedule-row" key={b.id}><div className="date-chip"><b>{new Date(b.testDate+"T00:00:00").getDate()}</b><small>{new Date(b.testDate+"T00:00:00").toLocaleDateString("en-IN",{month:"short"})}</small></div><div className="grow"><b>{b.testName}</b><small>{b.clientName}</small></div><span className="muted tiny">{b.testTime || "Time N/A"}</span></div>)}{!bookings.length&&<Empty text="No upcoming bookings yet."/>}</div></div>
      </section>}
      {tab==="clients" && <section className="page-content"><div className="toolbar"><div className="searchbox"><Search size={17}/><input placeholder="Search name, mobile, PIN or manager…" value={search} onChange={e=>setSearch(e.target.value)}/></div><div className="toolbar-actions"><label className="secondary file-btn"><Upload size={16}/> Import Excel<input type="file" accept=".xlsx,.xls,.csv" hidden onChange={e=>importClients(e.target.files?.[0])}/></label><button className="secondary" onClick={()=>exportRows(filteredClients.map(({id,...r})=>r),"clients.xlsx")}><Download size={16}/> Export</button><button className="primary" onClick={()=>{setEditingClient(null);setClientForm({...emptyClient,managerUid:isAdmin?"":user.uid});setShowClient(true)}}><Plus size={17}/> Add client</button></div></div><div className="panel"><div className="table-wrap"><table><thead><tr><th>Client</th><th>Mobile</th><th>Manager</th><th>PIN code</th><th>Serviceability</th><th>Bookings</th><th>Call status</th><th>Actions</th></tr></thead><tbody>{filteredClients.map(c=><tr key={c.id}><td><b>{c.clientName}</b><small className="cell-sub">{c.feedback || "No feedback"}</small></td><td>{c.mobile}</td><td>{c.managerName||"Unassigned"}</td><td>{c.pinCode||"—"}</td><td><span className={`status ${c.nonServiceable?"cancelled":"completed"}`}>{c.nonServiceable?"Non-serviceable":"Serviceable"}</span></td><td>{bookings.filter(b=>b.clientId===c.id).length}</td><td>{c.callStatus||"—"}</td><td><div className="action-row"><button title="View bookings" onClick={()=>{setSelectedClient(c);setTab("bookings");setSearch(c.clientName)}}><ClipboardList size={16}/></button><button title="Edit" onClick={()=>openEdit(c)}><Pencil size={16}/></button><button title="Delete" onClick={()=>removeClient(c)}><Trash2 size={16}/></button></div></td></tr>)}</tbody></table>{!filteredClients.length&&<Empty text="No clients found. Add a client or import your Excel sheet."/>}</div></div></section>}
      {tab==="bookings" && <section className="page-content"><div className="toolbar"><div className="searchbox"><Search size={17}/><input placeholder="Search client, test or platform…" value={search} onChange={e=>setSearch(e.target.value)}/></div><div className="toolbar-actions"><select value={statusFilter} onChange={e=>setStatusFilter(e.target.value)}><option>All</option><option>Pending</option><option>Completed</option><option>Cancelled</option><option>Rescheduled</option></select><button className="secondary" onClick={()=>exportRows(filteredBookings,"blood-test-bookings.xlsx")}><Download size={16}/> Export</button><button className="primary" onClick={()=>{setSelectedClient(clients[0]||null);setShowBooking(true)}}><Plus size={17}/> New booking</button></div></div>{selectedClient&&<div className="selected-banner">Showing / booking for <b>{selectedClient.clientName}</b><button onClick={()=>setSelectedClient(null)}>Clear selection</button></div>}<div className="panel"><BookingTable rows={filteredBookings.filter(b=>!selectedClient||b.clientId===selectedClient.id)} onStatus={changeBooking} detailed/></div></section>}
      {tab==="calendar" && <section className="page-content"><div className="panel"><div className="panel-head"><div><h3>Upcoming test schedule</h3><p className="muted">Sorted by scheduled test date and time</p></div></div>{[...bookings].filter(b=>b.status!=="Cancelled").sort((a,b)=>(a.testDate+a.testTime).localeCompare(b.testDate+b.testTime)).map(b=><div className="calendar-item" key={b.id}><div className="calendar-date"><b>{formatDate(b.testDate)}</b><small>{b.testTime||"Time not set"}</small></div><div className="grow"><b>{b.testName}</b><small>{b.clientName} · {b.platform}</small></div><Status status={b.status}/></div>)}{!bookings.length&&<Empty text="No bookings scheduled."/>}</div></section>}
      {tab==="team" && isAdmin && <section className="page-content"><div className="panel"><div className="panel-head"><div><h3>CRM users</h3><p className="muted">Create accounts in Firebase Authentication, then add their profile document.</p></div></div><table><thead><tr><th>Name</th><th>Email</th><th>Role</th><th>Status</th><th>User ID</th></tr></thead><tbody>{team.map(t=><tr key={t.uid}><td><b>{t.name||"—"}</b></td><td>{t.email}</td><td><span className="role-pill">{t.role}</span></td><td>{t.active===false?"Inactive":"Active"}</td><td className="mono">{t.uid}</td></tr>)}</tbody></table></div></section>}
    </main>
    {showClient&&<Modal title={editingClient?"Edit client":"Add new client"} close={()=>setShowClient(false)}><form className="form-grid" onSubmit={saveClient}><Field label="Client name"><input required value={clientForm.clientName} onChange={e=>setClientForm({...clientForm,clientName:e.target.value})}/></Field><Field label="Mobile number"><input required inputMode="numeric" pattern="[0-9+ -]{8,15}" value={clientForm.mobile} onChange={e=>setClientForm({...clientForm,mobile:e.target.value})}/></Field><Field label="Current PIN code"><input inputMode="numeric" value={clientForm.pinCode} onChange={e=>setClientForm({...clientForm,pinCode:e.target.value})}/></Field><Field label="Call status"><select value={clientForm.callStatus} onChange={e=>setClientForm({...clientForm,callStatus:e.target.value})}><option>A</option><option>N/A</option><option>Busy</option><option>Call back</option><option>Not reachable</option></select></Field>{isAdmin&&<Field label="Assign manager"><select value={clientForm.managerUid} onChange={e=>setClientForm({...clientForm,managerUid:e.target.value})}><option value="">Unassigned</option>{team.filter(t=>t.role==="manager"&&t.active!==false).map(t=><option key={t.uid} value={t.uid}>{t.name}</option>)}</select></Field>}<Field label="Feedback" wide><textarea rows={3} value={clientForm.feedback} onChange={e=>setClientForm({...clientForm,feedback:e.target.value})}/></Field><label className="check-field"><input type="checkbox" checked={clientForm.nonServiceable} onChange={e=>setClientForm({...clientForm,nonServiceable:e.target.checked})}/> Mark as non-serviceable</label><div className="modal-actions"><button type="button" className="secondary" onClick={()=>setShowClient(false)}>Cancel</button><button className="primary" disabled={saving}>{saving?"Saving…":"Save client"}</button></div></form></Modal>}
    {showBooking&&<Modal title="Add blood test booking" close={()=>setShowBooking(false)}><form className="form-grid" onSubmit={saveBooking}><Field label="Select client" wide><select required value={selectedClient?.id||""} onChange={e=>setSelectedClient(clients.find(c=>c.id===e.target.value)||null)}><option value="">Choose a client</option>{clients.map(c=><option key={c.id} value={c.id}>{c.clientName} — {c.mobile}</option>)}</select></Field><Field label="Blood test name"><input required placeholder="e.g. CBC Blood Test" value={bookingForm.testName} onChange={e=>setBookingForm({...bookingForm,testName:e.target.value})}/></Field><Field label="Test platform"><input value={bookingForm.platform} onChange={e=>setBookingForm({...bookingForm,platform:e.target.value})}/></Field><Field label="Booking date"><input type="date" required value={bookingForm.bookingDate} onChange={e=>setBookingForm({...bookingForm,bookingDate:e.target.value})}/></Field><Field label="Booking time"><input type="time" value={bookingForm.bookingTime} onChange={e=>setBookingForm({...bookingForm,bookingTime:e.target.value})}/></Field><Field label="Test date"><input type="date" required value={bookingForm.testDate} onChange={e=>setBookingForm({...bookingForm,testDate:e.target.value})}/></Field><Field label="Test time"><input type="time" value={bookingForm.testTime} onChange={e=>setBookingForm({...bookingForm,testTime:e.target.value})}/></Field><Field label="Completion date"><input type="date" value={bookingForm.completionDate} onChange={e=>setBookingForm({...bookingForm,completionDate:e.target.value})}/></Field><Field label="Completion time"><input type="time" value={bookingForm.completionTime} onChange={e=>setBookingForm({...bookingForm,completionTime:e.target.value})}/></Field><Field label="Status"><select value={bookingForm.status} onChange={e=>setBookingForm({...bookingForm,status:e.target.value as BookingStatus,testDone:e.target.value==="Completed"})}><option>Pending</option><option>Completed</option><option>Cancelled</option><option>Rescheduled</option></select></Field><Field label="Test done"><select value={bookingForm.testDone?"Yes":"No"} onChange={e=>setBookingForm({...bookingForm,testDone:e.target.value==="Yes"})}><option>No</option><option>Yes</option></select></Field><Field label="Feedback" wide><textarea rows={2} value={bookingForm.feedback} onChange={e=>setBookingForm({...bookingForm,feedback:e.target.value})}/></Field><div className="modal-actions"><button type="button" className="secondary" onClick={()=>setShowBooking(false)}>Cancel</button><button className="primary" disabled={saving||!selectedClient}>{saving?"Saving…":"Save booking"}</button></div></form></Modal>}
  </div>;
}

function SetupScreen(){return <div className="center-screen"><div className="login-card"><div className="brand-mark"><Activity/></div><h1>Connect Firebase</h1><p className="muted">Create <code>.env.local</code> from <code>.env.local.example</code>, add your Firebase Web App config, then restart the dev server.</p><ol className="setup-list"><li>Create a Firebase project.</li><li>Enable Authentication → Email/Password.</li><li>Create a Cloud Firestore database.</li><li>Copy the web app config into <code>.env.local</code>.</li><li>Deploy the Firestore rules included in this project.</li></ol></div></div>}
function Stat({icon:Icon,label,value,tint}:{icon:React.ElementType,label:string,value:number,tint:string}){return <div className="stat-card"><div className={`stat-icon ${tint}`}><Icon size={20}/></div><div><small>{label}</small><strong>{value}</strong></div></div>}
function Status({status}:{status:BookingStatus}){return <span className={`status ${status.toLowerCase()}`}>{status}</span>}
function BookingTable({rows,onStatus,detailed=false}:{rows:TestBooking[],onStatus:(b:TestBooking,p:Partial<TestBooking>)=>void,detailed?:boolean}){return <div className="table-wrap"><table><thead><tr><th>Client / Test</th><th>Booking date & time</th><th>Test date & time</th><th>Platform</th><th>Status</th>{detailed&&<th>Completion</th>}</tr></thead><tbody>{rows.map(b=><tr key={b.id}><td><b>{b.clientName}</b><small className="cell-sub">{b.testName}</small></td><td>{formatDate(b.bookingDate)}<small className="cell-sub">{b.bookingTime||"—"}</small></td><td>{formatDate(b.testDate)}<small className="cell-sub">{b.testTime||"—"}</small></td><td>{b.platform||"—"}</td><td><select className="status-select" value={b.status} onChange={e=>onStatus(b,{status:e.target.value as BookingStatus,testDone:e.target.value==="Completed"})}><option>Pending</option><option>Completed</option><option>Cancelled</option><option>Rescheduled</option></select></td>{detailed&&<td>{b.completionDate?`${formatDate(b.completionDate)} ${b.completionTime||""}`:"—"}</td>}</tr>)}</tbody></table>{!rows.length&&<Empty text="No blood test bookings found."/>}</div>}
function Empty({text}:{text:string}){return <div className="empty-state"><TestTube2 size={24}/><p>{text}</p></div>}
function Modal({title,close,children}:{title:string,close:()=>void,children:React.ReactNode}){return <div className="modal-backdrop" onMouseDown={e=>{if(e.target===e.currentTarget)close()}}><div className="modal"><div className="modal-head"><h2>{title}</h2><button onClick={close}><X/></button></div>{children}</div></div>}
function Field({label,wide=false,children}:{label:string,wide?:boolean,children:React.ReactNode}){return <label className={`field ${wide?"wide":""}`}>{label}{children}</label>}
