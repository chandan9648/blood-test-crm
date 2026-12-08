'use client';

import { useEffect, useMemo, useState } from "react";
import { collection, doc, writeBatch } from "firebase/firestore";
import Icon from "@/components/Icon";
import * as XLSX from "xlsx";
import { db } from "@/lib/firebase";
import { Agent, CALL_STATUSES, Client, CRMUser, PACKAGES, TestBooking } from "@/lib/types";
import { DateOrder, keyOf, normMobile, ParsedRow, parseSheet, similar, TEMPLATE_HEADERS } from "@/lib/uploadParser";

type Props = {
  uid: string; profile: CRMUser; isAdmin: boolean;
  clients: Client[]; bookings: TestBooking[]; team: CRMUser[]; agents: Agent[];
  onDone: (msg: string) => void;
};
/* ------------------------------------------------------------------ */
export default function UploadPage({ uid, profile, isAdmin, clients, bookings, agents, onDone }: Props) {
  const [fileName, setFileName] = useState("");
  const [wb, setWb] = useState<XLSX.WorkBook | null>(null);
  const [sheet, setSheet] = useState("");
  const [dateOrder, setDateOrder] = useState<DateOrder>("dmy");
  const [agentMap, setAgentMap] = useState<Record<string, string>>({});
  const [onlyIssues, setOnlyIssues] = useState(false);
  const [dragging, setDragging] = useState(false);
  const [importing, setImporting] = useState(false);
  const [progress, setProgress] = useState("");
  const [result, setResult] = useState("");
  const [error, setError] = useState("");

  async function loadFile(file?: File) {
    if (!file) return;
    setError(""); setResult(""); setAgentMap({});
    try {
      const book = XLSX.read(await file.arrayBuffer());
      setWb(book); setSheet(book.SheetNames[0]); setFileName(file.name);
    } catch { setError("Could not read this file. Please upload a valid .xlsx, .xls or .csv file."); }
  }

  /* ---------- parse ---------- */
  const { rows, columns, unknownCols } = useMemo(() => wb && sheet ? parseSheet(wb.Sheets[sheet], clients, bookings, dateOrder) : { rows: [] as ParsedRow[], columns: [] as string[], unknownCols: [] as string[] }, [wb, sheet, clients, bookings, dateOrder]);

  /* ---------- agent mapping (sheet name → existing agent / new / blank) ---------- */
  const sheetAgents = useMemo(() => {
    const m = new Map<string, { key: string; name: string; count: number }>();
    rows.filter(r => !r.error && r.agentKey).forEach(r => { const e = m.get(r.agentKey); if (e) e.count++; else m.set(r.agentKey, { key: r.agentKey, name: r.agentRaw, count: 1 }); });
    return [...m.values()].sort((a, b) => b.count - a.count);
  }, [rows]);

  useEffect(() => {
    // Suggest a mapping for names not yet mapped: exact agent → similar agent → similar (more frequent) sheet name → new.
    setAgentMap(prev => {
      const next = { ...prev };
      for (const sa of sheetAgents) {
        if (next[sa.key]) continue;
        const exact = agents.find(a => keyOf(a.name) === sa.key);
        if (exact) { next[sa.key] = `agent:${exact.id}`; continue; }
        const close = sa.key.length >= 4 ? agents.map(a => ({ a, s: similar(keyOf(a.name), sa.key) })).sort((x, y) => y.s - x.s)[0] : undefined;
        if (close && close.s >= 0.65) { next[sa.key] = `agent:${close.a.id}`; continue; }
        const twin = sa.key.length >= 4 ? sheetAgents.find(o => o.key !== sa.key && o.count >= sa.count && o.key.length >= 4 && similar(o.key, sa.key) >= 0.65) : undefined;
        next[sa.key] = twin ? `new:${twin.key}` : `new:${sa.key}`;
      }
      return next;
    });
  }, [sheetAgents, agents]);

  const valid = rows.filter(r => !r.error);
  const newClientKeys = new Set(valid.filter(r => r.clientState === "new").map(r => r.clientKey));
  const newAgentKeys = new Set(Object.entries(agentMap).filter(([k, v]) => v.startsWith("new:") && sheetAgents.some(s => s.key === k)).map(([, v]) => v.slice(4)));
  const stats = {
    total: rows.length,
    newClients: newClientKeys.size,
    existing: new Set(valid.filter(r => r.clientState === "existing").map(r => r.clientKey)).size,
    tests: valid.filter(r => r.testState === "new").length,
    duplicates: valid.filter(r => r.testState === "duplicate").length,
    errors: rows.filter(r => r.error).length,
    warnings: valid.filter(r => r.warnings.length).length,
  };
  const shown = onlyIssues ? rows.filter(r => r.error || r.warnings.length || r.testState === "duplicate") : rows;

  /* ---------- import ---------- */
  async function runImport() {
    if (!valid.length) return;
    setImporting(true); setError(""); setResult("");
    try {
      const now = new Date().toISOString();
      const ops: ((b: ReturnType<typeof writeBatch>) => void)[] = [];

      // agents
      const newAgentIds = new Map<string, string>();
      const agentOf = (key: string): { id: string; name: string } => {
        if (!key) return { id: "", name: "" };
        const target = agentMap[key] || `new:${key}`;
        if (target === "none") return { id: "", name: "" };
        if (target.startsWith("agent:")) { const a = agents.find(x => x.id === target.slice(6)); return { id: a?.id || "", name: a?.name || "" }; }
        const nk = target.slice(4);
        const display = sheetAgents.find(s => s.key === nk)?.name || nk;
        if (!isAdmin) return { id: "", name: display };
        if (!newAgentIds.has(nk)) {
          const ref = doc(collection(db, "agents")); newAgentIds.set(nk, ref.id);
          ops.push(b => b.set(ref, { name: display, mobile: "", email: "", area: "", notes: "Created from Excel upload", active: true, createdAt: now, updatedAt: now }));
        }
        return { id: newAgentIds.get(nk)!, name: display };
      };

      // clients: merge all rows of the same client (first non-blank value wins; feedback is combined)
      const clientIdByKey = new Map(clients.map(c => [`${normMobile(c.mobile)}|${keyOf(c.clientName)}`, c.id]));
      const groups = new Map<string, ParsedRow[]>();
      valid.filter(r => newClientKeys.has(r.clientKey)).forEach(r => { const l = groups.get(r.clientKey) || []; l.push(r); groups.set(r.clientKey, l); });
      for (const [key, list] of groups) {
        const first = <K extends keyof ParsedRow>(k: K) => list.map(r => r[k]).find(v => v !== "" && v !== undefined) ?? "";
        const lastCall = [...list].reverse().find(r => r.callStatus)?.callStatus || "";
        const feedback = [...new Set(list.map(r => r.feedback).filter(Boolean))].join(" | ");
        const ag = agentOf(String(first("agentKey")));
        const ref = doc(collection(db, "clients")); clientIdByKey.set(key, ref.id);
        const data = {
          clientName: list[0].clientName, mobile: list[0].mobile, pinCode: String(first("pinCode")), nonServiceable: list.some(r => r.nonServiceable),
          callStatus: lastCall, feedback, package: String(first("pkg")), agentId: ag.id, agentName: ag.name,
          managerUid: isAdmin ? "" : uid, managerName: isAdmin ? "Unassigned" : profile.name, createdAt: now, updatedAt: now,
        };
        ops.push(b => b.set(ref, data));
      }

      // tests
      for (const r of valid) {
        if (r.testState !== "new") continue;
        const clientId = clientIdByKey.get(r.clientKey); if (!clientId) continue;
        const data = {
          clientId, clientName: r.clientName, testType: r.testType, testName: r.testName, platform: r.platform,
          bookingDate: r.bookingDate, bookingTime: r.bookingTime, testDate: r.testDate, testTime: r.testTime,
          completionDate: r.completionDate, completionTime: r.completionTime, status: r.status, testDone: r.testDone,
          feedback: r.testFeedback, createdBy: uid, createdAt: now, updatedAt: now,
        };
        ops.push(b => b.set(doc(collection(db, "testBookings")), data));
      }

      for (let i = 0; i < ops.length; i += 400) {
        setProgress(`Uploading ${Math.min(i + 400, ops.length)} / ${ops.length}…`);
        const batch = writeBatch(db); ops.slice(i, i + 400).forEach(op => op(batch)); await batch.commit();
      }
      const msg = `Upload complete: ${stats.newClients} new client${stats.newClients === 1 ? "" : "s"}, ${stats.tests} test${stats.tests === 1 ? "" : "s"}${newAgentIds.size ? ` and ${newAgentIds.size} new agent${newAgentIds.size === 1 ? "" : "s"}` : ""} added.`;
      setResult(msg); onDone(msg); setWb(null); setFileName(""); setAgentMap({});
    } catch (e) { setError("Upload failed: " + (e as Error).message); }
    setProgress(""); setImporting(false);
  }

  /* ---------- template ---------- */
  function downloadTemplate() {
    const ag1 = agents[0]?.name || "Meenu Bisht", ag2 = agents[1]?.name || "SK";
    const rowsAoa: string[][] = [
      TEMPLATE_HEADERS,
      ["1", "Ramesh Kumar", "9876543210", ag1, "", "110007", "tele gp", "05/12/2026", "10:30", "06/12/2026", "13:00", "completed", "yes", "HealthAssure", "A", ""],
      ["2", "Ramesh Kumar", "9876543210", ag1, "", "110007", "cbc blood test", "08/12/2026", "9:00 AM", "", "", "", "", "HealthAssure", "A", "Fasting required"],
      ["3", "Sita Devi", "9123456780", ag2, "", "700131", "Package 1 - 560", "07/12/2026", "8:00 AM", "", "", "", "", "Practo", "A", ""],
      ["4", "Mohan Lal", "9988776655", ag2, "Non serviceable", "", "", "", "", "", "", "", "", "", "N/A", "call back monday"],
    ];
    const ws = XLSX.utils.aoa_to_sheet(rowsAoa);
    // Keep every cell as text so dates like 26/10/2026 stay exactly as typed.
    for (let r = 0; r < 501; r++) for (let c = 0; c < TEMPLATE_HEADERS.length; c++) {
      const ref = XLSX.utils.encode_cell({ r, c });
      if (!ws[ref]) ws[ref] = { t: "s", v: "" };
      ws[ref].z = "@";
    }
    ws["!ref"] = XLSX.utils.encode_range({ s: { r: 0, c: 0 }, e: { r: 500, c: TEMPLATE_HEADERS.length - 1 } });
    ws["!cols"] = [6, 26, 15, 14, 15, 14, 22, 16, 16, 18, 15, 14, 18, 15, 12, 36].map(wch => ({ wch }));
    ws["!autofilter"] = { ref: `A1:${XLSX.utils.encode_col(TEMPLATE_HEADERS.length - 1)}1` };

    const guide = XLSX.utils.aoa_to_sheet([
      ["Column", "What to enter", "Allowed / example values"],
      ["S.no", "Serial number (optional, ignored on upload)", "1, 2, 3…"],
      ["Client Name", "Required", "Ramesh Kumar"],
      ["Client Mobile no", "Required – 10 digits (+91 / leading 0 removed automatically)", "9876543210"],
      ["Manager", "Agent name. Matched with the Agents list; new names can be mapped or created during upload", [ag1, ag2].join(", ")],
      ["Non serviceable", "Leave blank if serviceable", "Non serviceable"],
      ["Current Pincode", "6-digit PIN (blank if not known)", "110007"],
      ["Blood Test / Tele Consult", "Service booked. Sets test type and package", "tele gp · cbc blood test · cbc · Package 1 - 560 … Package 5"],
      ["Test Booking Date", "DD/MM/YYYY", "05/12/2026"],
      ["Test Booking Timing", "24h or AM/PM", "10:30 · 8:30 AM"],
      ["Test Date Completed", "DD/MM/YYYY (date the test/consultation happened). Write 'cancel' if cancelled", "06/12/2026 · cancel"],
      ["Test Done Timing", "24h or AM/PM", "13:00"],
      ["Status", "Test status", "completed · pending · scheduled · report pending · cancel · rescheduled"],
      ["Test Done By Clients", "yes / no", "yes"],
      ["Test Platform", "Lab / platform", "HealthAssure · Practo"],
      ["Call Status", "A = Answered, N/A = Not Answered", "A · N/A · Busy · Call back · Not reachable · Not interested"],
      ["Feedback", "Any remarks", "call back monday"],
      [],
      ["Notes"],
      ["• One row = one client + one test. For a 2nd / 3rd test of the same client, add another row with the same name and mobile."],
      ["• Same mobile with a different name (family members) creates separate clients."],
      ["• Any cell left blank stays blank in the CRM."],
      ["• Uploading the same sheet again will not create duplicate clients or tests."],
    ]);
    guide["!cols"] = [{ wch: 26 }, { wch: 70 }, { wch: 60 }];

    const lists = XLSX.utils.aoa_to_sheet([
      ["Agents (Manager)", "Packages", "Services", "Call Status", "Status", "Platform"],
      ...Array.from({ length: Math.max(agents.length || 2, PACKAGES.length + 2, CALL_STATUSES.length) }, (_, i) => [
        (agents.length ? agents.map(a => a.name) : [ag1, ag2])[i] || "",
        PACKAGES[i] || "",
        ["tele gp", "cbc blood test", ...PACKAGES.slice(1).map(p => `${p} - 560`)][i] || "",
        ["A", "N/A", "Busy", "Call back", "Not reachable", "Not interested"][i] || "",
        ["completed", "pending", "report pending", "cancel", "rescheduled"][i] || "",
        ["HealthAssure", "Practo"][i] || "",
      ]),
    ]);
    lists["!cols"] = [22, 14, 22, 16, 16, 16].map(wch => ({ wch }));

    const book = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(book, ws, "Clients & Tests");
    XLSX.utils.book_append_sheet(book, guide, "How to fill");
    XLSX.utils.book_append_sheet(book, lists, "Allowed values");
    XLSX.writeFile(book, "CareTrack-Blood-TeleGP-template.xlsx");
  }

  const fieldLabel: Record<string, string> = { clientName: "Client Name", mobile: "Mobile", agent: "Manager/Agent", nonServiceable: "Non serviceable", pinCode: "Pincode", service: "Blood Test / Tele Consult", package: "Package", testType: "Test type", bookingDate: "Booking date", bookingTime: "Booking time", doneDate: "Date completed", doneTime: "Done timing", status: "Status", testDone: "Test done", platform: "Platform", callStatus: "Call status", feedback: "Feedback" };

  return <section className="page-content">
    {!wb && <div className="panel upload-panel">
      <label className={`dropzone ${dragging ? "drag" : ""}`}
        onDragOver={e => { e.preventDefault(); setDragging(true); }} onDragLeave={() => setDragging(false)}
        onDrop={e => { e.preventDefault(); setDragging(false); loadFile(e.dataTransfer.files?.[0]); }}>
        <div className="drop-icon"><Icon name="table_view" size={30} /></div>
        <b>Drag & drop your Excel sheet here</b>
        <span className="muted">or click to browse · .xlsx, .xls, .csv</span>
        <span className="primary"><Icon name="upload" size={16} /> Choose file</span>
        <input type="file" accept=".xlsx,.xls,.csv" hidden onChange={e => { loadFile(e.target.files?.[0]); e.target.value = ""; }} />
      </label>
      <div className="upload-help">
        <div className="panel-head"><div><h3>Blood Test & Tele GP sheet</h3><p className="muted">Same columns as your working sheet</p></div><button className="primary" onClick={downloadTemplate}><Icon name="download" size={16} /> Download template</button></div>
        <div className="tpl-cols">{TEMPLATE_HEADERS.map(h => <span key={h} className={h === "Client Name" || h === "Client Mobile no" ? "req" : ""}>{h}</span>)}</div>
        <ul>
          <li><b>Required:</b> Client Name and Client Mobile no (10 digits). Everything else is optional — blank cells stay blank.</li>
          <li><b>Blood Test / Tele Consult:</b> “tele gp” → Tele GP · “cbc …” → Blood Test + CBC package · “Package 1 - 560” → Blood Test + Package 1.</li>
          <li><b>Manager</b> becomes the client&apos;s agent. Spelling differences (e.g. “Meenu Bhist”) can be mapped to one agent before uploading.</li>
          <li><b>Call Status:</b> A → Answered, N/A → Not Answered. Other text is kept in Feedback.</li>
          <li>Several rows with the same name + mobile = one client with several tests. Re-uploading the same sheet does not create duplicates.</li>
        </ul>
      </div>
    </div>}

    {error && <div className="notice error-notice"><span><Icon name="warning" size={15} /> {error}</span><button onClick={() => setError("")}><Icon name="close" size={16} /></button></div>}
    {result && <div className="notice"><span><Icon name="check_circle" size={15} /> {result}</span><button onClick={() => setResult("")}><Icon name="close" size={16} /></button></div>}

    {wb && <>
      <div className="toolbar">
        <div className="file-chip"><Icon name="table_view" size={18} /><b>{fileName}</b>{wb.SheetNames.length > 1 && <select value={sheet} onChange={e => { setSheet(e.target.value); setAgentMap({}); }}>{wb.SheetNames.map(n => <option key={n}>{n}</option>)}</select>}</div>
        <div className="toolbar-actions">
          <label className="filter-select on"><span>Dates in sheet</span><select value={dateOrder} onChange={e => setDateOrder(e.target.value as DateOrder)}><option value="dmy">DD/MM/YYYY (India)</option><option value="mdy">MM/DD/YYYY</option></select></label>
          <button className="secondary" disabled={importing} onClick={() => { setWb(null); setFileName(""); setAgentMap({}); }}>Cancel</button>
          <button className="primary" disabled={importing || !(stats.newClients || stats.tests)} onClick={runImport}><Icon name="upload" size={16} /> {importing ? progress || "Uploading…" : `Upload ${stats.newClients} clients & ${stats.tests} tests`}</button>
        </div>
      </div>

      {!columns.includes("clientName") || !columns.includes("mobile")
        ? <div className="notice error-notice"><span><Icon name="warning" size={15} /> Could not find the &quot;Client Name&quot; and &quot;Client Mobile no&quot; header row. Please use the template.</span></div>
        : <>
          <div className="upload-stats">
            <div><small>Rows</small><b>{stats.total}</b></div>
            <div className="ok"><small>New clients</small><b>{stats.newClients}</b></div>
            <div><small>Already in CRM</small><b>{stats.existing}</b></div>
            <div className="ok"><small>Tests to add</small><b>{stats.tests}</b></div>
            <div className="warn"><small>Duplicate tests (skip)</small><b>{stats.duplicates}</b></div>
            <div className="bad"><small>Errors (skip)</small><b>{stats.errors}</b></div>
          </div>

          {sheetAgents.length > 0 && <div className="panel map-panel">
            <div className="panel-head"><div><h3>Manager → Agent mapping</h3><p className="muted">{isAdmin ? "Each name in the Manager column is linked to an agent. Similar spellings are merged automatically — change it if needed." : "Unknown names are saved as text only (ask admin to create the agent)."}</p></div>{newAgentKeys.size > 0 && isAdmin && <span className="pkg-badge">{newAgentKeys.size} new agent{newAgentKeys.size > 1 ? "s" : ""} will be created</span>}</div>
            <div className="map-grid">{sheetAgents.map(sa => <div key={sa.key} className="map-row">
              <div><b>{sa.name}</b><small className="cell-sub">{sa.count} row{sa.count > 1 ? "s" : ""}</small></div>
              <Icon name="arrow_forward" size={16} className="muted" />
              <select value={agentMap[sa.key] || `new:${sa.key}`} onChange={e => setAgentMap(m => ({ ...m, [sa.key]: e.target.value }))}>
                <optgroup label="Existing agents">{agents.map(a => <option key={a.id} value={`agent:${a.id}`}>{a.name}</option>)}</optgroup>
                <optgroup label={isAdmin ? "Create new agent" : "Save as text"}>{sheetAgents.map(o => <option key={o.key} value={`new:${o.key}`}>{o.name}{o.key === sa.key ? "" : " (merge)"}</option>)}</optgroup>
                <option value="none">Leave blank</option>
              </select>
            </div>)}</div>
          </div>}

          {unknownCols.length > 0 && <div className="notice"><span><Icon name="info" size={15} /> Ignored columns: {unknownCols.join(", ")}</span></div>}

          <div className="panel"><div className="panel-head"><div><h3>Preview</h3><p className="muted">Detected: {columns.map(c => fieldLabel[c] || c).join(" · ")}{shown.length > 300 ? " · showing first 300 rows" : ""}</p></div>
            <label className="check-field inline"><input type="checkbox" checked={onlyIssues} onChange={e => setOnlyIssues(e.target.checked)} /> Only rows with issues ({stats.errors + stats.warnings + stats.duplicates})</label></div>
            <div className="table-wrap"><table><thead><tr><th>Row</th><th>Result</th><th>Client</th><th>Mobile</th><th>Agent</th><th>PIN</th><th>Service</th><th>Booked</th><th>Test / done</th><th>Status</th><th>Platform</th><th>Call</th><th>Feedback</th></tr></thead><tbody>
              {shown.slice(0, 300).map(r => <tr key={r.line} className={r.error ? "row-bad" : ""}>
                <td>{r.line}</td>
                <td>{r.error ? <span className="status cancelled">{r.error}</span> : <>
                  <span className={`status ${r.clientState === "new" ? "completed" : "pending"}`}>{r.clientState === "new" ? "New client" : r.clientState === "repeat" ? "Same client" : "In CRM"}</span>
                  {r.testState === "duplicate" && <small className="cell-sub">Test already exists – skip</small>}
                  {r.warnings.map((w, i) => <small key={i} className="cell-sub warn-text">{w}</small>)}
                </>}</td>
                <td><b>{r.clientName || "—"}</b>{r.nonServiceable && <small className="cell-sub"><span className="tag-red">Non-serviceable</span></small>}</td>
                <td>{r.mobile || "—"}</td>
                <td>{r.agentRaw || <span className="muted">—</span>}</td>
                <td>{r.pinCode || <span className="muted">—</span>}</td>
                <td>{r.hasTest ? <><span className={`type-badge ${r.testType === "Tele GP" ? "gp" : "blood"}`}>{r.testType}</span><small className="cell-sub">{r.testName || "—"}{r.pkg ? ` · ${r.pkg}` : ""}</small></> : <span className="muted">No test</span>}</td>
                <td>{r.bookingDate || <span className="muted">—</span>}<small className="cell-sub">{r.bookingTime}</small></td>
                <td>{r.completionDate || <span className="muted">—</span>}<small className="cell-sub">{r.completionTime}</small></td>
                <td>{r.hasTest ? <span className={`status ${r.status.toLowerCase()}`}>{r.status}</span> : "—"}</td>
                <td>{r.platform || <span className="muted">—</span>}</td>
                <td>{r.callStatus || <span className="muted">—</span>}</td>
                <td className="fb-cell" title={[r.feedback, r.testFeedback].filter(Boolean).join(" | ")}>{[r.feedback, r.testFeedback].filter(Boolean).join(" | ") || <span className="muted">—</span>}</td>
              </tr>)}
            </tbody></table>{!shown.length && <div className="empty-state"><p>{onlyIssues ? "No issues found 🎉" : "No rows found in this sheet."}</p></div>}</div></div>
        </>}
    </>}
  </section>;
}
