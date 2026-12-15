
import { useEffect, useLayoutEffect, useRef, useState } from "react";
import * as XLSX from "xlsx";
import "./App.css";

const API = import.meta.env.VITE_API_URL || (
  import.meta.env.DEV ? "http://127.0.0.1:5001/api" : "/api"
);
function getLocalDateString() {
  const today = new Date();

  const year = today.getFullYear();
  const month = String(today.getMonth() + 1).padStart(2, "0");
  const day = String(today.getDate()).padStart(2, "0");

  return `${year}-${month}-${day}`;
}

// ===== Statement printing helpers =====
const stmtEsc = v => String(v ?? "").replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
const stmtDay = v => String(v || "").slice(0, 10);
const stmtInRange = (day, from, to) => (!from || day >= from) && (!to || day <= to);
const stmtOverlap = (v, from, to) => (!to || stmtDay(v.arrival_date) <= to) && (!from || stmtDay(v.departure_date) >= from);
const STMT_CSS = `
  body{font-family:Arial,sans-serif;color:#111;margin:26px;font-size:11.5px}
  .head{text-align:center;border-bottom:3px double #1e3a8a;padding-bottom:8px;margin-bottom:12px}
  .head h1{margin:0;font-size:20px;letter-spacing:1px;color:#1e3a8a}.head h2{margin:3px 0 0;font-size:14px}.head p{margin:4px 0 0;color:#444}
  h3{margin:20px 0 6px;font-size:14px;background:#1e3a8a;color:#fff;padding:5px 9px}
  .box{border:1px solid #888;margin:12px 0;padding:8px 10px;page-break-inside:avoid}
  .grid{display:grid;grid-template-columns:1fr 1fr;gap:4px 22px;margin-bottom:6px}.grid div{padding:2px 0;border-bottom:1px dotted #bbb}
  b.k{display:inline-block;min-width:130px;color:#333}
  table{width:100%;border-collapse:collapse;margin-top:6px}th,td{border:1px solid #777;padding:5px 6px;text-align:left;vertical-align:top}th{background:#e8edf8}
  .sum{display:flex;gap:14px;margin:8px 0}.sum span{border:1px solid #1e3a8a;padding:4px 10px;border-radius:4px}
  .sign{display:flex;justify-content:space-between;margin-top:60px}.sign div{width:30%;border-top:1px solid #222;text-align:center;padding-top:6px}
  .foot{margin-top:20px;font-size:9.5px;color:#555;text-align:center}
  @media print{body{margin:12mm}}
`;
function stmtOpen(title, body) {
  const w = window.open("", "_blank", "width=1100,height=800");
  if (!w) return false;
  w.document.open();
  w.document.write(`<!doctype html><html><head><meta charset="utf-8"><title>${stmtEsc(title)}</title><style>${STMT_CSS}</style></head><body>${body}
<p class="foot">Generated from VPP Deployment Cell – Staff Deployment Management System on ${stmtEsc(new Date().toLocaleString())}. Administrative record only.</p>
<script>window.onload=function(){window.focus();window.print();};</script></body></html>`);
  w.document.close();
  return true;
}
function stmtHead(title, from, to) {
  const period = from === to ? stmtEsc(from) : `${stmtEsc(from || "—")} to ${stmtEsc(to || "—")}`;
  return `<div class="head"><h1>DELHI POLICE</h1><h2>VPP Deployment Cell – ${stmtEsc(title)}</h2><p>Period: <b>${period}</b></p></div>`;
}
function stmtDutyRows(list, infoOf, withIdentity) {
  return list.map((d, i) => { const n = infoOf(d); return `<tr><td>${i + 1}</td><td>${stmtEsc(stmtDay(d.duty_date))}</td>${withIdentity ? `<td>${stmtEsc(d.name)}</td><td>${stmtEsc(d.designation)}</td><td>${stmtEsc(n.belt_number || "—")}</td><td>${stmtEsc(n.pis_no || "—")}</td><td>${stmtEsc(n.mobile_number || "—")}</td>` : ""}<td>${stmtEsc(d.duty_type || "—")}</td><td>${stmtEsc(d.duty_location || "—")}</td><td>${stmtEsc(d.reporting_time || "—")}</td><td>${stmtEsc(d.duty_status || "Assigned")}</td></tr>`; }).join("");
}
// Complete statement for the department: all protectee deployments + all staff-assigned duties in the period.
function printAdminStatement({ from, to, scope, visits, deployments, infoOf }) {
  const vs = scope === "duties" ? [] : visits.filter(v => stmtOverlap(v, from, to)).sort((a, b) => stmtDay(a.arrival_date).localeCompare(stmtDay(b.arrival_date)));
  const ds = scope === "protectees" ? [] : deployments.filter(d => stmtInRange(stmtDay(d.duty_date), from, to)).sort((a, b) => stmtDay(a.duty_date).localeCompare(stmtDay(b.duty_date)) || String(a.name).localeCompare(String(b.name)));
  const staffCount = vs.reduce((n, v) => n + (v.staff_assignments || []).length, 0);
  let body = stmtHead("Complete Deployment Statement", from, to);
  body += `<div class="sum"><span>Protectees: <b>${vs.length}</b></span><span>Protectee staff assignments: <b>${staffCount}</b></span><span>Staff assigned duties: <b>${ds.length}</b></span></div>`;
  if (scope !== "duties") {
    body += `<h3>A. Complete Protectee Deployment</h3>`;
    body += vs.length ? vs.map((v, idx) => {
      const rows = (v.staff_assignments || []).map((a, i) => { const n = infoOf(a); return `<tr><td>${i + 1}</td><td>${stmtEsc(a.name)}</td><td>${stmtEsc(a.designation)}</td><td>${stmtEsc(n.belt_number || "—")}</td><td>${stmtEsc(n.pis_no || "—")}</td><td>${stmtEsc(n.mobile_number || "—")}</td><td>${stmtEsc(a.duty_type)}</td><td>${stmtEsc(a.duty_location || "—")}</td><td>${stmtEsc(a.reporting_time || "—")}</td><td>${stmtEsc(a.duty_status || "Assigned")}</td></tr>`; }).join("");
      const veh = (v.vehicles || []).map((x, i) => `<tr><td>${i + 1}</td><td>${stmtEsc(x.vehicle_type)}</td><td>${stmtEsc(x.registration_no || "—")}</td><td>${stmtEsc(x.make_model || "—")}</td><td>${stmtEsc(x.assigned_driver || "—")}</td></tr>`).join("");
      return `<div class="box"><b>${idx + 1}. ${stmtEsc(v.protectee_name)}</b> – ${stmtEsc(v.protectee_designation)}
<div class="grid"><div><b class="k">State Security Cat.:</b> ${stmtEsc(v.state_security_category || "—")}</div><div><b class="k">Delhi Security Cat.:</b> ${stmtEsc(v.delhi_security_category || "—")}</div>
<div><b class="k">Place of Stay / Duty:</b> ${stmtEsc(v.stay_duty_place || "—")}</div><div><b class="k">Period:</b> ${stmtEsc(stmtDay(v.arrival_date))} to ${stmtEsc(stmtDay(v.departure_date))}</div></div>
<table><thead><tr><th>Sl.</th><th>Staff Name</th><th>Designation</th><th>Belt No.</th><th>PIS No.</th><th>Mobile No.</th><th>Duty Type</th><th>Duty Place</th><th>Reporting</th><th>Status</th></tr></thead><tbody>${rows || '<tr><td colspan="10">No staff assigned</td></tr>'}</tbody></table>
<table><thead><tr><th>Sl.</th><th>Vehicle Type</th><th>Registration No.</th><th>Make / Model</th><th>Driver</th></tr></thead><tbody>${veh || '<tr><td colspan="5">No vehicle recorded</td></tr>'}</tbody></table></div>`;
    }).join("") : `<p>No protectee deployments in this period.</p>`;
  }
  if (scope !== "protectees") {
    body += `<h3>${scope === "duties" ? "A" : "B"}. Staff Assigned Duty</h3>`;
    body += `<table><thead><tr><th>Sl.</th><th>Date</th><th>Staff Name</th><th>Designation</th><th>Belt No.</th><th>PIS No.</th><th>Mobile No.</th><th>Duty Type</th><th>Duty Place</th><th>Reporting</th><th>Status</th></tr></thead><tbody>${stmtDutyRows(ds, infoOf, true) || '<tr><td colspan="11">No staff duties in this period</td></tr>'}</tbody></table>`;
  }
  body += `<div class="sign"><div>Prepared By</div><div>Checked By</div><div>Approved By</div></div>`;
  return stmtOpen("Deployment Statement", body);
}
// Personal statement for one staff member.
function printStaffStatement({ from, to, profile, visits, deployments }) {
  const rows = [];
  visits.filter(v => stmtOverlap(v, from, to)).forEach(v => (v.my_assignments || []).forEach(a => rows.push({ v, a })));
  const ds = deployments.filter(d => stmtInRange(stmtDay(d.duty_date), from, to)).sort((a, b) => stmtDay(a.duty_date).localeCompare(stmtDay(b.duty_date)));
  let body = stmtHead("Personal Duty Statement", from, to);
  body += `<div class="box"><div class="grid"><div><b class="k">Name:</b> ${stmtEsc(profile.name || profile.username)}</div><div><b class="k">Designation:</b> ${stmtEsc(profile.designation || "—")}</div>
<div><b class="k">Belt No.:</b> ${stmtEsc(profile.belt_number || "—")}</div><div><b class="k">PIS No.:</b> ${stmtEsc(profile.pis_no || profile.username || "—")}</div><div><b class="k">Mobile No.:</b> ${stmtEsc(profile.mobile_number || "—")}</div></div></div>`;
  body += `<div class="sum"><span>Protectee duties: <b>${rows.length}</b></span><span>Other assigned duties: <b>${ds.length}</b></span></div>`;
  body += `<h3>A. Protectee Deployment</h3><table><thead><tr><th>Sl.</th><th>Protectee</th><th>Designation</th><th>Place of Stay / Duty</th><th>Arrival</th><th>Departure</th><th>Duty Type</th><th>Duty Place</th><th>Reporting</th><th>Status</th></tr></thead><tbody>${rows.map(({ v, a }, i) => `<tr><td>${i + 1}</td><td>${stmtEsc(v.protectee_name)}</td><td>${stmtEsc(v.protectee_designation)}</td><td>${stmtEsc(v.stay_duty_place || "—")}</td><td>${stmtEsc(stmtDay(v.arrival_date))}</td><td>${stmtEsc(stmtDay(v.departure_date))}</td><td>${stmtEsc(a.duty_type)}</td><td>${stmtEsc(a.duty_location || "—")}</td><td>${stmtEsc(a.reporting_time || "—")}</td><td>${stmtEsc(a.duty_status || "Assigned")}</td></tr>`).join("") || '<tr><td colspan="10">No protectee duties in this period</td></tr>'}</tbody></table>`;
  body += `<h3>B. Assigned Duty</h3><table><thead><tr><th>Sl.</th><th>Date</th><th>Duty Type</th><th>Duty Place</th><th>Reporting</th><th>Status</th></tr></thead><tbody>${stmtDutyRows(ds, () => ({}), false) || '<tr><td colspan="6">No duties in this period</td></tr>'}</tbody></table>`;
  body += `<div class="sign"><div>Signature of Staff</div><div>Approved By</div></div>`;
  return stmtOpen("Personal Duty Statement", body);
}
// Password box with a Show / Hide (eye) toggle. Drop-in replacement for a normal password input.
function PasswordInput({ style, ...props }) {
  const [show, setShow] = useState(false);
  const [gap, setGap] = useState(null);
  const ref = useRef(null);
  useLayoutEffect(() => {
    if (ref.current) {
      const cs = window.getComputedStyle(ref.current);
      setGap({ top: cs.marginTop, bottom: cs.marginBottom });
    }
  }, []);
  const eye = (
    <svg width="20" height="20" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round" aria-hidden="true">
      <path d="M1 12s4-7 11-7 11 7 11 7-4 7-11 7S1 12 1 12z" /><circle cx="12" cy="12" r="3" />
    </svg>
  );
  const eyeOff = (
    <svg width="20" height="20" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round" aria-hidden="true">
      <path d="M17.94 17.94A10.9 10.9 0 0 1 12 19C5 19 1 12 1 12a18.6 18.6 0 0 1 5.06-5.94M9.9 4.24A10.9 10.9 0 0 1 12 4c7 0 11 8 11 8a18.5 18.5 0 0 1-2.16 3.19M14.12 14.12a3 3 0 1 1-4.24-4.24" /><line x1="1" y1="1" x2="23" y2="23" />
    </svg>
  );
  return (
    <span style={{ position: "relative", display: "block", width: "100%", marginTop: gap?.top, marginBottom: gap?.bottom }}>
      <input
        {...props}
        ref={ref}
        type={show ? "text" : "password"}
        style={{ ...style, width: "100%", boxSizing: "border-box", paddingRight: 44, ...(gap ? { margin: 0 } : {}) }}
      />
      <button
        type="button"
        onClick={() => setShow(v => !v)}
        aria-label={show ? "Hide password" : "Show password"}
        title={show ? "Hide password" : "Show password"}
        style={{ position: "absolute", right: 6, top: "50%", transform: "translateY(-50%)", width: 32, height: 32, minWidth: 0, margin: 0, padding: 0, display: "flex", alignItems: "center", justifyContent: "center", background: "transparent", border: 0, boxShadow: "none", borderRadius: 6, color: "#64748b", cursor: "pointer" }}
      >
        {show ? eyeOff : eye}
      </button>
    </span>
  );
}
function D3Count({ value }) {
  const [n, setN] = useState(0);
  useEffect(() => {
    let raf, start = null;
    const to = Number(value) || 0;
    const step = t => {
      if (start === null) start = t;
      const p = Math.min(1, (t - start) / 800);
      setN(Math.round(to * (1 - Math.pow(1 - p, 3))));
      if (p < 1) raf = requestAnimationFrame(step);
    };
    raf = requestAnimationFrame(step);
    return () => cancelAnimationFrame(raf);
  }, [value]);
  return <>{n}</>;
}
function App() {
  const [token, setToken] = useState(
    localStorage.getItem("staffToken") || ""
  );

  const [user, setUser] = useState(null);
  const [staff, setStaff] = useState([]);
  const [deployments, setDeployments] = useState([]);
  const [protecteeVisits, setProtecteeVisits] = useState([]);
  const [activePage, setActivePage] = useState("dashboard");
  const [protecteeMaster, setProtecteeMaster] = useState([]);
  const [vehicleMaster, setVehicleMaster] = useState([]);
  const [driverMaster, setDriverMaster] = useState([]);
  const [masterImportBusy, setMasterImportBusy] = useState(false);
  const [protecteeForm, setProtecteeForm] = useState({
    protectee_name: "", protectee_designation: "",
    state_security_category: "", delhi_security_category: "",
    stay_duty_place: "", arrival_date: "", departure_date: "",
    administrative_notes: "",
    staff_assignments: [{ staff_id: "", duty_type: "PSO", duty_location: "", reporting_time: "", assignment_notes: "" }],
    vehicles: []
  });
  // Staff availability and leave management
const [availabilityRecords, setAvailabilityRecords] = useState([]);

const [availabilityForm, setAvailabilityForm] = useState({
  staff_id: "",
  availability_type: "Casual Leave",
  start_date: "",
  end_date: "",
  remarks: "",
  reference_no: ""
});

const [showAvailability, setShowAvailability] = useState(false);
  const [auditLogs, setAuditLogs] = useState([]);
  const [showAuditLogs, setShowAuditLogs] = useState(false);
  const [officerAccounts, setOfficerAccounts] = useState([]);
const [showOfficerManagement, setShowOfficerManagement] = useState(false);
  const [selectedDate, setSelectedDate] = useState(
  getLocalDateString()
);
const [deploymentSearch, setDeploymentSearch] = useState("");
const [staffSearch, setStaffSearch] = useState("");
  const [message, setMessage] = useState("");

  const [login, setLogin] = useState({
    username: "",
    password: ""
  });
  const [loginMode, setLoginMode] = useState("officer");
  const [myData, setMyData] = useState(null);
  const [myTab, setMyTab] = useState("upcoming");
  const [stmtFrom, setStmtFrom] = useState(getLocalDateString());
  const [stmtTo, setStmtTo] = useState(getLocalDateString());
  const [stmtScope, setStmtScope] = useState("all");
  const [pwOpen, setPwOpen] = useState(false);
  const [pwBusy, setPwBusy] = useState(false);
  const [pwMsg, setPwMsg] = useState({ t: "", m: "" });
  const [pwForm, setPwForm] = useState({ current: "", next: "", confirm: "" });
  const [forgotOpen, setForgotOpen] = useState(false);
  const [forgotForm, setForgotForm] = useState({ pis_no: "", mobile_number: "", new_password: "", confirm: "" });
  const [d3ShowAll, setD3ShowAll] = useState(false);
  const [officerReset, setOfficerReset] = useState(null);

  
const emptyStaffForm = {
  serial_no: "",
  name: "",
  designation: "",
  belt_number: "",
  pis_no: "",
  mobile_number: "",
  staff_category: "Permanent",
  parent_unit: "",
  place_of_posting: "",
  current_status: "Active"
};

const [staffForm, setStaffForm] = useState({ ...emptyStaffForm });


  const emptyDutyForm = {
    staff_id: "",
    duty_date: "",
    duty_type: "General",
    duty_location: "",
    reporting_time: "",
    instructions: ""
  };

  const [dutyForm, setDutyForm] = useState({ ...emptyDutyForm });

  const [officerForm, setOfficerForm] = useState({
    username: "",
    password: ""
  });

  const [editingId, setEditingId] = useState(null);

const [importRows, setImportRows] = useState([]);
const [importPreview, setImportPreview] = useState(null);
const [importFileName, setImportFileName] = useState("");
const [importBusy, setImportBusy] = useState(false);

  const isAdmin = user?.role === "admin";

  async function api(path, options = {}) {
    const response = await fetch(`${API}${path}`, {
      ...options,
      headers: {
        "Content-Type": "application/json",
        ...(token ? {
          Authorization: `Bearer ${token}`
        } : {}),
        ...options.headers
      }
    });

    const data = await response.json();

    if (response.status === 401 && token) {
      logout();
    }

    if (!response.ok) {
      throw new Error(data.message || "Request failed");
    }

    return data;
  }

  function logout() {
    localStorage.removeItem("staffToken");
    setToken("");
    setUser(null);
    setStaff([]);
    setDeployments([]);
    setProtecteeVisits([]);
    setMyData(null);
  }

  async function loginUser(e) {
    e.preventDefault();
    setMessage("");

    try {
      const isStaffLogin = loginMode === "staff";
      const response = await fetch(`${API}${isStaffLogin ? "/staff-login" : "/login"}`, {
        method: "POST",
        headers: {
          "Content-Type": "application/json"
        },
        body: JSON.stringify(isStaffLogin
          ? { pis_no: login.username.trim(), username: login.username.trim(), password: login.password.trim() }
          : login)
      });

      const data = await response.json();

      if (!response.ok) {
        throw new Error(data.message);
      }

      localStorage.setItem("staffToken", data.token);
      setToken(data.token);
      setUser(data.user);
      setLogin({ username: "", password: "" });
      setMessage("Login successful");
    } catch (error) {
      setMessage(error.message);
    }
  }
  
async function loadData() {
  setMessage("Loading application records...");

  const getArray = (data, keys = []) => {
    if (Array.isArray(data)) return data;

    for (const key of keys) {
      if (Array.isArray(data?.[key])) return data[key];
    }

    if (Array.isArray(data?.data)) return data.data;

    return [];
  };

  const requests = [
    { key: "staff", endpoint: "/staff-directory", fields: ["staff", "records"] },
    { key: "duties", endpoint: "/deployments", fields: ["deployments", "records"] },
    { key: "availability", endpoint: "/staff-availability", fields: ["availability", "records"] },
    { key: "visits", endpoint: "/protectee-visits", fields: ["visits", "records"] },
    { key: "protectees", endpoint: "/protectee-master", fields: ["protectees", "records"] },
    { key: "vehicles", endpoint: "/vehicle-master", fields: ["vehicles", "records"] },
    { key: "drivers", endpoint: "/driver-master", fields: ["drivers", "records"] }
  ];

  const results = await Promise.allSettled(
    requests.map(item => api(item.endpoint))
  );

  const loaded = {};
  const errors = [];

  results.forEach((result, index) => {
    const item = requests[index];

    if (result.status === "fulfilled") {
      loaded[item.key] = getArray(result.value, item.fields);
    } else {
      loaded[item.key] = [];
      errors.push(`${item.key}: ${result.reason.message}`);
    }
  });

  setStaff(loaded.staff);
  setDeployments(loaded.duties);
  setAvailabilityRecords(loaded.availability);
  setProtecteeVisits(loaded.visits);
  setProtecteeMaster(loaded.protectees);
  setVehicleMaster(loaded.vehicles);
  setDriverMaster(loaded.drivers);

  setMessage(
    errors.length
      ? "Some records could not load: " + errors.join(" | ")
      : "All application records loaded successfully."
  );
}

async function loadAuditLogs() {
  try {
    const data = await api("/audit-logs");
    setAuditLogs(Array.isArray(data) ? data : []);
  } catch (error) {
    setMessage(error.message);
  }
}

// LOAD OFFICER ACCOUNTS
async function loadOfficerAccounts() {
  try {
    const data = await api("/users");
    setOfficerAccounts(Array.isArray(data) ? data : []);
  } catch (error) {
    setMessage(error.message);
  }
}

// ACTIVATE OR DEACTIVATE AN OFFICER
async function changeOfficerStatus(id, isActive) {
  const action = isActive ? "activate" : "deactivate";

  if (!window.confirm(`Are you sure you want to ${action} this account?`)) {
    return;
  }

  try {
    await api(`/users/${id}/status`, {
      method: "PATCH",
      body: JSON.stringify({ is_active: isActive })
    });

    setMessage(`Officer account ${action}d successfully.`);
    await loadOfficerAccounts();
  } catch (error) {
    setMessage(error.message);
  }
}

// RESET OFFICER PASSWORD
function resetOfficerPassword(id) {
  setOfficerReset({ id, pw: "" });
}

async function submitOfficerReset(e) {
  e.preventDefault();
  const { id, pw } = officerReset;
  if (pw.length < 12 || pw.length > 200) {
    setMessage("Password must contain between 12 and 200 characters.");
    return;
  }
  
  try {
    await api(`/users/${id}/password`, {
      method: "PATCH",
      body: JSON.stringify({ password: pw })
    });
    setOfficerReset(null);
    setMessage("Officer password reset successfully.");
  } catch (error) {
    setMessage(error.message);
  }
}

  useEffect(() => {
    if (!token) return;

    let active = true;

    async function initialize() {
      try {
        const data = await api("/me");

        if (!active) return;

        setUser(data.user);

        if (data.user?.role === "staff") await loadMyDeployments(data.user);
        else await loadData();

if (!active) return;
      } catch (error) {
        if (active) setMessage(error.message);
      }
    }

    initialize();

    return () => {
      active = false;
    };
  }, [token]);

  
  // Staff self-service: loads only the logged-in staff member's own duties.
  async function loadMyDeployments(currentUser = user) {
    try {
      let profile = null, duties = [], visits = [];
      try {
        const data = await api("/my-deployments");
        profile = data.staff || null;
        duties = data.deployments || [];
        visits = (data.protectee_visits || data.visits || []).map(v => ({ ...v, my_assignments: v.my_assignments || v.staff_assignments || [] }));
      } catch (primaryError) {
        // Fallback when the server has no /my-deployments route: filter the shared lists by this staff member.
        const [d, p] = await Promise.all([api("/deployments"), api("/protectee-visits")]);
        const mine = r => (currentUser?.staff_id != null && String(r.staff_id) === String(currentUser.staff_id)) ||
          (r.pis_no && String(r.pis_no) === String(currentUser?.pis_no || currentUser?.username));
        duties = (d.deployments || d || []).filter(mine);
        visits = (p.visits || p || []).map(v => ({ ...v, my_assignments: (v.staff_assignments || []).filter(mine) })).filter(v => v.my_assignments.length);
      }
      setMyData({ staff: profile, deployments: duties, visits });
    } catch (error) {
      setMyData({ staff: null, deployments: [], visits: [] });
      setMessage(error.message || "Could not load your deployment details");
    }
  }

  // Open a page from a dashboard icon / card (runs the same loaders as the page menu).
  function goPage(page) {
    handlePageChange({ target: { value: page } });
    window.scrollTo({ top: 0, behavior: "smooth" });
  }

  // Change password for any logged-in user (staff, officer, admin)
  function openPasswordDialog() {
    setPwForm({ current: "", next: "", confirm: "" });
    setPwMsg({ t: "", m: "" });
    setPwOpen(true);
  }

  async function submitPasswordChange(e) {
    e.preventDefault();
    const isStaff = user?.role === "staff";
    const min = isStaff ? 8 : 12;
    if (pwForm.next.length < min) return setPwMsg({ t: "err", m: `New password must be at least ${min} characters.` });
    if (pwForm.next !== pwForm.confirm) return setPwMsg({ t: "err", m: "New password and confirmation do not match." });
    if (pwForm.next === pwForm.current) return setPwMsg({ t: "err", m: "New password must be different from the current password." });
    setPwBusy(true);
    try {
      const data = await api(isStaff ? "/my-password" : "/change-password", {
        method: "POST",
        body: JSON.stringify({ current_password: pwForm.current, new_password: pwForm.next })
      });
      setPwForm({ current: "", next: "", confirm: "" });
      setPwMsg({ t: "ok", m: data.message || "Password changed successfully." });
    } catch (error) {
      setPwMsg({ t: "err", m: error.message });
    } finally {
      setPwBusy(false);
    }
  }

  // Staff forgot password: PIS No. + registered mobile number
  async function submitForgotPassword(e) {
    e.preventDefault();
    setMessage("");
    if (forgotForm.new_password.length < 8) return setMessage("New password must be at least 8 characters.");
    if (forgotForm.new_password !== forgotForm.confirm) return setMessage("New password and confirmation do not match.");
    try {
      const response = await fetch(`${API}/staff-forgot-password`, {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
          pis_no: forgotForm.pis_no.trim(),
          mobile_number: forgotForm.mobile_number.trim(),
          new_password: forgotForm.new_password
        })
      });
      const data = await response.json();
      if (!response.ok) throw new Error(data.message || "Unable to reset password");
      setForgotForm({ pis_no: "", mobile_number: "", new_password: "", confirm: "" });
      setForgotOpen(false);
      setMessage("Password changed successfully. Please log in with your new password.");
    } catch (error) {
      setMessage(error.message);
    }
  }

  // Admin: reset a staff member's password back to their PIS No.
  async function resetStaffPassword(person) {
    if (!window.confirm(`Reset the login password of ${person.name} back to the PIS No.?`)) return;
    try {
      const data = await api(`/staff/${person.id}/reset-password`, { method: "POST" });
      setMessage(data.message || "Staff password reset.");
    } catch (error) {
      setMessage(error.message);
    }
  }

async function saveStaff(e) {
  e.preventDefault();

  try {
    const path = editingId
      ? `/staff-directory/${editingId}`
      : "/staff-directory";

    await api(path, {
      method: editingId ? "PUT" : "POST",
      body: JSON.stringify(staffForm)
    });

    setStaffForm({ ...emptyStaffForm });
    setEditingId(null);

    setMessage(
      editingId
        ? "Staff directory record updated successfully"
        : "Staff directory record added successfully"
    );

    await loadData();
  } catch (error) {
    setMessage(error.message);
  }
}
// Submit leave or training request
async function submitAvailability(e) {
  e.preventDefault();

  try {
    await api("/staff-availability", {
      method: "POST",
      body: JSON.stringify(availabilityForm)
    });

    setAvailabilityForm({
      staff_id: "",
      availability_type: "Casual Leave",
      start_date: "",
      end_date: "",
      remarks: "",
      reference_no: ""
    });

    setMessage("Leave/training request submitted successfully.");

    await loadData();

  } catch (error) {
    setMessage(error.message);
  }
}

// Approve or reject request - admin only
async function reviewAvailability(id, status) {
  try {
    await api(`/staff-availability/${id}/approval`, {
      method: "PATCH",
      body: JSON.stringify({
        approval_status: status
      })
    });

    setMessage(`Request ${status.toLowerCase()} successfully.`);

    await loadData();

  } catch (error) {
    setMessage(error.message);
  }
}
function editStaff(person) {
  setEditingId(person.id);

  setStaffForm({
    serial_no: person.serial_no || "",
    name: person.name || "",
    designation: person.designation || "",
    belt_number: person.belt_number || "",
    pis_no: person.pis_no || "",
    mobile_number: person.mobile_number || "",
    staff_category: person.staff_category || "Permanent",
    parent_unit: person.parent_unit || "",
    place_of_posting: person.place_of_posting || "",
    current_status: person.current_status || "Active"
  });

  window.scrollTo({
    top: 0,
    behavior: "smooth"
  });
}


  async function assignDuty(e) {
  e.preventDefault();

  console.log("Assign Duty button clicked");
  console.log("Duty form data:", dutyForm);

  setMessage("Submitting assignment...");

  
    try {
      await api("/deployments", {
        method: "POST",
        body: JSON.stringify(dutyForm)
      });

      setDutyForm({ ...emptyDutyForm });

      setMessage("Assignment created successfully");
      await loadData();
    } catch (error) {
      setMessage(error.message);
    }
  }

  async function importMasterFile(event, endpoint, kind) {
    const file = event.target.files?.[0];
    if (!file) return;
    setMasterImportBusy(true);
    try {
      const buffer = await file.arrayBuffer();
      const workbook = XLSX.read(buffer, { type: "array" });
      const firstSheet = workbook.Sheets[workbook.SheetNames[0]];
      const rows = XLSX.utils.sheet_to_json(firstSheet, { defval: "" });
      if (!rows.length) throw new Error("The selected Excel sheet is empty");
      const normalized = rows.map(row => {
        const result = {};
        Object.entries(row).forEach(([key, value]) => {
          result[String(key).trim().toLowerCase().replace(/[^a-z0-9]+/g, "_").replace(/^_|_$/g, "")] = String(value ?? "").trim();
        });
        return result;
      });
      const result = await api(endpoint, {
        method: "POST",
        body: JSON.stringify({ records: normalized })
      });
      setMessage(result.message || `${kind} imported successfully`);
      await loadData();
    } catch (error) {
      setMessage(error.message || `Unable to import ${kind}`);
    } finally {
      setMasterImportBusy(false);
      event.target.value = "";
    }
  }

  function downloadImportTemplate(kind) {
    const templates = {
      protectees: [{ protectee_name: "Example Name", designation: "Example Designation", state_security_category: "", delhi_security_category: "" }],
      vehicles: [{ vehicle_type: "Escort Car", registration_no: "XX00XX0000", make_model: "Make / Model" }],
      drivers: [{ driver_name: "Example Driver", mobile_number: "", licence_number: "" }]
    };
    const sheet = XLSX.utils.json_to_sheet(templates[kind]);
    const book = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(book, sheet, "Import Template");
    XLSX.writeFile(book, `${kind}-import-template.xlsx`);
  }

  function updateProtecteeField(field, value) {
    setProtecteeForm(previous => ({ ...previous, [field]: value }));
  }

  function updateProtecteeStaff(index, field, value) {
    setProtecteeForm(previous => ({
      ...previous,
      staff_assignments: previous.staff_assignments.map((row, i) =>
        i === index ? { ...row, [field]: value } : row
      )
    }));
  }

  function updateProtecteeVehicle(index, field, value) {
    setProtecteeForm(previous => ({
      ...previous,
      vehicles: previous.vehicles.map((row, i) =>
        i === index ? { ...row, [field]: value } : row
      )
    }));
  }

  async function createProtecteeVisit(e) {
    e.preventDefault();
    setMessage("Saving protectee deployment...");
    try {
      await api("/protectee-visits", {
        method: "POST",
        body: JSON.stringify(protecteeForm)
      });
      setProtecteeForm({
        protectee_name: "", protectee_designation: "",
        state_security_category: "", delhi_security_category: "",
        stay_duty_place: "", arrival_date: "", departure_date: "",
        administrative_notes: "",
        staff_assignments: [{ staff_id: "", duty_type: "PSO", duty_location: "", reporting_time: "", assignment_notes: "" }],
        vehicles: []
      });
      setMessage("Protectee deployment saved successfully");
      await loadData();
    } catch (error) {
      setMessage(error.message);
    }
  }

  async function updateProtecteeAssignmentStatus(id, status) {
    try {
      await api(`/protectee-assignments/${id}`, {
        method: "PATCH", body: JSON.stringify({ duty_status: status })
      });
      setMessage("Protectee staff duty status updated");
      await loadData();
    } catch (error) { setMessage(error.message); }
  }

  async function updateStatus(id, status) {
    try {
      await api(`/deployments/${id}`, {
        method: "PATCH",
        body: JSON.stringify({
          duty_status: status
        })
      });

      setMessage("Status updated successfully");
      await loadData();
    } catch (error) {
      setMessage(error.message);
    }
  }

  async function createOfficer(e) {
  e.preventDefault();

  try {
    await api("/users", {
      method: "POST",
      body: JSON.stringify(officerForm)
    });

    setOfficerForm({
      username: "",
      password: ""
    });

    setMessage("Officer account created successfully.");

    await loadOfficerAccounts();
  } catch (error) {
    setMessage(error.message);
  }
}

  // Deployments for the selected date
const selectedDateDeployments = deployments.filter(
  d => d.duty_date === selectedDate
);

// Staff with an active assignment on the selected date
const assignedStaffIds = new Set(
  selectedDateDeployments
    .filter(d => d.duty_status === "Assigned")
    .map(d => Number(d.staff_id))
);

// Dashboard statistics
const totalStaff = staff.length;

const totalDateAssignments = selectedDateDeployments.length;

const assignedCount = assignedStaffIds.size;
const completedDateCount = selectedDateDeployments.filter(
  d => d.duty_status === "Completed"
).length;

const cancelledDateCount = selectedDateDeployments.filter(
  d => d.duty_status === "Cancelled"
).length;
const availableCount = Math.max(
  0,
  totalStaff - assignedCount
);

// Return only staff who are active and free for the complete requested date range.
// Approved leave/training and existing active assignments make a staff member unavailable.
function getAvailableStaffForRange(startDate, endDate, selectedStaffIds = [], keepStaffId = "") {
  if (!startDate || !endDate) return [];

  const start = String(startDate).slice(0, 10);
  const end = String(endDate).slice(0, 10);
  const overlaps = (from, to) => {
    if (!from || !to) return false;
    const a = String(from).slice(0, 10);
    const b = String(to).slice(0, 10);
    return a <= end && b >= start;
  };

  const selected = new Set(selectedStaffIds.map(String).filter(id => id && id !== String(keepStaffId)));

  return staff.filter(person => {
    const id = String(person.id);
    const status = String(person.current_status || "Active").trim().toLowerCase();
    if (status !== "active") return false;
    if (selected.has(id)) return false;

    const onApprovedLeave = availabilityRecords.some(record =>
      String(record.staff_id) === id &&
      String(record.approval_status || "").toLowerCase() === "approved" &&
      overlaps(record.start_date, record.end_date)
    );
    if (onApprovedLeave) return false;

    const onExistingDuty = deployments.some(record =>
      String(record.staff_id) === id &&
      String(record.duty_status || "Assigned").toLowerCase() === "assigned" &&
      overlaps(record.duty_date, record.duty_date)
    );
    if (onExistingDuty) return false;

    const onProtecteeDeployment = protecteeVisits.some(visit =>
      overlaps(visit.arrival_date, visit.departure_date) &&
      (visit.staff_assignments || []).some(assignment =>
        String(assignment.staff_id) === id &&
        String(assignment.duty_status || "Assigned").toLowerCase() === "assigned"
      )
    );
    return !onProtecteeDeployment;
  });
}

// For Assign Staff Duty, never retain a selected staff member in the
// available list if the selected duty date makes that person unavailable.
const dutyDateAvailableStaff = getAvailableStaffForRange(
  dutyForm.duty_date,
  dutyForm.duty_date
);

  // LOGIN SCREEN
  // Search and filter deployments
  const filteredStaff = staff.filter(person => {
  const search = staffSearch.trim().toLowerCase();

  return (
    String(person.name || "").toLowerCase().includes(search) ||
    String(person.designation || "").toLowerCase().includes(search) ||
    String(person.belt_number || "").toLowerCase().includes(search) ||
    String(person.pis_no || "").toLowerCase().includes(search) ||
    String(person.mobile_number || "").toLowerCase().includes(search)
  );
});
const filteredDeployments = deployments.filter(duty => {
  const search = deploymentSearch.toLowerCase().trim();

  return (
    duty.name?.toLowerCase().includes(search) ||
    duty.designation?.toLowerCase().includes(search) ||
    duty.duty_date?.includes(search) ||
    duty.duty_status?.toLowerCase().includes(search) ||
    duty.duty_type?.toLowerCase().includes(search) ||
    duty.duty_location?.toLowerCase().includes(search) ||
    duty.reporting_time?.includes(search)
  );
});
// Staff identity details (Belt No., PIS No., Mobile No.) for a duty / assignment row.
// Uses values on the row if the server sends them, otherwise looks the person up in the staff directory.
function getStaffInfo(row) {
  const sid = row?.staff_id ?? row?.staffId;
  const person =
    staff.find(p => sid != null && String(p.id) === String(sid)) ||
    staff.find(p => row?.name && p.name === row.name && (!row.designation || p.designation === row.designation)) ||
    {};
  return {
    belt_number: row?.belt_number || person.belt_number || "",
    pis_no: row?.pis_no || person.pis_no || "",
    mobile_number: row?.mobile_number || person.mobile_number || ""
  };
}
function exportToExcel() {
  // Build the protectee deployment sheet from the protectee visit records,
  // not from the separate generic duty list. This keeps protectee assignments
  // in the consolidated workbook even when there are no generic deployments.
  const protecteeDeploymentRows = protecteeVisits.flatMap(visit => {
    const assignments = Array.isArray(visit.staff_assignments)
      ? visit.staff_assignments
      : [];

    if (assignments.length === 0) {
      return [{
        "Protectee Name": visit.protectee_name || "",
        "Designation": visit.protectee_designation || "",
        "State Security Category": visit.state_security_category || "",
        "Delhi Security Category": visit.delhi_security_category || "",
        "Place of Stay / Duty": visit.stay_duty_place || "",
        "Arrival Date": visit.arrival_date || "",
        "Departure Date": visit.departure_date || "",
        "Staff Name": "",
        "Staff Designation": "",
        "Belt No.": "",
        "PIS No.": "",
        "Mobile No.": "",
        "Duty Type": "",
        "Duty Place": "",
        "Reporting Time": "",
        "Duty Status": ""
      }];
    }

    return assignments.map(assignment => ({
      "Protectee Name": visit.protectee_name || "",
      "Designation": visit.protectee_designation || "",
      "State Security Category": visit.state_security_category || "",
      "Delhi Security Category": visit.delhi_security_category || "",
      "Place of Stay / Duty": visit.stay_duty_place || "",
      "Arrival Date": visit.arrival_date || "",
      "Departure Date": visit.departure_date || "",
      "Staff Name": assignment.name || "",
      "Staff Designation": assignment.designation || "",
      "Belt No.": getStaffInfo(assignment).belt_number,
      "PIS No.": getStaffInfo(assignment).pis_no,
      "Mobile No.": getStaffInfo(assignment).mobile_number,
      "Duty Type": assignment.duty_type || "",
      "Duty Place": assignment.duty_location || "",
      "Reporting Time": assignment.reporting_time || "",
      "Duty Status": assignment.duty_status || "Assigned"
    }));
  });

  // Available staff is calculated for the dashboard's selected report date.
  const reportDate = selectedDate || getLocalDateString();
  const onApprovedLeave = person => availabilityRecords.some(record =>
    String(record.staff_id) === String(person.id) &&
    String(record.approval_status || "").toLowerCase() === "approved" &&
    String(record.start_date || "").slice(0, 10) <= reportDate &&
    String(record.end_date || "").slice(0, 10) >= reportDate
  );
  const onGenericDuty = person => deployments.some(duty =>
    String(duty.staff_id) === String(person.id) &&
    String(duty.duty_date || "").slice(0, 10) === reportDate &&
    String(duty.duty_status || "Assigned").toLowerCase() === "assigned"
  );
  const onProtecteeDuty = person => protecteeVisits.some(visit => {
    const visitOverlaps = String(visit.arrival_date || "").slice(0, 10) <= reportDate &&
      String(visit.departure_date || "").slice(0, 10) >= reportDate;
    return visitOverlaps && (visit.staff_assignments || []).some(assignment =>
      String(assignment.staff_id) === String(person.id) &&
      String(assignment.duty_status || "Assigned").toLowerCase() === "assigned"
    );
  });

  const availableStaffRows = staff
    .filter(person =>
      String(person.current_status || "Active").toLowerCase() === "active" &&
      !onApprovedLeave(person) &&
      !onGenericDuty(person) &&
      !onProtecteeDuty(person)
    )
    .map(person => ({
      "Report Date": reportDate,
      "Serial No.": person.serial_no || "",
      "Staff Name": person.name || "",
      "Designation": person.designation || "",
      "Belt Number": person.belt_number || "",
      "PIS No.": person.pis_no || "",
      "Staff Category": person.staff_category || "",
      "Parent Unit / Cell": person.parent_unit || "",
      "Place of Posting": person.place_of_posting || "",
      "Current Status": person.current_status || "Active"
    }));

  // Reserve staff are those with a Reserve duty type in either deployment module.
  const reserveStaffRows = [
    ...deployments
      .filter(duty => String(duty.duty_type || "").toLowerCase() === "reserve")
      .map(duty => ({
        "Report Date": duty.duty_date || "",
        "Staff Name": duty.name || "",
        "Designation": duty.designation || "",
        "Reserve Source": "Assign Staff Duty",
        "Protectee / Visit": "",
        "Duty Location": duty.duty_location || "",
        "Reporting Time": duty.reporting_time || "",
        "Status": duty.duty_status || ""
      })),
    ...protecteeVisits.flatMap(visit =>
      (visit.staff_assignments || [])
        .filter(assignment => String(assignment.duty_type || "").toLowerCase() === "reserve")
        .map(assignment => ({
          "Report Date": `${visit.arrival_date || ""} to ${visit.departure_date || ""}`,
          "Staff Name": assignment.name || "",
          "Designation": assignment.designation || "",
          "Reserve Source": "Protectee Deployment",
          "Protectee / Visit": visit.protectee_name || "",
          "Duty Location": assignment.duty_location || "",
          "Reporting Time": assignment.reporting_time || "",
          "Status": assignment.duty_status || "Assigned"
        }))
    )
  ];

  const leaveRows = availabilityRecords.map(record => ({
    "Staff Name": record.staff_name || "",
    "Leave / Training Type": record.availability_type || "",
    "From Date": record.start_date || "",
    "To Date": record.end_date || "",
    "Approval Status": record.approval_status || "",
    "Reference No.": record.reference_no || "",
    "Remarks": record.remarks || ""
  }));

  const workbook = XLSX.utils.book_new();
  const addSheet = (rows, sheetName, emptyMessage) => {
    const sheet = XLSX.utils.json_to_sheet(rows);
    if (rows.length === 0) {
      XLSX.utils.sheet_add_aoa(sheet, [[emptyMessage]], { origin: "A2" });
    }
    XLSX.utils.book_append_sheet(workbook, sheet, sheetName);
  };

  addSheet(protecteeDeploymentRows, "Protectee Deployment", "No protectee deployment records found.");
  addSheet(availableStaffRows, "Available Staff", `Available staff as on ${reportDate}. No matching staff found.`);
  addSheet(reserveStaffRows, "Reserve Staff", "No staff marked with Reserve duty type found.");
  addSheet(leaveRows, "Leave Statement", "No leave or training requests found.");

  XLSX.writeFile(
    workbook,
    `consolidated-staff-report-${reportDate}.xlsx`
  );

  setMessage("Consolidated report downloaded: Protectee Deployment, Available Staff, Reserve Staff and Leave Statement.");
}

function escapeHtml(value) {
  return String(value ?? "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/\"/g, "&quot;")
    .replace(/'/g, "&#39;");
}

function printProtecteeDeploymentOrder(visit) {
  const printWindow = window.open("", "_blank", "width=1000,height=750");
  if (!printWindow) {
    setMessage("The print window was blocked. Allow pop-ups for this application and try again.");
    return;
  }

  const staffRows = (visit.staff_assignments || []).map((assignment, index) => `
    <tr>
      <td>${index + 1}</td>
      <td>${escapeHtml(assignment.name)}</td>
      <td>${escapeHtml(assignment.designation)}</td>
      <td>${escapeHtml(getStaffInfo(assignment).belt_number || "—")}</td>
      <td>${escapeHtml(getStaffInfo(assignment).pis_no || "—")}</td>
      <td>${escapeHtml(getStaffInfo(assignment).mobile_number || "—")}</td>
      <td>${escapeHtml(assignment.duty_type)}</td>
      <td>${escapeHtml(assignment.duty_location || "—")}</td>
      <td>${escapeHtml(assignment.reporting_time || "—")}</td>
      <td>${escapeHtml(assignment.duty_status)}</td>
    </tr>`).join("");

  const vehicleRows = (visit.vehicles || []).map((vehicle, index) => `
    <tr>
      <td>${index + 1}</td>
      <td>${escapeHtml(vehicle.vehicle_type)}</td>
      <td>${escapeHtml(vehicle.registration_no || "—")}</td>
      <td>${escapeHtml(vehicle.make_model || "—")}</td>
      <td>${escapeHtml(vehicle.assigned_driver || "—")}</td>
    </tr>`).join("");

  const documentHtml = `<!doctype html>
<html><head><meta charset="utf-8"><title>Protectee Deployment Order - ${escapeHtml(visit.protectee_name)}</title>
<style>
  body{font-family:Arial,sans-serif;color:#111;margin:28px;font-size:12px}
  h1,h2{text-align:center;margin:6px 0} h1{font-size:19px} h2{font-size:15px;margin-top:22px}
  .sub{text-align:center;margin:4px 0 18px}.details{display:grid;grid-template-columns:1fr 1fr;gap:8px 24px;margin:18px 0}
  .details div{padding:5px 0;border-bottom:1px solid #ddd}strong{display:inline-block;min-width:145px}
  table{width:100%;border-collapse:collapse;margin-top:10px}th,td{border:1px solid #777;padding:7px;text-align:left}th{background:#eee}
  .signatures{display:flex;justify-content:space-between;margin-top:65px}.signatures div{width:40%;border-top:1px solid #222;text-align:center;padding-top:7px}
  .footer{margin-top:28px;font-size:10px;color:#555;text-align:center}
  @media print{body{margin:15mm}button{display:none}}
</style></head><body>
<h1>STAFF DEPLOYMENT ORDER</h1><p class="sub">Protectee Deployment / Administrative Record</p>
<div class="details">
  <div><strong>Protectee Name:</strong> ${escapeHtml(visit.protectee_name)}</div>
  <div><strong>Designation:</strong> ${escapeHtml(visit.protectee_designation)}</div>
  <div><strong>State Security Category:</strong> ${escapeHtml(visit.state_security_category || "Not entered")}</div>
  <div><strong>Delhi Security Category:</strong> ${escapeHtml(visit.delhi_security_category || "Not entered")}</div>
  <div><strong>Place of Stay / Duty:</strong> ${escapeHtml(visit.stay_duty_place || "Not entered")}</div>
  <div><strong>Arrival Date:</strong> ${escapeHtml(visit.arrival_date)}</div>
  <div><strong>Departure Date:</strong> ${escapeHtml(visit.departure_date)}</div>
</div>
<h2>Staff Deployment</h2>
<table><thead><tr><th>Sl.</th><th>Staff Name</th><th>Designation</th><th>Belt No.</th><th>PIS No.</th><th>Mobile No.</th><th>Duty Type</th><th>Duty Place</th><th>Reporting Time</th><th>Status</th></tr></thead><tbody>${staffRows || '<tr><td colspan="10">No staff assignments recorded</td></tr>'}</tbody></table>
<h2>Vehicle Deployment</h2>
<table><thead><tr><th>Sl.</th><th>Vehicle Type</th><th>Registration No.</th><th>Make / Model</th><th>Assigned Driver</th></tr></thead><tbody>${vehicleRows || '<tr><td colspan="5">No vehicle details recorded</td></tr>'}</tbody></table>
<div class="signatures"><div>Prepared By</div><div>Approved By</div></div>
<p class="footer">Generated from Staff Deployment Management System on ${escapeHtml(new Date().toLocaleString())}. Administrative record only.</p>
<script>window.onload=function(){window.focus();window.print();};</script>
</body></html>`;

  printWindow.document.open();
  printWindow.document.write(documentHtml);
  printWindow.document.close();
}

function exportProtecteeReportsToExcel() {
  if (!protecteeVisits.length) {
    setMessage("There are no protectee deployment records to export.");
    return;
  }

  const visitRows = protecteeVisits.map(visit => ({
    
    "Protectee Name": visit.protectee_name || "",
    "Designation": visit.protectee_designation || "",
    "State Security Category": visit.state_security_category || "",
    "Delhi Security Category": visit.delhi_security_category || "",
    "Place of Stay / Duty": visit.stay_duty_place || "",
    "Arrival Date": visit.arrival_date || "",
    "Departure Date": visit.departure_date || ""
  }));

  const assignmentRows = protecteeVisits.flatMap(visit =>
    (visit.staff_assignments || []).map(assignment => ({
      
      "Protectee Name": visit.protectee_name || "",
      "Staff Name": assignment.name || "",
      "Staff Designation": assignment.designation || "",
      "Belt No.": getStaffInfo(assignment).belt_number,
      "PIS No.": getStaffInfo(assignment).pis_no,
      "Mobile No.": getStaffInfo(assignment).mobile_number,
      "Duty Type": assignment.duty_type || "",
      "Duty Place": assignment.duty_location || "",
      "Reporting Time": assignment.reporting_time || "",
      "Duty Status": assignment.duty_status || ""
    }))
  );

  const vehicleRows = protecteeVisits.flatMap(visit =>
    (visit.vehicles || []).map(vehicle => ({
      
      "Protectee Name": visit.protectee_name || "",
      "Vehicle Type": vehicle.vehicle_type || "",
      "Registration Number": vehicle.registration_no || "",
      "Make / Model": vehicle.make_model || "",
      "Assigned Driver": vehicle.assigned_driver || ""
    }))
  );

  const workbook = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(workbook, XLSX.utils.json_to_sheet(visitRows), "Protectee Visits");
  XLSX.utils.book_append_sheet(workbook, XLSX.utils.json_to_sheet(assignmentRows), "Staff Assignments");
  XLSX.utils.book_append_sheet(workbook, XLSX.utils.json_to_sheet(vehicleRows), "Vehicles");
  XLSX.writeFile(workbook, `protectee-deployment-report-${getLocalDateString()}.xlsx`);
  setMessage("Protectee deployment Excel report downloaded successfully.");
}
// STAFF DIRECTORY EXCEL IMPORT
async function handleStaffExcelFile(e) {
  const file = e.target.files?.[0];
  if (!file) return;

  setImportPreview(null);
  setImportRows([]);
  setImportFileName(file.name);

  try {
    const buffer = await file.arrayBuffer();
    const workbook = XLSX.read(buffer, { type: "array" });
    const sheet = workbook.Sheets[workbook.SheetNames[0]];

    if (!sheet) throw new Error("Excel sheet is empty.");

    const rows = XLSX.utils.sheet_to_json(sheet, {
      defval: "",
      raw: false
    });

    if (!rows.length) throw new Error("No records found in Excel.");

    const mappedRows = rows.map(row => {
      const headers = {};

      Object.keys(row).forEach(key => {
        headers[key.toLowerCase().replace(/[^a-z0-9]/g, "")] = row[key];
      });

      const getValue = (...names) => {
        for (const name of names) {
          const key = name.toLowerCase().replace(/[^a-z0-9]/g, "");
          if (headers[key] !== undefined) {
            return String(headers[key]).trim();
          }
        }
        return "";
      };

      return {
        serial_no: getValue("Serial No", "Serial Number"),
        name: getValue("Name", "Staff Name"),
        designation: getValue("Designation"),
        belt_number: getValue("Belt Number", "Belt No"),
        pis_no: getValue("PIS No", "PIS Number", "PIS"),
        mobile_number: getValue("Mobile Number", "Mobile No"),
        staff_category: getValue("Staff Category", "Staff Type") || "Permanent",
        parent_unit: getValue("Parent Unit", "Parent Unit Cell"),
        place_of_posting: getValue("Place of Posting", "Present Unit", "Department"),
        current_status: getValue("Current Status") || "Active"
      };
    });

    setImportRows(mappedRows);
    setMessage(`${mappedRows.length} Excel records loaded. Click Preview Import.`);
  } catch (error) {
    setMessage("Excel reading error: " + error.message);
  }
}

async function previewStaffImport() {
  if (!importRows.length) {
    setMessage("Please select an Excel file first.");
    return;
  }

  setImportBusy(true);

  try {
    const data = await api("/staff-directory/import/preview", {
      method: "POST",
      body: JSON.stringify({ rows: importRows })
    });

    setImportPreview(data);
    setMessage("Excel import preview is ready.");
  } catch (error) {
    setMessage(error.message);
  } finally {
    setImportBusy(false);
  }
}

async function commitStaffImport() {
  if (!importPreview || importPreview.summary.errors > 0) {
    setMessage("Please correct all import errors before continuing.");
    return;
  }

  if (!window.confirm("Are you sure you want to import these staff records?")) {
    return;
  }

  setImportBusy(true);

  try {
    const data = await api("/staff-directory/import", {
      method: "POST",
      body: JSON.stringify({ rows: importRows })
    });

    setMessage(
      `Import successful. Added: ${data.summary.added}, Updated: ${data.summary.updated}.`
    );

    setImportRows([]);
    setImportPreview(null);
    setImportFileName("");

    await loadData();
  } catch (error) {
    setMessage(error.message);
  } finally {
    setImportBusy(false);
  }
}
  if (!token || !user) {
    return (
      <div className="login-page">
        <div className="login-card">
          <div className="login-brand-logo">
            <img src="/images/delhi-police-logo.png" alt="Delhi Police logo placeholder"/>
          </div>

          <h1>Staff Deployment</h1>
          <p>Management System</p>

          <div style={{ display: "flex", gap: 8, margin: "12px 0" }}>
            <button type="button" className={loginMode === "officer" ? "" : "secondary"} style={{ flex: 1 }}
              onClick={() => { setLoginMode("officer"); setForgotOpen(false); setLogin({ username: "", password: "" }); setMessage(""); }}>Officer Login</button>
            <button type="button" className={loginMode === "staff" ? "" : "secondary"} style={{ flex: 1 }}
              onClick={() => { setLoginMode("staff"); setForgotOpen(false); setLogin({ username: "", password: "" }); setMessage(""); }}>Staff Login (PIS No.)</button>
          </div>

          {message && (
            <div className="message">{message}</div>
          )}

          {forgotOpen ? (
            loginMode === "staff" ? (
              <form onSubmit={submitForgotPassword}>
                <label>PIS No.</label>
                <input value={forgotForm.pis_no} inputMode="numeric" required
                  onChange={e => setForgotForm({ ...forgotForm, pis_no: e.target.value })} />
                <label>Registered Mobile No.</label>
                <input value={forgotForm.mobile_number} inputMode="tel" placeholder="Mobile number saved in the staff directory" required
                  onChange={e => setForgotForm({ ...forgotForm, mobile_number: e.target.value })} />
                <label>New Password (minimum 8 characters)</label>
                <PasswordInput value={forgotForm.new_password} required
                  onChange={e => setForgotForm({ ...forgotForm, new_password: e.target.value })} />
                <label>Confirm New Password</label>
                <PasswordInput value={forgotForm.confirm} required
                  onChange={e => setForgotForm({ ...forgotForm, confirm: e.target.value })} />
                <button type="submit">Reset Password</button>
              </form>
            ) : (
              <div className="message">
                Officers: please ask the Administrator to reset your password
                (Officer Management → Reset Password), then change it after you log in.
              </div>
            )
          ) : (
            <form onSubmit={loginUser}>
            <label>{loginMode === "staff" ? "Login ID (PIS No.)" : "Username"}</label>

            <input
              value={login.username}
              inputMode={loginMode === "staff" ? "numeric" : undefined}
              placeholder={loginMode === "staff" ? "Enter your PIS No." : ""}
              onChange={e => setLogin({
                ...login,
                username: e.target.value
              })}
              required
            />

            <label>Password</label>

            <PasswordInput
              value={login.password}
              placeholder={loginMode === "staff" ? "Your PIS No. (default password)" : ""}
              onChange={e => setLogin({
                ...login,
                password: e.target.value
              })}
              required
            />

            <button type="submit">Login</button>
          </form>
          )}
          <button type="button" onClick={() => { setForgotOpen(!forgotOpen); setMessage(""); }}
            style={{ background: "none", border: 0, boxShadow: "none", color: "#2563eb", textDecoration: "underline", cursor: "pointer", marginTop: 10, padding: 0, fontSize: 14 }}>
            {forgotOpen ? "← Back to login" : "Forgot password?"}
          </button>

          <small>{loginMode === "staff" ? "Staff: Login ID and password are both your PIS No. to view your deployments." : "Authorized users only"}</small>
        </div>
      </div>
    );
  }


  const changePasswordModal = pwOpen ? (
    <div className="pw-overlay" onClick={() => setPwOpen(false)}>
      <style>{`
.pw-overlay{position:fixed;inset:0;z-index:9999;display:flex;align-items:center;justify-content:center;padding:16px;background:rgba(2,6,23,.65);backdrop-filter:blur(4px)}
.pw-box{width:100%;max-width:400px;padding:22px;border-radius:18px;background:#fff;color:#111827;box-shadow:0 30px 60px rgba(0,0,0,.5);font-family:"Segoe UI",system-ui,Arial,sans-serif}
.pw-box h3{margin:0 0 4px}.pw-box p{margin:0 0 12px;color:#4b5563;font-size:13px}
.pw-box label{display:block;margin:10px 0 4px;font-size:13px;font-weight:600}
.pw-box input{width:100%;padding:10px;border:1px solid #cbd5e1;border-radius:8px;font-size:15px}
.pw-actions{display:flex;gap:10px;justify-content:flex-end;margin-top:16px}
.pw-actions button{padding:9px 16px;border-radius:8px;border:0;cursor:pointer;font-weight:700}
.pw-actions .go{background:#1d4ed8;color:#fff}.pw-actions .no{background:#e5e7eb;color:#111827}
.pw-msg{padding:8px 10px;border-radius:8px;font-size:13px;margin-bottom:6px}.pw-msg.ok{background:#dcfce7;color:#166534}.pw-msg.err{background:#fee2e2;color:#991b1b}
`}</style>
      <form className="pw-box" onClick={e => e.stopPropagation()} onSubmit={submitPasswordChange}>
        <h3>Change Password</h3>
        <p>Logged in as <b>{user.name || user.username}</b> ({user.role}).</p>
        {pwMsg.m && <div className={"pw-msg " + pwMsg.t}>{pwMsg.m}</div>}
        <label>Current password</label>
        <PasswordInput value={pwForm.current} required autoComplete="current-password" onChange={e => setPwForm({ ...pwForm, current: e.target.value })} />
        <label>New password (minimum {user.role === "staff" ? 8 : 12} characters)</label>
        <PasswordInput value={pwForm.next} required autoComplete="new-password" onChange={e => setPwForm({ ...pwForm, next: e.target.value })} />
        <label>Confirm new password</label>
        <PasswordInput value={pwForm.confirm} required autoComplete="new-password" onChange={e => setPwForm({ ...pwForm, confirm: e.target.value })} />
        <div className="pw-actions">
          <button type="button" className="no" onClick={() => setPwOpen(false)}>Close</button>
          <button type="submit" className="go" disabled={pwBusy}>{pwBusy ? "Saving…" : "Change Password"}</button>
        </div>
      </form>
    </div>
  ) : null;

  const officerResetModal = officerReset ? (
    <div className="pw-overlay" onClick={() => setOfficerReset(null)}>
      <style>{`
.pw-overlay{position:fixed;inset:0;z-index:9999;display:flex;align-items:center;justify-content:center;padding:16px;background:rgba(2,6,23,.65);backdrop-filter:blur(4px)}
.pw-box{width:100%;max-width:400px;padding:22px;border-radius:18px;background:#fff;color:#111827;box-shadow:0 30px 60px rgba(0,0,0,.5);font-family:"Segoe UI",system-ui,Arial,sans-serif}
.pw-box h3{margin:0 0 4px}.pw-box p{margin:0 0 12px;color:#4b5563;font-size:13px}
.pw-box label{display:block;margin:10px 0 4px;font-size:13px;font-weight:600}
.pw-box input{width:100%;padding:10px;border:1px solid #cbd5e1;border-radius:8px;font-size:15px}
.pw-actions{display:flex;gap:10px;justify-content:flex-end;margin-top:16px}
.pw-actions button{padding:9px 16px;border-radius:8px;border:0;cursor:pointer;font-weight:700}
.pw-actions .go{background:#1d4ed8;color:#fff}.pw-actions .no{background:#e5e7eb;color:#111827}
.pw-msg{padding:8px 10px;border-radius:8px;font-size:13px;margin-bottom:6px}.pw-msg.ok{background:#dcfce7;color:#166534}.pw-msg.err{background:#fee2e2;color:#991b1b}
`}</style>
      <form className="pw-box" onClick={e => e.stopPropagation()} onSubmit={submitOfficerReset}>
        <h3>Reset Officer Password</h3>
        <p>Enter a new temporary password (minimum 12 characters). Ask the officer to change it after logging in.</p>
        <label>New temporary password</label>
        <PasswordInput value={officerReset.pw} required minLength={12} autoComplete="new-password"
          onChange={e => setOfficerReset({ ...officerReset, pw: e.target.value })} />
        <div className="pw-actions">
          <button type="button" className="no" onClick={() => setOfficerReset(null)}>Cancel</button>
          <button type="submit" className="go">Reset Password</button>
        </div>
      </form>
    </div>
  ) : null;

  if (user.role === "staff") {
    const today = getLocalDateString();
    const m = myData || { staff: null, deployments: [], visits: [] };
    const prof = { ...user, ...(m.staff || {}) };
    const keepDay = day => myTab === "all" || (myTab === "today" ? day === today : day >= today);
    const keepVisit = v => myTab === "all" || (myTab === "today" ? stmtDay(v.arrival_date) <= today && stmtDay(v.departure_date) >= today : stmtDay(v.departure_date) >= today);
    const myDuties = m.deployments.filter(d => keepDay(stmtDay(d.duty_date))).sort((a, b) => stmtDay(a.duty_date).localeCompare(stmtDay(b.duty_date)));
    const myVisitRows = m.visits.filter(keepVisit).flatMap(v => v.my_assignments.map(a => ({ v, a })));
    const todayCount = m.deployments.filter(d => stmtDay(d.duty_date) === today).length + m.visits.filter(v => stmtDay(v.arrival_date) <= today && stmtDay(v.departure_date) >= today).reduce((n, v) => n + v.my_assignments.length, 0);
    const upcomingCount = m.deployments.filter(d => stmtDay(d.duty_date) > today).length + m.visits.filter(v => stmtDay(v.arrival_date) > today).reduce((n, v) => n + v.my_assignments.length, 0);
    const printMine = () => { if (!printStaffStatement({ from: stmtFrom, to: stmtTo, profile: prof, visits: m.visits, deployments: m.deployments })) setMessage("Pop-up blocked. Allow pop-ups to print."); };
    return (
      <div className="sp-wrap">
        {changePasswordModal}
        <style>{`
.sp-wrap{min-height:100vh;padding:22px;color:#e8eefc;font-family:"Segoe UI",system-ui,Arial,sans-serif;background:radial-gradient(1000px 500px at 5% -10%,#1d4ed8 0%,transparent 60%),radial-gradient(800px 480px at 100% 0%,#9a3412 0%,transparent 55%),linear-gradient(160deg,#070d22,#0a1430 55%,#050914)}
.sp-wrap *{box-sizing:border-box}.sp-top{display:flex;flex-wrap:wrap;justify-content:space-between;align-items:center;gap:12px;margin-bottom:20px}
.sp-top h1{margin:0;font-size:24px;background:linear-gradient(90deg,#fde68a,#f59e0b 45%,#fff);-webkit-background-clip:text;background-clip:text;color:transparent}
.sp-top p{margin:2px 0 0;color:#9fb3d9;font-size:12px;letter-spacing:1.5px;text-transform:uppercase}
.sp-btn{border:0;border-radius:12px;padding:10px 16px;font-weight:700;cursor:pointer;color:#1c1203;background:linear-gradient(180deg,#fde68a,#f59e0b);box-shadow:0 4px 0 #92400e,0 10px 16px rgba(0,0,0,.4)}
.sp-btn.alt{color:#fff;background:linear-gradient(180deg,#3b82f6,#1d4ed8);box-shadow:0 4px 0 #1e3a8a,0 10px 16px rgba(0,0,0,.4)}
.sp-card{padding:18px;border-radius:20px;margin-bottom:18px;background:linear-gradient(160deg,rgba(255,255,255,.12),rgba(255,255,255,.03));border:1px solid rgba(255,255,255,.15);box-shadow:0 24px 40px -20px rgba(0,0,0,.75)}
.sp-prof{display:grid;grid-template-columns:repeat(auto-fit,minmax(170px,1fr));gap:12px}.sp-prof div{padding:10px 12px;border-radius:12px;background:rgba(2,6,23,.45)}
.sp-prof small{display:block;color:#8ea3cc;font-size:11px;letter-spacing:1px;text-transform:uppercase}.sp-prof b{font-size:16px}
.sp-kpis{display:grid;grid-template-columns:repeat(auto-fit,minmax(150px,1fr));gap:14px;margin-bottom:18px}
.sp-kpi{padding:16px;border-radius:18px;text-align:center;background:linear-gradient(145deg,rgba(255,255,255,.16),rgba(255,255,255,.03));border:1px solid rgba(255,255,255,.18);box-shadow:0 8px 0 -2px #1d4ed8,0 20px 30px -14px rgba(0,0,0,.7)}
.sp-kpi b{display:block;font-size:38px;color:#fde68a}.sp-kpi span{font-size:12px;letter-spacing:1.2px;text-transform:uppercase;color:#b6c6e6}
.sp-tabs{display:flex;gap:8px;flex-wrap:wrap;margin-bottom:12px}.sp-tabs button{border:1px solid rgba(255,255,255,.2);background:rgba(255,255,255,.07);color:#e8eefc;padding:7px 16px;border-radius:99px;cursor:pointer;font-weight:600}
.sp-tabs button.on{background:linear-gradient(180deg,#fde68a,#f59e0b);color:#1c1203;border-color:transparent}
.sp-wrap h3{margin:0 0 10px}.sp-scroll{overflow-x:auto}.sp-wrap table{width:100%;border-collapse:separate;border-spacing:0 6px;min-width:640px}
.sp-wrap th{text-align:left;padding:8px 10px;font-size:11px;letter-spacing:.8px;text-transform:uppercase;color:#fde68a;background:#14213f}
.sp-wrap td{padding:9px 10px;background:rgba(255,255,255,.07)}.sp-empty{padding:20px;text-align:center;color:#8ea3cc;border:1px dashed rgba(255,255,255,.2);border-radius:14px}
.sp-print{display:flex;flex-wrap:wrap;gap:10px;align-items:flex-end}.sp-print label{display:flex;flex-direction:column;font-size:11px;letter-spacing:1px;text-transform:uppercase;color:#9fb3d9;gap:4px}
.sp-print input{background:rgba(2,6,23,.6);color:#fff;border:1px solid rgba(255,255,255,.2);border-radius:10px;padding:8px 10px;color-scheme:dark}
.sp-msg{margin-bottom:14px;padding:10px 14px;border-radius:12px;background:rgba(251,113,133,.18);border:1px solid rgba(251,113,133,.5)}
`}</style>
        <div className="sp-top">
          <div style={{ display: "flex", alignItems: "center", gap: 14 }}>
            <img src="/images/delhi-police-logo.png" alt="Delhi Police" style={{ height: 56 }} />
            <div><h1>My Deployment</h1><p>VPP Deployment Cell • Delhi Police</p></div>
          </div>
          <div style={{ display: "flex", gap: 10, alignItems: "center" }}>
            <span>{prof.name || prof.username}</span>
            <button className="sp-btn alt" onClick={() => loadMyDeployments(user)}>Refresh</button>
            <button className="sp-btn alt" onClick={openPasswordDialog}>Change Password</button>
            <button className="sp-btn" onClick={logout}>Logout</button>
          </div>
        </div>
        {message && <div className="sp-msg">{message}</div>}

        <div className="sp-card"><div className="sp-prof">
          <div><small>Name</small><b>{prof.name || "—"}</b></div>
          <div><small>Designation</small><b>{prof.designation || "—"}</b></div>
          <div><small>Belt No.</small><b>{prof.belt_number || "—"}</b></div>
          <div><small>PIS No.</small><b>{prof.pis_no || prof.username || "—"}</b></div>
          <div><small>Mobile No.</small><b>{prof.mobile_number || "—"}</b></div>
        </div></div>

        <div className="sp-kpis">
          <div className="sp-kpi"><b><D3Count value={todayCount} /></b><span>On duty today</span></div>
          <div className="sp-kpi"><b><D3Count value={upcomingCount} /></b><span>Upcoming duties</span></div>
          <div className="sp-kpi"><b><D3Count value={m.deployments.length + m.visits.reduce((n, v) => n + v.my_assignments.length, 0)} /></b><span>Total duties</span></div>
        </div>

        <div className="sp-card">
          <div className="sp-tabs">
            {[["today", "Today"], ["upcoming", "Today & Upcoming"], ["all", "All"]].map(([k, l]) => <button key={k} className={myTab === k ? "on" : ""} onClick={() => setMyTab(k)}>{l}</button>)}
          </div>
          <h3>Protectee Deployment</h3>
          {myData === null ? <div className="sp-empty">Loading…</div> : myVisitRows.length === 0 ? <div className="sp-empty">No protectee duties for this view.</div> : (
            <div className="sp-scroll"><table><thead><tr><th>Protectee</th><th>Place of Stay / Duty</th><th>Arrival</th><th>Departure</th><th>Duty Type</th><th>Duty Place</th><th>Reporting</th><th>Status</th></tr></thead>
              <tbody>{myVisitRows.map(({ v, a }, i) => <tr key={`${v.id}-${a.id || i}`}><td><b>{v.protectee_name}</b><br /><small>{v.protectee_designation}</small></td><td>{v.stay_duty_place || "—"}</td><td>{stmtDay(v.arrival_date)}</td><td>{stmtDay(v.departure_date)}</td><td>{a.duty_type}</td><td>{a.duty_location || "—"}</td><td>{a.reporting_time || "—"}</td><td>{a.duty_status || "Assigned"}</td></tr>)}</tbody></table></div>
          )}
        </div>

        <div className="sp-card">
          <h3>Assigned Duty</h3>
          {myData === null ? <div className="sp-empty">Loading…</div> : myDuties.length === 0 ? <div className="sp-empty">No assigned duties for this view.</div> : (
            <div className="sp-scroll"><table><thead><tr><th>Date</th><th>Duty Type</th><th>Duty Place</th><th>Reporting</th><th>Status</th></tr></thead>
              <tbody>{myDuties.map(d => <tr key={d.id}><td>{stmtDay(d.duty_date)}</td><td>{d.duty_type || "—"}</td><td>{d.duty_location || "—"}</td><td>{d.reporting_time || "—"}</td><td>{d.duty_status || "Assigned"}</td></tr>)}</tbody></table></div>
          )}
        </div>

        <div className="sp-card">
          <h3>Print My Statement</h3>
          <div className="sp-print">
            <label>From<input type="date" value={stmtFrom} onChange={e => setStmtFrom(e.target.value)} /></label>
            <label>To<input type="date" value={stmtTo} onChange={e => setStmtTo(e.target.value)} /></label>
            <button className="sp-btn" onClick={printMine}>🖨 Print Statement</button>
          </div>
        </div>
      </div>
    );
  }

  // ===== 3D dashboard data =====
  const d3Fmt = dt => `${dt.getFullYear()}-${String(dt.getMonth() + 1).padStart(2, "0")}-${String(dt.getDate()).padStart(2, "0")}`;
  const d3Day = value => String(value || "").slice(0, 10);
  const d3Week = Array.from({ length: 7 }, (_, i) => {
    const base = new Date(`${selectedDate || getLocalDateString()}T00:00:00`);
    base.setDate(base.getDate() + i);
    const key = d3Fmt(base);
    const dutyCount = deployments.filter(d => d3Day(d.duty_date) === key && d.duty_status !== "Cancelled").length;
    const protecteeCount = protecteeVisits.reduce((sum, v) =>
      d3Day(v.arrival_date) <= key && d3Day(v.departure_date) >= key
        ? sum + (v.staff_assignments || []).filter(a => a.duty_status !== "Cancelled").length
        : sum, 0);
    return {
      key,
      label: base.toLocaleDateString("en-IN", { weekday: "short" }),
      dm: base.toLocaleDateString("en-IN", { day: "2-digit", month: "short" }),
      total: dutyCount + protecteeCount,
      dutyCount,
      protecteeCount
    };
  });
  const d3Max = Math.max(1, ...d3Week.map(d => d.total));
  const d3ActiveVisits = protecteeVisits.filter(v => d3Day(v.arrival_date) <= selectedDate && d3Day(v.departure_date) >= selectedDate);
  const d3StatusTotal = assignedCount + completedDateCount + cancelledDateCount;
  const d3Pct = n => (d3StatusTotal ? (n / d3StatusTotal) * 100 : 0);
  const d3Donut = d3StatusTotal === 0
    ? "conic-gradient(#33415c 0 100%)"
    : `conic-gradient(#38bdf8 0 ${d3Pct(assignedCount)}%, #34d399 ${d3Pct(assignedCount)}% ${d3Pct(assignedCount) + d3Pct(completedDateCount)}%, #fb7185 ${d3Pct(assignedCount) + d3Pct(completedDateCount)}% 100%)`;
  const d3Utilisation = totalStaff ? Math.round((assignedCount / totalStaff) * 100) : 0;
  const d3Kpis = [
    { label: "Total Staff", value: totalStaff, icon: "👮", tone: "blue", page: "staff" },
    { label: "Deployments Today", value: totalDateAssignments, icon: "📋", tone: "violet", page: "assignDuty" },
    { label: "Assigned Staff", value: assignedCount, icon: "🛡️", tone: "gold", page: "assignDuty" },
    { label: "Available Staff", value: availableCount, icon: "✅", tone: "green", page: "leave" },
    { label: "Protectee Visits", value: d3ActiveVisits.length, icon: "⭐", tone: "rose", page: "protectees" }
  ];

  const d3Board = [
    ...selectedDateDeployments.filter(d => d.duty_status !== "Cancelled").map(d => ({
      key: "d" + d.id, row: d, name: d.name, designation: d.designation, type: d.duty_type || "General",
      place: d.duty_location, time: d.reporting_time, who: ""
    })),
    ...d3ActiveVisits.flatMap(v => (v.staff_assignments || []).filter(a => a.duty_status !== "Cancelled").map(a => ({
      key: "p" + a.id, row: a, name: a.name, designation: a.designation, type: a.duty_type || "PSO",
      place: a.duty_location || v.stay_duty_place, time: a.reporting_time, who: v.protectee_name
    })))
  ];
  const d3TypeMap = d3Board.reduce((m, b) => { m[b.type] = (m[b.type] || 0) + 1; return m; }, {});
  const d3Types = Object.entries(d3TypeMap).sort((a, b) => b[1] - a[1]).slice(0, 5);
  const d3TypeMax = Math.max(1, ...d3Types.map(t => t[1]));
  const d3Tilt = e => {
    const el = e.currentTarget, r = el.getBoundingClientRect();
    el.style.setProperty("--ry", `${((e.clientX - r.left) / r.width - 0.5) * 16}deg`);
    el.style.setProperty("--rx", `${-((e.clientY - r.top) / r.height - 0.5) * 16}deg`);
  };
  const d3TiltReset = e => { e.currentTarget.style.setProperty("--ry", "0deg"); e.currentTarget.style.setProperty("--rx", "0deg"); };

  const phase5PageStyle = page => ({ display: activePage === page ? "block" : "none" });
  const pageOptions = [
    ["dashboard", "Dashboard"],
    ["protectees", "Protectee Deployments"],
    ["assignDuty", "Assign Staff Duty"],
    ["protecteeMaster", "Protectee List"],
    ["staff", "Staff Management"],
    ["vehicles", "Vehicle Management"],
    ["drivers", "Driver Management"],
    ["leave", "Leave Management"],
    ["statement", "Print Statement"],
    ["reports", "Reports"]
  ];
  if (isAdmin) pageOptions.push(["officers", "Officer Management"], ["audit", "Audit Logs"]);

  function handlePageChange(event) {
    const page = event.target.value;
    setActivePage(page);
    if (page === "leave") loadData();
    if (page === "officers" && isAdmin) loadOfficerAccounts();
    if (page === "audit" && isAdmin) loadAuditLogs();
  }

  return (
    <div className="app">
      {changePasswordModal}
      {officerResetModal}

      <header className="topbar">
        <div className="topbar-brand">
          <img className="delhi-police-logo" src="/images/delhi-police-logo.png" alt="Delhi Police logo placeholder"/>
          <div>
            <h1>Staff Deployment System</h1>
            <p>Delhi Police | Department Administration</p>
          </div>
        </div>

        <nav className="phase5-nav" aria-label="Main pages">
          <label htmlFor="main-page-menu">Open page:</label>
          <select id="main-page-menu" value={activePage} onChange={handlePageChange}>
            {pageOptions.map(([page, label]) => <option key={page} value={page}>{label}</option>)}
          </select>
        </nav>
        <div className="profile">
          <span>
            {user.username} ({user.role})
          </span>

          <button onClick={openPasswordDialog}>
            Change Password
          </button>

          <button onClick={logout}>
            Logout
          </button>
        </div>
      </header>

      <section className="staff-visual-strip" aria-label="Delhi Police personnel banner">
        <img className="staff-visual-photo commando-photo" src="/images/commando-photo.png" alt="Illustrative commando portrait" />
        <div className="staff-visual-title" onMouseMove={d3Tilt} onMouseLeave={d3TiltReset}>
          <style>{`
.staff-visual-strip{perspective:1000px}
.staff-visual-strip .staff-visual-title{--rx:0deg;--ry:0deg;position:relative;display:flex!important;flex-direction:column;align-items:center;justify-content:center;gap:6px;
  overflow:hidden;text-align:center;padding:16px 22px!important;margin:0 12px;border-radius:20px;isolation:isolate;transform-style:preserve-3d;
  transform:rotateX(var(--rx)) rotateY(var(--ry));transition:transform .18s ease-out;
  background:radial-gradient(520px 160px at 50% 0%,rgba(96,165,250,.45),transparent 70%),linear-gradient(160deg,#0c2a6b 0%,#0a1a4a 55%,#060f2d 100%)!important;
  border:1px solid rgba(253,224,138,.55);
  box-shadow:0 22px 34px -14px rgba(0,0,0,.75),0 8px 0 -2px #92400e,0 0 0 1px rgba(255,255,255,.06) inset,0 1px 0 rgba(255,255,255,.35) inset}
.staff-visual-strip .staff-visual-title::before{content:"";position:absolute;inset:auto -10% -2px -10%;height:55%;z-index:-1;opacity:.35;
  background-image:linear-gradient(rgba(147,180,255,.8) 1px,transparent 1px),linear-gradient(90deg,rgba(147,180,255,.8) 1px,transparent 1px);background-size:28px 28px;
  transform:perspective(260px) rotateX(60deg);transform-origin:bottom;animation:vtgrid 5s linear infinite;
  -webkit-mask-image:linear-gradient(to top,#000,transparent);mask-image:linear-gradient(to top,#000,transparent)}
.staff-visual-strip .staff-visual-title::after{content:"";position:absolute;top:0;left:-60%;width:40%;height:100%;z-index:1;pointer-events:none;
  background:linear-gradient(100deg,transparent,rgba(255,255,255,.28),transparent);transform:skewX(-20deg);animation:vtshine 5s ease-in-out infinite}
@keyframes vtgrid{to{background-position:0 28px}}
@keyframes vtshine{0%,55%{left:-60%}100%{left:150%}}
.staff-visual-title .vt-top{display:flex;align-items:center;gap:12px;transform:translateZ(46px)}
.staff-visual-title .vt-top i{display:block;width:54px;height:3px;border-radius:3px;background:linear-gradient(90deg,transparent,#fcd34d);box-shadow:0 2px 6px rgba(245,158,11,.7)}
.staff-visual-title .vt-top i:last-child{transform:scaleX(-1)}
.staff-visual-title .vt-name{font-size:30px!important;font-weight:900!important;letter-spacing:5px!important;line-height:1;color:#fde68a!important;
  text-shadow:0 1px 0 #f59e0b,0 2px 0 #d97706,0 3px 0 #b45309,0 4px 0 #92400e,0 5px 0 #78350f,0 6px 0 #451a03,0 14px 18px rgba(0,0,0,.6),0 0 22px rgba(251,191,36,.35)}
.staff-visual-title .vt-sub{font-size:17px!important;font-weight:800!important;letter-spacing:.8px;color:#fff!important;transform:translateZ(30px);
  text-shadow:0 1px 0 #93c5fd,0 2px 0 #3b82f6,0 3px 0 #1d4ed8,0 4px 0 #1e3a8a,0 10px 14px rgba(0,0,0,.55)}
.staff-visual-title .vt-pills{display:flex;gap:10px;margin-top:4px;transform:translateZ(38px)}
.staff-visual-title .vt-pills b{padding:3px 14px;border-radius:99px;font-size:11px;font-weight:800;letter-spacing:1.6px;text-transform:uppercase;color:#1c1203;
  background:linear-gradient(180deg,#fde68a,#f59e0b);box-shadow:0 3px 0 #92400e,0 7px 10px rgba(0,0,0,.45),inset 0 1px 0 rgba(255,255,255,.7)}
@media(max-width:700px){.staff-visual-title .vt-name{font-size:20px!important;letter-spacing:3px!important}.staff-visual-title .vt-sub{font-size:13px!important}}
`}</style>
          <div className="vt-top"><i /><span className="vt-name">DELHI POLICE</span><i /></div>
          <strong className="vt-sub">Staff Deployment Management System</strong>
          <div className="vt-pills"><b>Peace</b><b>Service</b><b>Justice</b></div>
        </div>
        <img className="staff-visual-photo pso-photo" src="/images/pso-photo.png" alt="Illustrative personal security officer portrait" />
      </section>

      {message && (
        <div className="message">{message}</div>
      )}

      {isAdmin && activePage === "audit" && (
        <section className="panel">
          <div className="section-heading">
            <h2>Audit Logs</h2>
            <button
              type="button"
              className="secondary"
              onClick={loadAuditLogs}
            >
              Refresh Logs
            </button>
          </div>

          <p>Recent administrative activities (latest records first).</p>

          <div className="table-wrap">
            <table>
              <thead>
                <tr>
                  <th>Date / Time</th>
                  <th>User</th>
                  <th>Role</th>
                  <th>Action</th>
                  <th>Record Type</th>
                  <th>Record ID</th>
                  <th>Details</th>
                </tr>
              </thead>
              <tbody>
                {auditLogs.map((log, index) => (
                  <tr key={log.id || index}>
                    <td>{log.created_at || log.timestamp || "—"}</td>
                    <td>{log.actor_username || "—"}</td>
                    <td>{log.actor_role || "—"}</td>
                    <td>{log.action || "—"}</td>
                    <td>{log.entity_type || "—"}</td>
                    <td>{log.entity_id || "—"}</td>
                    <td>{log.details || "—"}</td>
                  </tr>
                ))}
                {auditLogs.length === 0 && (
                  <tr>
                    <td colSpan={7}>No audit records found yet.</td>
                  </tr>
                )}
              </tbody>
            </table>
          </div>
        </section>
      )}
{isAdmin && activePage === "officers" && (
  <section className="panel">
    <div className="section-heading">
      <h2>Officer Account Management</h2>

      <button
        type="button"
        className="secondary"
        onClick={loadOfficerAccounts}
      >
        Refresh Accounts
      </button>
    </div>

    <p>
      View, activate, deactivate and reset officer accounts.
    </p>

    <div className="table-wrap">
      <table>
        <thead>
          <tr>
            <th>ID</th>
            <th>Username</th>
            <th>Role</th>
            <th>Status</th>
            <th>Created</th>
            <th>Actions</th>
          </tr>
        </thead>

        <tbody>
          {officerAccounts.map(officer => (
            <tr key={officer.id}>
              <td>{officer.id}</td>

              <td>{officer.username}</td>

              <td>{officer.role}</td>

              <td>
                {officer.is_active ? "Active" : "Inactive"}
              </td>

              <td>{officer.created_at || "—"}</td>

              <td>
                <div className="actions">
                  <button
                    type="button"
                    onClick={() =>
                      changeOfficerStatus(
                        officer.id,
                        !officer.is_active
                      )
                    }
                  >
                    {officer.is_active ? "Deactivate" : "Activate"}
                  </button>

                  <button
                    type="button"
                    className="secondary"
                    onClick={() => resetOfficerPassword(officer.id)}
                  >
                    Reset Password
                  </button>
                </div>
              </td>
            </tr>
          ))}

          {officerAccounts.length === 0 && (
            <tr>
              <td colSpan={6}>
                No officer accounts found.
              </td>
            </tr>
          )}
        </tbody>
      </table>
    </div>
  </section>
)}
      <section className="panel" style={phase5PageStyle("statement")}>
  <h2>Print Statement</h2>
  <p>Print the complete protectee deployment together with all staff assigned duty for a date or date range.</p>
  <div className="form-grid">
    <div><label>From Date</label><input type="date" value={stmtFrom} onChange={e => setStmtFrom(e.target.value)} /></div>
    <div><label>To Date</label><input type="date" value={stmtTo} onChange={e => setStmtTo(e.target.value)} /></div>
    <div><label>Statement Contents</label>
      <select value={stmtScope} onChange={e => setStmtScope(e.target.value)}>
        <option value="all">Complete (Protectee Deployment + Staff Assigned Duty)</option>
        <option value="protectees">Protectee Deployment only</option>
        <option value="duties">Staff Assigned Duty only</option>
      </select></div>
  </div>
  <p><b>{protecteeVisits.filter(v => stmtOverlap(v, stmtFrom, stmtTo)).length}</b> protectee deployment(s) and <b>{deployments.filter(d => stmtInRange(stmtDay(d.duty_date), stmtFrom, stmtTo)).length}</b> staff duty record(s) in this period.</p>
  <button type="button" onClick={() => { if (!printAdminStatement({ from: stmtFrom, to: stmtTo, scope: stmtScope, visits: protecteeVisits, deployments, infoOf: getStaffInfo })) setMessage("Pop-up blocked. Allow pop-ups to print."); }}>🖨 Print Statement</button>
</section>

<section className="d3-stage" style={phase5PageStyle("dashboard")}>
  <style>{`
.d3-stage{position:relative;overflow:hidden;border-radius:28px;padding:30px;margin-bottom:24px;color:#e8eefc;isolation:isolate;
  background:radial-gradient(1100px 520px at 8% -10%,#1d4ed8 0%,transparent 58%),radial-gradient(900px 520px at 105% 0%,#9a3412 0%,transparent 55%),linear-gradient(160deg,#070d22,#0a1430 55%,#050914);
  box-shadow:0 40px 80px -24px rgba(2,6,23,.85),inset 0 1px 0 rgba(255,255,255,.1);font-family:"Segoe UI",system-ui,Arial,sans-serif}
.d3-stage *{box-sizing:border-box}
.d3-floor{position:absolute;left:-20%;right:-20%;bottom:-10px;height:60%;z-index:-1;opacity:.28;pointer-events:none;
  background-image:linear-gradient(rgba(125,160,255,.55) 1px,transparent 1px),linear-gradient(90deg,rgba(125,160,255,.55) 1px,transparent 1px);
  background-size:46px 46px;transform:perspective(520px) rotateX(62deg);transform-origin:bottom;animation:d3grid 6s linear infinite;
  -webkit-mask-image:linear-gradient(to top,#000,transparent 85%);mask-image:linear-gradient(to top,#000,transparent 85%)}
@keyframes d3grid{to{background-position:0 46px}}
.d3-orb{position:absolute;z-index:-1;border-radius:50%;filter:blur(64px);opacity:.5;pointer-events:none;animation:d3float 9s ease-in-out infinite}
.d3-orb.a{width:240px;height:240px;background:#f59e0b;top:-70px;right:10%}.d3-orb.b{width:280px;height:280px;background:#3b82f6;bottom:-100px;left:-50px;animation-delay:-4s}
@keyframes d3float{0%,100%{transform:translateY(0)}50%{transform:translateY(24px)}}
.d3-hero{display:flex;flex-wrap:wrap;justify-content:space-between;align-items:center;gap:20px;margin-bottom:30px}
.d3-brand{display:flex;align-items:center;gap:26px}
.d3-coin-scene{position:relative;width:104px;height:104px;perspective:700px;flex:none;margin:4px 12px 4px 4px}
.d3-coin{position:relative;width:100%;height:100%;transform-style:preserve-3d;animation:d3coin 7s linear infinite}
.d3-coin img{position:absolute;inset:0;width:100%;height:100%;object-fit:contain;filter:drop-shadow(0 10px 10px rgba(0,0,0,.55)) drop-shadow(0 0 14px rgba(251,191,36,.35))}
.d3-coin img.f{transform:translateZ(4px)}.d3-coin img.b{transform:rotateY(180deg) translateZ(4px)}
.d3-coin-shadow{position:absolute;left:14%;right:14%;bottom:-14px;height:14px;border-radius:50%;background:radial-gradient(closest-side,rgba(0,0,0,.55),transparent);animation:d3shadow 7s linear infinite}
@keyframes d3coin{from{transform:rotateY(0)}to{transform:rotateY(360deg)}}
@keyframes d3shadow{0%,50%,100%{transform:scaleX(1);opacity:.9}25%,75%{transform:scaleX(.25);opacity:.5}}
.d3-title{margin:0;font-size:34px;font-weight:900;letter-spacing:.5px;line-height:1.05;
  background:linear-gradient(90deg,#fde68a,#f59e0b 38%,#fff 72%);-webkit-background-clip:text;background-clip:text;color:transparent;
  filter:drop-shadow(0 4px 0 rgba(0,0,0,.4)) drop-shadow(0 10px 14px rgba(0,0,0,.35))}
.d3-sub{margin:8px 0 0;color:#9fb3d9;font-size:12px;letter-spacing:2.2px;text-transform:uppercase}
.d3-date{display:flex;flex-direction:column;gap:5px;padding:12px 16px;border-radius:16px;background:rgba(255,255,255,.07);border:1px solid rgba(255,255,255,.15);
  backdrop-filter:blur(12px);box-shadow:0 14px 28px rgba(0,0,0,.4),inset 0 1px 0 rgba(255,255,255,.2)}
.d3-date span{font-size:11px;letter-spacing:1.4px;text-transform:uppercase;color:#9fb3d9}
.d3-date input{background:rgba(2,6,23,.6);color:#fff;border:1px solid rgba(255,255,255,.2);border-radius:10px;padding:8px 10px;font-size:15px;color-scheme:dark}
.d3-kpis{display:grid;grid-template-columns:repeat(auto-fit,minmax(176px,1fr));gap:20px;perspective:1200px;margin-bottom:28px}
.d3-card{--rx:0deg;--ry:0deg;position:relative;padding:20px 18px 18px;border-radius:22px;transform-style:preserve-3d;overflow:hidden;
  transform:rotateX(var(--rx)) rotateY(var(--ry));transition:transform .16s ease-out,box-shadow .25s;
  background:linear-gradient(145deg,rgba(255,255,255,.16),rgba(255,255,255,.03));border:1px solid rgba(255,255,255,.18);
  box-shadow:0 26px 40px -14px rgba(0,0,0,.7),0 8px 0 -2px var(--edge),inset 0 1px 0 rgba(255,255,255,.3);animation:d3bob 5s ease-in-out infinite}
.d3-card:nth-child(2n){animation-delay:-1.2s}.d3-card:nth-child(3n){animation-delay:-2.4s}
@keyframes d3bob{0%,100%{translate:0 0}50%{translate:0 -6px}}
.d3-card:hover{box-shadow:0 40px 56px -16px rgba(0,0,0,.8),0 10px 0 -2px var(--edge),0 0 44px -6px var(--glow),inset 0 1px 0 rgba(255,255,255,.35)}
.d3-card::before{content:"";position:absolute;width:150px;height:150px;border-radius:50%;right:-44px;top:-56px;background:var(--glow);opacity:.4;filter:blur(32px)}
.d3-card::after{content:"";position:absolute;top:0;left:-70%;width:45%;height:100%;background:linear-gradient(100deg,transparent,rgba(255,255,255,.22),transparent);transform:skewX(-18deg);animation:d3shine 5.5s ease-in-out infinite}
@keyframes d3shine{0%,60%{left:-70%}100%{left:140%}}
.d3-card.blue{--edge:#1d4ed8;--glow:#3b82f6}.d3-card.violet{--edge:#6d28d9;--glow:#8b5cf6}.d3-card.gold{--edge:#b45309;--glow:#f59e0b}
.d3-card.green{--edge:#047857;--glow:#10b981}.d3-card.rose{--edge:#be123c;--glow:#fb7185}
.d3-ico{position:relative;font-size:28px;display:inline-block;transform:translateZ(50px);filter:drop-shadow(0 10px 8px rgba(0,0,0,.55))}
.d3-num{position:relative;margin:8px 0 2px;font-size:46px;font-weight:900;line-height:1;transform:translateZ(66px);text-shadow:0 7px 0 rgba(0,0,0,.3),0 16px 26px rgba(0,0,0,.45)}
.d3-lab{position:relative;font-size:12px;letter-spacing:1.3px;text-transform:uppercase;color:#b6c6e6;transform:translateZ(30px)}
.d3-row{display:grid;grid-template-columns:minmax(0,2fr) minmax(0,1fr);gap:22px;margin-bottom:22px}
@media(max-width:960px){.d3-row{grid-template-columns:1fr}}
.d3-panel{padding:22px;border-radius:22px;background:linear-gradient(160deg,rgba(255,255,255,.11),rgba(255,255,255,.02));border:1px solid rgba(255,255,255,.15);
  box-shadow:0 28px 44px -20px rgba(0,0,0,.75),inset 0 1px 0 rgba(255,255,255,.2)}
.d3-panel h3{margin:0 0 4px;font-size:17px;color:#fff;letter-spacing:.5px}.d3-panel p{margin:0 0 14px;color:#9fb3d9;font-size:12px}
.d3-chart{display:flex;align-items:flex-end;justify-content:space-around;gap:10px;height:240px;padding:26px 10px 0;border-bottom:2px solid rgba(255,255,255,.2);perspective:900px}
.d3-col{display:flex;flex-direction:column;align-items:center;justify-content:flex-end;height:100%;flex:1;cursor:pointer;background:none;border:0;color:inherit;padding:0}
.d3-val{font-weight:900;font-size:15px;margin-bottom:18px;color:#fde68a}
.d3-bar{position:relative;width:40px;min-height:6px;height:var(--h);border-radius:3px 3px 0 0;background:linear-gradient(180deg,#60a5fa,#1d4ed8);
  transform:rotateX(-6deg);transform-origin:bottom;transition:height .7s cubic-bezier(.2,.9,.3,1.2),filter .2s,transform .2s;box-shadow:-12px 0 26px -8px rgba(37,99,235,.6)}
.d3-bar::before{content:"";position:absolute;left:0;top:-13px;width:100%;height:13px;background:#93c5fd;transform:skewX(-45deg);transform-origin:bottom left}
.d3-bar::after{content:"";position:absolute;left:100%;top:0;width:13px;height:100%;background:#1e3a8a;transform:skewY(-45deg);transform-origin:top left}
.d3-col:hover .d3-bar{filter:brightness(1.25);transform:rotateX(-6deg) translateY(-5px)}
.d3-col.on .d3-bar{background:linear-gradient(180deg,#fcd34d,#d97706);box-shadow:-12px 0 30px -6px rgba(245,158,11,.75)}
.d3-col.on .d3-bar::before{background:#fef3c7}.d3-col.on .d3-bar::after{background:#92400e}
.d3-day{margin-top:12px;font-size:12px;font-weight:800;color:#e8eefc}.d3-dm{font-size:10px;color:#8ea3cc}
.d3-donut-wrap{display:flex;justify-content:center;perspective:700px;height:190px}
.d3-donut{position:relative;width:170px;height:170px;transform:rotateX(52deg);transform-style:preserve-3d}
.d3-ring{position:absolute;inset:0;border-radius:50%;-webkit-mask:radial-gradient(circle,transparent 46%,#000 47%);mask:radial-gradient(circle,transparent 46%,#000 47%)}
.d3-ring.layer{background:#0f172a;filter:brightness(.55)}
.d3-donut-c{position:absolute;inset:0;display:flex;flex-direction:column;align-items:center;justify-content:center;transform:translateZ(0) rotateX(-52deg)}
.d3-donut-c b{font-size:32px;line-height:1;text-shadow:0 4px 0 rgba(0,0,0,.35)}.d3-donut-c small{font-size:10px;color:#9fb3d9;letter-spacing:1px;text-transform:uppercase}
.d3-legend{display:grid;gap:8px;margin-top:6px}
.d3-leg{display:flex;align-items:center;justify-content:space-between;font-size:13px;padding:8px 12px;border-radius:12px;background:rgba(255,255,255,.06);border:1px solid rgba(255,255,255,.09)}
.d3-leg i{display:inline-block;width:10px;height:10px;border-radius:3px;margin-right:8px}
.d3-meter{margin-top:14px}.d3-meter span{display:flex;justify-content:space-between;font-size:12px;color:#b6c6e6;margin-bottom:6px}
.d3-track{height:12px;border-radius:99px;background:rgba(2,6,23,.65);box-shadow:inset 0 3px 6px rgba(0,0,0,.6)}
.d3-fill{height:100%;border-radius:99px;background:linear-gradient(90deg,#34d399,#fbbf24,#fb7185);box-shadow:0 3px 10px rgba(251,191,36,.5);transition:width .7s}
.d3-hbar{display:grid;grid-template-columns:90px 1fr 30px;align-items:center;gap:10px;margin:11px 0;font-size:13px}
.d3-htrack{height:16px;border-radius:8px;background:rgba(2,6,23,.6);box-shadow:inset 0 3px 6px rgba(0,0,0,.6)}
.d3-hfill{height:100%;border-radius:8px;background:linear-gradient(180deg,#fcd34d,#d97706);box-shadow:0 5px 0 #92400e,0 8px 14px rgba(245,158,11,.4);transition:width .7s}
.d3-board{display:grid;grid-template-columns:repeat(auto-fill,minmax(250px,1fr));gap:16px;perspective:1100px}
.d3-duty{--rx:0deg;--ry:0deg;padding:14px 16px;border-radius:16px;transform:rotateX(var(--rx)) rotateY(var(--ry));transition:transform .16s ease-out;
  background:linear-gradient(150deg,rgba(255,255,255,.13),rgba(255,255,255,.03));border:1px solid rgba(255,255,255,.14);border-left:4px solid #f59e0b;
  box-shadow:0 18px 28px -14px rgba(0,0,0,.7)}
.d3-duty b{display:block;font-size:15px;color:#fff}.d3-duty small{color:#9fb3d9}
.d3-tag{display:inline-block;margin:8px 6px 6px 0;padding:2px 9px;border-radius:99px;font-size:11px;font-weight:700;background:rgba(245,158,11,.18);color:#fde68a;border:1px solid rgba(245,158,11,.4)}
.d3-meta{display:grid;grid-template-columns:1fr 1fr;gap:3px 10px;font-size:12px;color:#c9d6f2;margin-top:4px}.d3-meta span{color:#8ea3cc}
.d3-empty{padding:26px;text-align:center;color:#8ea3cc;font-size:14px;border:1px dashed rgba(255,255,255,.2);border-radius:16px}
.d3-card{cursor:pointer}.d3-card:focus-visible{outline:3px solid #fde68a;outline-offset:3px}
.d3-go{position:relative;margin-top:10px;font-size:11px;font-weight:800;letter-spacing:1.2px;text-transform:uppercase;color:#fde68a;transform:translateZ(30px);opacity:.85}
.d3-card:hover .d3-go{opacity:1;text-decoration:underline}
.d3-link{float:right;border:1px solid rgba(253,224,138,.5);background:rgba(245,158,11,.15);color:#fde68a;border-radius:99px;padding:4px 12px;font-size:11px;font-weight:800;letter-spacing:.8px;cursor:pointer}
.d3-link:hover{background:rgba(245,158,11,.3)}.d3-duty{cursor:pointer}
/* date-wise report restyle */
.d3-report{border-radius:24px!important;background:linear-gradient(160deg,#0b1430,#0a1129)!important;color:#e8eefc!important;border:1px solid rgba(255,255,255,.12)!important;
  box-shadow:0 30px 50px -24px rgba(2,6,23,.8),inset 0 1px 0 rgba(255,255,255,.12)!important}
.d3-report h2,.d3-report p,.d3-report strong{color:#fff!important}
.d3-report .stat{background:linear-gradient(145deg,rgba(255,255,255,.12),rgba(255,255,255,.03))!important;border:1px solid rgba(255,255,255,.14)!important;color:#e8eefc!important;
  border-radius:16px!important;box-shadow:0 14px 24px -12px rgba(0,0,0,.7),0 5px 0 -2px #1d4ed8!important}
.d3-report .stat span{color:#9fb3d9!important}.d3-report .stat h2{color:#fde68a!important}
.d3-report table{border-collapse:separate!important;border-spacing:0 6px!important;background:transparent!important}
.d3-report th{background:#14213f!important;color:#fde68a!important;border:0!important;letter-spacing:.8px;text-transform:uppercase;font-size:11px}
.d3-report td{background:rgba(255,255,255,.06)!important;color:#e8eefc!important;border:0!important}
.d3-report tbody tr:hover td{background:rgba(245,158,11,.14)!important}
`}</style>
  <div className="d3-floor" /><div className="d3-orb a" /><div className="d3-orb b" />

  <div className="d3-hero">
    <div className="d3-brand">
      <div className="d3-coin-scene">
        <div className="d3-coin">
          <img className="f" src="/images/delhi-police-logo.png" alt="Delhi Police logo" />
          <img className="b" src="/images/delhi-police-logo.png" alt="" />
        </div>
        <div className="d3-coin-shadow" />
      </div>
      <div>
        <h2 className="d3-title">VPP Deployment Cell</h2>
        <p className="d3-sub">Command Dashboard • {selectedDate}</p>
      </div>
    </div>
    <div style={{ display: "flex", gap: 12, alignItems: "stretch", flexWrap: "wrap" }}>
      <button type="button" onClick={() => { setStmtFrom(selectedDate); setStmtTo(selectedDate); setActivePage("statement"); }}
        style={{ border: 0, borderRadius: 16, padding: "0 18px", fontWeight: 800, cursor: "pointer", color: "#1c1203", background: "linear-gradient(180deg,#fde68a,#f59e0b)", boxShadow: "0 5px 0 #92400e,0 12px 20px rgba(0,0,0,.45)" }}>🖨 Print Statement</button>
      <label className="d3-date">
        <span>Select Dashboard Date</span>
        <input type="date" value={selectedDate} onChange={e => setSelectedDate(e.target.value)} />
      </label>
    </div>
  </div>

  <div className="d3-kpis">
    {d3Kpis.map(k => (
      <div key={k.label} className={"d3-card " + k.tone} role="button" tabIndex={0} title={"Open " + k.label}
        onClick={() => goPage(k.page)} onKeyDown={e => { if (e.key === "Enter" || e.key === " ") { e.preventDefault(); goPage(k.page); } }}
        onMouseMove={d3Tilt} onMouseLeave={d3TiltReset}>
        <span className="d3-ico">{k.icon}</span>
        <div className="d3-num"><D3Count value={k.value} /></div>
        <div className="d3-lab">{k.label}</div>
        <div className="d3-go">Open →</div>
      </div>
    ))}
  </div>

  <div className="d3-row">
    <div className="d3-panel">
      <h3>7-Day Deployment Outlook</h3>
      <p>Duty deployments + protectee staff assignments from the selected date. Click a bar to open that day.</p>
      <div className="d3-chart">
        {d3Week.map(day => (
          <button type="button" key={day.key} className={"d3-col" + (day.key === selectedDate ? " on" : "")}
            onClick={() => setSelectedDate(day.key)} title={`${day.dutyCount} duty • ${day.protecteeCount} protectee`}>
            <span className="d3-val">{day.total}</span>
            <span className="d3-bar" style={{ "--h": `${Math.max(3, (day.total / d3Max) * 160)}px` }} />
            <span className="d3-day">{day.label}</span>
            <span className="d3-dm">{day.dm}</span>
          </button>
        ))}
      </div>
    </div>

    <div className="d3-panel">
      <h3>Duty Status <button type="button" className="d3-link" onClick={() => goPage("reports")}>Open Reports →</button></h3>
      <p>Selected date: {totalDateAssignments} deployment(s)</p>
      <div className="d3-donut-wrap">
        <div className="d3-donut">
          {[7, 6, 5, 4, 3, 2, 1].map(n => <div key={n} className="d3-ring layer" style={{ transform: `translateZ(-${n * 3}px)` }} />)}
          <div className="d3-ring" style={{ background: d3Donut }} />
          <div className="d3-donut-c"><b>{totalDateAssignments}</b><small>Duties</small></div>
        </div>
      </div>
      <div className="d3-legend">
        <div className="d3-leg"><span><i style={{ background: "#38bdf8" }} />Assigned</span><b>{assignedCount}</b></div>
        <div className="d3-leg"><span><i style={{ background: "#34d399" }} />Completed</span><b>{completedDateCount}</b></div>
        <div className="d3-leg"><span><i style={{ background: "#fb7185" }} />Cancelled</span><b>{cancelledDateCount}</b></div>
      </div>
      <div className="d3-meter">
        <span><em>Staff utilisation</em><b>{d3Utilisation}%</b></span>
        <div className="d3-track"><div className="d3-fill" style={{ width: `${d3Utilisation}%` }} /></div>
      </div>
    </div>
  </div>

  <div className="d3-row">
    <div className="d3-panel">
      <h3>Live Duty Board <button type="button" className="d3-link" onClick={() => goPage("assignDuty")}>Assign Duty →</button></h3>
      <p>Staff on duty for {selectedDate} (general duties and protectee assignments).</p>
      {d3Board.length === 0 ? <div className="d3-empty">No staff deployed on this date.</div> : (
        <div className="d3-board">
          {d3Board.slice(0, d3ShowAll ? d3Board.length : 9).map(b => { const info = getStaffInfo(b.row); return (
            <div key={b.key} className="d3-duty" title="Open concerned page" onClick={() => goPage(b.who ? "protectees" : "assignDuty")} onMouseMove={d3Tilt} onMouseLeave={d3TiltReset}>
              <b>{b.name}</b><small>{b.designation}</small>
              <div><span className="d3-tag">{b.type}</span>{b.who && <span className="d3-tag">{b.who}</span>}</div>
              <div className="d3-meta">
                <div><span>Belt:</span> {info.belt_number || "—"}</div><div><span>PIS:</span> {info.pis_no || "—"}</div>
                <div><span>Mobile:</span> {info.mobile_number || "—"}</div><div><span>Time:</span> {b.time || "—"}</div>
                <div style={{ gridColumn: "1 / -1" }}><span>Place:</span> {b.place || "—"}</div>
              </div>
            </div>); })}
        </div>
      )}
      {d3Board.length > 9 && <p style={{ marginTop: 12 }}><button type="button" className="d3-link" style={{ float: "none" }} onClick={() => setD3ShowAll(!d3ShowAll)}>{d3ShowAll ? "Show fewer" : `Show all ${d3Board.length}`}</button></p>}
    </div>

    <div className="d3-panel">
      <h3>Duty Types</h3>
      <p>Top duty types on the selected date</p>
      {d3Types.length === 0 ? <div className="d3-empty">No data</div> : d3Types.map(([name, n]) => (
        <div className="d3-hbar" key={name}><span>{name}</span>
          <div className="d3-htrack"><div className="d3-hfill" style={{ width: `${(n / d3TypeMax) * 100}%` }} /></div><b>{n}</b></div>
      ))}
    </div>
  </div>
</section>

<section className="panel d3-report" style={phase5PageStyle("dashboard")}>
  <h2>Date-wise Deployment Report</h2>

  <p>
    Report Date: <strong>{selectedDate}</strong>
  </p>

  <div className="stats">
    <div className="stat">
      <span>Total Assignments</span>
      <h2>{totalDateAssignments}</h2>
    </div>

    <div className="stat">
      <span>Assigned</span>
      <h2>{assignedCount}</h2>
    </div>

    <div className="stat">
      <span>Completed</span>
      <h2>{completedDateCount}</h2>
    </div>

    <div className="stat">
      <span>Cancelled</span>
      <h2>{cancelledDateCount}</h2>
    </div>

    <div className="stat">
      <span>Protectee Visits</span>
      <h2>{d3ActiveVisits.length}</h2>
    </div>

    <div className="stat">
      <span>Protectee Staff Assigned</span>
      <h2>{d3ActiveVisits.reduce((n, v) => n + (v.staff_assignments || []).length, 0)}</h2>
    </div>
  </div>

  <h3 style={{ margin: "14px 0 4px" }}>Staff Assigned Duty <button type="button" className="d3-link" onClick={() => goPage("assignDuty")}>Open Assign Duty →</button></h3>
  <div className="table-wrap">
    <table>
      <thead>
        <tr>
          <th>Staff Name</th>
          <th>Designation</th>
          <th>Belt No.</th>
          <th>PIS No.</th>
          <th>Mobile No.</th>
          <th>Date</th>
          <th>Duty Type</th>
          <th>Location</th>
          <th>Reporting Time</th>
          <th>Instructions</th>
          <th>Status</th>
        </tr>
      </thead>

      <tbody>
        {selectedDateDeployments.map(duty => (
          <tr key={duty.id}>
            <td>{duty.name}</td>
            <td>{duty.designation}</td>
            <td>{getStaffInfo(duty).belt_number || "—"}</td>
            <td>{getStaffInfo(duty).pis_no || "—"}</td>
            <td>{getStaffInfo(duty).mobile_number || "—"}</td>
            <td>{duty.duty_date}</td>
            <td>{duty.duty_type || "General"}</td>
            <td>{duty.duty_location || "—"}</td>
            <td>{duty.reporting_time || "—"}</td>
            <td>{duty.instructions || "—"}</td>
            <td>{duty.duty_status}</td>
          </tr>
        ))}

        {selectedDateDeployments.length === 0 && (
          <tr>
            <td colSpan={11}>
              No assignments found for this date.
            </td>
          </tr>
        )}
      </tbody>
    </table>
  </div>

  <h3 style={{ margin: "20px 0 4px" }}>Protectee Deployment <button type="button" className="d3-link" onClick={() => goPage("protectees")}>Open Protectee Deployments →</button></h3>
  <div className="table-wrap">
    <table>
      <thead>
        <tr>
          <th>Protectee</th>
          <th>Security Category</th>
          <th>Place of Stay / Duty</th>
          <th>Arrival</th>
          <th>Departure</th>
          <th>Staff Name</th>
          <th>Designation</th>
          <th>Belt No.</th>
          <th>PIS No.</th>
          <th>Mobile No.</th>
          <th>Duty Type</th>
          <th>Duty Place</th>
          <th>Reporting</th>
          <th>Status</th>
          <th>Vehicles</th>
        </tr>
      </thead>
      <tbody>
        {d3ActiveVisits.flatMap(visit => {
          const people = (visit.staff_assignments || []);
          const vehicles = (visit.vehicles || []).map(x => `${x.vehicle_type}${x.registration_no ? " " + x.registration_no : ""}`).join(", ") || "—";
          const head = (
            <>
              <td><b>{visit.protectee_name}</b><br /><small>{visit.protectee_designation}</small></td>
              <td>{[visit.state_security_category, visit.delhi_security_category].filter(Boolean).join(" / ") || "—"}</td>
              <td>{visit.stay_duty_place || "—"}</td>
              <td>{String(visit.arrival_date || "").slice(0, 10)}</td>
              <td>{String(visit.departure_date || "").slice(0, 10)}</td>
            </>
          );
          if (people.length === 0) {
            return [<tr key={"v" + visit.id}>{head}<td colSpan={9}>No staff assigned</td><td>{vehicles}</td></tr>];
          }
          return people.map((a, i) => {
            const info = getStaffInfo(a);
            return (
              <tr key={`v${visit.id}-${a.id || i}`}>
                {head}
                <td>{a.name}</td>
                <td>{a.designation}</td>
                <td>{info.belt_number || "—"}</td>
                <td>{info.pis_no || "—"}</td>
                <td>{info.mobile_number || "—"}</td>
                <td>{a.duty_type || "—"}</td>
                <td>{a.duty_location || "—"}</td>
                <td>{a.reporting_time || "—"}</td>
                <td>{a.duty_status || "Assigned"}</td>
                <td>{vehicles}</td>
              </tr>
            );
          });
        })}
        {d3ActiveVisits.length === 0 && (
          <tr><td colSpan={15}>No protectee deployments on this date.</td></tr>
        )}
      </tbody>
    </table>
  </div>
</section>

<section className="panel" style={phase5PageStyle("staff")}>
  <h2>Staff Master Directory – Excel Import</h2>

  <p>
    Upload an Excel file to add new staff or update existing
    staff records using PIS Number.
  </p>

  <label>Select Staff Excel File</label>

  <input
    type="file"
    accept=".xlsx,.xls"
    onChange={handleStaffExcelFile}
  />

  {importFileName && (
    <p>Selected file: {importFileName}</p>
  )}

  <button
    type="button"
    onClick={previewStaffImport}
    disabled={importRows.length === 0 || importBusy}
  >
    {importBusy ? "Please wait..." : "Preview Import"}
  </button>

  {importPreview && (
    <div>
      <h3>Import Summary</h3>

      <div className="stats">
        <div className="stat">
          <span>Total Records</span>
          <h2>{importPreview.summary.total}</h2>
        </div>

        <div className="stat">
          <span>New Staff</span>
          <h2>{importPreview.summary.added}</h2>
        </div>

        <div className="stat">
          <span>Existing Staff to Update</span>
          <h2>{importPreview.summary.updated}</h2>
        </div>

        <div className="stat">
          <span>Errors</span>
          <h2>{importPreview.summary.errors}</h2>
        </div>
      </div>

      <h3>Records to Import</h3>

      <div className="table-wrap">
        <table>
          <thead>
            <tr>
              <th>Excel Row</th>
              <th>Action</th>
              <th>Name</th>
              <th>PIS Number</th>
            </tr>
          </thead>

          <tbody>
            {importPreview.records.map((record, index) => (
              <tr key={index}>
                <td>{record.row}</td>
                <td>{record.action}</td>
                <td>{record.name}</td>
                <td>{record.pis_no}</td>
              </tr>
            ))}
          </tbody>
        </table>
      </div>

      {importPreview.errors.length > 0 && (
        <>
          <h3>Import Errors</h3>

          <div className="table-wrap">
            <table>
              <thead>
                <tr>
                  <th>Excel Row</th>
                  <th>Error</th>
                </tr>
              </thead>

              <tbody>
                {importPreview.errors.map((error, index) => (
                  <tr key={index}>
                    <td>{error.row}</td>
                    <td>{error.message}</td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        </>
      )}

      <button
        type="button"
        onClick={commitStaffImport}
        disabled={
          importBusy ||
          importPreview.summary.errors > 0 ||
          importPreview.records.length === 0
        }
      >
        Confirm and Import Staff
      </button>

      <button
        type="button"
        className="secondary"
        onClick={() => {
          setImportPreview(null);
          setImportRows([]);
          setImportFileName("");
        }}
      >
        Clear Import
      </button>
    </div>
  )}
</section>

<div className="section-grid">

          <section className="panel" style={phase5PageStyle("staff")}>
            <h2>
              {editingId ? "Edit Staff" : "Register Staff"}
            </h2>

<form onSubmit={saveStaff}>

  <label>Serial Number</label>
  <input
    type="text"
    placeholder="Enter serial number"
    value={staffForm.serial_no}
    onChange={e => setStaffForm({
      ...staffForm,
      serial_no: e.target.value
    })}
  />

  <label>Staff Name</label>
  <input
    type="text"
    placeholder="Enter staff name"
    value={staffForm.name}
    onChange={e => setStaffForm({
      ...staffForm,
      name: e.target.value
    })}
    required
  />

  <label>Designation</label>
  <input
    type="text"
    placeholder="Enter designation"
    value={staffForm.designation}
    onChange={e => setStaffForm({
      ...staffForm,
      designation: e.target.value
    })}
    required
  />

  <label>Belt Number</label>
  <input
    type="text"
    placeholder="Enter belt number"
    value={staffForm.belt_number}
    onChange={e => setStaffForm({
      ...staffForm,
      belt_number: e.target.value
    })}
  />

  <label>PIS Number</label>
  <input
    type="text"
    placeholder="Enter PIS number"
    value={staffForm.pis_no}
    onChange={e => setStaffForm({
      ...staffForm,
      pis_no: e.target.value
    })}
  />

  <label>Mobile Number</label>
  <input
    type="tel"
    placeholder="Enter mobile number"
    value={staffForm.mobile_number}
    onChange={e => setStaffForm({
      ...staffForm,
      mobile_number: e.target.value
    })}
  />

  <label>Staff Category</label>
  <select
    value={staffForm.staff_category}
    onChange={e => setStaffForm({
      ...staffForm,
      staff_category: e.target.value
    })}
    required
  >
    <option value="Permanent">Permanent</option>
    <option value="Temporary">Temporary</option>
    <option value="Attached">Attached</option>
  </select>

  <label>Parent Unit / Cell</label>
  <input
    type="text"
    placeholder="Enter parent unit or cell"
    value={staffForm.parent_unit}
    onChange={e => setStaffForm({
      ...staffForm,
      parent_unit: e.target.value
    })}
  />

  <label>Place of Posting</label>
  <input
    type="text"
    placeholder="Enter place of posting"
    value={staffForm.place_of_posting}
    onChange={e => setStaffForm({
      ...staffForm,
      place_of_posting: e.target.value
    })}
    required
  />

  <label>Current Status</label>
  <select
    value={staffForm.current_status}
    onChange={e => setStaffForm({
      ...staffForm,
      current_status: e.target.value
    })}
    required
  >
    <option value="Active">Active</option>
    <option value="Transferred">Transferred</option>
    <option value="Returned">Returned</option>
  </select>

  <button type="submit">
    {editingId ? "Update Staff Record" : "Save Staff Record"}
  </button>

  {editingId && (
    <button
      type="button"
      className="secondary"
      onClick={() => {
        setEditingId(null);
        setStaffForm({ ...emptyStaffForm });
        setMessage("Edit cancelled");
      }}
    >
      Cancel Edit
    </button>
  )}

</form>
          </section>

        <section className="panel" style={phase5PageStyle("assignDuty")}>
          <h2>Assign Staff Duty</h2>

          <form onSubmit={assignDuty}>
            <label>Duty Date</label>
            <input
              type="date"
              value={dutyForm.duty_date}
              onChange={e => setDutyForm(prev => ({
                ...prev,
                duty_date: e.target.value,
                staff_id: ""
              }))}
              required
            />

            <label>Select Available Staff</label>
            <select
              value={dutyForm.staff_id}
              onChange={e => setDutyForm(prev => ({
                ...prev,
                staff_id: e.target.value
              }))}
              required
              disabled={!dutyForm.duty_date}
            >
              <option value="">{dutyForm.duty_date ? "Choose Available Staff" : "Select duty date first"}</option>
              {dutyDateAvailableStaff.map(person => (
                <option key={person.id} value={person.id}>
                  {person.name} - {person.designation}
                </option>
              ))}
            </select>
            {!dutyForm.duty_date && (
              <small>Select a duty date first. Only available active staff will then be listed.</small>
            )}
            {dutyForm.duty_date && dutyDateAvailableStaff.length === 0 && (
              <small>No available staff for this date. Staff who are inactive, on approved leave/training, or already assigned are hidden.</small>
            )}

            <label>Duty Type</label>
            <select
              value={dutyForm.duty_type}
              onChange={e => setDutyForm({
                ...dutyForm,
                duty_type: e.target.value
              })}
              required
            >
              <option value="General">General</option>
              <option value="Advance">Advance</option>
              <option value="Escort">Escort</option>
              <option value="Static">Static</option>
              <option value="Reserve">Reserve</option>
              <option value="Other">Other</option>
            </select>

            <label>Duty Location (general venue/location only)</label>
            <input
              type="text"
              maxLength={200}
              placeholder="Enter duty location"
              value={dutyForm.duty_location}
              onChange={e => setDutyForm({
                ...dutyForm,
                duty_location: e.target.value
              })}
            />

            <label>Reporting Time</label>
            <input
              type="time"
              value={dutyForm.reporting_time}
              onChange={e => setDutyForm({
                ...dutyForm,
                reporting_time: e.target.value
              })}
            />

            <label>Instructions (up to 1000 characters)</label>
            <textarea
              rows={3}
              maxLength={1000}
              placeholder="Enter non-sensitive administrative instructions"
              value={dutyForm.instructions}
              onChange={e => setDutyForm({
                ...dutyForm,
                instructions: e.target.value
              })}
            />

            <button type="submit">
              Assign Staff
            </button>
          </form>
        </section>

        <section className="panel" style={phase5PageStyle("protectees")}>
          <h2>Protectee Deployment & Multi-Staff Assignment</h2>
          <p>Create a protectee deployment record with multiple staff assignments and vehicle details. No visit reference is required.</p>
          <form onSubmit={createProtecteeVisit}>
            <h3>Protectee Deployment Details</h3>
            <label>Select from Imported Protectee List (optional)</label>
            <select defaultValue="" onChange={e => {
              const selected = protecteeMaster.find(item => String(item.id) === e.target.value);
              if (selected) setProtecteeForm(prev => ({ ...prev, protectee_name: selected.protectee_name, protectee_designation: selected.designation, state_security_category: selected.state_security_category || "", delhi_security_category: selected.delhi_security_category || "" }));
            }}>
              <option value="">Enter details manually / choose protectee</option>
              {protecteeMaster.map(item => <option key={item.id} value={item.id}>{item.protectee_name} – {item.designation}</option>)}
            </select>
            <label>Name of Protectee</label>
            <input required maxLength={120} value={protecteeForm.protectee_name} onChange={e => updateProtecteeField("protectee_name", e.target.value)} />
            <label>Designation</label>
            <input required maxLength={120} value={protecteeForm.protectee_designation} onChange={e => updateProtecteeField("protectee_designation", e.target.value)} />
            <label>Security Category – State</label>
            <input maxLength={80} placeholder="Enter approved category or N/A" value={protecteeForm.state_security_category} onChange={e => updateProtecteeField("state_security_category", e.target.value)} />
            <label>Security Category – Delhi</label>
            <input maxLength={80} placeholder="Enter approved category or N/A" value={protecteeForm.delhi_security_category} onChange={e => updateProtecteeField("delhi_security_category", e.target.value)} />
            <label>Place of Stay / General Duty Venue</label>
            <input required maxLength={200} placeholder="General venue/place only" value={protecteeForm.stay_duty_place} onChange={e => updateProtecteeField("stay_duty_place", e.target.value)} />
            <div className="form-grid">
              <div><label>Arrival Date</label><input type="date" required value={protecteeForm.arrival_date} onChange={e => updateProtecteeField("arrival_date", e.target.value)} /></div>
              <div><label>Departure Date</label><input type="date" required min={protecteeForm.arrival_date || undefined} value={protecteeForm.departure_date} onChange={e => updateProtecteeField("departure_date", e.target.value)} /></div>
            </div>
            <label>Administrative Notes (non-sensitive)</label>
            <textarea rows={2} maxLength={1000} value={protecteeForm.administrative_notes} onChange={e => updateProtecteeField("administrative_notes", e.target.value)} />

            <h3>Staff Deployment – Add Multiple Staff</h3>
            {protecteeForm.staff_assignments.map((row, index) => (
              <div className="panel" key={index}>
                <div className="section-heading"><strong>Staff Assignment {index + 1}</strong>
                  {protecteeForm.staff_assignments.length > 1 && <button type="button" className="secondary" onClick={() => setProtecteeForm(prev => ({ ...prev, staff_assignments: prev.staff_assignments.filter((_, i) => i !== index) }))}>Remove</button>}
                </div>
                <label>Select Available Staff</label>
                <select required value={row.staff_id} onChange={e => updateProtecteeStaff(index, "staff_id", e.target.value)}>
                  <option value="">Choose Available Staff</option>
                  {getAvailableStaffForRange(
                    protecteeForm.arrival_date,
                    protecteeForm.departure_date,
                    protecteeForm.staff_assignments.map((item, itemIndex) => itemIndex === index ? "" : item.staff_id),
                    row.staff_id
                  ).map(person => <option key={person.id} value={person.id}>{person.name} – {person.designation} ({person.pis_no || person.belt_number || person.id})</option>)}
                </select>
                {(!protecteeForm.arrival_date || !protecteeForm.departure_date) && <small>Select arrival and departure dates to see staff available for the complete deployment period.</small>}
                {protecteeForm.arrival_date && protecteeForm.departure_date && getAvailableStaffForRange(protecteeForm.arrival_date, protecteeForm.departure_date, protecteeForm.staff_assignments.map((item, itemIndex) => itemIndex === index ? "" : item.staff_id), row.staff_id).length === 0 && <small>No available staff for this period. Staff with inactive status, approved leave/training, or an overlapping assignment are hidden.</small>}
                <label>Type of Duty</label>
                <select required value={row.duty_type} onChange={e => updateProtecteeStaff(index, "duty_type", e.target.value)}>
                  { ["PSO", "LO", "Escort Car", "CDO", "Screening Duty", "Armed Guard", "AS Check", "BP Car", "Jammer Car", "Pilot Car", "Other"].map(type => <option key={type}>{type}</option>)}
                </select>
                <label>Staff Duty Place / General Venue</label>
                <input maxLength={200} value={row.duty_location} onChange={e => updateProtecteeStaff(index, "duty_location", e.target.value)} />
                <label>Reporting Time</label>
                <input type="time" value={row.reporting_time} onChange={e => updateProtecteeStaff(index, "reporting_time", e.target.value)} />
                <label>Administrative Assignment Notes</label>
                <textarea rows={2} maxLength={1000} value={row.assignment_notes} onChange={e => updateProtecteeStaff(index, "assignment_notes", e.target.value)} />
              </div>
            ))}
            <button type="button" className="secondary" onClick={() => setProtecteeForm(prev => ({ ...prev, staff_assignments: [...prev.staff_assignments, { staff_id: "", duty_type: "PSO", duty_location: "", reporting_time: "", assignment_notes: "" }] }))}>+ Add Another Staff Member</button>

            <h3>Vehicles Deployed (Optional – Multiple Vehicles)</h3>
            {protecteeForm.vehicles.map((row, index) => (
              <div className="panel" key={index}>
                <div className="section-heading"><strong>Vehicle {index + 1}</strong><button type="button" className="secondary" onClick={() => setProtecteeForm(prev => ({ ...prev, vehicles: prev.vehicles.filter((_, i) => i !== index) }))}>Remove</button></div>
                <label>Select from Vehicle Master List (optional)</label>
                <select defaultValue="" onChange={e => {
                  const selected = vehicleMaster.find(item => String(item.id) === e.target.value);
                  if (selected) setProtecteeForm(prev => ({ ...prev, vehicles: prev.vehicles.map((v, i) => i === index ? { ...v, vehicle_type: selected.vehicle_type, registration_no: selected.registration_no, make_model: selected.make_model || "" } : v) }));
                }}>
                  <option value="">Enter vehicle manually / choose vehicle</option>
                  {vehicleMaster.map(item => <option key={item.id} value={item.id}>{item.registration_no} – {item.vehicle_type}</option>)}
                </select>
                <label>Vehicle Type</label>
                <select required value={row.vehicle_type} onChange={e => updateProtecteeVehicle(index, "vehicle_type", e.target.value)}>{["Escort Car", "BP Car", "Jammer Car", "Pilot Car", "Other"].map(type => <option key={type}>{type}</option>)}</select>
                <label>Vehicle Registration Number</label><input maxLength={30} value={row.registration_no} onChange={e => updateProtecteeVehicle(index, "registration_no", e.target.value)} />
                <label>Make / Model</label><input maxLength={100} value={row.make_model} onChange={e => updateProtecteeVehicle(index, "make_model", e.target.value)} />
                <label>Select Driver (optional)</label>
                <select value={row.assigned_driver} onChange={e => updateProtecteeVehicle(index, "assigned_driver", e.target.value)}>
                  <option value="">Select driver / enter below</option>
                  {driverMaster.map(item => <option key={item.id} value={item.driver_name}>{item.driver_name}{item.mobile_number ? ` – ${item.mobile_number}` : ""}</option>)}
                </select>
                <label>Assigned Driver (if not in list)</label><input maxLength={120} value={row.assigned_driver} onChange={e => updateProtecteeVehicle(index, "assigned_driver", e.target.value)} />
                <label>Vehicle Notes (non-sensitive)</label><textarea rows={2} maxLength={500} value={row.vehicle_notes} onChange={e => updateProtecteeVehicle(index, "vehicle_notes", e.target.value)} />
              </div>
            ))}
            <button type="button" className="secondary" onClick={() => setProtecteeForm(prev => ({ ...prev, vehicles: [...prev.vehicles, { vehicle_type: "Escort Car", registration_no: "", make_model: "", assigned_driver: "", vehicle_notes: "" }] }))}>+ Add Vehicle</button>
            <button type="submit">Save Protectee Visit & All Deployments</button>
          </form>
        </section>

        <section className="panel" style={phase5PageStyle("protectees")}>
          <div className="section-heading">
            <h2>Protectee Deployment Records</h2>
            <button type="button" onClick={exportProtecteeReportsToExcel}>Export Protectee Reports to Excel</button>
          </div>
          {protecteeVisits.length === 0 ? <p>No protectee visit records available.</p> : protecteeVisits.map(visit => (
            <div className="panel" key={visit.id}>
              <div className="section-heading">
                <h3>{visit.protectee_name} – {visit.protectee_designation}</h3>
                <button type="button" className="secondary" onClick={() => printProtecteeDeploymentOrder(visit)}>Print Deployment Order</button>
              </div>
              <p><strong>Arrival:</strong> {visit.arrival_date} | <strong>Departure:</strong> {visit.departure_date}</p>
              <p><strong>State Category:</strong> {visit.state_security_category || "Not entered"} | <strong>Delhi Category:</strong> {visit.delhi_security_category || "Not entered"}</p>
              <p><strong>Stay / Duty Place:</strong> {visit.stay_duty_place}</p>
              <h4>Staff Assignments ({visit.staff_assignments.length})</h4>
              <div className="table-wrap"><table><thead><tr><th>Staff</th><th>Designation</th><th>Belt No.</th><th>PIS No.</th><th>Mobile No.</th><th>Duty Type</th><th>Duty Place</th><th>Reporting</th><th>Status</th><th>Action</th></tr></thead><tbody>{visit.staff_assignments.map(a => <tr key={a.id}><td>{a.name}</td><td>{a.designation}</td><td>{getStaffInfo(a).belt_number || "—"}</td><td>{getStaffInfo(a).pis_no || "—"}</td><td>{getStaffInfo(a).mobile_number || "—"}</td><td>{a.duty_type}</td><td>{a.duty_location || "—"}</td><td>{a.reporting_time || "—"}</td><td>{a.duty_status}</td><td>{a.duty_status === "Assigned" && <div className="actions"><button type="button" onClick={() => updateProtecteeAssignmentStatus(a.id, "Completed")}>Complete</button><button type="button" className="cancel" onClick={() => updateProtecteeAssignmentStatus(a.id, "Cancelled")}>Cancel</button></div>}</td></tr>)}</tbody></table></div>
              <h4>Vehicles ({visit.vehicles.length})</h4>
              {visit.vehicles.length === 0 ? <p>No vehicle details recorded.</p> : <div className="table-wrap"><table><thead><tr><th>Type</th><th>Registration</th><th>Make / Model</th><th>Assigned Driver</th></tr></thead><tbody>{visit.vehicles.map(v => <tr key={v.id}><td>{v.vehicle_type}</td><td>{v.registration_no || "—"}</td><td>{v.make_model || "—"}</td><td>{v.assigned_driver || "—"}</td></tr>)}</tbody></table></div>}
            </div>
          ))}
        </section>

        {isAdmin && (
          <section className="panel" style={phase5PageStyle("officers")}>
            <h2>Create Officer Account</h2>

            <form onSubmit={createOfficer}>
              <label>Officer Username</label>

              <input
                value={officerForm.username}
                onChange={e => setOfficerForm({
                  ...officerForm,
                  username: e.target.value
                })}
                minLength="3"
                required
              />

              <label>Temporary Password</label>

              <PasswordInput
                value={officerForm.password}
                onChange={e => setOfficerForm({
                  ...officerForm,
                  password: e.target.value
                })}
                minLength="12"
                required
              />

              <button type="submit">
                Create Officer
              </button>
            </form>
          </section>
        )}

      </div>

{activePage === "leave" && (
  <section className="panel">
    <div className="section-heading">
      <h2>Leave & Staff Availability</h2>
      <button
        type="button"
        className="secondary"
        onClick={loadData}
      >
        Refresh
      </button>
    </div>

    <p>
      Submit leave, training or other availability requests.
      Requests remain pending until reviewed by an administrator.
    </p>

    <form onSubmit={submitAvailability}>
      <label>Select Staff</label>
      <select
        value={availabilityForm.staff_id}
        onChange={e =>
          setAvailabilityForm({
            ...availabilityForm,
            staff_id: e.target.value
          })
        }
        required
      >
        <option value="">Choose Staff</option>
        {filteredStaff.map(person => (
          <option key={person.id} value={person.id}>
            {person.name} - {person.designation}
          </option>
        ))}
      </select>

      <label>Availability Type</label>
      <select
        value={availabilityForm.availability_type}
        onChange={e =>
          setAvailabilityForm({
            ...availabilityForm,
            availability_type: e.target.value
          })
        }
        required
      >
        <option>Casual Leave</option>
        <option>Earned Leave</option>
        <option>Medical Leave</option>
        <option>Child Care Leave (CCL)</option>
        <option>Training</option>
        <option>Other Leave</option>
        <option>Official Duty</option>
        <option>Weekly Off / Holiday</option>
      </select>

      <label>Start Date</label>
      <input
        type="date"
        value={availabilityForm.start_date}
        onChange={e =>
          setAvailabilityForm({
            ...availabilityForm,
            start_date: e.target.value
          })
        }
        required
      />

      <label>End Date</label>
      <input
        type="date"
        value={availabilityForm.end_date}
        min={availabilityForm.start_date || undefined}
        onChange={e =>
          setAvailabilityForm({
            ...availabilityForm,
            end_date: e.target.value
          })
        }
        required
      />

      <label>Remarks (optional)</label>
      <textarea
        value={availabilityForm.remarks}
        maxLength={500}
        onChange={e =>
          setAvailabilityForm({
            ...availabilityForm,
            remarks: e.target.value
          })
        }
      />

      <label>Reference Number (optional)</label>
      <input
        value={availabilityForm.reference_no}
        maxLength={80}
        onChange={e =>
          setAvailabilityForm({
            ...availabilityForm,
            reference_no: e.target.value
          })
        }
      />

      <button type="submit">Submit Request</button>
    </form>

    <h3>Availability Requests</h3>

    <div className="table-wrap">
      <table>
        <thead>
          <tr>
            <th>Staff</th>
            <th>Type</th>
            <th>From</th>
            <th>To</th>
            <th>Status</th>
            <th>Remarks</th>
            {isAdmin && <th>Review</th>}
          </tr>
        </thead>

        <tbody>
          {availabilityRecords.map(record => (
            <tr key={record.id}>
              <td>{record.staff_name}</td>
              <td>{record.availability_type}</td>
              <td>{record.start_date}</td>
              <td>{record.end_date}</td>
              <td>{record.approval_status}</td>
              <td>{record.remarks || "—"}</td>

              {isAdmin && (
                <td>
                  {record.approval_status === "Pending" ? (
                    <div className="actions">
                      <button
                        type="button"
                        onClick={() =>
                          reviewAvailability(record.id, "Approved")
                        }
                      >
                        Approve
                      </button>

                      <button
                        type="button"
                        className="cancel"
                        onClick={() =>
                          reviewAvailability(record.id, "Rejected")
                        }
                      >
                        Reject
                      </button>
                    </div>
                  ) : (
                    "—"
                  )}
                </td>
              )}
            </tr>
          ))}

          {availabilityRecords.length === 0 && (
            <tr>
              <td colSpan={isAdmin ? 7 : 6}>
                No availability requests found.
              </td>
            </tr>
          )}
        </tbody>
      </table>
    </div>
  </section>
)}

      <section className="panel" style={phase5PageStyle("staff")}>
        <h2>Staff Directory</h2>
<input
  type="text"
  placeholder="Search by Name, Designation, Belt No., PIS No. or Mobile No."
  value={staffSearch}
  onChange={e => setStaffSearch(e.target.value)}
  style={{ width: "100%", marginBottom: "15px" }}
/>
<div className="table-wrap">
  <table>
    <thead>
      <tr>
        <th>Serial No.</th>
        <th>Name</th>
        <th>Designation</th>
        <th>Belt Number</th>
        <th>PIS No.</th>
        <th>Mobile Number</th>
        <th>Staff Category</th>
        <th>Parent Unit / Cell</th>
        <th>Place of Posting</th>
        <th>Current Status</th>
        {isAdmin && <th>Action</th>}
      </tr>
    </thead>

    <tbody>
      {filteredStaff.map(person => (
        <tr key={person.id}>
          <td>{person.serial_no || "-"}</td>
          <td>{person.name || "-"}</td>
          <td>{person.designation || "-"}</td>
          <td>{person.belt_number || "-"}</td>
          <td>{person.pis_no || "-"}</td>
          <td>{person.mobile_number || "-"}</td>
          <td>{person.staff_category || "-"}</td>
          <td>{person.parent_unit || "-"}</td>
          <td>{person.place_of_posting || "-"}</td>
          <td>{person.current_status || "-"}</td>

          {isAdmin && (
            <td>
              <button
                type="button"
                onClick={() => editStaff(person)}
              >
                Edit
              </button>
              {" "}
              <button
                type="button"
                className="secondary"
                onClick={() => resetStaffPassword(person)}
              >
                Reset Login Password
              </button>
            </td>
          )}
        </tr>
      ))}

      {filteredStaff.length === 0 && (
        <tr>
          <td colSpan={isAdmin ? 11 : 10}>
            {filteredStaff.length === 0
  ? "No staff records available"
  : "No matching staff records found"}

          </td>
        </tr>
      )}
    </tbody>
  </table>
</div>

      </section>

      <section className="panel print-section" style={phase5PageStyle("reports")}>
  <h2>Staff Deployment Report</h2>
<button type="button" onClick={exportToExcel}>
  Export to Excel
</button>
<button
  type="button"
  className="secondary"
  onClick={() => window.print()}
>
  Print Deployment Report
</button>
  <div className="search-box">
    <input
      type="text"
      placeholder="Search staff, designation, date or status..."
      value={deploymentSearch}
      onChange={e => setDeploymentSearch(e.target.value)}
    />

    <button
      type="button"
      className="secondary"
      onClick={() => setDeploymentSearch("")}
    >
      Clear Search
    </button>
  </div>

  <p>
    Showing {filteredDeployments.length} of {deployments.length} deployments
  </p>

  <div className="table-wrap">
          <table>
            <thead>
              <tr>
                <th>Staff</th>
                <th>Designation</th>
                <th>Belt No.</th>
                <th>PIS No.</th>
                <th>Mobile No.</th>
                <th>Date</th>
                <th>Duty Type</th>
                <th>Location</th>
                <th>Reporting Time</th>
                <th>Status</th>
                <th>Action</th>
              </tr>
            </thead>

            <tbody>
              {filteredDeployments.map(duty => (
                <tr key={duty.id}>
                  <td>{duty.name}</td>
                  <td>{duty.designation}</td>
                  <td>{getStaffInfo(duty).belt_number || "—"}</td>
                  <td>{getStaffInfo(duty).pis_no || "—"}</td>
                  <td>{getStaffInfo(duty).mobile_number || "—"}</td>
                  <td>{duty.duty_date}</td>
                  <td>{duty.duty_type || "General"}</td>
                  <td>{duty.duty_location || "—"}</td>
                  <td>{duty.reporting_time || "—"}</td>
                  <td>
                    <span className={
                      "status " + duty.duty_status.toLowerCase()
                    }>
                      {duty.duty_status}
                    </span>
                  </td>

                  <td>
                    {duty.duty_status === "Assigned" && (
                      <div className="actions">
                        <button
                          onClick={() => updateStatus(
                            duty.id,
                            "Completed"
                          )}
                        >
                          Complete
                        </button>

                        <button
                          className="cancel"
                          onClick={() => updateStatus(
                            duty.id,
                            "Cancelled"
                          )}
                        >
                          Cancel
                        </button>
                      </div>
                    )}
                  </td>
                </tr>
              ))}

              {filteredDeployments.length === 0 && (
                <tr>
                  <td colSpan={11}>
                    {filteredDeployments.length === 0
                      ? "No deployment records available"
                      : "No matching deployments found"}
                  </td>
                </tr>
              )}
            </tbody>
          </table>
        </div>
      </section>

      <section className="panel" style={phase5PageStyle("protecteeMaster")}>
        <h2>Protectee Master List – Excel Import</h2>
        <p>Import the reusable protectee list. Required columns: protectee_name, designation. Optional: state_security_category, delhi_security_category.</p>
        <button type="button" className="secondary" onClick={() => downloadImportTemplate("protectees")}>Download Excel Template</button>
        <label>Choose Protectee Excel File</label>
        <input type="file" accept=".xlsx,.xls" disabled={masterImportBusy} onChange={e => importMasterFile(e, "/protectee-master/import", "protectee list")} />
        <div className="table-wrap"><table><thead><tr><th>Protectee</th><th>Designation</th><th>State Category</th><th>Delhi Category</th></tr></thead><tbody>
          {protecteeMaster.map(item => <tr key={item.id}><td>{item.protectee_name}</td><td>{item.designation}</td><td>{item.state_security_category || "—"}</td><td>{item.delhi_security_category || "—"}</td></tr>)}
          {!protecteeMaster.length && <tr><td colSpan={4}>No protectee master records imported.</td></tr>}
        </tbody></table></div>
      </section>

      <section className="panel" style={phase5PageStyle("vehicles")}>
        <h2>Vehicle Master List – Excel Import</h2>
        <p>Required columns: vehicle_type, registration_no. Optional: make_model. Registration number is used to update an existing vehicle.</p>
        <button type="button" className="secondary" onClick={() => downloadImportTemplate("vehicles")}>Download Excel Template</button>
        <label>Choose Vehicle Excel File</label>
        <input type="file" accept=".xlsx,.xls" disabled={masterImportBusy} onChange={e => importMasterFile(e, "/vehicle-master/import", "vehicle list")} />
        <div className="table-wrap"><table><thead><tr><th>Type</th><th>Registration</th><th>Make / Model</th></tr></thead><tbody>
          {vehicleMaster.map(item => <tr key={item.id}><td>{item.vehicle_type}</td><td>{item.registration_no}</td><td>{item.make_model || "—"}</td></tr>)}
          {!vehicleMaster.length && <tr><td colSpan={3}>No vehicle master records imported.</td></tr>}
        </tbody></table></div>
      </section>

      <section className="panel" style={phase5PageStyle("drivers")}>
        <h2>Driver Master List – Excel Import</h2>
        <p>Required column: driver_name. Optional: mobile_number, licence_number.</p>
        <button type="button" className="secondary" onClick={() => downloadImportTemplate("drivers")}>Download Excel Template</button>
        <label>Choose Driver Excel File</label>
        <input type="file" accept=".xlsx,.xls" disabled={masterImportBusy} onChange={e => importMasterFile(e, "/driver-master/import", "driver list")} />
        <div className="table-wrap"><table><thead><tr><th>Driver</th><th>Mobile</th><th>Licence Number</th></tr></thead><tbody>
          {driverMaster.map(item => <tr key={item.id}><td>{item.driver_name}</td><td>{item.mobile_number || "—"}</td><td>{item.licence_number || "—"}</td></tr>)}
          {!driverMaster.length && <tr><td colSpan={3}>No driver master records imported.</td></tr>}
        </tbody></table></div>
      </section>

    </div>
  );
}
export default App;