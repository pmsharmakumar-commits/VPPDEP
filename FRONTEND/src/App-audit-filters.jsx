
import { useEffect, useState } from "react";
import * as XLSX from "xlsx";
import "./App.css";

const API = "http://localhost:5000/api";
function getLocalDateString() {
  const today = new Date();

  const year = today.getFullYear();
  const month = String(today.getMonth() + 1).padStart(2, "0");
  const day = String(today.getDate()).padStart(2, "0");

  return `${year}-${month}-${day}`;
}
function App() {
  const [token, setToken] = useState(
    localStorage.getItem("staffToken") || ""
  );

  const [user, setUser] = useState(null);
  const [staff, setStaff] = useState([]);
  const [deployments, setDeployments] = useState([]);
  const [auditLogs, setAuditLogs] = useState([]);
  const [showAuditLogs, setShowAuditLogs] = useState(false);

  // Audit Log filters
  const [auditSearch, setAuditSearch] = useState("");
  const [auditAction, setAuditAction] = useState("");
  const [auditDate, setAuditDate] = useState("");
  const [selectedDate, setSelectedDate] = useState(
  getLocalDateString()
);
const [deploymentSearch, setDeploymentSearch] = useState("");
  const [message, setMessage] = useState("");

  const [login, setLogin] = useState({
    username: "",
    password: ""
  });

  const [staffForm, setStaffForm] = useState({
    name: "",
    designation: "",
    department: ""
  });

  const [dutyForm, setDutyForm] = useState({
    staff_id: "",
    visit_reference: "",
    duty_date: ""
  });

  const [officerForm, setOfficerForm] = useState({
    username: "",
    password: ""
  });

  const [editingId, setEditingId] = useState(null);

  const isAdmin = user?.role === "admin";

  // Apply the selected filters to the audit log records
  const filteredAuditLogs = auditLogs.filter(log => {
    const search = auditSearch.trim().toLowerCase();
    const username = String(log.actor_username || "").toLowerCase();
    const action = String(log.action || "").toLowerCase();
    const entity = String(log.entity_type || "").toLowerCase();
    const details = String(log.details || "").toLowerCase();
    const recordDate = String(log.created_at || "").slice(0, 10);

    const matchesSearch =
      !search ||
      username.includes(search) ||
      action.includes(search) ||
      entity.includes(search) ||
      details.includes(search);

    const matchesAction = !auditAction || log.action === auditAction;
    const matchesDate = !auditDate || recordDate === auditDate;

    return matchesSearch && matchesAction && matchesDate;
  });

  const auditActions = [...new Set(
    auditLogs.map(log => log.action).filter(Boolean)
  )].sort();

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
  }

  async function loginUser(e) {
    e.preventDefault();
    setMessage("");

    try {
      const response = await fetch(`${API}/login`, {
        method: "POST",
        headers: {
          "Content-Type": "application/json"
        },
        body: JSON.stringify(login)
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
    try {
      const [staffData, dutyData] = await Promise.all([
        api("/staff"),
        api("/deployments")
      ]);

      setStaff(staffData);
      setDeployments(dutyData);
    } catch (error) {
      setMessage(error.message);
    }
  }

  async function loadAuditLogs() {
    try {
      const data = await api("/audit-logs");
      setAuditLogs(Array.isArray(data) ? data : []);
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

        const [staffData, dutyData] = await Promise.all([
          api("/staff"),
          api("/deployments")
        ]);

        if (!active) return;

        setStaff(staffData);
        setDeployments(dutyData);
      } catch (error) {
        if (active) setMessage(error.message);
      }
    }

    initialize();

    return () => {
      active = false;
    };
  }, [token]);

  async function saveStaff(e) {
    e.preventDefault();

    try {
      const path = editingId
        ? `/staff/${editingId}`
        : "/staff";

      await api(path, {
        method: editingId ? "PUT" : "POST",
        body: JSON.stringify(staffForm)
      });

      setStaffForm({
        name: "",
        designation: "",
        department: ""
      });

      setEditingId(null);
      setMessage("Staff record saved successfully");
      await loadData();
    } catch (error) {
      setMessage(error.message);
    }
  }

  function editStaff(person) {
    setEditingId(person.id);

    setStaffForm({
      name: person.name,
      designation: person.designation,
      department: person.department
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

      setDutyForm({
        staff_id: "",
        visit_reference: "",
        duty_date: ""
      });

      setMessage("Assignment created successfully");
      await loadData();
    } catch (error) {
      setMessage(error.message);
    }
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

      setMessage("Officer account created successfully");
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

  // LOGIN SCREEN
  // Search and filter deployments
const filteredDeployments = deployments.filter(duty => {
  const search = deploymentSearch.toLowerCase().trim();

  return (
    duty.name?.toLowerCase().includes(search) ||
    duty.designation?.toLowerCase().includes(search) ||
    duty.visit_reference?.toLowerCase().includes(search) ||
    duty.duty_date?.includes(search) ||
    duty.duty_status?.toLowerCase().includes(search)
  );
});
function exportToExcel() {
  if (filteredDeployments.length === 0) {
    setMessage("There are no deployment records to export.");
    return;
  }

  const deploymentRows = filteredDeployments.map(duty => ({
    "Staff Name": duty.name || "",
    "Designation": duty.designation || "",
    "Visit Reference": duty.visit_reference || "",
    "Duty Date": duty.duty_date || "",
    "Status": duty.duty_status || ""
  }));

  const staffRows = staff.map(person => ({
    "Staff ID": person.id,
    "Staff Name": person.name || "",
    "Designation": person.designation || "",
    "Department": person.department || ""
  }));

  const workbook = XLSX.utils.book_new();

  const deploymentSheet =
    XLSX.utils.json_to_sheet(deploymentRows);

  XLSX.utils.book_append_sheet(
    workbook,
    deploymentSheet,
    "Deployments"
  );

  const staffSheet =
    XLSX.utils.json_to_sheet(staffRows);

  XLSX.utils.book_append_sheet(
    workbook,
    staffSheet,
    "Staff Directory"
  );

  XLSX.writeFile(
    workbook,
    `staff-deployment-report-${getLocalDateString()}.xlsx`
  );

  setMessage("Excel report downloaded successfully.");
}
  if (!token || !user) {
    return (
      <div className="login-page">
        <div className="login-card">
          <div className="logo">SD</div>

          <h1>Staff Deployment</h1>
          <p>Management System</p>

          {message && (
            <div className="message">{message}</div>
          )}

          <form onSubmit={loginUser}>
            <label>Username</label>

            <input
              value={login.username}
              onChange={e => setLogin({
                ...login,
                username: e.target.value
              })}
              required
            />

            <label>Password</label>

            <input
              type="password"
              value={login.password}
              onChange={e => setLogin({
                ...login,
                password: e.target.value
              })}
              required
            />

            <button type="submit">Login</button>
          </form>

          <small>Authorized users only</small>
        </div>
      </div>
    );
  }

  return (
    <div className="app">

      <header className="topbar">
        <div>
          <h1>Staff Deployment System</h1>
          <p>Department Administration Dashboard</p>
        </div>

        <div className="profile">
          <span>
            {user.username} ({user.role})
          </span>

          {isAdmin && (
            <button
              type="button"
              className="secondary"
              onClick={() => {
                const nextState = !showAuditLogs;
                setShowAuditLogs(nextState);
                if (nextState) loadAuditLogs();
              }}
            >
              {showAuditLogs ? "Hide Audit Logs" : "Audit Logs"}
            </button>
          )}

          <button onClick={logout}>
            Logout
          </button>
        </div>
      </header>

      {message && (
        <div className="message">{message}</div>
      )}

      {isAdmin && showAuditLogs && (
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

          <div className="search-box audit-filters">
            <input
              type="text"
              placeholder="Search username, action, record type or details..."
              value={auditSearch}
              onChange={e => setAuditSearch(e.target.value)}
            />

            <select
              value={auditAction}
              onChange={e => setAuditAction(e.target.value)}
            >
              <option value="">All actions</option>
              {auditActions.map(action => (
                <option key={action} value={action}>{action}</option>
              ))}
            </select>

            <input
              type="date"
              aria-label="Filter audit logs by date"
              value={auditDate}
              onChange={e => setAuditDate(e.target.value)}
            />

            <button
              type="button"
              className="secondary"
              onClick={() => {
                setAuditSearch("");
                setAuditAction("");
                setAuditDate("");
              }}
            >
              Clear Filters
            </button>
          </div>

          <p>
            Showing {filteredAuditLogs.length} of {auditLogs.length} audit records
          </p>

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
                {filteredAuditLogs.map((log, index) => (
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
                {filteredAuditLogs.length === 0 && (
                  <tr>
                    <td colSpan={7}>
                      {auditLogs.length === 0
                        ? "No audit records found yet."
                        : "No audit records match the selected filters."}
                    </td>
                  </tr>
                )}
              </tbody>
            </table>
          </div>
        </section>
      )}

      <section className="stats">

  <div className="stat">
    <span>Select Dashboard Date</span>

    <input
      type="date"
      value={selectedDate}
      onChange={e => setSelectedDate(e.target.value)}
    />
  </div>

  <div className="stat">
    <span>Total Staff</span>
    <h2>{totalStaff}</h2>
  </div>

  <div className="stat">
    <span>Deployments on Selected Date</span>
    <h2>{totalDateAssignments}</h2>
  </div>

  <div className="stat">
    <span>Assigned Staff</span>
    <h2>{assignedCount}</h2>
  </div>

  <div className="stat">
    <span>Available Staff</span>
    <h2>{availableCount}</h2>
  </div>

</section>

<section className="panel">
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
  </div>

  <div className="table-wrap">
    <table>
      <thead>
        <tr>
          <th>Staff Name</th>
          <th>Designation</th>
          <th>Visit Reference</th>
          <th>Date</th>
          <th>Status</th>
        </tr>
      </thead>

      <tbody>
        {selectedDateDeployments.map(duty => (
          <tr key={duty.id}>
            <td>{duty.name}</td>
            <td>{duty.designation}</td>
            <td>{duty.visit_reference}</td>
            <td>{duty.duty_date}</td>
            <td>{duty.duty_status}</td>
          </tr>
        ))}

        {selectedDateDeployments.length === 0 && (
          <tr>
            <td colSpan={5}>
              No assignments found for this date.
            </td>
          </tr>
        )}
      </tbody>
    </table>
  </div>
</section>

<div className="section-grid">

        {isAdmin && (
          <section className="panel">
            <h2>
              {editingId ? "Edit Staff" : "Register Staff"}
            </h2>

            <form onSubmit={saveStaff}>
              <label>Staff Name</label>

              <input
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
                placeholder="Enter designation"
                value={staffForm.designation}
                onChange={e => setStaffForm({
                  ...staffForm,
                  designation: e.target.value
                })}
                required
              />

              <label>Department</label>

              <input
                placeholder="Enter department"
                value={staffForm.department}
                onChange={e => setStaffForm({
                  ...staffForm,
                  department: e.target.value
                })}
                required
              />

              <button type="submit">
                {editingId ? "Update Staff" : "Save Staff"}
              </button>

              {editingId && (
                <button
                  type="button"
                  className="secondary"
                  onClick={() => {
                    setEditingId(null);
                    setStaffForm({
                      name: "",
                      designation: "",
                      department: ""
                    });
                  }}
                >
                  Cancel Edit
                </button>
              )}
            </form>
          </section>
        )}

        <section className="panel">
          <h2>Assign Staff Duty</h2>

          <form onSubmit={assignDuty}>
            <label>Select Staff</label>

            <select
              value={dutyForm.staff_id}
              onChange={e => setDutyForm({
                ...dutyForm,
                staff_id: e.target.value
              })}
              required
            >
              <option value="">Choose Staff</option>

              {staff.map(person => (
                <option
                  key={person.id}
                  value={person.id}
                >
                  {person.name} - {person.designation}
                </option>
              ))}
            </select>

            <label>Fictional Visit Reference</label>

            <input
              placeholder="Example: VISIT-001"
              value={dutyForm.visit_reference}
              onChange={e => setDutyForm({
                ...dutyForm,
                visit_reference: e.target.value
              })}
              required
            />

            <label>Duty Date</label>

            <input
              type="date"
              value={dutyForm.duty_date}
              onChange={e => setDutyForm({
                ...dutyForm,
                duty_date: e.target.value
              })}
              required
            />

            <button type="submit">
              Assign Staff
            </button>
          </form>
        </section>

        {isAdmin && (
          <section className="panel">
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

              <input
                type="password"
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

      <section className="panel">
        <h2>Staff Directory</h2>

        <div className="table-wrap">
          <table>
            <thead>
              <tr>
                <th>ID</th>
                <th>Name</th>
                <th>Designation</th>
                <th>Department</th>
                {isAdmin && <th>Action</th>}
              </tr>
            </thead>

            <tbody>
              {staff.map(person => (
                <tr key={person.id}>
                  <td>{person.id}</td>
                  <td>{person.name}</td>
                  <td>{person.designation}</td>
                  <td>{person.department}</td>

                  {isAdmin && (
                    <td>
                      <button
                        onClick={() => editStaff(person)}
                      >
                        Edit
                      </button>
                    </td>
                  )}
                </tr>
              ))}

              {staff.length === 0 && (
                <tr>
                  <td colSpan={isAdmin ? 5 : 4}>
                    No staff records available
                  </td>
                </tr>
              )}
            </tbody>
          </table>
        </div>
      </section>

      <section className="panel print-section">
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
      placeholder="Search staff, designation, reference, date or status..."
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
                <th>Visit Reference</th>
                <th>Date</th>
                <th>Status</th>
                <th>Action</th>
              </tr>
            </thead>

            <tbody>
              {filteredDeployments.map(duty => (
                <tr key={duty.id}>
                  <td>{duty.name}</td>
                  <td>{duty.designation}</td>
                  <td>{duty.visit_reference}</td>
                  <td>{duty.duty_date}</td>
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
                  <td colSpan={6}>
                    {deployments.length === 0
                      ? "No deployment records available"
                      : "No matching deployments found"}
                  </td>
                </tr>
              )}
            </tbody>
          </table>
        </div>
      </section>

    </div>
  );
}

export default App;
