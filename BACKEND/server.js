
const express = require("express");
const cors = require("cors");
const helmet = require("helmet");
const bcrypt = require("bcryptjs");
const jwt = require("jsonwebtoken");
const rateLimit = require("express-rate-limit");
const dotenv = require("dotenv");
const crypto = require("crypto");

dotenv.config();

const db = require("./database");
const app = express();
const path = require("path");
const fs = require("fs");
const frontendDistPath = path.join(__dirname, "../FRONTEND/dist");
const frontendIndexPath = path.join(frontendDistPath, "index.html");

// Create audit log table if it does not exist
db.exec(`
  CREATE TABLE IF NOT EXISTS audit_logs (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    actor_user_id INTEGER NOT NULL,
    actor_username TEXT NOT NULL,
    actor_role TEXT NOT NULL,
    action TEXT NOT NULL,
    entity_type TEXT NOT NULL,
    entity_id TEXT,
    details TEXT NOT NULL DEFAULT '{}',
    created_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP
  );

  CREATE INDEX IF NOT EXISTS idx_audit_logs_created_at
  ON audit_logs(created_at);
`);
// Optional personal passwords for staff (until a row exists, the default password is the staff member's PIS No.)
db.exec(`
  CREATE TABLE IF NOT EXISTS staff_credentials (
    staff_id INTEGER PRIMARY KEY,
    password_hash TEXT NOT NULL,
    updated_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP
  );
`);
// Add account status column if it does not already exist
const userColumns = db.prepare(
  "PRAGMA table_info(users)"
).all();

const hasActiveColumn = userColumns.some(
  column => column.name === "is_active"
);

if (!hasActiveColumn) {
  db.exec(`
    ALTER TABLE users
    ADD COLUMN is_active INTEGER NOT NULL DEFAULT 1
  `);

  console.log("User account status column added.");
}
const PORT = process.env.PORT || 5000;

// Validate required environment settings
if (!process.env.JWT_SECRET || process.env.JWT_SECRET.length < 32) {
  throw new Error("JWT_SECRET must be at least 32 characters");
}

if (!process.env.ADMIN_PASSWORD || process.env.ADMIN_PASSWORD.length < 12) {
  throw new Error("Set an ADMIN_PASSWORD of at least 12 characters in .env");
}

// Security and middleware
app.use(helmet());

const frontendOrigins = [process.env.FRONTEND_URL || "http://localhost:5173"];
if (!process.env.FRONTEND_URL) {
  frontendOrigins.push("http://127.0.0.1:5173");
  frontendOrigins.push("http://127.0.0.1:5174");
  frontendOrigins.push("http://localhost:5174");
}

app.use(cors({
  origin: frontendOrigins
}));

app.use(express.json({ limit: "10mb" }));
app.use((req, res, next) => {
  console.log("INCOMING REQUEST:", req.method, req.originalUrl);
  next();
});
const authLimiter = rateLimit({
  windowMs: 15 * 60 * 1000,
  limit: 10,
  standardHeaders: "draft-7",
  legacyHeaders: false
});

// Staff share office networks, so allow more attempts per IP than officer logins (a per-PIS lockout also applies).
const staffAuthLimiter = rateLimit({
  windowMs: 15 * 60 * 1000,
  limit: 100,
  standardHeaders: "draft-7",
  legacyHeaders: false
});

const staffLoginFailures = new Map(); // pis_no -> { count, until }
function staffIsLocked(pis) {
  const r = staffLoginFailures.get(pis);
  return Boolean(r && r.until > Date.now());
}
function staffRegisterFailure(pis) {
  const r = staffLoginFailures.get(pis) || { count: 0, until: 0 };
  if (r.until && r.until <= Date.now()) { r.count = 0; r.until = 0; }
  r.count += 1;
  if (r.count >= 5) { r.until = Date.now() + 15 * 60 * 1000; r.count = 0; }
  staffLoginFailures.set(pis, r);
}
function safeEqual(a, b) {
  const x = Buffer.from(String(a)), y = Buffer.from(String(b));
  return x.length === y.length && crypto.timingSafeEqual(x, y);
}

// Check whether a date is a real YYYY-MM-DD calendar date
function isValidDateOnly(value) {
  if (
    typeof value !== "string" ||
    !/^\d{4}-\d{2}-\d{2}$/.test(value)
  ) {
    return false;
  }

  const timestamp = Date.parse(value + "T00:00:00.000Z");

  return (
    Number.isFinite(timestamp) &&
    new Date(timestamp).toISOString().slice(0, 10) === value
  );
}

// Create initial administrator if necessary
async function initializeAdmin() {
  const username = process.env.ADMIN_USERNAME || "admin";

  const existing = db.prepare(
    "SELECT id, password FROM users WHERE username = ?"
  ).get(username);

  const password = process.env.ADMIN_PASSWORD;

  if (!existing) {
    const hash = await bcrypt.hash(password, 12);

    db.prepare(`
      INSERT INTO users (username, password, role)
      VALUES (?, ?, 'admin')
    `).run(username, hash);

    console.log("Initial administrator created.");
    return;
  }

  // Only overwrite the stored admin password from .env when explicitly requested
  // (set RESET_ADMIN_PASSWORD=true in .env, restart once, then remove the line).
  if (process.env.RESET_ADMIN_PASSWORD !== "true") return;

  const passwordMatches = await bcrypt.compare(
    password,
    existing.password
  );

  if (!passwordMatches) {
    const hash = await bcrypt.hash(password, 12);

    db.prepare(
      "UPDATE users SET password = ? WHERE id = ?"
    ).run(hash, existing.id);

    console.log("Administrator password synchronized.");
  }
}

// Authentication middleware
function authenticate(req, res, next) {
  const header = req.headers.authorization;

  if (!header || !header.startsWith("Bearer ")) {
    return res.status(401).json({
      message: "Please log in"
    });
  }

  const token = header.slice(7);

  try {
    req.user = jwt.verify(token, process.env.JWT_SECRET);
  } catch {
    return res.status(401).json({
      message: "Invalid or expired session. Please log in again."
    });
  }

  // Staff (PIS) accounts are restricted to their own self-service routes.
  if (req.user.role === "staff") {
    const path = req.originalUrl.split("?")[0].replace(/\/+$/, "");
    const allowed = ["/api/me", "/api/my-deployments", "/api/my-password"];
    if (!allowed.includes(path)) {
      return res.status(403).json({
        message: "Staff accounts can view their own deployments only"
      });
    }
  }

  next();
}

// Administrator-only middleware
function adminOnly(req, res, next) {
  if (req.user.role !== "admin") {
    return res.status(403).json({
      message: "Administrator permission required"
    });
  }

  next();
}

// Record an action performed by a logged-in user
function recordAudit(
  req,
  action,
  entityType,
  entityId,
  details = {}
) {
  db.prepare(`
    INSERT INTO audit_logs (
      actor_user_id,
      actor_username,
      actor_role,
      action,
      entity_type,
      entity_id,
      details
    )
    VALUES (?, ?, ?, ?, ?, ?, ?)
  `).run(
    req.user.id,
    req.user.username,
    req.user.role,
    action,
    entityType,
    String(entityId),
    JSON.stringify(details)
  );
}

// ==========================================
// STAFF AVAILABILITY, LEAVE AND TRAINING APIs
// ==========================================

const availabilityTypes = [
  "Casual Leave",
  "Earned Leave",
  "Medical Leave",
  "Child Care Leave (CCL)",
  "Training",
  "Other Leave",
  "Official Duty",
  "Weekly Off / Holiday"
];

// VIEW AVAILABILITY AND LEAVE REQUESTS
app.get(
  "/api/staff-availability",
  authenticate,
  (req, res) => {
    try {
      const selectedDate = req.query.date || null;

      if (
        selectedDate !== null &&
        !isValidDateOnly(selectedDate)
      ) {
        return res.status(400).json({
          message: "Invalid date. Use YYYY-MM-DD."
        });
      }

      const isAdmin = req.user.role === "admin";

      const records = db.prepare(`
        SELECT
          a.id,
          a.staff_id,
          s.name AS staff_name,
          s.designation,
          a.availability_type,
          a.start_date,
          a.end_date,
          a.remarks,
          a.reference_no,
          a.approval_status,
          a.created_at,
          a.updated_at,
          creator.username AS created_by_username,
          reviewer.username AS reviewed_by_username,
          a.approved_at
        FROM staff_availability a
        JOIN staff s ON s.id = a.staff_id
        LEFT JOIN users creator ON creator.id = a.created_by
        LEFT JOIN users reviewer ON reviewer.id = a.approved_by
        WHERE
          (? IS NULL OR (
            a.start_date <= ? AND a.end_date >= ?
          ))
          AND (
            ? = 1
            OR a.approval_status = 'Approved'
            OR a.created_by = ?
          )
        ORDER BY a.start_date DESC, a.id DESC
      `).all(
        selectedDate,
        selectedDate,
        selectedDate,
        isAdmin ? 1 : 0,
        req.user.id
      );

      res.json(records);
    } catch (error) {
      console.error("Availability list error:", error.message);

      res.status(500).json({
        message: "Unable to load availability records."
      });
    }
  }
);

// SUBMIT LEAVE OR TRAINING REQUEST
app.post(
  "/api/staff-availability",
  authenticate,
  (req, res) => {
    try {
      const {
        staff_id,
        availability_type,
        start_date,
        end_date,
        remarks,
        reference_no
      } = req.body || {};

      const staffId = Number(staff_id);

      if (
        !Number.isSafeInteger(staffId) ||
        staffId <= 0
      ) {
        return res.status(400).json({
          message: "Please select a valid staff member."
        });
      }

      if (!availabilityTypes.includes(availability_type)) {
        return res.status(400).json({
          message: "Please select a valid availability category."
        });
      }

      if (
        !isValidDateOnly(start_date) ||
        !isValidDateOnly(end_date) ||
        end_date < start_date
      ) {
        return res.status(400).json({
          message: "Please enter valid start and end dates."
        });
      }

      const startTimestamp = Date.parse(start_date);
      const endTimestamp = Date.parse(end_date);
      const numberOfDays =
        (endTimestamp - startTimestamp) / 86400000 + 1;

      if (numberOfDays > 366) {
        return res.status(400).json({
          message: "A request cannot exceed 366 days."
        });
      }

      const staffMember = db.prepare(
        "SELECT id FROM staff WHERE id = ?"
      ).get(staffId);

      if (!staffMember) {
        return res.status(404).json({
          message: "Selected staff member was not found."
        });
      }

      const cleanRemarks =
        typeof remarks === "string" ? remarks.trim() : "";

      const cleanReference =
        typeof reference_no === "string"
          ? reference_no.trim()
          : "";

      if (cleanRemarks.length > 500) {
        return res.status(400).json({
          message: "Remarks cannot exceed 500 characters."
        });
      }

      if (cleanReference.length > 80) {
        return res.status(400).json({
          message: "Reference number cannot exceed 80 characters."
        });
      }

      const result = db.prepare(`
        INSERT INTO staff_availability (
          staff_id,
          availability_type,
          start_date,
          end_date,
          remarks,
          reference_no,
          approval_status,
          created_by
        )
        VALUES (?, ?, ?, ?, ?, ?, 'Pending', ?)
      `).run(
        staffId,
        availability_type,
        start_date,
        end_date,
        cleanRemarks,
        cleanReference,
        req.user.id
      );

      recordAudit(
        req,
        "CREATE_AVAILABILITY_REQUEST",
        "staff_availability",
        result.lastInsertRowid,
        {
          staff_id: staffId,
          availability_type,
          start_date,
          end_date
        }
      );

      res.status(201).json({
        message: "Leave or training request submitted for approval.",
        id: result.lastInsertRowid
      });
    } catch (error) {
      console.error("Create availability error:", error.message);

      res.status(500).json({
        message: "Unable to submit the request."
      });
    }
  }
);

// ADMIN: APPROVE OR REJECT REQUEST
app.patch(
  "/api/staff-availability/:id/approval",
  authenticate,
  adminOnly,
  (req, res) => {
    try {
      const requestId = Number(req.params.id);
      const { approval_status } = req.body || {};

      if (
        !Number.isSafeInteger(requestId) ||
        requestId <= 0
      ) {
        return res.status(400).json({
          message: "Invalid request ID."
        });
      }

      const allowedStatuses = [
        "Approved",
        "Rejected",
        "Cancelled"
      ];

      if (!allowedStatuses.includes(approval_status)) {
        return res.status(400).json({
          message: "Select Approved, Rejected or Cancelled."
        });
      }

      const existing = db.prepare(`
        SELECT *
        FROM staff_availability
        WHERE id = ?
      `).get(requestId);

      if (!existing) {
        return res.status(404).json({
          message: "Availability request not found."
        });
      }

      if (existing.approval_status === "Cancelled") {
        return res.status(409).json({
          message: "This request has already been cancelled."
        });
      }

      // Prevent overlapping approved unavailability
      if (approval_status === "Approved") {
        const overlap = db.prepare(`
          SELECT id, availability_type
          FROM staff_availability
          WHERE staff_id = ?
            AND approval_status = 'Approved'
            AND id != ?
            AND start_date <= ?
            AND end_date >= ?
          LIMIT 1
        `).get(
          existing.staff_id,
          requestId,
          existing.end_date,
          existing.start_date
        );

        if (overlap) {
          return res.status(409).json({
            message:
              `This staff member already has approved ${overlap.availability_type} during an overlapping period.`
          });
        }
      }

      const reviewedAt = new Date().toISOString();

      db.prepare(`
        UPDATE staff_availability
        SET
          approval_status = ?,
          approved_by = ?,
          approved_at = ?,
          updated_at = ?
        WHERE id = ?
      `).run(
        approval_status,
        req.user.id,
        reviewedAt,
        reviewedAt,
        requestId
      );

      recordAudit(
        req,
        `AVAILABILITY_${approval_status.toUpperCase()}`,
        "staff_availability",
        requestId,
        {
          staff_id: existing.staff_id,
          availability_type: existing.availability_type
        }
      );

      res.json({
        message: `Request ${approval_status.toLowerCase()} successfully.`
      });
    } catch (error) {
      console.error("Approval error:", error.message);

      res.status(500).json({
        message: "Unable to update request approval."
      });
    }
  }
);

// ==========================================
// END STAFF AVAILABILITY APIs
// ==========================================

// Health check
app.get("/health", (req, res) => {
  res.json({ message: "Staff Deployment API is running" });
});

app.get("/", (req, res) => {
  if (fs.existsSync(frontendIndexPath)) {
    return res.sendFile(frontendIndexPath);
  }

  res.json({
    message: "Staff Deployment API is running"
  });
});

// LOGIN
app.post("/api/login", authLimiter, async (req, res) => {
  try {
    const { username, password } = req.body || {};

    if (
      typeof username !== "string" ||
      typeof password !== "string" ||
      username.trim().length === 0 ||
      username.length > 100 ||
      password.length > 200
    ) {
      return res.status(400).json({
        message: "Invalid login details"
      });
    }

    const user = db.prepare(
      "SELECT * FROM users WHERE username = ?"
    ).get(username.trim());

    if (!user) {
      return res.status(401).json({
        message: "Incorrect username or password"
      });
    }
if (user.is_active === 0) {
  return res.status(403).json({
    message: "This account is inactive. Contact the administrator."
  });
}
    const valid = await bcrypt.compare(password, user.password);

    if (!valid) {
      return res.status(401).json({
        message: "Incorrect username or password"
      });
    }

    const token = jwt.sign(
      {
        id: user.id,
        username: user.username,
        role: user.role
      },
      process.env.JWT_SECRET,
      { expiresIn: "2h" }
    );

    res.json({
      message: "Login successful",
      token,
      user: {
        id: user.id,
        username: user.username,
        role: user.role
      }
    });
  } catch (error) {
    console.error("Login error:", error.message);

    res.status(500).json({
      message: "Login failed due to a server error"
    });
  }
});

// CURRENT USER
app.get("/api/me", authenticate, (req, res) => {
  res.json({
    user: req.user
  });
});

// STAFF LOGIN - Login ID = PIS No.; default password = PIS No.
app.post("/api/staff-login", staffAuthLimiter, async (req, res) => {
  try {
    const body = req.body || {};
    const pis = String(body.pis_no ?? body.username ?? "").trim();
    const password = typeof body.password === "string" ? body.password.trim() : "";

    if (!pis || pis.length > 50 || !password || password.length > 200) {
      return res.status(400).json({ message: "Enter your PIS No. and password" });
    }

    if (staffIsLocked(pis)) {
      return res.status(429).json({
        message: "Too many failed attempts. Please try again after 15 minutes."
      });
    }

    const staff = db.prepare(
      "SELECT id, name, designation, belt_number, pis_no, mobile_number FROM staff WHERE pis_no = ?"
    ).get(pis);

    let valid = false;
    if (staff) {
      const cred = db.prepare(
        "SELECT password_hash FROM staff_credentials WHERE staff_id = ?"
      ).get(staff.id);
      valid = cred
        ? await bcrypt.compare(password, cred.password_hash)
        : safeEqual(password, String(staff.pis_no));
    }

    if (!staff || !valid) {
      staffRegisterFailure(pis);
      return res.status(401).json({ message: "Incorrect PIS No. or password" });
    }

    staffLoginFailures.delete(pis);

    const user = {
      id: staff.id,
      staff_id: staff.id,
      username: String(staff.pis_no),
      pis_no: String(staff.pis_no),
      name: staff.name,
      designation: staff.designation,
      belt_number: staff.belt_number || "",
      mobile_number: staff.mobile_number || "",
      role: "staff"
    };

    const token = jwt.sign(user, process.env.JWT_SECRET, { expiresIn: "2h" });

    res.json({ message: "Login successful", token, user });
  } catch (error) {
    console.error("Staff login error:", error.message);
    res.status(500).json({ message: "Login failed due to a server error" });
  }
});

// STAFF: OWN DEPLOYMENTS ONLY (general duties + protectee duties)
app.get("/api/my-deployments", authenticate, (req, res) => {
  if (req.user.role !== "staff") {
    return res.status(403).json({ message: "This page is for staff accounts" });
  }

  try {
    const staffId = req.user.staff_id;

    const staff = db.prepare(`
      SELECT id, name, designation, department, belt_number, pis_no, mobile_number
      FROM staff WHERE id = ?
    `).get(staffId);

    const deployments = db.prepare(`
      SELECT d.id, d.staff_id, d.visit_reference, d.duty_date, d.duty_status,
             d.duty_type, d.duty_location, d.reporting_time, d.instructions
      FROM deployments d
      WHERE d.staff_id = ?
      ORDER BY d.duty_date DESC, d.id DESC
    `).all(staffId);

    const visits = db.prepare(`
      SELECT DISTINCT v.id, v.protectee_name, v.protectee_designation,
             v.stay_duty_place, v.arrival_date, v.departure_date
      FROM protectee_visits v
      JOIN protectee_staff_assignments a ON a.visit_id = v.id
      WHERE a.staff_id = ?
      ORDER BY v.arrival_date DESC, v.id DESC
    `).all(staffId);

    const getMine = db.prepare(`
      SELECT a.id, a.staff_id, a.duty_type, a.duty_location, a.reporting_time, a.duty_status
      FROM protectee_staff_assignments a
      WHERE a.visit_id = ? AND a.staff_id = ?
      ORDER BY a.id
    `);

    res.json({
      staff,
      deployments,
      protectee_visits: visits.map(v => ({
        ...v,
        my_assignments: getMine.all(v.id, staffId)
      }))
    });
  } catch (error) {
    console.error("My deployments error:", error);
    res.status(500).json({ message: "Unable to load your deployments" });
  }
});

// STAFF: CHANGE OWN PASSWORD (replaces the default PIS No. password)
app.post("/api/my-password", authenticate, async (req, res) => {
  try {
    if (req.user.role !== "staff") {
      return res.status(403).json({ message: "This option is for staff accounts" });
    }

    const { current_password, new_password } = req.body || {};

    if (
      typeof current_password !== "string" ||
      typeof new_password !== "string" ||
      new_password.length < 8 ||
      new_password.length > 200
    ) {
      return res.status(400).json({ message: "New password must be at least 8 characters" });
    }

    const staff = db.prepare("SELECT id, pis_no FROM staff WHERE id = ?").get(req.user.staff_id);
    if (!staff) return res.status(404).json({ message: "Staff record not found" });

    const cred = db.prepare(
      "SELECT password_hash FROM staff_credentials WHERE staff_id = ?"
    ).get(staff.id);

    const ok = cred
      ? await bcrypt.compare(current_password.trim(), cred.password_hash)
      : safeEqual(current_password.trim(), String(staff.pis_no));

    if (!ok) return res.status(400).json({ message: "Current password is incorrect" });

    const hash = await bcrypt.hash(new_password, 12);
    db.prepare(`
      INSERT INTO staff_credentials (staff_id, password_hash, updated_at)
      VALUES (?, ?, CURRENT_TIMESTAMP)
      ON CONFLICT(staff_id) DO UPDATE SET
        password_hash = excluded.password_hash,
        updated_at = CURRENT_TIMESTAMP
    `).run(staff.id, hash);

    res.json({ message: "Password changed successfully" });
  } catch (error) {
    console.error("Staff password change error:", error.message);
    res.status(500).json({ message: "Unable to change password" });
  }
});


// OFFICER / ADMIN: CHANGE OWN PASSWORD
app.post("/api/change-password", authenticate, async (req, res) => {
  try {
    if (req.user.role === "staff") {
      return res.status(403).json({ message: "Staff should use the staff password option" });
    }

    const { current_password, new_password } = req.body || {};

    if (
      typeof current_password !== "string" ||
      typeof new_password !== "string" ||
      new_password.length < 12 ||
      new_password.length > 200
    ) {
      return res.status(400).json({ message: "New password must be at least 12 characters" });
    }

    const account = db.prepare("SELECT id, password FROM users WHERE id = ?").get(req.user.id);
    if (!account) return res.status(404).json({ message: "Account not found" });

    const ok = await bcrypt.compare(current_password, account.password);
    if (!ok) return res.status(400).json({ message: "Current password is incorrect" });

    if (current_password === new_password) {
      return res.status(400).json({ message: "New password must be different from the current password" });
    }

    const hash = await bcrypt.hash(new_password, 12);
    db.prepare("UPDATE users SET password = ? WHERE id = ?").run(hash, account.id);
    recordAudit(req, "CHANGE_OWN_PASSWORD", "user", account.id, {});

    res.json({ message: "Password changed successfully" });
  } catch (error) {
    console.error("Change password error:", error.message);
    res.status(500).json({ message: "Unable to change password" });
  }
});

// STAFF FORGOT PASSWORD: verified with PIS No. + the mobile number registered in the staff directory
app.post("/api/staff-forgot-password", staffAuthLimiter, async (req, res) => {
  try {
    const body = req.body || {};
    const pis = String(body.pis_no ?? "").trim();
    const mobile = String(body.mobile_number ?? "");
    const newPassword = typeof body.new_password === "string" ? body.new_password : "";

    if (!pis || pis.length > 50 || !mobile || newPassword.length < 8 || newPassword.length > 200) {
      return res.status(400).json({ message: "Enter PIS No., registered mobile number and a new password (minimum 8 characters)" });
    }

    if (staffIsLocked(pis)) {
      return res.status(429).json({ message: "Too many failed attempts. Please try again after 15 minutes." });
    }

    const digits = value => String(value || "").replace(/\D/g, "").slice(-10);
    const staff = db.prepare("SELECT id, pis_no, mobile_number FROM staff WHERE pis_no = ?").get(pis);

    const matches = staff &&
      digits(staff.mobile_number).length === 10 &&
      digits(mobile) === digits(staff.mobile_number);

    if (!matches) {
      staffRegisterFailure(pis);
      return res.status(400).json({
        message: "Details do not match our records, or no mobile number is registered. Please contact the administrator."
      });
    }

    const hash = await bcrypt.hash(newPassword, 12);
    db.prepare(`
      INSERT INTO staff_credentials (staff_id, password_hash, updated_at)
      VALUES (?, ?, CURRENT_TIMESTAMP)
      ON CONFLICT(staff_id) DO UPDATE SET
        password_hash = excluded.password_hash,
        updated_at = CURRENT_TIMESTAMP
    `).run(staff.id, hash);

    staffLoginFailures.delete(pis);
    res.json({ message: "Password changed successfully" });
  } catch (error) {
    console.error("Staff forgot password error:", error.message);
    res.status(500).json({ message: "Unable to reset password" });
  }
});

// ADMIN: RESET A STAFF MEMBER'S PASSWORD BACK TO THEIR PIS No.
app.post("/api/staff/:id/reset-password", authenticate, adminOnly, (req, res) => {
  const result = db.prepare("DELETE FROM staff_credentials WHERE staff_id = ?").run(Number(req.params.id));
  recordAudit(req, "RESET_STAFF_PASSWORD", "staff", req.params.id);
  res.json({ message: "Staff password reset to PIS No.", reset: result.changes > 0 });
});

// CREATE OFFICER ACCOUNT - ADMIN ONLY
app.post(
  "/api/users",
  authenticate,
  adminOnly,
  async (req, res) => {
    try {
      const { username, password } = req.body || {};

      if (
        typeof username !== "string" ||
        !/^[a-zA-Z0-9._-]{3,40}$/.test(username.trim()) ||
        typeof password !== "string" ||
        password.length < 12 ||
        password.length > 200
      ) {
        return res.status(400).json({
          message: "Enter a valid username and a password of at least 12 characters"
        });
      }

      const hash = await bcrypt.hash(password, 12);

      const result = db.prepare(`
        INSERT INTO users (username, password, role)
        VALUES (?, ?, 'officer')
      `).run(username.trim(), hash);
recordAudit(
  req,
  "CREATE_OFFICER_ACCOUNT",
  "user",
  result.lastInsertRowid,
  {
    username: username.trim()
  }
);
      res.status(201).json({
        message: "Officer account created successfully",
        id: result.lastInsertRowid
      });
    } catch (error) {
      if (error.code === "SQLITE_CONSTRAINT_UNIQUE") {
        return res.status(409).json({
          message: "This username already exists"
        });
      }

      console.error("Officer creation error:", error.message);

      res.status(500).json({
        message: "Unable to create officer account"
      });
    }
  }
);

// GET STAFF
app.get("/api/staff", authenticate, (req, res) => {
  const staff = db.prepare(
    "SELECT * FROM staff ORDER BY id DESC"
  ).all();

  res.json(staff);
});

// ADD STAFF - ADMIN ONLY
app.post(
  "/api/staff",
  authenticate,
  (req, res) => {
    const { name, designation, department } = req.body || {};

    const valid = [name, designation, department].every(
      value =>
        typeof value === "string" &&
        value.trim().length > 0 &&
        value.trim().length <= 100
    );

    if (!valid) {
      return res.status(400).json({
        message: "Please enter valid staff details"
      });
    }

    const result = db.prepare(`
      INSERT INTO staff (name, designation, department)
      VALUES (?, ?, ?)
    `).run(
      name.trim(),
      designation.trim(),
      department.trim()
    );

    recordAudit(
      req,
      "CREATE_STAFF",
      "staff",
      result.lastInsertRowid
    );

    res.status(201).json({
      message: "Staff added successfully",
      id: result.lastInsertRowid
    });
  }
);
// EDIT STAFF - ADMIN ONLY
app.put(
  "/api/staff/:id",
  authenticate,
  (req, res) => {
    const { name, designation, department } = req.body || {};
    const staffId = Number(req.params.id);

    if (
      !Number.isSafeInteger(staffId) ||
      staffId <= 0
    ) {
      return res.status(400).json({
        message: "Invalid staff ID"
      });
    }

    const valid = [name, designation, department].every(
      value =>
        typeof value === "string" &&
        value.trim().length > 0 &&
        value.trim().length <= 100
    );

    if (!valid) {
      return res.status(400).json({
        message: "Please enter valid staff details"
      });
    }

    const result = db.prepare(`
      UPDATE staff
      SET name = ?, designation = ?, department = ?
      WHERE id = ?
    `).run(
      name.trim(),
      designation.trim(),
      department.trim(),
      staffId
    );

    if (!result.changes) {
      return res.status(404).json({
        message: "Staff member not found"
      });
    }
recordAudit(
  req,
  "UPDATE_STAFF",
  "staff",
  req.params.id
);
    res.json({
      message: "Staff updated successfully"
    });
  }
);

// ==========================================
// STAFF MASTER DIRECTORY
// Admin and Officers can view, add and edit
// ==========================================

const validStaffCategories = [
  "Permanent",
  "Temporary",
  "Attached"
];

const validStaffStatuses = [
  "Active",
  "Transferred",
  "Returned"
];

function cleanStaffValue(value, maxLength = 100) {
  if (value === undefined || value === null) {
    return "";
  }

  if (typeof value !== "string" && typeof value !== "number") {
    return "";
  }

  return String(value).trim().slice(0, maxLength);
}

function validateDirectoryRecord(body) {
  const record = {
    serial_no: cleanStaffValue(body.serial_no, 30),
    name: cleanStaffValue(body.name),
    designation: cleanStaffValue(body.designation),
    belt_number: cleanStaffValue(body.belt_number, 50),
    pis_no: cleanStaffValue(body.pis_no, 50),
    mobile_number: cleanStaffValue(body.mobile_number, 20),
    staff_category: cleanStaffValue(body.staff_category, 20) || "Permanent",
    parent_unit: cleanStaffValue(body.parent_unit),
    place_of_posting: cleanStaffValue(body.place_of_posting),
    current_status: cleanStaffValue(body.current_status, 20) || "Active"
  };

  if (!record.name || !record.designation || !record.place_of_posting) {
    return {
      error: "Name, designation and place of posting are required"
    };
  }

  if (!validStaffCategories.includes(record.staff_category)) {
    return { error: "Invalid staff category" };
  }

  if (!validStaffStatuses.includes(record.current_status)) {
    return { error: "Invalid staff status" };
  }

  if (
    record.mobile_number &&
    !/^[0-9+\-\s]{7,20}$/.test(record.mobile_number)
  ) {
    return { error: "Enter a valid mobile number" };
  }

  return { record };
}

// VIEW COMPLETE STAFF DIRECTORY
app.get(
  "/api/staff-directory",
  authenticate,
  (req, res) => {
    const records = db.prepare(`
      SELECT *
      FROM staff
      ORDER BY
        CASE WHEN serial_no IS NULL OR serial_no = '' THEN 1 ELSE 0 END,
        serial_no,
        id DESC
    `).all();

    res.json(records);
  }
);

// ADD STAFF TO DIRECTORY
app.post(
  "/api/staff-directory",
  authenticate,
  (req, res) => {
    try {
      const { record, error } = validateDirectoryRecord(req.body || {});

      if (error) {
        return res.status(400).json({ message: error });
      }

      if (record.pis_no) {
        const duplicate = db.prepare(`
          SELECT id FROM staff WHERE pis_no = ?
        `).get(record.pis_no);

        if (duplicate) {
          return res.status(409).json({
            message: "This PIS number already exists"
          });
        }
      }

      const result = db.prepare(`
        INSERT INTO staff (
          name,
          designation,
          department,
          serial_no,
          belt_number,
          pis_no,
          mobile_number,
          staff_category,
          parent_unit,
          place_of_posting,
          current_status
        )
        VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
      `).run(
        record.name,
        record.designation,
        record.place_of_posting,
        record.serial_no || null,
        record.belt_number || null,
        record.pis_no || null,
        record.mobile_number || null,
        record.staff_category,
        record.parent_unit || null,
        record.place_of_posting,
        record.current_status
      );

      recordAudit(
        req,
        "CREATE_DIRECTORY_STAFF",
        "staff",
        result.lastInsertRowid
      );

      res.status(201).json({
        message: "Staff directory record created",
        id: result.lastInsertRowid
      });
    } catch (error) {
      console.error("Directory add error:", error.message);

      res.status(500).json({
        message: "Unable to add staff directory record"
      });
    }
  }
);

// EDIT STAFF DIRECTORY RECORD
app.put(
  "/api/staff-directory/:id",
  authenticate,
  (req, res) => {
    try {
      const staffId = Number(req.params.id);

      if (!Number.isSafeInteger(staffId) || staffId <= 0) {
        return res.status(400).json({
          message: "Invalid staff ID"
        });
      }

      const existing = db.prepare(
        "SELECT id FROM staff WHERE id = ?"
      ).get(staffId);

      if (!existing) {
        return res.status(404).json({
          message: "Staff record not found"
        });
      }

      const { record, error } = validateDirectoryRecord(req.body || {});

      if (error) {
        return res.status(400).json({ message: error });
      }

      if (record.pis_no) {
        const duplicate = db.prepare(`
          SELECT id
          FROM staff
          WHERE pis_no = ? AND id != ?
        `).get(record.pis_no, staffId);

        if (duplicate) {
          return res.status(409).json({
            message: "This PIS number belongs to another staff record"
          });
        }
      }

      db.prepare(`
        UPDATE staff
        SET
          name = ?,
          designation = ?,
          department = ?,
          serial_no = ?,
          belt_number = ?,
          pis_no = ?,
          mobile_number = ?,
          staff_category = ?,
          parent_unit = ?,
          place_of_posting = ?,
          current_status = ?
        WHERE id = ?
      `).run(
        record.name,
        record.designation,
        record.place_of_posting,
        record.serial_no || null,
        record.belt_number || null,
        record.pis_no || null,
        record.mobile_number || null,
        record.staff_category,
        record.parent_unit || null,
        record.place_of_posting,
        record.current_status,
        staffId
      );

      recordAudit(
        req,
        "UPDATE_DIRECTORY_STAFF",
        "staff",
        staffId
      );

      res.json({
        message: "Staff directory record updated"
      });
    } catch (error) {
      console.error("Directory update error:", error.message);

      res.status(500).json({
        message: "Unable to update staff directory record"
      });
    }
  }
);

/* ==========================================
   STAFF DIRECTORY EXCEL IMPORT
   Preview first, then commit valid records
========================================== */

function analyzeStaffImport(rows) {
  const errors = [];
  const items = [];

  if (!Array.isArray(rows) || rows.length === 0) {
    return {
      items: [],
      errors: [{ row: 0, message: "No Excel records received" }]
    };
  }

  if (rows.length > 1000) {
    return {
      items: [],
      errors: [{ row: 0, message: "Maximum 1000 records per import" }]
    };
  }

  const normalized = rows.map((row, index) => {
    if (!row || typeof row !== "object" || Array.isArray(row)) {
      return {
        rowNumber: index + 2,
        error: "Invalid Excel row"
      };
    }

    // Accept either place_of_posting or the older department heading.
    const input = {
      ...row,
      place_of_posting: row.place_of_posting || row.department
    };

    const result = validateDirectoryRecord(input);

    if (result.error) {
      return {
        rowNumber: index + 2,
        error: result.error
      };
    }

    if (!result.record.pis_no) {
      return {
        rowNumber: index + 2,
        error: "PIS number is required for safe Excel matching"
      };
    }

    return {
      rowNumber: index + 2,
      record: result.record
    };
  });

  // Detect duplicate PIS numbers within the uploaded Excel file.
  const pisCounts = {};

  normalized.forEach(item => {
    if (item.record) {
      const pis = item.record.pis_no;
      pisCounts[pis] = (pisCounts[pis] || 0) + 1;
    }
  });

  normalized.forEach(item => {
    if (item.error) {
      errors.push({
        row: item.rowNumber,
        message: item.error
      });
      return;
    }

    const record = item.record;

    if (pisCounts[record.pis_no] > 1) {
      errors.push({
        row: item.rowNumber,
        message: "Duplicate PIS number in Excel file"
      });
      return;
    }

    const existing = db.prepare(`
      SELECT id FROM staff WHERE pis_no = ?
    `).get(record.pis_no);

    items.push({
      row: item.rowNumber,
      action: existing ? "Update" : "Add",
      existingId: existing ? existing.id : null,
      record
    });
  });

  return { items, errors };
}

// PREVIEW EXCEL IMPORT
app.post(
  "/api/staff-directory/import/preview",
  authenticate,
  (req, res) => {
    console.log("PREVIEW IMPORT ROUTE HIT");
    try {
      const { rows } = req.body || {};
      const analysis = analyzeStaffImport(rows);

      res.json({
        message: "Import preview prepared",
        summary: {
          total: Array.isArray(rows) ? rows.length : 0,
          added: analysis.items.filter(x => x.action === "Add").length,
          updated: analysis.items.filter(x => x.action === "Update").length,
          errors: analysis.errors.length
        },
        records: analysis.items.map(item => ({
          row: item.row,
          action: item.action,
          name: item.record.name,
          pis_no: item.record.pis_no
        })),
        errors: analysis.errors
      });
    } catch (error) {
      console.error("Import preview error:", error.message);

      res.status(500).json({
        message: "Unable to prepare import preview"
      });
    }
  }
);

// COMMIT EXCEL IMPORT
app.post(
  "/api/staff-directory/import",
  authenticate,
  (req, res) => {
    try {
      const { rows } = req.body || {};
      const analysis = analyzeStaffImport(rows);

      // Do not save anything if any row has an error.
      if (analysis.errors.length > 0) {
        return res.status(400).json({
          message: "Correct all Excel errors before importing",
          errors: analysis.errors
        });
      }

      const insertStaff = db.prepare(`
        INSERT INTO staff (
          name, designation, department, serial_no,
          belt_number, pis_no, mobile_number,
          staff_category, parent_unit,
          place_of_posting, current_status
        )
        VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
      `);

      const updateStaff = db.prepare(`
        UPDATE staff SET
          name = ?,
          designation = ?,
          department = ?,
          serial_no = ?,
          belt_number = ?,
          mobile_number = ?,
          staff_category = ?,
          parent_unit = ?,
          place_of_posting = ?,
          current_status = ?
        WHERE id = ?
      `);

      const importTransaction = db.transaction(() => {
        let added = 0;
        let updated = 0;

        for (const item of analysis.items) {
          const r = item.record;

          if (item.action === "Add") {
            insertStaff.run(
              r.name,
              r.designation,
              r.place_of_posting,
              r.serial_no || null,
              r.belt_number || null,
              r.pis_no,
              r.mobile_number || null,
              r.staff_category,
              r.parent_unit || null,
              r.place_of_posting,
              r.current_status
            );

            added++;
          } else {
            updateStaff.run(
              r.name,
              r.designation,
              r.place_of_posting,
              r.serial_no || null,
              r.belt_number || null,
              r.mobile_number || null,
              r.staff_category,
              r.parent_unit || null,
              r.place_of_posting,
              r.current_status,
              item.existingId
            );

            updated++;
          }
        }

        return { added, updated };
      });

      const summary = importTransaction();

      recordAudit(
        req,
        "IMPORT_STAFF_DIRECTORY",
        "staff",
        "bulk",
        summary
      );

      res.json({
        message: "Staff Excel import completed",
        summary: {
          ...summary,
          skipped: 0,
          errors: 0
        }
      });
    } catch (error) {
      console.error("Staff import error:", error.message);

      res.status(500).json({
        message: "Import failed. No partial import was committed."
      });
    }
  }
);
console.log("STAFF EXCEL IMPORT ROUTES REGISTERED");


// PROTECTEE VISIT MANAGEMENT: one visit can contain multiple staff and vehicles.
app.get("/api/protectee-visits", authenticate, (req, res) => {
  try {
    const visits = db.prepare(`
      SELECT * FROM protectee_visits
      ORDER BY arrival_date DESC, id DESC
    `).all();
    const getStaff = db.prepare(`
      SELECT a.*, s.name, s.designation, s.belt_number, s.pis_no, s.mobile_number
      FROM protectee_staff_assignments a
      JOIN staff s ON s.id = a.staff_id
      WHERE a.visit_id = ? ORDER BY a.id
    `);
    const getVehicles = db.prepare(`
      SELECT * FROM protectee_vehicles WHERE visit_id = ? ORDER BY id
    `);
    res.json(visits.map(v => ({
      ...v, staff_assignments: getStaff.all(v.id), vehicles: getVehicles.all(v.id)
    })));
  } catch (error) {
    console.error("Protectee visit list error:", error);
    res.status(500).json({ message: "Unable to load protectee visits" });
  }
});

app.post("/api/protectee-visits", authenticate, (req, res) => {
  try {
    const body = req.body || {};
    const clean = value => typeof value === "string" ? value.trim() : "";
    const visitReference = `DEP-${Date.now()}-${Math.random().toString(36).slice(2, 8).toUpperCase()}`;
    const protecteeName = clean(body.protectee_name);
    const designation = clean(body.protectee_designation);
    const stayPlace = clean(body.stay_duty_place);
    const arrival = body.arrival_date;
    const departure = body.departure_date;
    const assignments = Array.isArray(body.staff_assignments) ? body.staff_assignments : [];
    const vehicles = Array.isArray(body.vehicles) ? body.vehicles : [];
    const allowedDutyTypes = [
      "PSO", "LO", "Escort Car", "CDO", "Screening Duty",
      "Armed Guard", "AS Check", "BP Car", "Jammer Car", "Pilot Car", "Other"
    ];
    const allowedVehicleTypes = [
      "Escort Car", "BP Car", "Jammer Car", "Pilot Car", "Other"
    ];

    if (!protecteeName || protecteeName.length > 120 || !designation || designation.length > 120)
      return res.status(400).json({ message: "Enter a valid protectee name and designation" });
    if (!stayPlace || stayPlace.length > 200)
      return res.status(400).json({ message: "Enter the place of stay/duty (maximum 200 characters)" });
    if (!isValidDateOnly(arrival) || !isValidDateOnly(departure) || departure < arrival)
      return res.status(400).json({ message: "Enter valid arrival and departure dates; departure cannot be before arrival" });
    if (assignments.length < 1 || assignments.length > 100)
      return res.status(400).json({ message: "Add at least one staff assignment (maximum 100)" });
    if (vehicles.length > 30)
      return res.status(400).json({ message: "Maximum 30 vehicle records per visit" });

    const staffIds = assignments.map(a => Number(a.staff_id));
    if (staffIds.some(id => !Number.isSafeInteger(id) || id <= 0))
      return res.status(400).json({ message: "Select a valid staff member for every assignment" });
    if (new Set(staffIds).size !== staffIds.length)
      return res.status(400).json({ message: "A staff member is listed more than once. Use one row per staff member" });
    for (const a of assignments) {
      if (!allowedDutyTypes.includes(clean(a.duty_type)))
        return res.status(400).json({ message: "Select a valid duty type for every staff member" });
      if (clean(a.duty_location).length > 200 || clean(a.assignment_notes).length > 1000)
        return res.status(400).json({ message: "Staff assignment details exceed the allowed length" });
      if (a.reporting_time && !/^([01]\d|2[0-3]):[0-5]\d$/.test(a.reporting_time))
        return res.status(400).json({ message: "Enter reporting time in 24-hour format" });
    }
    for (const v of vehicles) {
      if (!allowedVehicleTypes.includes(clean(v.vehicle_type)))
        return res.status(400).json({ message: "Select a valid vehicle type" });
      if (clean(v.registration_no).length > 30 || clean(v.make_model).length > 100 || clean(v.assigned_driver).length > 120 || clean(v.vehicle_notes).length > 500)
        return res.status(400).json({ message: "Vehicle details exceed the allowed length" });
    }

    const insertVisit = db.prepare(`INSERT INTO protectee_visits
      (visit_reference, protectee_name, protectee_designation, state_security_category,
       delhi_security_category, stay_duty_place, arrival_date, departure_date,
       administrative_notes, created_by)
      VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)`);
    const insertAssignment = db.prepare(`INSERT INTO protectee_staff_assignments
      (visit_id, staff_id, duty_type, duty_location, reporting_time, assignment_notes)
      VALUES (?, ?, ?, ?, ?, ?)`);
    const insertVehicle = db.prepare(`INSERT INTO protectee_vehicles
      (visit_id, vehicle_type, registration_no, make_model, assigned_driver, vehicle_notes)
      VALUES (?, ?, ?, ?, ?, ?)`);

    const createVisit = db.transaction(() => {
      const visit = insertVisit.run(
        visitReference, protecteeName, designation, clean(body.state_security_category),
        clean(body.delhi_security_category), stayPlace, arrival, departure,
        clean(body.administrative_notes).slice(0, 1000), req.user.id || null
      );
      const visitId = Number(visit.lastInsertRowid);
      for (const a of assignments) {
        const staffId = Number(a.staff_id);
        const staffRow = db.prepare("SELECT id FROM staff WHERE id = ?").get(staffId);
        if (!staffRow) throw new Error(`Staff ID ${staffId} was not found`);
        const unavailable = db.prepare(`SELECT availability_type FROM staff_availability
          WHERE staff_id = ? AND approval_status = 'Approved'
          AND start_date <= ? AND end_date >= ? LIMIT 1`).get(staffId, departure, arrival);
        if (unavailable) throw new Error(`Staff ID ${staffId} has approved ${unavailable.availability_type} overlapping this visit`);
        const overlap = db.prepare(`SELECT v.protectee_name FROM protectee_staff_assignments a
          JOIN protectee_visits v ON v.id = a.visit_id
          WHERE a.staff_id = ? AND a.duty_status = 'Assigned'
          AND v.arrival_date <= ? AND v.departure_date >= ? LIMIT 1`).get(staffId, departure, arrival);
        if (overlap) throw new Error(`Staff ID ${staffId} already has an overlapping deployment with ${overlap.protectee_name}`);
        insertAssignment.run(visitId, staffId, clean(a.duty_type), clean(a.duty_location), clean(a.reporting_time), clean(a.assignment_notes));
      }
      for (const v of vehicles) insertVehicle.run(visitId, clean(v.vehicle_type), clean(v.registration_no), clean(v.make_model), clean(v.assigned_driver), clean(v.vehicle_notes));
      return visitId;
    });

    const visitId = createVisit();
    recordAudit(req, "CREATE_PROTECTEE_VISIT", "protectee_visit", visitId, { protectee_name: protecteeName, staff_count: assignments.length, vehicle_count: vehicles.length });
    res.status(201).json({ message: "Protectee visit and deployment created successfully", id: visitId });
  } catch (error) {
    if (String(error.message).includes("UNIQUE constraint failed"))
      return res.status(409).json({ message: "A duplicate record already exists" });
    if (/Staff ID .* (was not found|has approved|already has)/.test(error.message))
      return res.status(409).json({ message: error.message });
    console.error("Create protectee visit error:", error);
    res.status(500).json({ message: "Unable to save protectee visit. Check backend terminal." });
  }
});

app.patch("/api/protectee-assignments/:id", authenticate, (req, res) => {
  const status = req.body?.duty_status;
  if (!["Assigned", "Completed", "Cancelled"].includes(status))
    return res.status(400).json({ message: "Invalid duty status" });
  const result = db.prepare("UPDATE protectee_staff_assignments SET duty_status = ? WHERE id = ?").run(status, req.params.id);
  if (!result.changes) return res.status(404).json({ message: "Staff assignment not found" });
  recordAudit(req, "UPDATE_PROTECTEE_ASSIGNMENT", "protectee_staff_assignment", req.params.id, { duty_status: status });
  res.json({ message: "Protectee staff assignment updated" });
});


// GET DEPLOYMENTS
app.get("/api/deployments", authenticate, (req, res) => {
  const deployments = db.prepare(`
    SELECT
      d.id,
      d.staff_id,
      d.visit_reference,
      d.duty_date,
      d.duty_status,
      d.duty_type,
      d.duty_location,
      d.reporting_time,
      d.instructions,
      s.name,
      s.designation,
      s.department,
      s.belt_number,
      s.pis_no,
      s.mobile_number
    FROM deployments d
    JOIN staff s ON s.id = d.staff_id
    ORDER BY d.duty_date DESC, d.id DESC
  `).all();

  res.json(deployments);
});

// CREATE DEPLOYMENT
app.post(
  "/api/deployments",
  authenticate,
  (req, res) => {
    try {
      const {
        staff_id,
        visit_reference,
        duty_date,
        duty_type,
        duty_location,
        reporting_time,
        instructions
      } = req.body || {};
      // Validate staff ID
      if (
        staff_id === undefined ||
        staff_id === null ||
        String(staff_id).trim() === "" ||
        !/^\d+$/.test(String(staff_id).trim())
      ) {
        return res.status(400).json({
          message: "Please select a staff member"
        });
      }

      const staffId = Number(staff_id);

      if (
        !Number.isSafeInteger(staffId) ||
        staffId <= 0
      ) {
        return res.status(400).json({
          message: "Invalid staff selection"
        });
      }

      // The user does not enter a visit reference. Keep an internal database value only.
      const reference = `GEN-${Date.now()}-${Math.random().toString(36).slice(2, 8).toUpperCase()}`;

      // Validate duty date
      if (!isValidDateOnly(duty_date)) {
        return res.status(400).json({
          message: "Please select a valid duty date"
        });
      }

      // Validate the additional deployment details.
      const cleanDutyType =
        typeof duty_type === "string" && duty_type.trim()
          ? duty_type.trim()
          : "General";
      const cleanDutyLocation =
        typeof duty_location === "string" ? duty_location.trim() : "";
      const cleanReportingTime =
        typeof reporting_time === "string" ? reporting_time.trim() : "";
      const cleanInstructions =
        typeof instructions === "string" ? instructions.trim() : "";

      if (cleanDutyType.length > 50) {
        return res.status(400).json({
          message: "Duty type cannot exceed 50 characters"
        });
      }

      if (cleanDutyLocation.length > 200) {
        return res.status(400).json({
          message: "Duty location cannot exceed 200 characters"
        });
      }

      if (
        cleanReportingTime &&
        !/^([01]\d|2[0-3]):[0-5]\d$/.test(cleanReportingTime)
      ) {
        return res.status(400).json({
          message: "Reporting time must use 24-hour HH:MM format"
        });
      }

      if (cleanInstructions.length > 1000) {
        return res.status(400).json({
          message: "Instructions cannot exceed 1000 characters"
        });
      }

      // Confirm that staff exists
      const staffMember = db.prepare(
        "SELECT id FROM staff WHERE id = ?"
      ).get(staffId);

      if (!staffMember) {
        return res.status(404).json({
          message: "Selected staff member was not found. Refresh the staff list and try again."
        });
      }
      // Prevent assignment during approved leave, training or other unavailability
      const availabilityConflict = db.prepare(`
        SELECT availability_type
        FROM staff_availability
        WHERE staff_id = ?
          AND approval_status = 'Approved'
          AND start_date <= ?
          AND end_date >= ?
        LIMIT 1
      `).get(staffId, duty_date, duty_date);

      if (availabilityConflict) {
        return res.status(409).json({
          message:
            `Duty cannot be assigned. This staff member has approved ${availabilityConflict.availability_type} on the selected date.`
        });
      }
      // Prevent duplicate active assignment for the same staff/date
      const conflict = db.prepare(`
        SELECT id
        FROM deployments
        WHERE staff_id = ?
          AND duty_date = ?
          AND duty_status = 'Assigned'
      `).get(staffId, duty_date);

      if (conflict) {
        return res.status(409).json({
          message: "This staff member already has an active assignment on this date"
        });
      }

      // Save assignment
      const result = db.prepare(`
        INSERT INTO deployments (
          staff_id,
          visit_reference,
          duty_date,
          duty_type,
          duty_location,
          reporting_time,
          instructions
        )
        VALUES (?, ?, ?, ?, ?, ?, ?)
      `).run(
        staffId,
        reference,
        duty_date,
        cleanDutyType,
        cleanDutyLocation || null,
        cleanReportingTime || null,
        cleanInstructions || null
      );

      recordAudit(
        req,
        "CREATE_DEPLOYMENT",
        "deployment",
        result.lastInsertRowid,
        {
          staff_id: staffId,
          visit_reference: reference,
          duty_date,
          duty_type: cleanDutyType
        }
      );

      res.status(201).json({
        message: "Assignment created successfully",
        id: result.lastInsertRowid
      });
    } catch (error) {
      console.error("Create assignment error:", error.message);

      res.status(500).json({
        message: "Unable to save assignment. Check the backend terminal."
      });
    }
  }
);


// UPDATE DEPLOYMENT STATUS
app.patch(
  "/api/deployments/:id",
  authenticate,
  (req, res) => {
    const { duty_status } = req.body;

    const allowed = [
      "Assigned",
      "Completed",
      "Cancelled"
    ];

    if (!allowed.includes(duty_status)) {
      return res.status(400).json({
        message: "Invalid duty status"
      });
    }

    const existing = db.prepare(`
      SELECT id, duty_status
      FROM deployments
      WHERE id = ?
    `).get(req.params.id);

    if (!existing) {
      return res.status(404).json({
        message: "Assignment not found"
      });
    }

    const result = db.prepare(`
      UPDATE deployments
      SET duty_status = ?
      WHERE id = ?
    `).run(duty_status, req.params.id);

    if (!result.changes) {
      return res.status(404).json({
        message: "Assignment not found"
      });
    }

    recordAudit(
      req,
      "UPDATE_DEPLOYMENT_STATUS",
      "deployment",
      req.params.id,
      {
        from_status: existing.duty_status,
        to_status: duty_status
      }
    );

    res.json({
      message: "Assignment status updated"
    });
  }
);



// ADMIN: VIEW AUDIT LOGS
app.get(
  "/api/audit-logs",
  authenticate,
  adminOnly,
  (req, res) => {
    const logs = db.prepare(`
      SELECT
        id,
        actor_user_id,
        actor_username,
        actor_role,
        action,
        entity_type,
        entity_id,
        details,
        created_at
      FROM audit_logs
      ORDER BY id DESC
      LIMIT 200
    `).all();

    res.json(logs);
  }
);
// ADMIN: VIEW OFFICER ACCOUNTS
app.get(
  "/api/users",
  authenticate,
  adminOnly,
  (req, res) => {
    const users = db.prepare(`
      SELECT
        id,
        username,
        role,
        is_active,
        created_at
      FROM users
      WHERE role = 'officer'
      ORDER BY id DESC
    `).all();

    res.json(users);
  }
);


// ADMIN: ACTIVATE OR DEACTIVATE OFFICER
app.patch(
  "/api/users/:id/status",
  authenticate,
  adminOnly,
  (req, res) => {
    const userId = Number(req.params.id);
    const { is_active } = req.body || {};

    if (
      !Number.isSafeInteger(userId) ||
      userId <= 0 ||
      typeof is_active !== "boolean"
    ) {
      return res.status(400).json({
        message: "Invalid account ID or status"
      });
    }

    const officer = db.prepare(`
      SELECT id, username, role, is_active
      FROM users
      WHERE id = ?
    `).get(userId);

    if (!officer || officer.role !== "officer") {
      return res.status(404).json({
        message: "Officer account not found"
      });
    }

    db.prepare(`
      UPDATE users
      SET is_active = ?
      WHERE id = ?
    `).run(is_active ? 1 : 0, userId);

    recordAudit(
      req,
      is_active
        ? "ACTIVATE_OFFICER"
        : "DEACTIVATE_OFFICER",
      "user",
      userId,
      {
        username: officer.username
      }
    );

    res.json({
      message: is_active
        ? "Officer account activated"
        : "Officer account deactivated"
    });
  }
);


// ADMIN: RESET OFFICER PASSWORD
app.patch(
  "/api/users/:id/password",
  authenticate,
  adminOnly,
  async (req, res) => {
    try {
      const userId = Number(req.params.id);
      const { password } = req.body || {};

      if (
        !Number.isSafeInteger(userId) ||
        userId <= 0 ||
        typeof password !== "string" ||
        password.length < 12 ||
        password.length > 200
      ) {
        return res.status(400).json({
          message: "Enter a valid account ID and a password of at least 12 characters"
        });
      }

      const officer = db.prepare(`
        SELECT id, username, role
        FROM users
        WHERE id = ?
      `).get(userId);

      if (!officer || officer.role !== "officer") {
        return res.status(404).json({
          message: "Officer account not found"
        });
      }

      const hash = await bcrypt.hash(password, 12);

      db.prepare(`
        UPDATE users
        SET password = ?
        WHERE id = ?
      `).run(hash, userId);

      recordAudit(
        req,
        "RESET_OFFICER_PASSWORD",
        "user",
        userId,
        {
          username: officer.username
        }
      );

      res.json({
        message: "Officer password reset successfully"
      });
    } catch (error) {
      console.error("Password reset error:", error.message);

      res.status(500).json({
        message: "Unable to reset officer password"
      });
    }
  }
);

// MASTER LISTS: protectees, vehicles and drivers. Imports are additive/upsert-only.
app.get("/api/protectee-master", authenticate, (req, res) => {
  res.json(db.prepare("SELECT * FROM protectee_master ORDER BY protectee_name").all());
});
app.post("/api/protectee-master/import", authenticate, (req, res) => {
  const rows = Array.isArray(req.body?.records) ? req.body.records : [];
  if (!rows.length || rows.length > 5000) return res.status(400).json({ message: "Upload between 1 and 5,000 protectee rows" });
  const clean = v => String(v ?? "").trim();
  const upsert = db.prepare(`INSERT INTO protectee_master
    (protectee_name, designation, state_security_category, delhi_security_category)
    VALUES (?, ?, ?, ?)
    ON CONFLICT(protectee_name, designation) DO UPDATE SET
      state_security_category=excluded.state_security_category,
      delhi_security_category=excluded.delhi_security_category`);
  let imported = 0;
  const tx = db.transaction(() => rows.forEach(row => {
    const name = clean(row.protectee_name || row.name);
    const designation = clean(row.designation);
    if (!name || !designation || name.length > 120 || designation.length > 120) return;
    upsert.run(name, designation, clean(row.state_security_category).slice(0,80), clean(row.delhi_security_category).slice(0,80));
    imported++;
  }));
  tx();
  recordAudit(req, "IMPORT_PROTECTEE_MASTER", "protectee_master", null, { imported });
  res.json({ message: `Imported or updated ${imported} protectee records`, imported });
});

app.get("/api/vehicle-master", authenticate, (req, res) => {
  res.json(db.prepare("SELECT * FROM vehicle_master ORDER BY registration_no").all());
});
app.post("/api/vehicle-master/import", authenticate, (req, res) => {
  const rows = Array.isArray(req.body?.records) ? req.body.records : [];
  if (!rows.length || rows.length > 5000) return res.status(400).json({ message: "Upload between 1 and 5,000 vehicle rows" });
  const clean = v => String(v ?? "").trim();
  const upsert = db.prepare(`INSERT INTO vehicle_master (vehicle_type, registration_no, make_model)
    VALUES (?, ?, ?) ON CONFLICT(registration_no) DO UPDATE SET
    vehicle_type=excluded.vehicle_type, make_model=excluded.make_model`);
  let imported = 0;
  const tx = db.transaction(() => rows.forEach(row => {
    const reg = clean(row.registration_no || row.registration || row.vehicle_number);
    const requestedType = clean(row.vehicle_type || row.type || "Other");
    const allowedTypes = ["Escort Car", "BP Car", "Jammer Car", "Pilot Car", "Other"];
    const type = allowedTypes.includes(requestedType) ? requestedType : "Other";
    if (!reg || reg.length > 30) return;
    upsert.run(type, reg, clean(row.make_model || row.model).slice(0,100)); imported++;
  }));
  tx();
  recordAudit(req, "IMPORT_VEHICLE_MASTER", "vehicle_master", null, { imported });
  res.json({ message: `Imported or updated ${imported} vehicle records`, imported });
});

app.get("/api/driver-master", authenticate, (req, res) => {
  res.json(db.prepare("SELECT * FROM driver_master ORDER BY driver_name").all());
});
app.post("/api/driver-master/import", authenticate, (req, res) => {
  const rows = Array.isArray(req.body?.records) ? req.body.records : [];
  if (!rows.length || rows.length > 5000) return res.status(400).json({ message: "Upload between 1 and 5,000 driver rows" });
  const clean = v => String(v ?? "").trim();
  const upsert = db.prepare(`INSERT INTO driver_master (driver_name, mobile_number, licence_number)
    VALUES (?, ?, ?) ON CONFLICT(driver_name, mobile_number) DO UPDATE SET
    licence_number=excluded.licence_number`);
  let imported = 0;
  const tx = db.transaction(() => rows.forEach(row => {
    const name = clean(row.driver_name || row.name);
    const mobile = clean(row.mobile_number || row.mobile);
    if (!name || name.length > 120 || mobile.length > 20) return;
    upsert.run(name, mobile, clean(row.licence_number || row.license_number).slice(0,50)); imported++;
  }));
  tx();
  recordAudit(req, "IMPORT_DRIVER_MASTER", "driver_master", null, { imported });
  res.json({ message: `Imported or updated ${imported} driver records`, imported });
});

// HANDLE INVALID API ROUTES
app.use("/api", (req, res) => {
  res.status(404).json({
    message: "API endpoint not found"
  });
});

app.use(express.static(frontendDistPath));
app.use((req, res, next) => {
  if (req.method !== "GET" || !fs.existsSync(frontendIndexPath)) {
    return next();
  }

  res.sendFile(frontendIndexPath);
});

// START SERVER
initializeAdmin()
  .then(() => {
   app.listen(PORT, () => {
  console.log("----------------------------------");
  console.log("Staff Deployment API is running");
  console.log(`Server: http://localhost:${PORT}`);
  console.log("----------------------------------");
});
  })
  .catch(error => {
    console.error("Backend initialization failed:", error);
    process.exit(1);
  });
