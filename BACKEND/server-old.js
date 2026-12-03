
const express = require("express");
const cors = require("cors");
const helmet = require("helmet");
const bcrypt = require("bcryptjs");
const jwt = require("jsonwebtoken");
const rateLimit = require("express-rate-limit");
const dotenv = require("dotenv");
const db = require("./database");

dotenv.config();

const app = express();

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

app.use(cors({
  origin: process.env.FRONTEND_URL || "http://localhost:5173"
}));

app.use(express.json({ limit: "20kb" }));

const authLimiter = rateLimit({
  windowMs: 15 * 60 * 1000,
  limit: 10,
  standardHeaders: "draft-7",
  legacyHeaders: false
});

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
    next();
  } catch {
    return res.status(401).json({
      message: "Invalid or expired session. Please log in again."
    });
  }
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

// Health check
app.get("/", (req, res) => {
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
  adminOnly,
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

    res.status(201).json({
      message: "Staff added successfully",
      id: result.lastInsertRowid
    });
  }
);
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
// EDIT STAFF - ADMIN ONLY
app.put(
  "/api/staff/:id",
  authenticate,
  adminOnly,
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

// GET DEPLOYMENTS
app.get("/api/deployments", authenticate, (req, res) => {
  const deployments = db.prepare(`
    SELECT
      d.id,
      d.staff_id,
      d.visit_reference,
      d.duty_date,
      d.duty_status,
      s.name,
      s.designation,
      s.department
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
        duty_date
      } = req.body || {};
recordAudit(
  req,
  "CREATE_DEPLOYMENT",
  "deployment",
  result.lastInsertRowid
);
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

      // Validate fictional visit reference
      const reference =
        typeof visit_reference === "string"
          ? visit_reference.trim()
          : "";

      if (!/^[a-zA-Z0-9_-]{2,40}$/.test(reference)) {
        return res.status(400).json({
          message: "Visit reference must contain 2 to 40 letters, numbers, hyphens or underscores"
        });
      }

      // Validate duty date
      if (!isValidDateOnly(duty_date)) {
        return res.status(400).json({
          message: "Please select a valid duty date"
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
        INSERT INTO deployments
        (staff_id, visit_reference, duty_date)
        VALUES (?, ?, ?)
      `).run(
        staffId,
        reference,
        duty_date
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

// HANDLE INVALID API ROUTES
app.use("/api", (req, res) => {
  res.status(404).json({
    message: "API endpoint not found"
  });
});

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
