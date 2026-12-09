const Database = require("better-sqlite3");

const db = new Database(process.env.DATABASE_PATH || "staff_deployment.db");

db.pragma("journal_mode = WAL");
db.pragma("foreign_keys = ON");

// Create the existing tables. Existing records are preserved.
db.exec(`
  CREATE TABLE IF NOT EXISTS users (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    username TEXT UNIQUE NOT NULL,
    password TEXT NOT NULL,
    role TEXT NOT NULL CHECK(role IN ('admin', 'officer')),
    is_active INTEGER NOT NULL DEFAULT 1,
    created_at TEXT DEFAULT CURRENT_TIMESTAMP
  );

  CREATE TABLE IF NOT EXISTS staff (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    name TEXT NOT NULL,
    designation TEXT NOT NULL,
    department TEXT NOT NULL
  );

  CREATE TABLE IF NOT EXISTS deployments (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    staff_id INTEGER NOT NULL,
    visit_reference TEXT NOT NULL,
    duty_date TEXT NOT NULL,
    duty_status TEXT DEFAULT 'Assigned',
    FOREIGN KEY (staff_id) REFERENCES staff(id)
  );
`);

// Safely add a column only if it does not already exist.
function addColumnIfMissing(tableName, columnName, definition) {
  const columns = db.prepare(
    `PRAGMA table_info(${tableName})`
  ).all();

  const exists = columns.some(
    column => column.name === columnName
  );

  if (!exists) {
    db.exec(
      `ALTER TABLE ${tableName} ADD COLUMN ${columnName} ${definition}`
    );
  }
}

// Preserve compatibility with older database versions.
addColumnIfMissing("users", "is_active", "INTEGER NOT NULL DEFAULT 1");

// Staff Master Directory fields.
addColumnIfMissing("staff", "serial_no", "TEXT");
addColumnIfMissing("staff", "belt_number", "TEXT");
addColumnIfMissing("staff", "pis_no", "TEXT");
addColumnIfMissing("staff", "mobile_number", "TEXT");
addColumnIfMissing(
  "staff",
  "staff_category",
  "TEXT NOT NULL DEFAULT 'Permanent'"
);
addColumnIfMissing("staff", "parent_unit", "TEXT");
addColumnIfMissing("staff", "place_of_posting", "TEXT");
addColumnIfMissing(
  "staff",
  "current_status",
  "TEXT NOT NULL DEFAULT 'Active'"
);

// Duty Deployment fields. Existing deployment rows receive safe defaults.
addColumnIfMissing(
  "deployments",
  "duty_type",
  "TEXT NOT NULL DEFAULT 'General'"
);
addColumnIfMissing("deployments", "duty_location", "TEXT");
addColumnIfMissing("deployments", "reporting_time", "TEXT");
addColumnIfMissing("deployments", "instructions", "TEXT");

// Indexes for existing deployments and staff directory searches.
db.exec(`
  CREATE INDEX IF NOT EXISTS idx_deployments_staff_date
  ON deployments(staff_id, duty_date);

  CREATE INDEX IF NOT EXISTS idx_staff_pis
  ON staff(pis_no);

  CREATE INDEX IF NOT EXISTS idx_staff_name
  ON staff(name);
`);

// Transfer / posting history.
db.exec(`
  CREATE TABLE IF NOT EXISTS staff_posting_history (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    staff_id INTEGER NOT NULL,
    previous_unit TEXT,
    new_unit TEXT NOT NULL,
    effective_date TEXT NOT NULL,
    order_reference TEXT,
    remarks TEXT,
    changed_by INTEGER,
    created_at TEXT DEFAULT CURRENT_TIMESTAMP,
    FOREIGN KEY (staff_id) REFERENCES staff(id)
  );

  CREATE INDEX IF NOT EXISTS idx_posting_history_staff
  ON staff_posting_history(staff_id);
`);

// Current and historical attachment records.
db.exec(`
  CREATE TABLE IF NOT EXISTS staff_attachments (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    staff_id INTEGER NOT NULL,
    direction TEXT NOT NULL
      CHECK(direction IN ('Incoming', 'Outgoing')),
    attachment_type TEXT NOT NULL
      CHECK(attachment_type IN ('Internal', 'External')),
    parent_unit TEXT NOT NULL,
    attached_to_unit TEXT NOT NULL,
    start_date TEXT NOT NULL,
    end_date TEXT NOT NULL,
    order_no TEXT,
    status TEXT NOT NULL DEFAULT 'Active'
      CHECK(status IN ('Active', 'Expired', 'Returned')),
    remarks TEXT,
    created_by INTEGER,
    created_at TEXT DEFAULT CURRENT_TIMESTAMP,
    FOREIGN KEY (staff_id) REFERENCES staff(id)
  );

  CREATE INDEX IF NOT EXISTS idx_attachments_staff
  ON staff_attachments(staff_id);

  CREATE INDEX IF NOT EXISTS idx_attachments_dates
  ON staff_attachments(end_date, status);
`);

// Records every attachment action, including extensions and returns.
db.exec(`
  CREATE TABLE IF NOT EXISTS staff_attachment_history (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    attachment_id INTEGER NOT NULL,
    staff_id INTEGER NOT NULL,
    event_type TEXT NOT NULL
      CHECK(event_type IN ('Created', 'Extended', 'Returned', 'Expired')),
    previous_end_date TEXT,
    new_end_date TEXT,
    remarks TEXT,
    changed_by INTEGER,
    created_at TEXT DEFAULT CURRENT_TIMESTAMP,
    FOREIGN KEY (attachment_id)
      REFERENCES staff_attachments(id),
    FOREIGN KEY (staff_id)
      REFERENCES staff(id)
  );

  CREATE INDEX IF NOT EXISTS idx_attachment_history_staff
  ON staff_attachment_history(staff_id);
`);

// Staff availability, leave and training records.
db.exec(`
  CREATE TABLE IF NOT EXISTS staff_availability (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    staff_id INTEGER NOT NULL,
    availability_type TEXT NOT NULL CHECK (
      availability_type IN (
        'Casual Leave',
        'Earned Leave',
        'Medical Leave',
        'Child Care Leave (CCL)',
        'Training',
        'Other Leave',
        'Official Duty',
        'Weekly Off / Holiday'
      )
    ),
    start_date TEXT NOT NULL,
    end_date TEXT NOT NULL,
    remarks TEXT,
    reference_no TEXT,
    approval_status TEXT NOT NULL DEFAULT 'Pending'
      CHECK (
        approval_status IN (
          'Pending',
          'Approved',
          'Rejected',
          'Cancelled'
        )
      ),
    created_by INTEGER,
    approved_by INTEGER,
    approved_at TEXT,
    created_at TEXT DEFAULT CURRENT_TIMESTAMP,
    updated_at TEXT DEFAULT CURRENT_TIMESTAMP,
    CHECK (end_date >= start_date),
    FOREIGN KEY (staff_id) REFERENCES staff(id),
    FOREIGN KEY (created_by) REFERENCES users(id),
    FOREIGN KEY (approved_by) REFERENCES users(id)
  );

  CREATE INDEX IF NOT EXISTS idx_staff_availability_staff_dates
  ON staff_availability(staff_id, start_date, end_date);

  CREATE INDEX IF NOT EXISTS idx_staff_availability_approval
  ON staff_availability(approval_status);
`);



// Protectee visits, multiple staff assignments and vehicle deployment records.
// These are additive tables; existing staff, leave and duty records are preserved.
db.exec(`
  CREATE TABLE IF NOT EXISTS protectee_visits (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    visit_reference TEXT NOT NULL UNIQUE,
    protectee_name TEXT NOT NULL,
    protectee_designation TEXT NOT NULL,
    state_security_category TEXT,
    delhi_security_category TEXT,
    stay_duty_place TEXT NOT NULL,
    arrival_date TEXT NOT NULL,
    departure_date TEXT NOT NULL,
    administrative_notes TEXT,
    created_by INTEGER,
    created_at TEXT DEFAULT CURRENT_TIMESTAMP,
    CHECK (departure_date >= arrival_date),
    FOREIGN KEY (created_by) REFERENCES users(id)
  );

  CREATE TABLE IF NOT EXISTS protectee_staff_assignments (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    visit_id INTEGER NOT NULL,
    staff_id INTEGER NOT NULL,
    duty_type TEXT NOT NULL,
    duty_location TEXT,
    reporting_time TEXT,
    assignment_notes TEXT,
    duty_status TEXT NOT NULL DEFAULT 'Assigned'
      CHECK (duty_status IN ('Assigned', 'Completed', 'Cancelled')),
    created_at TEXT DEFAULT CURRENT_TIMESTAMP,
    FOREIGN KEY (visit_id) REFERENCES protectee_visits(id) ON DELETE CASCADE,
    FOREIGN KEY (staff_id) REFERENCES staff(id)
  );

  CREATE TABLE IF NOT EXISTS protectee_vehicles (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    visit_id INTEGER NOT NULL,
    vehicle_type TEXT NOT NULL,
    registration_no TEXT,
    make_model TEXT,
    assigned_driver TEXT,
    vehicle_notes TEXT,
    created_at TEXT DEFAULT CURRENT_TIMESTAMP,
    FOREIGN KEY (visit_id) REFERENCES protectee_visits(id) ON DELETE CASCADE
  );

  CREATE INDEX IF NOT EXISTS idx_protectee_visits_dates
    ON protectee_visits(arrival_date, departure_date);
  CREATE INDEX IF NOT EXISTS idx_protectee_staff_staff
    ON protectee_staff_assignments(staff_id, duty_status);
  CREATE INDEX IF NOT EXISTS idx_protectee_staff_visit
    ON protectee_staff_assignments(visit_id);
  CREATE INDEX IF NOT EXISTS idx_protectee_vehicles_visit
    ON protectee_vehicles(visit_id);
`);


// Master lists used by the separate Protectee, Vehicle and Driver pages.
db.exec(`
  CREATE TABLE IF NOT EXISTS protectee_master (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    protectee_name TEXT NOT NULL,
    designation TEXT NOT NULL,
    state_security_category TEXT,
    delhi_security_category TEXT,
    created_at TEXT DEFAULT CURRENT_TIMESTAMP,
    UNIQUE(protectee_name, designation)
  );
  CREATE TABLE IF NOT EXISTS vehicle_master (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    vehicle_type TEXT NOT NULL,
    registration_no TEXT NOT NULL UNIQUE,
    make_model TEXT,
    created_at TEXT DEFAULT CURRENT_TIMESTAMP
  );
  CREATE TABLE IF NOT EXISTS driver_master (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    driver_name TEXT NOT NULL,
    mobile_number TEXT,
    licence_number TEXT,
    created_at TEXT DEFAULT CURRENT_TIMESTAMP,
    UNIQUE(driver_name, mobile_number)
  );
`);

module.exports = db;
