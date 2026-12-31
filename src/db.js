const fs = require('node:fs');
const path = require('node:path');
const crypto = require('node:crypto');
const { DatabaseSync } = require('node:sqlite');

const DATA_DIR =
  process.env.DATA_DIR ||
  process.env.RAILWAY_VOLUME_MOUNT_PATH ||
  path.join(__dirname, '..', 'data');
const UPLOADS_DIR = path.join(DATA_DIR, 'uploads');
fs.mkdirSync(UPLOADS_DIR, { recursive: true });

const DB_PATH = path.join(DATA_DIR, 'isletme_odeme.db');
const db = new DatabaseSync(DB_PATH);

db.exec(`
  PRAGMA journal_mode = WAL;
  PRAGMA foreign_keys = ON;

  CREATE TABLE IF NOT EXISTS settings (
    key TEXT PRIMARY KEY,
    value TEXT NOT NULL
  );

  CREATE TABLE IF NOT EXISTS teachers (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    name TEXT NOT NULL,
    normalized_name TEXT NOT NULL UNIQUE,
    qr_token TEXT NOT NULL UNIQUE,
    active INTEGER NOT NULL DEFAULT 1,
    created_at TEXT NOT NULL
  );

  CREATE TABLE IF NOT EXISTS students_radgrid (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    tc_masked TEXT,
    ogr_id TEXT,
    ogr_no TEXT,
    full_name TEXT NOT NULL,
    normalized_name TEXT NOT NULL,
    sinif TEXT,
    sube TEXT,
    student_tel TEXT,
    dal TEXT,
    teacher_id INTEGER REFERENCES teachers(id),
    teacher_name TEXT,
    business_name TEXT,
    normalized_business TEXT,
    business_tel TEXT
  );

  CREATE TABLE IF NOT EXISTS periods (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    name TEXT NOT NULL,
    radgrid_file_name TEXT DEFAULT '',
    payment_file_name TEXT DEFAULT '',
    payment_file_path TEXT DEFAULT '',
    expected_col_index INTEGER NOT NULL DEFAULT 9,
    entered_col_index INTEGER,
    total_row_excel_idx INTEGER,
    is_active INTEGER NOT NULL DEFAULT 0,
    created_at TEXT NOT NULL
  );

  CREATE TABLE IF NOT EXISTS payments (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    period_id INTEGER REFERENCES periods(id),
    excel_row INTEGER NOT NULL,
    sira_no INTEGER,
    business_name TEXT NOT NULL,
    normalized_business TEXT NOT NULL,
    employee_count INTEGER,
    tc_no TEXT NOT NULL,
    tc_hash TEXT DEFAULT '',
    student_name TEXT NOT NULL,
    normalized_name TEXT NOT NULL,
    paid_days INTEGER DEFAULT 0,
    absent_days INTEGER DEFAULT 0,
    past_period_payment REAL DEFAULT 0,
    expected_amount REAL NOT NULL DEFAULT 0,
    entered_amount REAL,
    raw_entered_amount REAL,
    dekont_received INTEGER NOT NULL DEFAULT 0,
    teacher_note TEXT DEFAULT '',
    teacher_id INTEGER REFERENCES teachers(id),
    match_method TEXT DEFAULT 'unmatched',
    sinif TEXT DEFAULT '',
    sube TEXT DEFAULT '',
    updated_at TEXT,
    updated_by_teacher_id INTEGER
  );

  CREATE INDEX IF NOT EXISTS idx_payments_teacher ON payments(teacher_id);
  CREATE INDEX IF NOT EXISTS idx_payments_business ON payments(normalized_business);
  CREATE INDEX IF NOT EXISTS idx_teachers_token ON teachers(qr_token);

  CREATE TABLE IF NOT EXISTS audit_logs (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    created_at TEXT NOT NULL,
    actor_type TEXT NOT NULL,
    actor_id INTEGER,
    actor_name TEXT NOT NULL,
    action TEXT NOT NULL,
    category TEXT NOT NULL,
    target_type TEXT DEFAULT '',
    target_id TEXT DEFAULT '',
    summary TEXT NOT NULL,
    details TEXT DEFAULT '',
    ip TEXT DEFAULT ''
  );

  CREATE INDEX IF NOT EXISTS idx_audit_created_at ON audit_logs(created_at DESC);
  CREATE INDEX IF NOT EXISTS idx_audit_actor_type ON audit_logs(actor_type);
  CREATE INDEX IF NOT EXISTS idx_audit_category ON audit_logs(category);
  CREATE INDEX IF NOT EXISTS idx_audit_action ON audit_logs(action);
`);

const periodCols = db.prepare("PRAGMA table_info(periods)").all();
if (!periodCols.some((c) => c.name === 'entered_col_index')) {
  db.exec('ALTER TABLE periods ADD COLUMN entered_col_index INTEGER;');
}

// Migrate existing databases that lack payments.period_id or payments.tc_hash
const payCols = db.prepare("PRAGMA table_info(payments)").all();
if (!payCols.some((c) => c.name === 'period_id')) {
  db.exec('ALTER TABLE payments ADD COLUMN period_id INTEGER REFERENCES periods(id);');
}
if (!payCols.some((c) => c.name === 'tc_hash')) {
  db.exec("ALTER TABLE payments ADD COLUMN tc_hash TEXT DEFAULT '';");
}
if (!payCols.some((c) => c.name === 'raw_entered_amount')) {
  db.exec('ALTER TABLE payments ADD COLUMN raw_entered_amount REAL;');
}
db.exec('CREATE INDEX IF NOT EXISTS idx_payments_period ON payments(period_id);');

function maskTc(tc) {
  const s = String(tc || '').trim();
  if (s.length <= 4) return s;
  if (s.includes('*')) return s;
  return `${s.slice(0, 2)}***${s.slice(-2)}`;
}

function hashTc(tc) {
  const s = String(tc || '').trim();
  if (!s) return '';
  return crypto.createHash('sha256').update(s).digest('hex');
}

// KVKK: scrub any legacy unmasked TCs and phone numbers in existing DB
const unmaskedRows = db.prepare("SELECT id, tc_no, tc_hash FROM payments WHERE tc_no NOT LIKE '%*%' AND length(tc_no) >= 6").all();
if (unmaskedRows.length > 0) {
  const updTc = db.prepare('UPDATE payments SET tc_no = ?, tc_hash = ? WHERE id = ?');
  db.exec('BEGIN');
  try {
    for (const r of unmaskedRows) {
      updTc.run(maskTc(r.tc_no), r.tc_hash || hashTc(r.tc_no), r.id);
    }
    db.exec('COMMIT');
  } catch (err) {
    db.exec('ROLLBACK');
    throw err;
  }
}
db.exec("UPDATE students_radgrid SET student_tel = '', business_tel = '', ogr_id = '', ogr_no = '', dal = '' WHERE student_tel != '' OR business_tel != '' OR ogr_id != '' OR ogr_no != '';");

function normalizeTr(str) {
  return String(str || '')
    .trim()
    .toLocaleUpperCase('tr-TR')
    .replace(/\s+/g, ' ');
}

function generateQrToken() {
  return crypto.randomBytes(12).toString('base64url');
}

function hashPassword(password) {
  const salt = crypto.randomBytes(16).toString('hex');
  const hash = crypto.scryptSync(String(password), salt, 64).toString('hex');
  return `${salt}:${hash}`;
}

function verifyPassword(password, stored) {
  if (!stored || !stored.includes(':')) return false;
  const [salt, hash] = stored.split(':');
  const derived = crypto.scryptSync(String(password), salt, 64).toString('hex');
  return crypto.timingSafeEqual(Buffer.from(hash, 'hex'), Buffer.from(derived, 'hex'));
}

function getSetting(key, fallback = null) {
  const row = db.prepare('SELECT value FROM settings WHERE key = ?').get(key);
  return row ? row.value : fallback;
}

function setSetting(key, value) {
  db.prepare(
    'INSERT INTO settings (key, value) VALUES (?, ?) ON CONFLICT(key) DO UPDATE SET value = excluded.value'
  ).run(key, String(value));
}

// Initialize default admin password if not set
if (!getSetting('admin_password_hash')) {
  const initialPass = process.env.ADMIN_PASSWORD || 'admin123';
  setSetting('admin_password_hash', hashPassword(initialPass));
}

if (getSetting('data_entry_open') === null) {
  setSetting('data_entry_open', '1');
}

function isDataEntryOpen() {
  return getSetting('data_entry_open', '1') !== '0';
}

// Migrate legacy single-period payments into periods table if needed
const legacyOrphan = db.prepare('SELECT COUNT(*) AS cnt FROM payments WHERE period_id IS NULL').get().cnt;
if (legacyOrphan > 0) {
  let activePeriod = db.prepare('SELECT * FROM periods WHERE is_active = 1 LIMIT 1').get();
  if (!activePeriod) {
    const pName = getSetting('period_title', 'Mevcut Dönem');
    const info = db
      .prepare(
        `INSERT INTO periods (name, radgrid_file_name, payment_file_name, payment_file_path, expected_col_index, total_row_excel_idx, is_active, created_at)
         VALUES (?, ?, ?, ?, ?, ?, 1, ?)`
      )
      .run(
        pName,
        getSetting('radgrid_file_name', ''),
        getSetting('payment_file_name', ''),
        getSetting('payment_file_path', ''),
        Number(getSetting('expected_col_index', '9')) || 9,
        getSetting('total_row_excel_idx') ? Number(getSetting('total_row_excel_idx')) : null,
        getSetting('payment_imported_at', new Date().toISOString())
      );
    activePeriod = db.prepare('SELECT * FROM periods WHERE id = ?').get(info.lastInsertRowid);
  }
  db.prepare('UPDATE payments SET period_id = ? WHERE period_id IS NULL').run(activePeriod.id);
}

function getActivePeriod() {
  return (
    db.prepare('SELECT * FROM periods WHERE is_active = 1 ORDER BY id DESC LIMIT 1').get() ||
    db.prepare('SELECT * FROM periods ORDER BY id DESC LIMIT 1').get() ||
    null
  );
}

function getPeriodById(periodId) {
  if (!periodId) return getActivePeriod();
  return db.prepare('SELECT * FROM periods WHERE id = ?').get(Number(periodId)) || null;
}

function resolveUploadFilePath(storedPath) {
  if (!storedPath) return null;
  if (fs.existsSync(storedPath)) return storedPath;
  const fallback = path.join(UPLOADS_DIR, path.basename(storedPath));
  if (fs.existsSync(fallback)) return fallback;
  return null;
}

function getOrCreateTeacher(name) {
  const cleanName = String(name || '').trim();
  const norm = normalizeTr(cleanName);
  if (!norm) return null;

  const existing = db.prepare('SELECT * FROM teachers WHERE normalized_name = ?').get(norm);
  if (existing) {
    if (existing.name !== cleanName) {
      db.prepare('UPDATE teachers SET name = ? WHERE id = ?').run(cleanName, existing.id);
      existing.name = cleanName;
    }
    return existing;
  }

  const token = generateQrToken();
  const now = new Date().toISOString();
  const info = db
    .prepare(
      'INSERT INTO teachers (name, normalized_name, qr_token, active, created_at) VALUES (?, ?, ?, 1, ?)'
    )
    .run(cleanName, norm, token, now);
  return db.prepare('SELECT * FROM teachers WHERE id = ?').get(info.lastInsertRowid);
}

function logAudit({
  actorType = 'system',
  actorId = null,
  actorName = 'Sistem',
  action = 'unknown',
  category = 'system',
  targetType = '',
  targetId = '',
  summary = '',
  details = null,
  ip = '',
} = {}) {
  try {
    const now = new Date().toISOString();
    let detailsStr = '';
    if (details !== null && details !== undefined) {
      detailsStr = typeof details === 'string' ? details : JSON.stringify(details);
    }
    db.prepare(
      `INSERT INTO audit_logs
       (created_at, actor_type, actor_id, actor_name, action, category, target_type, target_id, summary, details, ip)
       VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)`
    ).run(
      now,
      String(actorType || 'system'),
      actorId !== null && actorId !== undefined ? Number(actorId) : null,
      String(actorName || 'Sistem'),
      String(action || 'unknown'),
      String(category || 'system'),
      String(targetType || ''),
      targetId !== null && targetId !== undefined ? String(targetId) : '',
      String(summary || ''),
      detailsStr,
      String(ip || '')
    );
  } catch (err) {
    console.error('Audit log yazma hatası:', err.message);
  }
}

module.exports = {
  db,
  DATA_DIR,
  UPLOADS_DIR,
  normalizeTr,
  generateQrToken,
  hashPassword,
  verifyPassword,
  getSetting,
  setSetting,
  getOrCreateTeacher,
  getActivePeriod,
  getPeriodById,
  resolveUploadFilePath,
  isDataEntryOpen,
  maskTc,
  hashTc,
  logAudit,
};
