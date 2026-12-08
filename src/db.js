const fs = require('node:fs');
const path = require('node:path');
const crypto = require('node:crypto');
const { DatabaseSync } = require('node:sqlite');

const DATA_DIR = path.join(__dirname, '..', 'data');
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

  CREATE TABLE IF NOT EXISTS payments (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    excel_row INTEGER NOT NULL,
    sira_no INTEGER,
    business_name TEXT NOT NULL,
    normalized_business TEXT NOT NULL,
    employee_count INTEGER,
    tc_no TEXT NOT NULL,
    student_name TEXT NOT NULL,
    normalized_name TEXT NOT NULL,
    paid_days INTEGER DEFAULT 0,
    absent_days INTEGER DEFAULT 0,
    past_period_payment REAL DEFAULT 0,
    expected_amount REAL NOT NULL DEFAULT 0,
    entered_amount REAL,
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
`);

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
};
