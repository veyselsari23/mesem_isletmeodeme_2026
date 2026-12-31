const fs = require('node:fs');
const os = require('node:os');
const path = require('node:path');
const crypto = require('node:crypto');
const express = require('express');
const cookieParser = require('cookie-parser');
const multer = require('multer');
const QRCode = require('qrcode');

const {
  db,
  DATA_DIR,
  UPLOADS_DIR,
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
  logAudit,
} = require('./src/db');
const {
  importRadGridFile,
  importPaymentFile,
  importBothFiles,
  exportUpdatedPaymentExcel,
  generateSingleTemplateExcel,
  importTeacherKeysFile,
  generateTeacherKeysTemplateExcel,
} = require('./src/excel');

const app = express();
app.set('trust proxy', 1);
const PORT = Number(process.env.PORT) || 3100;

function compareTr(a, b) {
  return String(a || '').localeCompare(String(b || ''), 'tr-TR', { sensitivity: 'base' });
}

function getClientIp(req) {
  const fwd = req.headers['x-forwarded-for'];
  if (fwd) return String(fwd).split(',')[0].trim();
  const raw = req.ip || req.socket?.remoteAddress || '';
  return String(raw).replace(/^::ffff:/, '');
}

function audit(req, payload) {
  logAudit({ ...payload, ip: getClientIp(req) });
  notifyAdminUpdate('audit_log');
}

app.use(express.json());
app.use(cookieParser());
app.use('/api', (_req, res, next) => {
  res.setHeader('Cache-Control', 'no-store, no-cache, must-revalidate, proxy-revalidate');
  res.setHeader('Pragma', 'no-cache');
  res.setHeader('Expires', '0');
  next();
});
app.use(
  express.static(path.join(__dirname, 'public'), {
    setHeaders: (res, filePath) => {
      if (filePath.endsWith('.html') || filePath.endsWith('sw.js')) {
        res.setHeader('Cache-Control', 'no-store, no-cache, must-revalidate, proxy-revalidate');
        res.setHeader('Pragma', 'no-cache');
        res.setHeader('Expires', '0');
      }
    },
  })
);

const DOWNLOADABLE_DOCS = {
  'fesih-dilekcesi': {
    file: 'FesihDilekcesi.pdf',
    downloadName: 'FesihDilekcesi.pdf',
  },
  'veli-onay-kilavuzu': {
    file: 'E-MESEM-Veli-Onay-Kilavuzu.pdf',
    downloadName: 'E-MESEM-Veli-Onay-Sureci.pdf',
  },
  'isletme-onay-kilavuzu': {
    file: 'E-MESEM-Isletme-Onay-Kilavuzu.pdf',
    downloadName: 'E-MESEM-Isletme-Onay-Sureci.pdf',
  },
  'staj-rehberi': {
    file: 'Staj-Dosyasi-Doldurma-Rehberi.pdf',
    downloadName: 'MESEM-Staj-Dosyasi-Doldurma-Rehberi.pdf',
  },
  'staj-ornek-yaprak': {
    file: 'Staj-Ornek-Is-Yapragi.pdf',
    downloadName: 'MESEM-Ornek-Is-Yapragi.pdf',
  },
};

app.get('/download/:docKey', (req, res) => {
  const doc = DOWNLOADABLE_DOCS[req.params.docKey];
  if (!doc) return res.status(404).json({ error: 'Belge bulunamadı.' });
  const teacher = getTeacherFromRequest(req);
  audit(req, {
    actorType: teacher ? 'teacher' : 'system',
    actorId: teacher ? teacher.id : null,
    actorName: teacher ? teacher.name : 'Misafir / Bağlantı',
    action: 'doc.download',
    category: 'file',
    targetType: 'document',
    targetId: req.params.docKey,
    summary: `Belge indirildi: ${doc.downloadName}`,
    details: { docKey: req.params.docKey, file: doc.downloadName },
  });
  const filePath = path.join(__dirname, 'public', doc.file);
  res.setHeader('Content-Type', 'application/octet-stream');
  res.setHeader('Content-Disposition', `attachment; filename="${doc.downloadName}"`);
  res.sendFile(filePath);
});

// In-memory admin sessions (7 days)
const adminSessions = new Map();
const adminSseClients = new Set();

function notifyAdminUpdate(type = 'payment') {
  const payload = `data: ${JSON.stringify({ type, ts: Date.now() })}\n\n`;
  for (const res of adminSseClients) {
    try {
      res.write(payload);
    } catch {
      adminSseClients.delete(res);
    }
  }
}
const SESSION_TTL_MS = 7 * 24 * 60 * 60 * 1000;

function getLanIps() {
  const nets = os.networkInterfaces();
  const ips = [];
  for (const name of Object.keys(nets)) {
    for (const net of nets[name] || []) {
      if (net.family === 'IPv4' && !net.internal) {
        ips.push(net.address);
      }
    }
  }
  return ips;
}

function getBaseUrl(req) {
  const configured = getSetting('public_base_url', '').trim();
  if (configured) return configured.replace(/\/+$/, '');
  const proto = req.headers['x-forwarded-proto'] || req.protocol || 'http';
  const host = req.headers['x-forwarded-host'] || req.headers.host || `localhost:${PORT}`;
  if (/^(localhost|127\.0\.0\.1)(:\d+)?$/i.test(host)) {
    const ips = getLanIps();
    if (ips.length > 0) return `http://${ips[0]}:${PORT}`;
  }
  return `${proto}://${host}`;
}

function requireAdmin(req, res, next) {
  const sid = req.cookies.admin_session;
  if (!sid || !adminSessions.has(sid)) {
    return res.status(401).json({ error: 'Yönetici oturumu gerekli.' });
  }
  const sess = adminSessions.get(sid);
  if (Date.now() > sess.expiresAt) {
    adminSessions.delete(sid);
    return res.status(401).json({ error: 'Oturum süresi doldu.' });
  }
  next();
}

function getTeacherFromRequest(req) {
  const token = String(req.headers['x-teacher-token'] || req.cookies.teacher_token || '').trim();
  if (!token) return null;
  return db.prepare('SELECT * FROM teachers WHERE qr_token = ? AND active = 1').get(token) || null;
}

// Multer storage for uploaded Excel files
const storage = multer.diskStorage({
  destination: (_req, _file, cb) => cb(null, UPLOADS_DIR),
  filename: (_req, file, cb) => {
    const ext = path.extname(file.originalname || '.xls') || '.xls';
    const safe = `${Date.now()}_${crypto.randomBytes(4).toString('hex')}${ext}`;
    cb(null, safe);
  },
});
const upload = multer({ storage, limits: { fileSize: 25 * 1024 * 1024 } });

// ==================== TEACHER QR ENTRY & API ====================

app.get('/t/:token', (req, res) => {
  const token = String(req.params.token || '').trim();
  const teacher = db.prepare('SELECT * FROM teachers WHERE qr_token = ? AND active = 1').get(token);
  if (!teacher) {
    return res.redirect('/?error=invalid_qr');
  }
  res.cookie('teacher_token', teacher.qr_token, {
    maxAge: 365 * 24 * 60 * 60 * 1000,
    sameSite: 'lax',
    path: '/',
  });
  res.redirect(`/?k=${encodeURIComponent(teacher.qr_token)}`);
});

app.get('/api/teacher/status', (_req, res) => {
  res.json({ dataEntryOpen: isDataEntryOpen() });
});

app.post('/api/teacher/auth', (req, res) => {
  const rawToken = String(req.body?.token || '').trim();
  const candidates = [rawToken];
  if (rawToken.includes('/t/')) {
    candidates.push(rawToken.split('/t/').pop().split(/[?#]/)[0]);
  }
  try {
    const u = new URL(rawToken);
    if (u.searchParams.get('k')) candidates.push(u.searchParams.get('k'));
    if (u.searchParams.get('token')) candidates.push(u.searchParams.get('token'));
    const seg = u.pathname.split('/').filter(Boolean).pop();
    if (seg) candidates.push(seg);
  } catch {
    // not a URL
  }
  let teacher = null;
  for (const cand of candidates) {
    if (!cand) continue;
    teacher = db.prepare('SELECT * FROM teachers WHERE qr_token = ? AND active = 1').get(cand.trim());
    if (teacher) break;
  }
  if (!teacher) {
    audit(req, {
      actorType: 'teacher',
      actorName: 'Bilinmeyen Öğretmen',
      action: 'teacher.login_failed',
      category: 'auth',
      targetType: 'teacher',
      summary: 'Başarısız öğretmen QR girişi denemesi',
      details: { tokenPreview: rawToken.slice(0, 12) },
    });
    return res.status(401).json({ error: 'Geçersiz veya pasif QR anahtarı.' });
  }
  res.cookie('teacher_token', teacher.qr_token, {
    maxAge: 365 * 24 * 60 * 60 * 1000,
    sameSite: 'lax',
    path: '/',
  });
  audit(req, {
    actorType: 'teacher',
    actorId: teacher.id,
    actorName: teacher.name,
    action: 'teacher.login',
    category: 'auth',
    targetType: 'teacher',
    targetId: teacher.id,
    summary: `${teacher.name} sisteme giriş yaptı`,
  });
  res.json({
    dataEntryOpen: true,
    teacher: { id: teacher.id, name: teacher.name, qr_token: teacher.qr_token },
  });
});

app.post('/api/teacher/logout', (req, res) => {
  const teacher = getTeacherFromRequest(req);
  if (teacher) {
    audit(req, {
      actorType: 'teacher',
      actorId: teacher.id,
      actorName: teacher.name,
      action: 'teacher.logout',
      category: 'auth',
      targetType: 'teacher',
      targetId: teacher.id,
      summary: `${teacher.name} sistemden çıkış yaptı`,
    });
  }
  res.clearCookie('teacher_token', { path: '/' });
  res.json({ ok: true });
});

app.get('/api/teacher/me', (req, res) => {
  const teacher = getTeacherFromRequest(req);
  if (!teacher) {
    return res.status(401).json({ error: 'Oturum bulunamadı.' });
  }

  const dataEntryOpen = isDataEntryOpen();
  if (!dataEntryOpen) {
    return res.json({
      dataEntryOpen: false,
      teacher: {
        id: teacher.id,
        name: teacher.name,
        qr_token: teacher.qr_token,
      },
      periodTitle: 'Veri Girişi Kapalı',
      currentPeriodId: null,
      periods: [],
      summary: {
        businessCount: 0,
        studentCount: 0,
        completedCount: 0,
        pendingCount: 0,
        totalExpected: 0,
        totalEntered: 0,
      },
      businesses: [],
    });
  }

  const allPeriods = db.prepare('SELECT id, name, is_active FROM periods ORDER BY id DESC').all();
  const targetPeriod = getPeriodById(req.query.periodId);

  const rows = targetPeriod
    ? db
        .prepare(
          `SELECT id, sira_no, business_name, normalized_business, student_name,
                  paid_days, absent_days, past_period_payment, expected_amount,
                  entered_amount, dekont_received, teacher_note, sinif, sube, updated_at
           FROM payments
           WHERE teacher_id = ? AND period_id = ?
           ORDER BY business_name COLLATE NOCASE ASC, student_name COLLATE NOCASE ASC`
        )
        .all(teacher.id, targetPeriod.id)
    : [];

  // Group by normalized_business
  const bizMap = new Map();
  let totalExpected = 0;
  let totalEntered = 0;
  let completedCount = 0;

  for (const r of rows) {
    totalExpected += Number(r.expected_amount || 0);
    if (r.entered_amount !== null && r.entered_amount !== undefined) {
      totalEntered += Number(r.entered_amount);
      completedCount++;
    }

    if (!bizMap.has(r.normalized_business)) {
      bizMap.set(r.normalized_business, {
        business_name: r.business_name,
        normalized_business: r.normalized_business,
        students: [],
        total_expected: 0,
        total_entered: 0,
        completed_count: 0,
      });
    }
    const b = bizMap.get(r.normalized_business);
    b.students.push(r);
    b.total_expected += Number(r.expected_amount || 0);
    if (r.entered_amount !== null && r.entered_amount !== undefined) {
      b.total_entered += Number(r.entered_amount);
      b.completed_count++;
    }
  }

  const businesses = [...bizMap.values()].sort((a, b) => compareTr(a.business_name, b.business_name));
  for (const b of businesses) {
    b.students.sort((a, b) => compareTr(a.student_name, b.student_name));
  }

  res.json({
    dataEntryOpen: true,
    teacher: {
      id: teacher.id,
      name: teacher.name,
      qr_token: teacher.qr_token,
    },
    periodTitle: targetPeriod ? targetPeriod.name : 'Ödeme Listesi',
    currentPeriodId: targetPeriod ? targetPeriod.id : null,
    periods: allPeriods,
    summary: {
      businessCount: bizMap.size,
      studentCount: rows.length,
      completedCount,
      pendingCount: rows.length - completedCount,
      totalExpected: Math.round(totalExpected * 100) / 100,
      totalEntered: Math.round(totalEntered * 100) / 100,
    },
    businesses,
  });
});

app.post('/api/teacher/payment/:id', (req, res) => {
  if (!isDataEntryOpen()) {
    return res.status(403).json({
      systemClosed: true,
      error: 'Sistem veri girişine kapatılmıştır. Kayıt işlemi yapılamaz.',
    });
  }
  const teacher = getTeacherFromRequest(req);
  if (!teacher) {
    return res.status(401).json({ error: 'Oturum bulunamadı.' });
  }

  const paymentId = Number(req.params.id);
  const payment = db.prepare('SELECT * FROM payments WHERE id = ?').get(paymentId);
  if (!payment) {
    return res.status(404).json({ error: 'Kayıt bulunamadı.' });
  }
  if (payment.teacher_id !== teacher.id) {
    return res.status(403).json({ error: 'Bu öğrenci kaydı size atanmamış.' });
  }

  let enteredAmount = req.body?.entered_amount;
  let rawEnteredAmount = null;
  let capped = false;
  if (enteredAmount === '' || enteredAmount === null || enteredAmount === undefined) {
    enteredAmount = null;
  } else {
    enteredAmount = Number(enteredAmount);
    if (!Number.isFinite(enteredAmount) || enteredAmount < 0) {
      return res.status(400).json({ error: 'Geçerli bir tutar giriniz.' });
    }
    enteredAmount = Math.round(enteredAmount * 100) / 100;
    rawEnteredAmount = enteredAmount;
    const maxAllowed = Math.round(Number(payment.expected_amount || 0) * 100) / 100;
    if (enteredAmount > maxAllowed) {
      enteredAmount = maxAllowed;
      capped = true;
    }
  }

  const dekontReceived = enteredAmount !== null && enteredAmount > 0 ? 1 : 0;
  const teacherNote = String(req.body?.teacher_note || '').trim().slice(0, 300);
  const now = new Date().toISOString();

  db.prepare(
    `UPDATE payments
     SET entered_amount = ?, raw_entered_amount = ?, dekont_received = ?, teacher_note = ?,
         updated_at = ?, updated_by_teacher_id = ?
     WHERE id = ?`
  ).run(enteredAmount, rawEnteredAmount, dekontReceived, teacherNote, now, teacher.id, paymentId);

  const updated = db.prepare('SELECT * FROM payments WHERE id = ?').get(paymentId);
  const amountLabel =
    enteredAmount === null
      ? 'Temizlendi (-)'
      : enteredAmount === 0
      ? 'Dekont Yok (0,00 ₺)'
      : `${enteredAmount.toFixed(2)} ₺`;
  audit(req, {
    actorType: 'teacher',
    actorId: teacher.id,
    actorName: teacher.name,
    action: 'payment.update',
    category: 'payment',
    targetType: 'payment',
    targetId: paymentId,
    summary: `${teacher.name}: ${payment.student_name} (${payment.business_name}) → ${amountLabel}`,
    details: {
      periodId: payment.period_id,
      student: payment.student_name,
      business: payment.business_name,
      expectedAmount: payment.expected_amount,
      previousAmount: payment.entered_amount,
      newAmount: enteredAmount,
      rawEnteredAmount,
      capped,
      note: teacherNote || null,
    },
  });
  notifyAdminUpdate('payment');
  res.json({ ok: true, payment: updated, capped });
});

app.post('/api/teacher/business-complete', (req, res) => {
  if (!isDataEntryOpen()) {
    return res.status(403).json({
      systemClosed: true,
      error: 'Sistem veri girişine kapatılmıştır. Kayıt işlemi yapılamaz.',
    });
  }
  const teacher = getTeacherFromRequest(req);
  if (!teacher) {
    return res.status(401).json({ error: 'Oturum bulunamadı.' });
  }
  const normalizedBusiness = String(req.body?.normalized_business || '').trim();
  const period = getPeriodById(req.body?.periodId);
  if (!normalizedBusiness || !period) {
    return res.status(400).json({ error: 'Geçersiz işletme veya dönem.' });
  }
  const now = new Date().toISOString();
  const info = db
    .prepare(
      `UPDATE payments
       SET entered_amount = expected_amount,
           raw_entered_amount = expected_amount,
           dekont_received = 1,
           updated_at = ?,
           updated_by_teacher_id = ?
       WHERE teacher_id = ? AND period_id = ? AND normalized_business = ? AND entered_amount IS NULL`
    )
    .run(now, teacher.id, teacher.id, period.id, normalizedBusiness);

  notifyAdminUpdate('payment');
  audit(req, {
    actorType: 'teacher',
    actorId: teacher.id,
    actorName: teacher.name,
    action: 'business.complete',
    category: 'payment',
    targetType: 'business',
    targetId: normalizedBusiness,
    summary: `${teacher.name}: "${normalizedBusiness}" işletmesinde ${info.changes} öğrenciyi tam ödendi olarak işaretledi`,
    details: {
      periodId: period.id,
      periodName: period.name,
      business: normalizedBusiness,
      updatedCount: info.changes,
    },
  });
  res.json({ ok: true, updatedCount: info.changes });
});

// ==================== ADMIN ROUTES ====================

app.get('/api/admin/events', requireAdmin, (req, res) => {
  res.setHeader('Content-Type', 'text/event-stream');
  res.setHeader('Cache-Control', 'no-cache');
  res.setHeader('Connection', 'keep-alive');
  res.setHeader('X-Accel-Buffering', 'no');
  res.flushHeaders?.();
  res.write(`data: ${JSON.stringify({ type: 'connected', ts: Date.now() })}\n\n`);

  adminSseClients.add(res);
  const keepAlive = setInterval(() => {
    try {
      res.write(': ping\n\n');
    } catch {
      clearInterval(keepAlive);
      adminSseClients.delete(res);
    }
  }, 25000);

  req.on('close', () => {
    clearInterval(keepAlive);
    adminSseClients.delete(res);
  });
});

app.get('/admin', (_req, res) => {
  res.sendFile(path.join(__dirname, 'public', 'admin.html'));
});

app.get('/api/admin/me', (req, res) => {
  const sid = req.cookies.admin_session;
  const sess = sid && adminSessions.get(sid);
  const authenticated = Boolean(sess && Date.now() <= sess.expiresAt);
  res.json({ authenticated });
});

app.post('/api/admin/login', (req, res) => {
  const password = String(req.body?.password || '');
  const stored = getSetting('admin_password_hash');
  if (!verifyPassword(password, stored)) {
    audit(req, {
      actorType: 'admin',
      actorName: 'Yönetici (Admin)',
      action: 'admin.login_failed',
      category: 'auth',
      targetType: 'admin',
      summary: 'Başarısız yönetici girişi denemesi (hatalı şifre)',
    });
    return res.status(401).json({ error: 'Hatalı yönetici şifresi.' });
  }
  const sid = crypto.randomBytes(24).toString('hex');
  adminSessions.set(sid, { expiresAt: Date.now() + SESSION_TTL_MS });
  res.cookie('admin_session', sid, {
    httpOnly: true,
    sameSite: 'lax',
    maxAge: SESSION_TTL_MS,
    path: '/',
  });
  audit(req, {
    actorType: 'admin',
    actorName: 'Yönetici (Admin)',
    action: 'admin.login',
    category: 'auth',
    targetType: 'admin',
    summary: 'Yönetici panele giriş yaptı',
  });
  res.json({ ok: true });
});

app.post('/api/admin/logout', (req, res) => {
  const sid = req.cookies.admin_session;
  if (sid) {
    adminSessions.delete(sid);
    audit(req, {
      actorType: 'admin',
      actorName: 'Yönetici (Admin)',
      action: 'admin.logout',
      category: 'auth',
      targetType: 'admin',
      summary: 'Yönetici panelden çıkış yaptı',
    });
  }
  res.clearCookie('admin_session', { path: '/' });
  res.json({ ok: true });
});

app.post('/api/admin/change-password', requireAdmin, (req, res) => {
  const { currentPassword, newPassword } = req.body || {};
  const stored = getSetting('admin_password_hash');
  if (!verifyPassword(String(currentPassword || ''), stored)) {
    return res.status(400).json({ error: 'Mevcut şifre yanlış.' });
  }
  if (!newPassword || String(newPassword).length < 4) {
    return res.status(400).json({ error: 'Yeni şifre en az 4 karakter olmalıdır.' });
  }
  setSetting('admin_password_hash', hashPassword(newPassword));
  audit(req, {
    actorType: 'admin',
    actorName: 'Yönetici (Admin)',
    action: 'admin.password_change',
    category: 'settings',
    targetType: 'admin',
    summary: 'Yönetici şifresi değiştirildi',
  });
  res.json({ ok: true });
});

app.get('/api/admin/periods', requireAdmin, (_req, res) => {
  const periods = db
    .prepare(
      `SELECT p.*,
        COUNT(pay.id) AS total_students,
        SUM(CASE WHEN pay.entered_amount IS NOT NULL THEN 1 ELSE 0 END) AS entered_count,
        COALESCE(SUM(pay.expected_amount), 0) AS total_expected,
        COALESCE(SUM(pay.entered_amount), 0) AS total_entered
       FROM periods p
       LEFT JOIN payments pay ON pay.period_id = p.id
       GROUP BY p.id
       ORDER BY p.id DESC`
    )
    .all();
  res.json({ periods });
});

app.get('/api/admin/template.xls', requireAdmin, (_req, res) => {
  const buf = generateSingleTemplateExcel();
  res.setHeader('Content-Type', 'application/vnd.ms-excel');
  res.setHeader('Content-Disposition', 'attachment; filename="Isletme_Odeme_Sablon.xls"');
  res.send(buf);
});

app.post(
  '/api/admin/periods/create-from-files',
  requireAdmin,
  upload.fields([
    { name: 'radgrid', maxCount: 1 },
    { name: 'payment', maxCount: 1 },
  ]),
  (req, res) => {
    const radFile = req.files?.radgrid?.[0];
    const payFile = req.files?.payment?.[0];
    if (!payFile) {
      return res.status(400).json({ error: 'Ödeme listesi dosyası seçilmelidir.' });
    }
    try {
      const periodName = String(req.body?.periodName || '').trim();
      const setActive = req.body?.setActive !== 'false' && req.body?.setActive !== '0';
      const result = radFile
        ? importBothFiles({
            radgridPath: radFile.path,
            radgridName: radFile.originalname,
            paymentPath: payFile.path,
            paymentName: payFile.originalname,
            periodName,
            setActive,
          })
        : importPaymentFile(payFile.path, payFile.originalname, {
            periodName,
            setActive,
          });
      audit(req, {
        actorType: 'admin',
        actorName: 'Yönetici (Admin)',
        action: 'admin.period_create',
        category: 'period',
        targetType: 'period',
        targetId: result.periodId || '',
        summary: `Yeni dönem oluşturuldu: ${periodName || payFile.originalname} (${result.totalRows || result.matched || 0} kayıt)`,
        details: {
          periodName: periodName || payFile.originalname,
          paymentFile: payFile.originalname,
          radgridFile: radFile ? radFile.originalname : null,
          setActive,
          result,
        },
      });
      res.json({ ok: true, ...result });
    } catch (err) {
      res.status(400).json({ error: err.message || 'Dönem oluşturulamadı.' });
    } finally {
      if (radFile?.path && fs.existsSync(radFile.path)) {
        fs.unlink(radFile.path, () => {});
      }
    }
  }
);

app.post('/api/admin/periods/:id/activate', requireAdmin, (req, res) => {
  const id = Number(req.params.id);
  const period = db.prepare('SELECT * FROM periods WHERE id = ?').get(id);
  if (!period) return res.status(404).json({ error: 'Dönem bulunamadı.' });
  db.exec('BEGIN');
  try {
    db.prepare('UPDATE periods SET is_active = 0').run();
    db.prepare('UPDATE periods SET is_active = 1 WHERE id = ?').run(id);
    setSetting('period_title', period.name);
    db.exec('COMMIT');
    audit(req, {
      actorType: 'admin',
      actorName: 'Yönetici (Admin)',
      action: 'admin.period_activate',
      category: 'period',
      targetType: 'period',
      targetId: id,
      summary: `Aktif dönem değiştirildi: ${period.name}`,
      details: { periodId: id, periodName: period.name },
    });
    res.json({ ok: true, period });
  } catch (err) {
    db.exec('ROLLBACK');
    res.status(500).json({ error: 'Aktif dönem güncellenemedi.' });
  }
});

app.delete('/api/admin/periods/:id', requireAdmin, (req, res) => {
  const id = Number(req.params.id);
  const password = String(req.body?.password || '');
  const stored = getSetting('admin_password_hash');
  if (!verifyPassword(password, stored)) {
    return res.status(403).json({ error: 'Silme işlemi için yönetici şifresi hatalı.' });
  }

  const period = db.prepare('SELECT * FROM periods WHERE id = ?').get(id);
  if (!period) return res.status(404).json({ error: 'Dönem bulunamadı.' });
  db.exec('BEGIN');
  try {
    db.prepare('DELETE FROM payments WHERE period_id = ?').run(id);
    db.prepare('DELETE FROM periods WHERE id = ?').run(id);
    if (period.is_active) {
      const next = db.prepare('SELECT * FROM periods ORDER BY id DESC LIMIT 1').get();
      if (next) db.prepare('UPDATE periods SET is_active = 1 WHERE id = ?').run(next.id);
    }
    db.exec('COMMIT');

    const fileToRemove = resolveUploadFilePath(period.payment_file_path);
    if (fileToRemove) {
      fs.unlink(fileToRemove, () => {});
    }

    audit(req, {
      actorType: 'admin',
      actorName: 'Yönetici (Admin)',
      action: 'admin.period_delete',
      category: 'period',
      targetType: 'period',
      targetId: id,
      summary: `Dönem silindi: ${period.name}`,
      details: { periodId: id, periodName: period.name, paymentFile: period.payment_file_name },
    });

    res.json({ ok: true });
  } catch (err) {
    db.exec('ROLLBACK');
    res.status(500).json({ error: 'Dönem silinemedi.' });
  }
});

app.get('/api/admin/dashboard', requireAdmin, (req, res) => {
  const period = getPeriodById(req.query.periodId);
  const pid = period ? period.id : -1;
  const stats = db
    .prepare(
      `SELECT
        COUNT(*) AS total_students,
        SUM(CASE WHEN teacher_id IS NOT NULL THEN 1 ELSE 0 END) AS matched_students,
        SUM(CASE WHEN teacher_id IS NULL THEN 1 ELSE 0 END) AS unmatched_students,
        SUM(CASE WHEN entered_amount IS NOT NULL THEN 1 ELSE 0 END) AS entered_count,
        SUM(CASE WHEN dekont_received = 1 THEN 1 ELSE 0 END) AS dekont_count,
        COALESCE(SUM(expected_amount), 0) AS total_expected,
        COALESCE(SUM(entered_amount), 0) AS total_entered
       FROM payments
       WHERE period_id = ?`
    )
    .get(pid);

  const teacherCount = db.prepare('SELECT COUNT(*) AS cnt FROM teachers WHERE active = 1').get().cnt;
  const radgridCount = db.prepare('SELECT COUNT(*) AS cnt FROM students_radgrid').get().cnt;

  res.json({
    stats,
    teacherCount,
    radgridCount,
    selectedPeriod: period,
    periodTitle: period ? period.name : '',
    paymentFileName: period ? period.payment_file_name : '',
    paymentImportedAt: period ? period.created_at : '',
    radgridFileName: period ? period.radgrid_file_name : getSetting('radgrid_file_name', ''),
    radgridImportedAt: getSetting('radgrid_imported_at', ''),
    publicBaseUrl: getSetting('public_base_url', ''),
    detectedBaseUrl: getBaseUrl(req),
    lanIps: getLanIps().map((ip) => `http://${ip}:${PORT}`),
    dataEntryOpen: isDataEntryOpen(),
    teacherKeysFileName: getSetting('teacher_keys_file_name', ''),
    storageStatus: {
      isRailway: Boolean(process.env.RAILWAY_ENVIRONMENT || process.env.RAILWAY_PROJECT_ID || process.env.RAILWAY_PUBLIC_DOMAIN),
      isPersistentVolume: Boolean(process.env.RAILWAY_VOLUME_MOUNT_PATH || process.env.DATA_DIR),
      dataDir: DATA_DIR,
    },
  });
});

app.post('/api/admin/settings', requireAdmin, (req, res) => {
  const changes = {};
  if (req.body?.publicBaseUrl !== undefined) {
    const val = String(req.body.publicBaseUrl || '').trim();
    setSetting('public_base_url', val);
    changes.publicBaseUrl = val;
  }
  if (typeof req.body?.dataEntryOpen === 'boolean') {
    setSetting('data_entry_open', req.body.dataEntryOpen ? '1' : '0');
    changes.dataEntryOpen = req.body.dataEntryOpen;
  }
  const summaryParts = [];
  if (typeof changes.dataEntryOpen === 'boolean') {
    summaryParts.push(changes.dataEntryOpen ? 'Veri girişi AÇILDI' : 'Veri girişi KAPATILDI');
  }
  if (changes.publicBaseUrl !== undefined) {
    summaryParts.push(`Genel URL güncellendi (${changes.publicBaseUrl || 'otomatik'})`);
  }
  audit(req, {
    actorType: 'admin',
    actorName: 'Yönetici (Admin)',
    action: 'admin.settings_update',
    category: 'settings',
    targetType: 'settings',
    summary: summaryParts.length ? summaryParts.join(' • ') : 'Sistem ayarları güncellendi',
    details: changes,
  });
  res.json({
    ok: true,
    publicBaseUrl: getSetting('public_base_url', ''),
    dataEntryOpen: isDataEntryOpen(),
  });
});

app.get('/api/admin/teacher-keys-template.xls', requireAdmin, (_req, res) => {
  const buf = generateTeacherKeysTemplateExcel();
  res.setHeader('Content-Type', 'application/vnd.ms-excel');
  res.setHeader('Content-Disposition', 'attachment; filename="Ogretmen_Anahtar_Sablon.xls"');
  res.send(buf);
});

app.post('/api/admin/upload-teacher-keys', requireAdmin, upload.single('file'), (req, res) => {
  if (!req.file) {
    return res.status(400).json({ error: 'Dosya seçilmedi.' });
  }
  try {
    const result = importTeacherKeysFile(req.file.path, req.file.originalname);
    audit(req, {
      actorType: 'admin',
      actorName: 'Yönetici (Admin)',
      action: 'admin.upload_teacher_keys',
      category: 'file',
      targetType: 'teacher',
      summary: `Öğretmen anahtar tablosu yüklendi: ${req.file.originalname}`,
      details: { fileName: req.file.originalname, ...result },
    });
    res.json({ ok: true, ...result });
  } catch (err) {
    res.status(400).json({ error: err.message || 'Anahtar tablosu işlenemedi.' });
  } finally {
    if (req.file?.path && fs.existsSync(req.file.path)) {
      fs.unlink(req.file.path, () => {});
    }
  }
});

app.post('/api/admin/upload-radgrid', requireAdmin, upload.single('file'), (req, res) => {
  if (!req.file) {
    return res.status(400).json({ error: 'Dosya seçilmedi.' });
  }
  try {
    const periodId = req.body?.periodId ? Number(req.body.periodId) : null;
    const result = importRadGridFile(req.file.path, req.file.originalname, { periodId });
    audit(req, {
      actorType: 'admin',
      actorName: 'Yönetici (Admin)',
      action: 'admin.upload_radgrid',
      category: 'file',
      targetType: 'period',
      targetId: periodId || '',
      summary: `RadGrid öğrenci dosyası yüklendi: ${req.file.originalname}`,
      details: { fileName: req.file.originalname, periodId, ...result },
    });
    res.json({ ok: true, ...result });
  } catch (err) {
    res.status(400).json({ error: err.message || 'Dosya işlenemedi.' });
  } finally {
    if (req.file?.path && fs.existsSync(req.file.path)) {
      fs.unlink(req.file.path, () => {});
    }
  }
});

app.post('/api/admin/upload-payment', requireAdmin, upload.single('file'), (req, res) => {
  if (!req.file) {
    return res.status(400).json({ error: 'Dosya seçilmedi.' });
  }
  try {
    const preserveEntered = req.body?.preserveEntered === 'true' || req.body?.preserveEntered === '1';
    const periodId = req.body?.periodId ? Number(req.body.periodId) : null;
    const periodName = String(req.body?.periodName || '').trim();
    const result = importPaymentFile(req.file.path, req.file.originalname, {
      periodId,
      periodName,
      preserveEntered,
    });
    audit(req, {
      actorType: 'admin',
      actorName: 'Yönetici (Admin)',
      action: 'admin.upload_payment',
      category: 'file',
      targetType: 'period',
      targetId: result.periodId || periodId || '',
      summary: `Ödeme listesi yüklendi: ${req.file.originalname}`,
      details: { fileName: req.file.originalname, periodId, periodName, preserveEntered, ...result },
    });
    res.json({ ok: true, ...result });
  } catch (err) {
    res.status(400).json({ error: err.message || 'Ödeme dosyası işlenemedi.' });
  }
});

app.get('/api/admin/teachers', requireAdmin, (req, res) => {
  const baseUrl = getBaseUrl(req);
  const period = getPeriodById(req.query.periodId);
  const pid = period ? period.id : -1;
  const teachers = db
    .prepare(
      `SELECT t.*,
        COUNT(p.id) AS student_count,
        SUM(CASE WHEN p.entered_amount IS NOT NULL THEN 1 ELSE 0 END) AS entered_count,
        COALESCE(SUM(p.expected_amount), 0) AS total_expected,
        COALESCE(SUM(p.entered_amount), 0) AS total_entered
       FROM teachers t
       LEFT JOIN payments p ON p.teacher_id = t.id AND p.period_id = ?
       GROUP BY t.id
       ORDER BY t.name COLLATE NOCASE ASC`
    )
    .all(pid)
    .map((t) => ({
      ...t,
      qr_url: `${baseUrl}/t/${t.qr_token}`,
    }))
    .sort((a, b) => compareTr(a.name, b.name));
  res.json({ teachers, baseUrl });
});

app.post('/api/admin/teachers', requireAdmin, (req, res) => {
  const name = String(req.body?.name || '').trim();
  if (!name) {
    return res.status(400).json({ error: 'Öğretmen adı gerekli.' });
  }
  const teacher = getOrCreateTeacher(name);
  const baseUrl = getBaseUrl(req);
  audit(req, {
    actorType: 'admin',
    actorName: 'Yönetici (Admin)',
    action: 'admin.teacher_create',
    category: 'teacher',
    targetType: 'teacher',
    targetId: teacher?.id || '',
    summary: `Öğretmen eklendi: ${teacher?.name || name}`,
    details: { teacherId: teacher?.id, name: teacher?.name || name },
  });
  res.json({
    ok: true,
    teacher: { ...teacher, qr_url: `${baseUrl}/t/${teacher.qr_token}` },
  });
});

app.patch('/api/admin/teachers/:id', requireAdmin, (req, res) => {
  const id = Number(req.params.id);
  const teacher = db.prepare('SELECT * FROM teachers WHERE id = ?').get(id);
  if (!teacher) return res.status(404).json({ error: 'Öğretmen bulunamadı.' });

  if (typeof req.body?.active === 'boolean') {
    db.prepare('UPDATE teachers SET active = ? WHERE id = ?').run(req.body.active ? 1 : 0, id);
  }
  if (req.body?.name && String(req.body.name).trim()) {
    db.prepare('UPDATE teachers SET name = ? WHERE id = ?').run(String(req.body.name).trim(), id);
  }
  const updated = db.prepare('SELECT * FROM teachers WHERE id = ?').get(id);
  audit(req, {
    actorType: 'admin',
    actorName: 'Yönetici (Admin)',
    action: 'admin.teacher_update',
    category: 'teacher',
    targetType: 'teacher',
    targetId: id,
    summary: `Öğretmen güncellendi: ${updated.name} (${updated.active ? 'Aktif' : 'Pasif'})`,
    details: {
      teacherId: id,
      previousName: teacher.name,
      newName: updated.name,
      previousActive: Boolean(teacher.active),
      newActive: Boolean(updated.active),
    },
  });
  res.json({ ok: true, teacher: updated });
});

app.post('/api/admin/teachers/:id/regenerate-qr', requireAdmin, (req, res) => {
  const id = Number(req.params.id);
  const teacher = db.prepare('SELECT * FROM teachers WHERE id = ?').get(id);
  if (!teacher) return res.status(404).json({ error: 'Öğretmen bulunamadı.' });

  const newToken = generateQrToken();
  db.prepare('UPDATE teachers SET qr_token = ? WHERE id = ?').run(newToken, id);
  const baseUrl = getBaseUrl(req);
  audit(req, {
    actorType: 'admin',
    actorName: 'Yönetici (Admin)',
    action: 'admin.teacher_qr_regen',
    category: 'teacher',
    targetType: 'teacher',
    targetId: id,
    summary: `Öğretmen QR anahtarı yenilendi: ${teacher.name}`,
    details: { teacherId: id, teacherName: teacher.name },
  });
  res.json({
    ok: true,
    qr_token: newToken,
    qr_url: `${baseUrl}/t/${newToken}`,
  });
});

app.get('/api/admin/teachers/:id/qr.png', requireAdmin, async (req, res) => {
  const id = Number(req.params.id);
  const teacher = db.prepare('SELECT * FROM teachers WHERE id = ?').get(id);
  if (!teacher) return res.status(404).send('Not found');

  const baseUrl = getBaseUrl(req);
  const url = `${baseUrl}/t/${teacher.qr_token}`;
  const pngBuffer = await QRCode.toBuffer(url, {
    width: 360,
    margin: 2,
    color: { dark: '#0f172a', light: '#ffffff' },
  });
  res.setHeader('Content-Type', 'image/png');
  res.setHeader('Cache-Control', 'no-store');
  res.send(pngBuffer);
});

app.get('/api/admin/payments', requireAdmin, (req, res) => {
  const search = String(req.query.search || '').trim().toLocaleLowerCase('tr-TR');
  const teacherId = req.query.teacherId ? String(req.query.teacherId) : '';
  const status = String(req.query.status || 'all');
  const period = getPeriodById(req.query.periodId);
  const pid = period ? period.id : -1;

  let rows = db
    .prepare(
      `SELECT p.*, t.name AS teacher_name
       FROM payments p
       LEFT JOIN teachers t ON t.id = p.teacher_id
       WHERE p.period_id = ?
       ORDER BY p.sira_no ASC, p.id ASC`
    )
    .all(pid);

  if (teacherId === 'unmatched') {
    rows = rows.filter((r) => !r.teacher_id);
  } else if (teacherId) {
    const tid = Number(teacherId);
    rows = rows.filter((r) => r.teacher_id === tid);
  }

  if (status === 'entered') {
    rows = rows.filter((r) => r.entered_amount !== null && r.entered_amount !== undefined);
  } else if (status === 'pending') {
    rows = rows.filter((r) => r.entered_amount === null || r.entered_amount === undefined);
  } else if (status === 'unmatched') {
    rows = rows.filter((r) => !r.teacher_id);
  }

  if (search) {
    rows = rows.filter(
      (r) =>
        r.student_name.toLocaleLowerCase('tr-TR').includes(search) ||
        r.business_name.toLocaleLowerCase('tr-TR').includes(search) ||
        (r.teacher_name || '').toLocaleLowerCase('tr-TR').includes(search) ||
        r.tc_no.includes(search)
    );
  }

  rows.sort((a, b) => compareTr(a.student_name, b.student_name));
  res.json({ payments: rows });
});

app.patch('/api/admin/payments/:id', requireAdmin, (req, res) => {
  const id = Number(req.params.id);
  const payment = db.prepare('SELECT * FROM payments WHERE id = ?').get(id);
  if (!payment) return res.status(404).json({ error: 'Kayıt bulunamadı.' });

  if (req.body?.teacher_id !== undefined) {
    const tid = req.body.teacher_id ? Number(req.body.teacher_id) : null;
    db.prepare('UPDATE payments SET teacher_id = ?, match_method = ? WHERE id = ?').run(
      tid,
      tid ? 'manual' : 'unmatched',
      id
    );
  }

  if (req.body?.entered_amount !== undefined) {
    let val =
      req.body.entered_amount === null || req.body.entered_amount === ''
        ? null
        : Math.round(Number(req.body.entered_amount) * 100) / 100;
    const rawVal = val;
    if (val !== null) {
      const maxAllowed = Math.round(Number(payment.expected_amount || 0) * 100) / 100;
      if (val > maxAllowed) val = maxAllowed;
    }
    const dekontVal = val !== null && val > 0 ? 1 : 0;
    db.prepare('UPDATE payments SET entered_amount = ?, raw_entered_amount = ?, dekont_received = ?, updated_at = ? WHERE id = ?').run(
      val,
      rawVal,
      dekontVal,
      new Date().toISOString(),
      id
    );
  }

  const updated = db
    .prepare(
      `SELECT p.*, t.name AS teacher_name
       FROM payments p
       LEFT JOIN teachers t ON t.id = p.teacher_id
       WHERE p.id = ?`
    )
    .get(id);
  const parts = [];
  if (req.body?.teacher_id !== undefined) {
    parts.push(`Öğretmen → ${updated.teacher_name || 'Eşleşmemiş'}`);
  }
  if (req.body?.entered_amount !== undefined) {
    const lbl =
      updated.entered_amount === null
        ? 'Temizlendi (-)'
        : updated.entered_amount === 0
        ? 'Dekont Yok (0,00 ₺)'
        : `${Number(updated.entered_amount).toFixed(2)} ₺`;
    parts.push(`Tutar → ${lbl}`);
  }
  audit(req, {
    actorType: 'admin',
    actorName: 'Yönetici (Admin)',
    action: 'admin.payment_update',
    category: 'payment',
    targetType: 'payment',
    targetId: id,
    summary: `Yönetici düzenlemesi: ${payment.student_name} (${payment.business_name}) • ${parts.join(', ')}`,
    details: {
      periodId: payment.period_id,
      student: payment.student_name,
      business: payment.business_name,
      previousTeacherId: payment.teacher_id,
      newTeacherId: updated.teacher_id,
      newTeacherName: updated.teacher_name,
      previousAmount: payment.entered_amount,
      newAmount: updated.entered_amount,
    },
  });
  res.json({ ok: true, payment: updated });
});

app.get('/api/admin/reports', requireAdmin, (req, res) => {
  const baseUrl = getBaseUrl(req);
  const period = getPeriodById(req.query.periodId);
  const pid = period ? period.id : -1;
  const overallRow = db
    .prepare(
      `SELECT
        COUNT(*) AS total_students,
        SUM(CASE WHEN entered_amount IS NOT NULL THEN 1 ELSE 0 END) AS entered_count,
        SUM(CASE WHEN entered_amount IS NULL THEN 1 ELSE 0 END) AS pending_count,
        SUM(CASE WHEN entered_amount IS NOT NULL AND ABS(entered_amount - expected_amount) < 0.01 THEN 1 ELSE 0 END) AS exact_match_count,
        SUM(CASE WHEN entered_amount IS NOT NULL AND ABS(entered_amount - expected_amount) >= 0.01 THEN 1 ELSE 0 END) AS diff_count,
        SUM(CASE WHEN dekont_received = 1 THEN 1 ELSE 0 END) AS dekont_count,
        SUM(CASE WHEN teacher_id IS NULL THEN 1 ELSE 0 END) AS unmatched_count,
        COALESCE(SUM(expected_amount), 0) AS total_expected,
        COALESCE(SUM(entered_amount), 0) AS total_entered
       FROM payments
       WHERE period_id = ?`
    )
    .get(pid);

  const totalStudents = Number(overallRow.total_students || 0);
  const enteredCount = Number(overallRow.entered_count || 0);
  const completionRate = totalStudents > 0 ? Math.round((enteredCount / totalStudents) * 1000) / 10 : 0;

  const teacherRows = db
    .prepare(
      `SELECT
        t.id, t.name, t.qr_token, t.active,
        COUNT(p.id) AS total_students,
        SUM(CASE WHEN p.entered_amount IS NOT NULL THEN 1 ELSE 0 END) AS entered_count,
        SUM(CASE WHEN p.entered_amount IS NULL THEN 1 ELSE 0 END) AS pending_count,
        SUM(CASE WHEN p.dekont_received = 1 THEN 1 ELSE 0 END) AS dekont_count,
        COALESCE(SUM(p.expected_amount), 0) AS total_expected,
        COALESCE(SUM(p.entered_amount), 0) AS total_entered,
        MAX(p.updated_at) AS last_activity
       FROM teachers t
       LEFT JOIN payments p ON p.teacher_id = t.id AND p.period_id = ?
       GROUP BY t.id
       HAVING total_students > 0
       ORDER BY entered_count ASC, pending_count DESC, t.name COLLATE NOCASE ASC`
    )
    .all(pid)
    .map((t) => {
      const tot = Number(t.total_students || 0);
      const ent = Number(t.entered_count || 0);
      return {
        ...t,
        qr_url: `${baseUrl}/t/${t.qr_token}`,
        completion_rate: tot > 0 ? Math.round((ent / tot) * 1000) / 10 : 0,
      };
    })
    .sort((a, b) => compareTr(a.name, b.name));

  const teacherParticipation = {
    zero_entered: teacherRows.filter((t) => t.entered_count === 0).length,
    partial: teacherRows.filter((t) => t.entered_count > 0 && t.entered_count < t.total_students).length,
    completed: teacherRows.filter((t) => t.entered_count === t.total_students && t.total_students > 0).length,
  };

  const pendingBusinesses = db
    .prepare(
      `SELECT
        p.business_name,
        COALESCE(t.name, 'Atanmamış') AS teacher_name,
        COUNT(p.id) AS pending_students,
        COALESCE(SUM(p.expected_amount), 0) AS pending_expected
       FROM payments p
       LEFT JOIN teachers t ON t.id = p.teacher_id
       WHERE p.period_id = ? AND p.entered_amount IS NULL
       GROUP BY p.normalized_business, p.teacher_id
       ORDER BY pending_students DESC, pending_expected DESC
       LIMIT 30`
    )
    .all(pid);

  const underPayments = db
    .prepare(
      `SELECT
        p.id, p.student_name, p.business_name, p.expected_amount, p.entered_amount,
        p.dekont_received, p.teacher_note, p.updated_at,
        COALESCE(t.name, 'Atanmamış') AS teacher_name
       FROM payments p
       LEFT JOIN teachers t ON t.id = p.teacher_id
       WHERE p.period_id = ? AND p.entered_amount IS NOT NULL AND p.entered_amount < (p.expected_amount - 0.01)
       ORDER BY (p.expected_amount - p.entered_amount) DESC`
    )
    .all(pid);

  const overPayments = db
    .prepare(
      `SELECT
        p.id, p.student_name, p.business_name, p.expected_amount, p.entered_amount, p.raw_entered_amount,
        p.dekont_received, p.teacher_note, p.updated_at,
        COALESCE(t.name, 'Atanmamış') AS teacher_name
       FROM payments p
       LEFT JOIN teachers t ON t.id = p.teacher_id
       WHERE p.period_id = ? AND p.raw_entered_amount IS NOT NULL AND p.raw_entered_amount > (p.expected_amount + 0.01)
       ORDER BY (p.raw_entered_amount - p.expected_amount) DESC`
    )
    .all(pid);

  const recentUpdates = db
    .prepare(
      `SELECT
        p.student_name, p.business_name, p.expected_amount, p.entered_amount,
        p.dekont_received, p.updated_at,
        COALESCE(t.name, 'Yönetici') AS teacher_name
       FROM payments p
       LEFT JOIN teachers t ON t.id = p.updated_by_teacher_id
       WHERE p.period_id = ? AND p.updated_at IS NOT NULL
       ORDER BY p.updated_at DESC
       LIMIT 15`
    )
    .all(pid);

  pendingBusinesses.sort((a, b) => compareTr(a.business_name, b.business_name));
  underPayments.sort((a, b) => compareTr(a.student_name, b.student_name));
  overPayments.sort((a, b) => compareTr(a.student_name, b.student_name));

  res.json({
    overall: { ...overallRow, completion_rate: completionRate },
    teacherParticipation,
    teachers: teacherRows,
    pendingBusinesses,
    underPayments,
    overPayments,
    recentUpdates,
  });
});

app.get('/api/admin/export-original', requireAdmin, (req, res) => {
  const periodId = req.query.periodId ? Number(req.query.periodId) : null;
  const period = getPeriodById(periodId);
  const filePath = resolveUploadFilePath(period?.payment_file_path);
  if (!period || !filePath) {
    return res.status(404).json({ error: 'Orijinal ödeme listesi dosyası bulunamadı.' });
  }
  const origName = period.payment_file_name || 'orijinal_odeme_listesi.xls';
  audit(req, {
    actorType: 'admin',
    actorName: 'Yönetici (Admin)',
    action: 'admin.export_original',
    category: 'export',
    targetType: 'period',
    targetId: period.id,
    summary: `Orijinal ödeme listesi indirildi: ${period.name} (${origName})`,
    details: { periodId: period.id, periodName: period.name, fileName: origName },
  });
  res.setHeader('Content-Type', 'application/vnd.ms-excel');
  res.setHeader(
    'Content-Disposition',
    `attachment; filename="orijinal_odeme_listesi.xls"; filename*=UTF-8''${encodeURIComponent(origName)}`
  );
  res.sendFile(path.resolve(filePath));
});

app.get('/api/admin/export', requireAdmin, (req, res) => {
  const mode = req.query.mode === 'entered_or_expected' ? 'entered_or_expected' : 'entered_or_zero';
  const periodId = req.query.periodId ? Number(req.query.periodId) : null;
  try {
    const { buffer, downloadName } = exportUpdatedPaymentExcel({ periodId, mode });
    audit(req, {
      actorType: 'admin',
      actorName: 'Yönetici (Admin)',
      action: 'admin.export_excel',
      category: 'export',
      targetType: 'period',
      targetId: periodId || '',
      summary: `Doldurulmuş ödeme listesi indirildi: ${downloadName} (${mode === 'entered_or_expected' ? 'Girilmeyenlere Beklenen' : 'Girilmeyenlere 0'})`,
      details: { periodId, mode, downloadName },
    });
    res.setHeader('Content-Type', 'application/vnd.ms-excel');
    res.setHeader(
      'Content-Disposition',
      `attachment; filename="odeme_listesi_islenmis.xls"; filename*=UTF-8''${encodeURIComponent(downloadName)}`
    );
    res.send(buffer);
  } catch (err) {
    res.status(400).json({ error: err.message || 'Dışa aktarma başarısız.' });
  }
});

app.get('/api/admin/logs', requireAdmin, (req, res) => {
  const q = String(req.query.q || '').trim().toLocaleLowerCase('tr-TR');
  const actorType = String(req.query.actorType || '').trim();
  const category = String(req.query.category || '').trim();
  const actorName = String(req.query.actorName || '').trim();
  const dateFrom = String(req.query.dateFrom || '').trim();
  const dateTo = String(req.query.dateTo || '').trim();
  const page = Math.max(1, Number(req.query.page) || 1);
  const limit = Math.min(200, Math.max(10, Number(req.query.limit) || 50));

  const where = [];
  const params = [];

  if (actorType && actorType !== 'all') {
    where.push('actor_type = ?');
    params.push(actorType);
  }
  if (category && category !== 'all') {
    where.push('category = ?');
    params.push(category);
  }
  if (actorName && actorName !== 'all') {
    where.push('actor_name = ?');
    params.push(actorName);
  }
  if (dateFrom) {
    where.push('created_at >= ?');
    params.push(`${dateFrom}T00:00:00.000Z`);
  }
  if (dateTo) {
    where.push('created_at <= ?');
    params.push(`${dateTo}T23:59:59.999Z`);
  }

  const whereSql = where.length ? `WHERE ${where.join(' AND ')}` : '';
  let rows = db
    .prepare(`SELECT * FROM audit_logs ${whereSql} ORDER BY id DESC`)
    .all(...params);

  if (q) {
    rows = rows.filter((r) => {
      const hay = `${r.actor_name} ${r.action} ${r.summary} ${r.details} ${r.target_id} ${r.ip}`.toLocaleLowerCase('tr-TR');
      return hay.includes(q);
    });
  }

  const total = rows.length;
  const totalPages = Math.max(1, Math.ceil(total / limit));
  const safePage = Math.min(page, totalPages);
  const offset = (safePage - 1) * limit;
  const paged = rows.slice(offset, offset + limit);

  const todayPrefix = new Date().toISOString().slice(0, 10);
  const stats = db
    .prepare(
      `SELECT
        COUNT(*) AS totalCount,
        SUM(CASE WHEN created_at >= ? THEN 1 ELSE 0 END) AS todayCount,
        SUM(CASE WHEN actor_type = 'teacher' THEN 1 ELSE 0 END) AS teacherCount,
        SUM(CASE WHEN actor_type = 'admin' THEN 1 ELSE 0 END) AS adminCount
       FROM audit_logs`
    )
    .get(`${todayPrefix}T00:00:00.000Z`);

  const actors = db
    .prepare('SELECT DISTINCT actor_name FROM audit_logs ORDER BY actor_name COLLATE NOCASE ASC')
    .all()
    .map((r) => r.actor_name)
    .sort(compareTr);

  res.json({
    logs: paged,
    total,
    page: safePage,
    limit,
    totalPages,
    stats: {
      totalCount: Number(stats?.totalCount || 0),
      todayCount: Number(stats?.todayCount || 0),
      teacherCount: Number(stats?.teacherCount || 0),
      adminCount: Number(stats?.adminCount || 0),
    },
    actors,
  });
});

app.listen(PORT, '0.0.0.0', () => {
  const ips = getLanIps();
  console.log(`İşletme Ödeme Takip Sistemi çalışıyor:`);
  console.log(`  Yerel:  http://localhost:${PORT}`);
  console.log(`  Yönetim: http://localhost:${PORT}/admin`);
  for (const ip of ips) {
    console.log(`  Ağ (Mobil QR): http://${ip}:${PORT}`);
  }
});
