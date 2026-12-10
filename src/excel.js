const fs = require('node:fs');
const XLSX = require('xlsx');
const {
  db,
  normalizeTr,
  generateQrToken,
  getOrCreateTeacher,
  getSetting,
  setSetting,
  getActivePeriod,
  getPeriodById,
  maskTc,
  hashTc,
} = require('./db');

function toNumber(val) {
  if (typeof val === 'number' && Number.isFinite(val)) return val;
  if (val === null || val === undefined || val === '') return 0;
  let s = String(val).replace(/[₺\s]|TL/gi, '').trim();
  if (!s) return 0;
  if (s.includes(',') && s.includes('.')) {
    if (s.lastIndexOf(',') > s.lastIndexOf('.')) {
      s = s.replace(/\./g, '').replace(',', '.');
    } else {
      s = s.replace(/,/g, '');
    }
  } else if (s.includes(',')) {
    s = s.replace(',', '.');
  } else if (/^\d{1,3}(\.\d{3})+$/.test(s)) {
    s = s.replace(/\./g, '');
  }
  const n = Number(s);
  return Number.isFinite(n) ? n : 0;
}

function importRadGridFile(filePath, originalName = 'RadGridExport.xls', { periodId = null } = {}) {
  const wb = XLSX.readFile(filePath);
  const ws = wb.Sheets[wb.SheetNames[0]];
  const rows = XLSX.utils.sheet_to_json(ws, { header: 1, defval: '' });
  if (rows.length < 2) {
    throw new Error('Öğrenci/Öğretmen listesi boş veya geçersiz.');
  }

  const header = rows[0].map((h) => normalizeTr(h));
  const colIdx = {
    tc: header.findIndex((h) => h.includes('T.C') || h === 'TC NO' || h.includes('KİMLİK')),
    ogrId: header.findIndex((h) => h.includes('ÖĞR.ID') || h === 'OGR.ID'),
    ogrNo: header.findIndex((h) => h.includes('ÖĞR.NO') || h === 'OGR.NO'),
    name: header.findIndex((h) => h.includes('AD SOYAD')),
    sinif: header.findIndex((h) => h === 'SINIF'),
    sube: header.findIndex((h) => h === 'ŞUBE' || h === 'SUBE'),
    tel: header.findIndex((h) => h.includes('ÖĞRENCİ TEL')),
    dal: header.findIndex((h) => h === 'DAL'),
    teacher: header.findIndex((h) => h === 'ÖĞRETMEN' || h === 'OGRETMEN'),
    business: header.findIndex((h) => h === 'İŞLETME' || h === 'ISLETME'),
    businessTel: header.findIndex((h) => h.includes('İŞYERİ TEL')),
  };

  if (colIdx.name === -1 || colIdx.teacher === -1) {
    throw new Error('Dosyada "Ad Soyad" veya "Öğretmen" sütunu bulunamadı.');
  }

  db.exec('BEGIN');
  try {
    db.prepare('DELETE FROM students_radgrid').run();

    const insertStmt = db.prepare(`
      INSERT INTO students_radgrid (
        tc_masked, ogr_id, ogr_no, full_name, normalized_name,
        sinif, sube, student_tel, dal, teacher_id, teacher_name,
        business_name, normalized_business, business_tel
      ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
    `);

    let studentCount = 0;
    const teacherNames = new Set();

    for (let i = 1; i < rows.length; i++) {
      const r = rows[i];
      const fullName = String(r[colIdx.name] || '').trim();
      if (!fullName) continue;

      const teacherName = String(r[colIdx.teacher] || '').trim();
      let teacherId = null;
      if (teacherName) {
        const teacher = getOrCreateTeacher(teacherName);
        teacherId = teacher ? teacher.id : null;
        teacherNames.add(teacherName);
      }

      const businessName = colIdx.business >= 0 ? String(r[colIdx.business] || '').trim() : '';

      // KVKK: Do not store student/business phone numbers, school IDs, or unmasked TC in DB; keep ogr_no as unique key
      insertStmt.run(
        colIdx.tc >= 0 ? maskTc(String(r[colIdx.tc] || '').trim()) : '',
        '',
        colIdx.ogrNo >= 0 ? String(r[colIdx.ogrNo] || '').trim() : '',
        fullName,
        normalizeTr(fullName),
        colIdx.sinif >= 0 ? String(r[colIdx.sinif] || '').trim() : '',
        colIdx.sube >= 0 ? String(r[colIdx.sube] || '').trim() : '',
        '',
        '',
        teacherId,
        teacherName,
        businessName,
        normalizeTr(businessName),
        ''
      );
      studentCount++;
    }

    setSetting('radgrid_file_name', originalName);
    setSetting('radgrid_imported_at', new Date().toISOString());
    if (periodId) {
      db.prepare('UPDATE periods SET radgrid_file_name = ? WHERE id = ?').run(originalName, Number(periodId));
    }
    db.exec('COMMIT');

    const targetPeriodId = periodId || getActivePeriod()?.id || null;
    const rematched = targetPeriodId ? rematchPaymentsWithRadGrid(targetPeriodId) : 0;

    return {
      studentCount,
      teacherCount: teacherNames.size,
      rematched,
    };
  } catch (err) {
    db.exec('ROLLBACK');
    throw err;
  }
}

function buildRadGridLookups() {
  const radRows = db.prepare('SELECT * FROM students_radgrid').all();
  const byTcAndName = new Map();
  const byNameAndBiz = new Map();
  const byNameList = new Map();
  const byBizTeachers = new Map();

  for (const r of radRows) {
    const tc = String(r.tc_masked || '').trim();
    if (tc.length >= 4) {
      const key = `${r.normalized_name}|${tc.slice(0, 2)}|${tc.slice(-2)}`;
      byTcAndName.set(key, r);
    }
    if (r.normalized_business) {
      const nbKey = `${r.normalized_name}|${r.normalized_business}`;
      byNameAndBiz.set(nbKey, r);

      if (!byBizTeachers.has(r.normalized_business)) {
        byBizTeachers.set(r.normalized_business, new Set());
      }
      if (r.teacher_id) {
        byBizTeachers.get(r.normalized_business).add(r.teacher_id);
      }
    }
    if (!byNameList.has(r.normalized_name)) {
      byNameList.set(r.normalized_name, []);
    }
    byNameList.get(r.normalized_name).push(r);
  }

  return { byTcAndName, byNameAndBiz, byNameList, byBizTeachers };
}

function matchStudent(lookups, normName, tcNo, normBiz) {
  const tc = String(tcNo || '').trim();
  if (tc.length >= 4) {
    const key = `${normName}|${tc.slice(0, 2)}|${tc.slice(-2)}`;
    const hit = lookups.byTcAndName.get(key);
    if (hit && hit.teacher_id) {
      return { teacherId: hit.teacher_id, method: 'tc_name', sinif: hit.sinif, sube: hit.sube };
    }
  }

  if (normBiz) {
    const hit = lookups.byNameAndBiz.get(`${normName}|${normBiz}`);
    if (hit && hit.teacher_id) {
      return { teacherId: hit.teacher_id, method: 'name_business', sinif: hit.sinif, sube: hit.sube };
    }
  }

  const nameHits = lookups.byNameList.get(normName) || [];
  if (nameHits.length === 1 && nameHits[0].teacher_id) {
    return {
      teacherId: nameHits[0].teacher_id,
      method: 'name_only',
      sinif: nameHits[0].sinif,
      sube: nameHits[0].sube,
    };
  }

  if (normBiz && lookups.byBizTeachers.has(normBiz)) {
    const tSet = lookups.byBizTeachers.get(normBiz);
    if (tSet.size === 1) {
      const [onlyTeacherId] = [...tSet];
      return { teacherId: onlyTeacherId, method: 'business_inferred', sinif: '', sube: '' };
    }
  }

  return { teacherId: null, method: 'unmatched', sinif: '', sube: '' };
}

function rematchPaymentsWithRadGrid(periodId) {
  if (!periodId) return 0;
  const payments = db
    .prepare('SELECT id, normalized_name, tc_no, normalized_business, match_method FROM payments WHERE period_id = ?')
    .all(Number(periodId));
  if (payments.length === 0) return 0;

  const lookups = buildRadGridLookups();
  const upd = db.prepare(
    'UPDATE payments SET teacher_id = ?, match_method = ?, sinif = ?, sube = ? WHERE id = ?'
  );

  let matchedCount = 0;
  db.exec('BEGIN');
  try {
    for (const p of payments) {
      if (p.match_method === 'manual') continue;
      const m = matchStudent(lookups, p.normalized_name, p.tc_no, p.normalized_business);
      upd.run(m.teacherId, m.method, m.sinif || '', m.sube || '', p.id);
      if (m.teacherId) matchedCount++;
    }
    db.exec('COMMIT');
  } catch (err) {
    db.exec('ROLLBACK');
    throw err;
  }
  return matchedCount;
}

function importPaymentFile(
  filePath,
  originalName = 'Ogrenci_odeme_listesi.xls',
  { periodId = null, periodName = '', radgridFileName = '', setActive = true, preserveEntered = false } = {}
) {
  const wb = XLSX.readFile(filePath, { raw: true });
  const ws = wb.Sheets[wb.SheetNames[0]];
  const rows = XLSX.utils.sheet_to_json(ws, { header: 1, defval: '' });
  if (rows.length < 4) {
    throw new Error('Ödeme listesi dosyası boş veya geçersiz.');
  }

  const titleText = String(rows[0]?.[0] || '').trim();
  const periodMatch = titleText.match(/([A-ZÇĞİÖŞÜa-zçğıöşü]+\s*\/\s*\d{4})/);
  const detectedTitle = periodMatch ? periodMatch[1].replace(/\s+/g, ' ') : originalName.replace(/\.(xls|xlsx)$/i, '');
  const finalPeriodName = String(periodName || '').trim() || detectedTitle;

  let headerRowIdx = -1;
  for (let i = 0; i < Math.min(10, rows.length); i++) {
    const joined = rows[i].map((c) => normalizeTr(c)).join('|');
    if (joined.includes('ÖĞRENCİ ADI') || joined.includes('TC KİMLİK')) {
      headerRowIdx = i;
      break;
    }
  }
  if (headerRowIdx === -1) {
    throw new Error('Ödeme listesi başlık satırı bulunamadı.');
  }

  const header = rows[headerRowIdx].map((h) => normalizeTr(h));
  const col = {
    sira: header.findIndex((h) => h === 'SIRA'),
    business: header.findIndex((h) => h.includes('İŞLETME ADI') || h === 'İŞLETME' || h === 'ISLETME'),
    empCount: header.findIndex((h) => h.includes('ÇALIŞAN')),
    ogrNo: header.findIndex((h) => h === 'ÖĞRENCİ NO' || h === 'OGRENCI NO' || h === 'ÖĞR.NO' || h === 'OGR.NO' || h.includes('ÖĞRENCİ NUMARA')),
    tc: header.findIndex((h) => h.includes('TC KİMLİK') || h.includes('T.C') || h === 'TC NO'),
    name: header.findIndex((h) => h.includes('ÖĞRENCİ ADI') || h.includes('AD SOYAD')),
    teacher: header.findIndex((h) => h === 'ÖĞRETMEN' || h === 'OGRETMEN' || h.includes('ÖĞRETMEN ADI')),
    sinif: header.findIndex((h) => h === 'SINIF'),
    sube: header.findIndex((h) => h === 'ŞUBE' || h === 'SUBE'),
    paidDays: header.findIndex((h) => h.includes('TOPLAM GÜN')),
    absentDays: header.findIndex((h) => h.includes('DEVAMSIZ')),
    pastPay: header.findIndex((h) => h.includes('GEÇMİŞ DÖNEM')),
    expected: header.findIndex(
      (h) => h.includes('TOPLAM TUTAR') || h.includes('ÖDEME YAPILACAK TUTAR') || h.includes('ÖDENECEK TUTAR') || h === 'TUTAR'
    ),
    entered: header.findIndex((h) => h === 'ÖDENEN TUTAR' || h === 'ODENEN TUTAR'),
  };

  if (col.name === -1 || col.expected === -1) {
    throw new Error('Ödeme listesinde gerekli sütunlar (Öğrenci Adı Soyadı / Toplam Tutar) bulunamadı.');
  }

  const lookups = buildRadGridLookups();

  db.exec('BEGIN');
  try {
    let targetPeriodId = periodId ? Number(periodId) : null;
    const preservedByTc = new Map();

    if (targetPeriodId) {
      if (preserveEntered) {
        const prev = db
          .prepare(
            'SELECT tc_no, tc_hash, entered_amount, dekont_received, teacher_note, updated_at, updated_by_teacher_id FROM payments WHERE period_id = ? AND (entered_amount IS NOT NULL OR dekont_received = 1)'
          )
          .all(targetPeriodId);
        for (const p of prev) {
          const key = p.tc_hash || p.tc_no;
          if (key) preservedByTc.set(String(key).trim(), p);
        }
      }
      db.prepare('DELETE FROM payments WHERE period_id = ?').run(targetPeriodId);
    } else {
      if (setActive) {
        db.prepare('UPDATE periods SET is_active = 0').run();
      }
      const pInfo = db
        .prepare(
          `INSERT INTO periods (name, radgrid_file_name, payment_file_name, payment_file_path, expected_col_index, is_active, created_at)
           VALUES (?, ?, ?, ?, ?, ?, ?)`
        )
        .run(
          finalPeriodName,
          radgridFileName || getSetting('radgrid_file_name', ''),
          originalName,
          filePath,
          col.expected,
          setActive ? 1 : 0,
          new Date().toISOString()
        );
      targetPeriodId = Number(pInfo.lastInsertRowid);
    }

    const insertStmt = db.prepare(`
      INSERT INTO payments (
        period_id, excel_row, sira_no, business_name, normalized_business, employee_count,
        tc_no, tc_hash, student_name, normalized_name, paid_days, absent_days,
        past_period_payment, expected_amount, entered_amount, dekont_received,
        teacher_note, teacher_id, match_method, sinif, sube, updated_at, updated_by_teacher_id
      ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
    `);

    let totalRows = 0;
    let matchedCount = 0;
    let totalRowExcelIdx = null;

    for (let i = headerRowIdx + 1; i < rows.length; i++) {
      const r = rows[i];
      const rowText = r.map((c) => String(c || '')).join(' ').toLocaleLowerCase('tr-TR');
      if (rowText.includes('genel toplam')) {
        totalRowExcelIdx = i + 1;
        continue;
      }

      const studentName = String(r[col.name] || '').trim();
      const siraVal = col.sira >= 0 ? r[col.sira] : '';
      if (!studentName) continue;

      const businessName = col.business >= 0 ? String(r[col.business] || '').trim() : '';
      const ogrNo = col.ogrNo >= 0 ? String(r[col.ogrNo] || '').trim() : '';
      const tcNo = col.tc >= 0 ? String(r[col.tc] || '').trim() : '';
      const normName = normalizeTr(studentName);
      const normBiz = normalizeTr(businessName);
      const studentKeyDisplay = ogrNo || maskTc(tcNo);
      const studentKeyHash = ogrNo
        ? `ogr:${ogrNo}`
        : tcNo
          ? hashTc(tcNo)
          : `biz:${normBiz}|stu:${normName}`;

      let m;
      const directTeacherName = col.teacher >= 0 ? String(r[col.teacher] || '').trim() : '';
      if (directTeacherName) {
        const tObj = getOrCreateTeacher(directTeacherName);
        m = {
          teacherId: tObj ? tObj.id : null,
          method: tObj ? 'excel_direct' : 'unmatched',
          sinif: col.sinif >= 0 ? String(r[col.sinif] || '').trim() : '',
          sube: col.sube >= 0 ? String(r[col.sube] || '').trim() : '',
        };
      } else {
        m = matchStudent(lookups, normName, tcNo, normBiz);
      }
      if (m.teacherId) matchedCount++;

      const prev = preservedByTc.get(studentKeyHash) || preservedByTc.get(studentKeyDisplay);
      const expectedAmt = Math.round(toNumber(r[col.expected]) * 100) / 100;

      let initialEntered = null;
      let initialDekont = 0;
      if (prev) {
        initialEntered = prev.entered_amount;
        initialDekont = prev.dekont_received;
      } else if (col.entered >= 0 && r[col.entered] !== '' && r[col.entered] !== null && r[col.entered] !== undefined) {
        let parsedEnt = Math.round(toNumber(r[col.entered]) * 100) / 100;
        if (parsedEnt > expectedAmt) parsedEnt = expectedAmt;
        if (parsedEnt >= 0) {
          initialEntered = parsedEnt;
          initialDekont = parsedEnt > 0 ? 1 : 0;
        }
      }

      insertStmt.run(
        targetPeriodId,
        i + 1,
        Number(siraVal) || totalRows + 1,
        businessName,
        normBiz,
        col.empCount >= 0 ? Number(r[col.empCount]) || 0 : 0,
        studentKeyDisplay,
        studentKeyHash,
        studentName,
        normName,
        col.paidDays >= 0 ? Number(r[col.paidDays]) || 0 : 0,
        col.absentDays >= 0 ? Number(r[col.absentDays]) || 0 : 0,
        col.pastPay >= 0 ? toNumber(r[col.pastPay]) : 0,
        expectedAmt,
        initialEntered,
        initialDekont,
        prev ? prev.teacher_note : '',
        m.teacherId,
        m.method,
        m.sinif || '',
        m.sube || '',
        prev ? prev.updated_at : null,
        prev ? prev.updated_by_teacher_id : null
      );
      totalRows++;
    }

    db.prepare(
      `UPDATE periods
       SET payment_file_path = ?, payment_file_name = ?, expected_col_index = ?, entered_col_index = ?, total_row_excel_idx = ?,
           radgrid_file_name = COALESCE(NULLIF(?, ''), radgrid_file_name)
       WHERE id = ?`
    ).run(
      filePath,
      originalName,
      col.expected,
      col.entered >= 0 ? col.entered : null,
      totalRowExcelIdx,
      radgridFileName,
      targetPeriodId
    );

    setSetting('period_title', finalPeriodName);
    db.exec('COMMIT');

    return {
      periodId: targetPeriodId,
      totalRows,
      matchedCount,
      unmatchedCount: totalRows - matchedCount,
      periodTitle: finalPeriodName,
    };
  } catch (err) {
    db.exec('ROLLBACK');
    throw err;
  }
}

function importBothFiles({
  radgridPath,
  radgridName,
  paymentPath,
  paymentName,
  periodName = '',
  setActive = true,
}) {
  const radResult = importRadGridFile(radgridPath, radgridName);
  const payResult = importPaymentFile(paymentPath, paymentName, {
    periodName,
    radgridFileName: radgridName,
    setActive,
  });
  return {
    ...payResult,
    radgridStudentCount: radResult.studentCount,
    teacherCount: radResult.teacherCount,
  };
}

function exportUpdatedPaymentExcel({ periodId = null, mode = 'entered_or_zero' } = {}) {
  const period = getPeriodById(periodId);
  if (!period || !period.payment_file_path || !fs.existsSync(period.payment_file_path)) {
    throw new Error('Seçili dönem için ödeme listesi dosyası bulunamadı.');
  }

  const wb = XLSX.readFile(period.payment_file_path, { raw: true });
  const sheetName = wb.SheetNames[0];
  const ws = wb.Sheets[sheetName];

  const colIdx =
    period.entered_col_index !== null && period.entered_col_index !== undefined
      ? Number(period.entered_col_index)
      : Number(period.expected_col_index ?? 9);
  const colLetter = XLSX.utils.encode_col(colIdx);

  const payments = db
    .prepare('SELECT excel_row, expected_amount, entered_amount FROM payments WHERE period_id = ? ORDER BY excel_row ASC')
    .all(period.id);

  let grandTotal = 0;
  for (const p of payments) {
    let val = 0;
    if (mode === 'entered_or_expected') {
      val =
        p.entered_amount !== null && p.entered_amount !== undefined
          ? Number(p.entered_amount)
          : Number(p.expected_amount || 0);
    } else {
      val = p.entered_amount !== null && p.entered_amount !== undefined ? Number(p.entered_amount) : 0;
    }
    val = Math.round(val * 100) / 100;
    grandTotal += val;

    const cellAddr = `${colLetter}${p.excel_row}`;
    if (!ws[cellAddr]) {
      ws[cellAddr] = { t: 'n', v: val };
    } else {
      ws[cellAddr].t = 'n';
      ws[cellAddr].v = val;
      delete ws[cellAddr].w;
    }
  }

  if (period.total_row_excel_idx) {
    const totalCellAddr = `${colLetter}${period.total_row_excel_idx}`;
    const roundedTotal = Math.round(grandTotal * 100) / 100;
    const formattedTotal = roundedTotal.toLocaleString('tr-TR', {
      minimumFractionDigits: 2,
      maximumFractionDigits: 2,
    });
    if (!ws[totalCellAddr]) {
      ws[totalCellAddr] = { t: 's', v: formattedTotal };
    } else {
      ws[totalCellAddr].t = 's';
      ws[totalCellAddr].v = formattedTotal;
      delete ws[totalCellAddr].w;
    }
  }

  const buffer = XLSX.write(wb, { type: 'buffer', bookType: 'biff8' });
  const origName = period.payment_file_name || 'Ogrenci_odeme_listesi.xls';
  const baseName = origName.replace(/\.(xls|xlsx)$/i, '');
  const downloadName = `${baseName}_islenmis.xls`;

  return { buffer, downloadName, grandTotal, period };
}

function generateSingleTemplateExcel() {
  const aoa = [
    ['Çorum Mesleki Eğitim Merkezi - ARALIK / 2026 - ÖĞRENCİ ÖDEME LİSTESİ', '', '', '', '', '', ''],
    ['', '', '', '', '', '', ''],
    ['Sıra', 'İşletme Adı', 'Öğrenci No', 'Öğrenci Adı Soyadı', 'Öğretmen', 'Ödeme Yapılacak Tutar', 'Ödenen Tutar'],
    [1, 'ÖRNEK OTOMOTİV SERVİSİ', 24429, 'Ali YILMAZ', 'Ahmet BAYRAK', 8422.65, ''],
    [2, 'ÖRNEK MAKİNA SANAYİ', 24365, 'Mehmet DEMİR', 'Ahmet BAYRAK', 14037.75, ''],
  ];

  const wb = XLSX.utils.book_new();
  const ws = XLSX.utils.aoa_to_sheet(aoa);
  ws['!merges'] = [
    { s: { c: 0, r: 0 }, e: { c: 6, r: 0 } },
    { s: { c: 0, r: 1 }, e: { c: 6, r: 1 } },
  ];
  ws['!cols'] = [
    { wch: 6 },
    { wch: 32 },
    { wch: 14 },
    { wch: 24 },
    { wch: 22 },
    { wch: 22 },
    { wch: 16 },
  ];
  XLSX.utils.book_append_sheet(wb, ws, 'Öğrenci Ödeme Listesi');
  return XLSX.write(wb, { type: 'buffer', bookType: 'biff8' });
}

function importTeacherKeysFile(filePath, originalName = 'Ogretmen_Anahtarlari.xls') {
  const wb = XLSX.readFile(filePath, { raw: true });
  const ws = wb.Sheets[wb.SheetNames[0]];
  const rows = XLSX.utils.sheet_to_json(ws, { header: 1, defval: '' });
  if (rows.length < 2) {
    throw new Error('Öğretmen anahtar tablosu boş veya geçersiz.');
  }

  let headerIdx = -1;
  let colName = -1;
  let colKey = -1;

  for (let i = 0; i < Math.min(5, rows.length); i++) {
    const h = rows[i].map((c) => normalizeTr(c));
    const nIdx = h.findIndex((x) => x === 'ÖĞRETMEN' || x === 'OGRETMEN' || x.includes('ÖĞRETMEN ADI') || x.includes('AD SOYAD'));
    const kIdx = h.findIndex(
      (x) => x.includes('ANAHTAR') || x === 'KEY' || x === 'TOKEN' || x === 'KOD' || x.includes('QR') || x.includes('ŞİFRE')
    );
    if (nIdx >= 0 && kIdx >= 0) {
      headerIdx = i;
      colName = nIdx;
      colKey = kIdx;
      break;
    }
  }

  if (headerIdx === -1) {
    throw new Error('Tabloda "Öğretmen" ve "Anahtar" sütunları bulunamadı.');
  }

  const now = new Date().toISOString();
  let created = 0;
  let updated = 0;

  db.exec('BEGIN');
  try {
    for (let i = headerIdx + 1; i < rows.length; i++) {
      const r = rows[i];
      const name = String(r[colName] || '').trim();
      if (!name) continue;
      const norm = normalizeTr(name);
      const rawKey = String(r[colKey] || '').trim();
      const token = rawKey || generateQrToken();

      // Check if another teacher already holds this token
      const tokenOwner = db.prepare('SELECT id, normalized_name FROM teachers WHERE qr_token = ?').get(token);
      if (tokenOwner && tokenOwner.normalized_name !== norm) {
        throw new Error(`"${token}" anahtarı birden fazla öğretmene verilmiş. Her öğretmenin anahtarı benzersiz olmalıdır.`);
      }

      const existing = db.prepare('SELECT id FROM teachers WHERE normalized_name = ?').get(norm);
      if (existing) {
        db.prepare('UPDATE teachers SET name = ?, qr_token = ?, active = 1 WHERE id = ?').run(name, token, existing.id);
        updated++;
      } else {
        db.prepare(
          'INSERT INTO teachers (name, normalized_name, qr_token, active, created_at) VALUES (?, ?, ?, 1, ?)'
        ).run(name, norm, token, now);
        created++;
      }
    }

    setSetting('teacher_keys_file_name', originalName);
    setSetting('teacher_keys_imported_at', now);
    db.exec('COMMIT');

    return { created, updated, total: created + updated };
  } catch (err) {
    db.exec('ROLLBACK');
    throw err;
  }
}

function generateTeacherKeysTemplateExcel() {
  const aoa = [
    ['Öğretmen', 'Anahtar'],
    ['Ahmet BAYRAK', 'ahmet-2026-key1'],
    ['Mustafa GEDİK', 'mustafa-2026-key2'],
  ];
  const wb = XLSX.utils.book_new();
  const ws = XLSX.utils.aoa_to_sheet(aoa);
  ws['!cols'] = [{ wch: 26 }, { wch: 26 }];
  XLSX.utils.book_append_sheet(wb, ws, 'Öğretmen Anahtarları');
  return XLSX.write(wb, { type: 'buffer', bookType: 'biff8' });
}

module.exports = {
  importRadGridFile,
  importPaymentFile,
  importBothFiles,
  rematchPaymentsWithRadGrid,
  exportUpdatedPaymentExcel,
  generateSingleTemplateExcel,
  importTeacherKeysFile,
  generateTeacherKeysTemplateExcel,
};
