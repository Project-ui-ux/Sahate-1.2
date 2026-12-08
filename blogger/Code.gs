/* ==========================================================================
   SAHATE — Backend Google Apps Script (Produksi & Rekap Otomatis)
   Database : Google Spreadsheet (JSON di Data_Produksi + tabel siap-baca)
   API      : Web App (doGet JSON / JSONP, doPost JSON)
   ========================================================================== */

var CFG = {
  TOKEN: 'sahate-2026',          // Samakan dengan token di aplikasi
  DB_SHEET: 'Database',
  TRIAL_DB_SHEET: 'Database_Uji_Coba',
  CHUNK_SIZE: 40000,
  MAX_BYTES: 6 * 1024 * 1024
};

/* --------------------------------------------------------------------------
 * Entry point
 * ------------------------------------------------------------------------ */
function doGet(e) {
  if (!e) setup();
  return handle_(e, false);
}

function doPost(e) {
  return handle_(e, true);
}

function handle_(e, isPost) {
  var params = (e && e.parameter) || {};
  var callback = params.callback || '';
  var body = {};

  if (isPost) {
    try {
      body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    } catch (err) {
      return output_({ ok: false, error: 'Format permintaan tidak valid.' }, callback);
    }
  }

  var action = String(body.action || params.action || 'ping').toLowerCase();
  var token = String(body.token || params.token || '');
  var environment = normalizeEnvironment_(body.environment || params.environment);

  if (!isValidCallback_(callback)) callback = '';

  var result;
  try {
    if (CFG.TOKEN && token !== CFG.TOKEN) {
      result = { ok: false, error: 'Token API tidak valid. Samakan dengan TOKEN di Code.gs.' };
    } else if (action === 'ping') {
      result = ping_(environment);
    } else if (action === 'load') {
      result = load_(environment);
    } else if (action === 'save') {
      result = save_(body, environment);
    } else {
      result = { ok: false, error: 'Aksi tidak dikenal: ' + action };
    }
  } catch (err) {
    result = { ok: false, error: 'Kesalahan server: ' + (err && err.message ? err.message : err) };
  }

  return output_(result, callback);
}

function output_(result, callback) {
  var json = JSON.stringify(result);
  if (callback) {
    return ContentService
      .createTextOutput(callback + '(' + json + ');')
      .setMimeType(ContentService.MimeType.JAVASCRIPT);
  }
  return ContentService
    .createTextOutput(json)
    .setMimeType(ContentService.MimeType.JSON);
}

function isValidCallback_(name) {
  return /^[A-Za-z_$][A-Za-z0-9_$]*(\.[A-Za-z_$][A-Za-z0-9_$]*)*$/.test(String(name || ''));
}

/* --------------------------------------------------------------------------
 * API
 * ------------------------------------------------------------------------ */
function normalizeEnvironment_(value) {
  return String(value || '').toLowerCase() === 'trial' ? 'trial' : 'production';
}

function ping_(environment) {
  var meta = readMeta_(environment);
  return {
    ok: true,
    app: 'SAHATE',
    version: '1.0',
    revision: Number(meta.revision || 0),
    updatedAt: meta.updatedAt || null,
    environment: environment,
    time: new Date().toISOString()
  };
}

function load_(environment) {
  var text = readChunks_(environment);
  var db = null;
  if (text) {
    try {
      db = JSON.parse(text);
    } catch (err) {
      throw new Error('Data tersimpan rusak (JSON tidak valid).');
    }
  }
  var meta = readMeta_(environment);
  return {
    ok: true,
    app: 'SAHATE',
    db: db,
    revision: Number(meta.revision || 0),
    updatedAt: meta.updatedAt || null,
    environment: environment
  };
}

function save_(body, environment) {
  var db = body.db;
  if (!db || typeof db !== 'object' || !Array.isArray(db.users) || !Array.isArray(db.patients)) {
    throw new Error('Struktur database tidak valid.');
  }

  var text = JSON.stringify(db);
  if (text.length > CFG.MAX_BYTES) {
    throw new Error('Ukuran database melebihi batas ' + Math.round(CFG.MAX_BYTES / 1024 / 1024) + ' MB.');
  }

  var lock = LockService.getScriptLock();
  if (!lock.tryLock(25000)) {
    throw new Error('Server sedang menulis data. Silakan coba lagi.');
  }

  try {
    var meta = readMeta_(environment);
    var currentRev = Number(meta.revision || 0);
    if (body.baseRevision !== undefined && body.baseRevision !== null && Number(body.baseRevision) !== currentRev) {
      return {
        ok: false,
        conflict: true,
        revision: currentRev,
        environment: environment,
        error: 'Data di server lebih baru (revisi ' + currentRev + '). Memuat ulang data terbaru.'
      };
    }
    var revision = currentRev + 1;
    var updatedAt = new Date().toISOString();
    writeChunks_(text, environment);
    writeMeta_(revision, updatedAt, body.client || '', environment);
    syncReadableSheets_(db, environment, updatedAt);
    return {
      ok: true,
      revision: revision,
      updatedAt: updatedAt,
      bytes: text.length,
      environment: environment
    };
  } finally {
    lock.releaseLock();
  }
}

/* --------------------------------------------------------------------------
 * Spreadsheet helpers & formatting
 * ------------------------------------------------------------------------ */
function styleDatabaseSheet_(sheet) {
  var lastRow = Math.max(sheet.getLastRow(), 4);
  sheet.setFrozenRows(1);
  sheet.setRowHeight(1, 30);

  sheet.getRange(1, 1, 1, 2)
    .setBackground('#073763').setFontColor('#ffffff').setFontWeight('bold')
    .setHorizontalAlignment('center').setVerticalAlignment('middle');
  sheet.getRange(1, 4, 1, 2)
    .setBackground('#073763').setFontColor('#ffffff').setFontWeight('bold')
    .setHorizontalAlignment('center').setVerticalAlignment('middle');

  sheet.getRange(1, 1, 4, 2)
    .setBorder(true, true, true, true, true, true, '#dbe7f0', SpreadsheetApp.BorderStyle.SOLID)
    .setVerticalAlignment('middle').setWrapStrategy(SpreadsheetApp.WrapStrategy.CLIP);
  sheet.getRange(1, 4, lastRow, 2)
    .setBorder(true, true, true, true, true, true, '#dbe7f0', SpreadsheetApp.BorderStyle.SOLID)
    .setVerticalAlignment('middle').setWrapStrategy(SpreadsheetApp.WrapStrategy.CLIP);

  sheet.setColumnWidth(1, 130);
  sheet.setColumnWidth(2, 240);
  sheet.setColumnWidth(3, 30);
  sheet.setColumnWidth(4, 90);
  sheet.setColumnWidth(5, 500);
}

function ensureDbSheet_(environment) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) throw new Error('Spreadsheet tidak ditemukan. Jalankan script dari Google Sheets.');

  environment = normalizeEnvironment_(environment);
  var dbName = environment === 'trial' ? CFG.TRIAL_DB_SHEET : CFG.DB_SHEET;
  var sheet = ss.getSheetByName(dbName);

  if (!sheet) {
    sheet = ss.insertSheet(dbName);
    sheet.getRange(1, 1, 4, 2).setValues([
      ['key', 'value'],
      ['revision', 0],
      ['updatedAt', ''],
      ['client', '']
    ]);
    sheet.getRange(1, 4, 1, 2).setValues([['chunk', 'content']]);

    // Migrasi otomatis dari Data_Produksi & Meta_Produksi lama bila ada
    if (environment === 'production') {
      var oldMeta = ss.getSheetByName('Meta_Produksi');
      var oldData = ss.getSheetByName('Data_Produksi');
      if (oldMeta && oldMeta.getLastRow() >= 2) {
        sheet.getRange(1, 1, Math.min(4, oldMeta.getLastRow()), 2).setValues(
          oldMeta.getRange(1, 1, Math.min(4, oldMeta.getLastRow()), 2).getValues()
        );
      }
      if (oldData && oldData.getLastRow() >= 2) {
        var oldRows = oldData.getRange(2, 1, oldData.getLastRow() - 1, 2).getValues();
        sheet.getRange(2, 4, oldRows.length, 2).setValues(oldRows);
      }
    }
    styleDatabaseSheet_(sheet);
  }

  if (environment === 'production' && (!ss.getSheetByName('Rekap') || !ss.getSheetByName('Akun') || !ss.getSheetByName('Pasien'))) {
    syncReadableSheets_(emptyDb_(), 'production', '');
  }

  return sheet;
}

function emptyDb_() {
  return {
    users: [], patients: [], health: {}, readings: [], meds: [], medLogs: [],
    reminders: [], selfLogs: {}, screenings: [], eduLogs: [], followups: [],
    nursing: [], activity: {}
  };
}

function readChunks_(environment) {
  var sheet = ensureDbSheet_(environment);
  var last = sheet.getLastRow();
  if (last < 2) return '';

  var values = sheet.getRange(2, 4, last - 1, 2).getValues().filter(function (row) {
    return row[0] !== '' && row[0] !== null;
  });
  values.sort(function (a, b) { return Number(a[0]) - Number(b[0]); });
  return values.map(function (row) { return String(row[1] == null ? '' : row[1]); }).join('');
}

function writeChunks_(text, environment) {
  var sheet = ensureDbSheet_(environment);
  var last = sheet.getLastRow();
  if (last > 1) sheet.getRange(2, 4, last - 1, 2).clearContent();

  var rows = [];
  for (var i = 0; i < text.length; i += CFG.CHUNK_SIZE) {
    rows.push([rows.length + 1, text.slice(i, i + CFG.CHUNK_SIZE)]);
  }
  if (rows.length) sheet.getRange(2, 4, rows.length, 2).setValues(rows);
}

function readMeta_(environment) {
  var sheet = ensureDbSheet_(environment);
  var values = sheet.getRange(1, 1, 4, 2).getValues();
  var meta = {};
  for (var i = 1; i < values.length; i++) {
    if (values[i][0]) meta[String(values[i][0])] = values[i][1];
  }
  return meta;
}

function writeMeta_(revision, updatedAt, client, environment) {
  var sheet = ensureDbSheet_(environment);
  sheet.getRange(1, 1, 4, 2).setValues([
    ['key', 'value'],
    ['revision', revision],
    ['updatedAt', updatedAt],
    ['client', client || '']
  ]);
}

function writeTableSheet_(ss, name, headers, rows, fullFormat) {
  var sheet = ss.getSheetByName(name);
  var isNew = !sheet;
  if (isNew) sheet = ss.insertSheet(name);
  var allRows = [headers].concat(rows);
  var lastRow = sheet.getLastRow();
  var lastCol = sheet.getLastColumn();

  // Lewati sheet yang sudah kosong ber-header agar simpan realtime jauh lebih cepat
  if (!isNew && !fullFormat && rows.length === 0 && lastRow === 1 && lastCol >= headers.length) {
    return;
  }

  if (lastRow > allRows.length && lastCol > 0) {
    sheet.getRange(allRows.length + 1, 1, lastRow - allRows.length, lastCol).clearContent().clearFormat();
  }
  sheet.getRange(1, 1, allRows.length, headers.length).setValues(allRows);

  if (isNew || fullFormat || lastRow === 0) {
    sheet.setFrozenRows(1);
    sheet.setRowHeight(1, 32);
    sheet.getRange(1, 1, 1, headers.length)
      .setBackground('#073763')
      .setFontColor('#ffffff')
      .setFontWeight('bold')
      .setHorizontalAlignment('center')
      .setVerticalAlignment('middle');
  }

  if (rows.length > 0) {
    var bgs = [];
    for (var r = 0; r < rows.length; r++) {
      var bg = (r % 2 === 1) ? '#f7fbfe' : '#ffffff';
      var rowBg = [];
      for (var c = 0; c < headers.length; c++) rowBg.push(bg);
      bgs.push(rowBg);
    }
    sheet.getRange(2, 1, rows.length, headers.length)
      .setBackgrounds(bgs)
      .setFontColor('#1e293b')
      .setFontWeight('normal')
      .setVerticalAlignment('middle')
      .setWrapStrategy(SpreadsheetApp.WrapStrategy.WRAP);
  }

  sheet.getRange(1, 1, allRows.length, headers.length)
    .setBorder(true, true, true, true, true, true, '#dbe7f0', SpreadsheetApp.BorderStyle.SOLID);

  if (isNew || fullFormat) {
    sheet.autoResizeColumns(1, headers.length);
    for (var col = 1; col <= headers.length; col++) {
      var w = sheet.getColumnWidth(col);
      if (w < 110) sheet.setColumnWidth(col, 110);
      else if (w > 300) sheet.setColumnWidth(col, 300);
    }
  }
}

function classifyBP_(sys, dia) {
  var s = Number(sys), d = Number(dia);
  if (!s || !d) return '—';
  if (s > 180 || d > 120) return 'Sangat Tinggi';
  if (s >= 140 || d >= 90) return 'Hipertensi Tahap 2';
  if (s >= 130 || d >= 80) return 'Hipertensi Tahap 1';
  if (s >= 120) return 'Meningkat';
  if (s < 90 || d < 60) return 'Tekanan Darah Rendah';
  return 'Normal';
}

function writeRekapSheet_(ss, name, db, updatedAt) {
  var sheet = ss.getSheetByName(name);
  if (!sheet) sheet = ss.insertSheet(name);
  sheet.clearContents();
  sheet.clearFormats();

  var users = db.users || [];
  var patients = db.patients || [];
  var readings = db.readings || [];
  var meds = db.meds || [];
  var medLogs = db.medLogs || [];
  var screenings = db.screenings || [];
  var followups = db.followups || [];
  var nursing = db.nursing || [];

  var countByRole = { pasien: 0, kader: 0, perawat: 0 };
  users.forEach(function (u) {
    if (countByRole[u.role] !== undefined) countByRole[u.role]++;
  });

  var highBP = readings.filter(function (r) {
    return Number(r.systolic) >= 140 || Number(r.diastolic) >= 90;
  }).length;

  var fuDone = followups.filter(function (f) { return f.status === 'selesai'; }).length;
  var fuPending = followups.filter(function (f) { return f.status === 'pending'; }).length;
  var fuFail = followups.filter(function (f) { return f.status === 'tidak_selesai'; }).length;

  var preCount = screenings.filter(function (s) { return s.phase === 'pre'; }).length;
  var postCount = screenings.filter(function (s) { return s.phase === 'post'; }).length;

  var summaryRows = [
    ['Ringkasan SAHATE', 'Nilai'],
    ['Total Akun Terdaftar', users.length + ' (Pasien: ' + countByRole.pasien + ', Kader: ' + countByRole.kader + ', Perawat: ' + countByRole.perawat + ')'],
    ['Total Pasien', patients.length],
    ['Total Pengukuran TD', readings.length + ' (TD Tinggi >=140/90: ' + highBP + ')'],
    ['Total Obat Aktif / Log Minum', meds.length + ' obat / ' + medLogs.length + ' log'],
    ['Total Skrining', screenings.length + ' (Pre: ' + preCount + ', Post: ' + postCount + ')'],
    ['Total Tindak Lanjut', followups.length + ' (Selesai: ' + fuDone + ', Belum: ' + fuPending + ', Tidak selesai: ' + fuFail + ')'],
    ['Total Asuhan Keperawatan', nursing.length],
    ['Terakhir Diperbarui', updatedAt || '—']
  ];

  sheet.getRange(1, 1, summaryRows.length, 2).setValues(summaryRows);
  sheet.getRange(1, 1, 1, 2)
    .setBackground('#073763').setFontColor('#ffffff').setFontWeight('bold').setHorizontalAlignment('center');
  sheet.getRange(2, 1, summaryRows.length - 1, 1).setFontWeight('bold').setBackground('#f7fbfe');
  sheet.getRange(1, 1, summaryRows.length, 2)
    .setBorder(true, true, true, true, true, true, '#dbe7f0', SpreadsheetApp.BorderStyle.SOLID)
    .setVerticalAlignment('middle');

  var startRow = summaryRows.length + 2;
  var pHeaders = [
    'ID Pasien', 'Nama Pasien', 'Usia', 'Wilayah', 'TD Terakhir',
    'Tanggal TD', 'Kategori TD', 'Jml Pengukuran', 'Jml Obat',
    'Pengetahuan (Pre/Post)', 'Kepatuhan (Pre/Post)', 'Self-Mgmt (Pre/Post)',
    'Tindak Lanjut (Selesai/Total)', 'Asuhan Keperawatan'
  ];

  var readingsByPt = {};
  readings.forEach(function (r) {
    if (!readingsByPt[r.patientId]) readingsByPt[r.patientId] = [];
    readingsByPt[r.patientId].push(r);
  });

  function lastScr(ptId, type, phase) {
    var list = screenings.filter(function (s) {
      return s.patientId === ptId && s.type === type && s.phase === phase;
    });
    if (!list.length) return '—';
    var last = list[list.length - 1];
    return (last.percent != null ? last.percent + '%' : last.score);
  }

  var pRows = patients.map(function (p) {
    var rs = (readingsByPt[p.id] || []).slice().sort(function (a, b) {
      return String((a.date || '') + (a.time || '')).localeCompare(String((b.date || '') + (b.time || '')));
    });
    var latest = rs.length ? rs[rs.length - 1] : null;
    var ptMeds = meds.filter(function (m) { return m.patientId === p.id; }).length;
    var ptFu = followups.filter(function (f) { return f.patientId === p.id; });
    var ptFuDone = ptFu.filter(function (f) { return f.status === 'selesai'; }).length;
    var ptNs = nursing.filter(function (n) { return n.patientId === p.id; }).length;

    return [
      p.id || '', p.name || '', p.age || '', p.region || '',
      latest ? (latest.systolic + '/' + latest.diastolic) : '—',
      latest ? (latest.date || '') : '—',
      latest ? classifyBP_(latest.systolic, latest.diastolic) : '—',
      rs.length, ptMeds,
      lastScr(p.id, 'knowledge', 'pre') + ' / ' + lastScr(p.id, 'knowledge', 'post'),
      lastScr(p.id, 'adherence', 'pre') + ' / ' + lastScr(p.id, 'adherence', 'post'),
      lastScr(p.id, 'self', 'pre') + ' / ' + lastScr(p.id, 'self', 'post'),
      ptFuDone + '/' + ptFu.length,
      ptNs
    ];
  });

  var tableRows = [pHeaders].concat(pRows);
  sheet.getRange(startRow, 1, tableRows.length, pHeaders.length).setValues(tableRows);
  sheet.setRowHeight(startRow, 32);
  sheet.getRange(startRow, 1, 1, pHeaders.length)
    .setBackground('#073763').setFontColor('#ffffff').setFontWeight('bold')
    .setHorizontalAlignment('center').setVerticalAlignment('middle');

  if (pRows.length > 0) {
    var bgs = [];
    for (var i = 0; i < pRows.length; i++) {
      var bg = (i % 2 === 1) ? '#f7fbfe' : '#ffffff';
      var rowBg = [];
      for (var c = 0; c < pHeaders.length; c++) rowBg.push(bg);
      bgs.push(rowBg);
    }
    sheet.getRange(startRow + 1, 1, pRows.length, pHeaders.length)
      .setBackgrounds(bgs).setFontColor('#1e293b').setVerticalAlignment('middle');
  }

  sheet.getRange(startRow, 1, tableRows.length, pHeaders.length)
    .setBorder(true, true, true, true, true, true, '#dbe7f0', SpreadsheetApp.BorderStyle.SOLID);

  sheet.autoResizeColumns(1, pHeaders.length);
  for (var col = 1; col <= pHeaders.length; col++) {
    var w = sheet.getColumnWidth(col);
    if (w < 110) sheet.setColumnWidth(col, 110);
    else if (w > 280) sheet.setColumnWidth(col, 280);
  }
}

/* --------------------------------------------------------------------------
 * Sinkronisasi seluruh tabel fitur web SAHATE
 * ------------------------------------------------------------------------ */
function syncReadableSheets_(db, environment, updatedAt) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss || !db) return;
  var suffix = normalizeEnvironment_(environment) === 'trial' ? '_Uji_Coba' : '';

  var patientName = {};
  (db.patients || []).forEach(function (p) { patientName[p.id] = p.name || ''; });
  var medName = {};
  (db.meds || []).forEach(function (m) { medName[m.id] = m.name || ''; });
  var healthMap = db.health || {};
  var activityMap = db.activity || {};

  writeRekapSheet_(ss, 'Rekap' + suffix, db, updatedAt);

  writeTableSheet_(ss, 'Akun' + suffix,
    ['ID', 'Username', 'Nama', 'Peran', 'ID Pasien', 'Status Aktivitas', 'Aktivitas Terakhir', 'Dibuat'],
    (db.users || []).map(function (u) {
      var act = (u.patientId && activityMap[u.patientId]) ? activityMap[u.patientId] : {};
      return [u.id || '', u.username || '', u.name || '', u.role || '', u.patientId || '', act.status || '', act.lastActivityAt || '', u.createdAt || ''];
    })
  );

  writeTableSheet_(ss, 'Pasien' + suffix,
    ['ID', 'Nama', 'Usia', 'Tanggal Lahir', 'NIK', 'Jenis Kelamin', 'Wilayah', 'Lama Hipertensi', 'No HP', 'BB (kg)', 'TB (cm)', 'Merokok', 'Garam', 'Tidur', 'Dibuat'],
    (db.patients || []).map(function (p) {
      var h = healthMap[p.id] || {};
      return [
        p.id || '', p.name || '', p.age || '', p.birthDate || '', p.nik || '',
        p.gender || '', p.region || '', p.duration || h.duration || '', p.phone || '',
        h.weight || '', h.height || '', h.smoking || '', h.salt || '', h.sleep || '',
        p.createdAt || ''
      ];
    })
  );

  writeTableSheet_(ss, 'Tekanan_Darah' + suffix,
    ['ID', 'ID Pasien', 'Nama Pasien', 'Tanggal', 'Jam', 'Sistolik', 'Diastolik', 'Kategori', 'Nadi', 'RR', 'SpO2', 'Suhu', 'Dicatat Oleh', 'Dibuat'],
    (db.readings || []).map(function (r) {
      return [r.id || '', r.patientId || '', patientName[r.patientId] || '', r.date || '', r.time || '', r.systolic || '', r.diastolic || '', classifyBP_(r.systolic, r.diastolic), r.pulse || '', r.rr || '', r.spo2 || '', r.temp || '', r.recordedBy || '', r.createdAt || ''];
    })
  );

  writeTableSheet_(ss, 'Obat' + suffix,
    ['ID', 'ID Pasien', 'Nama Pasien', 'Nama Obat', 'Dosis', 'Frekuensi', 'Jam Minum', 'Jenis', 'Dibuat'],
    (db.meds || []).map(function (m) {
      return [m.id || '', m.patientId || '', patientName[m.patientId] || '', m.name || '', m.dose || '', m.frequency || '', (m.times || []).join(', '), m.type || '', m.createdAt || ''];
    })
  );

  writeTableSheet_(ss, 'Kepatuhan_Obat' + suffix,
    ['ID', 'ID Pasien', 'Nama Pasien', 'ID Obat', 'Nama Obat', 'Tanggal', 'Jam', 'Status'],
    (db.medLogs || []).map(function (l) {
      return [l.id || '', l.patientId || '', patientName[l.patientId] || '', l.medId || '', medName[l.medId] || '', l.date || '', l.time || '', l.status || ''];
    })
  );

  writeTableSheet_(ss, 'Pengingat' + suffix,
    ['ID', 'ID Pasien', 'Nama Pasien', 'Pengingat', 'Jenis', 'Tanggal', 'Jam', 'Catatan', 'Dibuat'],
    (db.reminders || []).map(function (r) {
      return [r.id || '', r.patientId || '', patientName[r.patientId] || '', r.medName || '', r.type || '', r.date || '', r.time || '', r.note || '', r.createdAt || ''];
    })
  );

  var selfRows = [];
  Object.keys(db.selfLogs || {}).forEach(function (k) {
    var parts = k.split('|');
    var ptId = parts[0] || '';
    var dt = parts[1] || '';
    var items = db.selfLogs[k] || [];
    selfRows.push([ptId, patientName[ptId] || '', dt, items.length, items.join(', ')]);
  });
  writeTableSheet_(ss, 'Self_Management' + suffix,
    ['ID Pasien', 'Nama Pasien', 'Tanggal', 'Jumlah Selesai', 'Item Selesai'],
    selfRows
  );

  writeTableSheet_(ss, 'Skrining' + suffix,
    ['ID', 'ID Pasien', 'Nama Pasien', 'Jenis', 'Tahap', 'Skor', 'Maks', 'Persen', 'Kategori', 'Tanggal', 'Dibuat'],
    (db.screenings || []).map(function (s) {
      return [s.id || '', s.patientId || '', patientName[s.patientId] || '', s.type || '', s.phase || '', s.score != null ? s.score : '', s.max || '', s.percent != null ? s.percent : '', (s.category && s.category.label) || '', s.date || '', s.createdAt || ''];
    })
  );

  writeTableSheet_(ss, 'Edukasi' + suffix,
    ['ID Pasien', 'Nama Pasien', 'Materi Dibaca', 'Terakhir Dibaca'],
    (db.eduLogs || []).map(function (e) {
      return [e.patientId || '', patientName[e.patientId] || '', e.slug || e.title || '', e.readAt || e.createdAt || ''];
    })
  );

  writeTableSheet_(ss, 'Tindak_Lanjut' + suffix,
    ['ID', 'ID Pasien', 'Nama Pasien', 'Tanggal', 'Status', 'Hasil', 'Edukasi', 'Kendala', 'Petugas', 'Dibuat'],
    (db.followups || []).map(function (f) {
      return [f.id || '', f.patientId || '', patientName[f.patientId] || '', f.date || '', f.status || '', f.result || '', f.education || '', f.obstacle || '', f.createdBy || '', f.createdAt || ''];
    })
  );

  writeTableSheet_(ss, 'Asuhan_Keperawatan' + suffix,
    ['ID', 'ID Pasien', 'Nama Pasien', 'Tanggal', 'Pengkajian', 'Diagnosis', 'Intervensi', 'Evaluasi', 'Status', 'Perawat', 'Dibuat'],
    (db.nursing || []).map(function (n) {
      return [n.id || '', n.patientId || '', patientName[n.patientId] || '', n.date || '', n.assessment || '', n.diagnosis || '', n.intervention || '', n.evaluation || '', n.status || '', n.createdBy || '', n.createdAt || ''];
    })
  );
}

/* --------------------------------------------------------------------------
 * Setup, menu otomatis & uji
 * ------------------------------------------------------------------------ */
function syncAllTables() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ensureDbSheet_('production');
  styleDatabaseSheet_(sheet);
  ['Data_Produksi', 'Meta_Produksi', 'Data_Uji_Coba', 'Meta_Uji_Coba'].forEach(function (name) {
    var old = ss.getSheetByName(name);
    if (old && ss.getSheets().length > 1) ss.deleteSheet(old);
  });
  var prod = load_('production');
  var meta = readMeta_('production');
  syncReadableSheets_(prod.db || emptyDb_(), 'production', meta.updatedAt || '');
}

function onOpen() {
  try {
    SpreadsheetApp.getUi()
      .createMenu('SAHATE')
      .addItem('Perbarui Semua Tabel & Rekap', 'syncAllTables')
      .addItem('Jalankan Setup Awal', 'setup')
      .addSeparator()
      .addItem('Reset Database Produksi', 'resetDatabase')
      .addToUi();
  } catch (e) { /* ignore if no UI */ }
  try {
    syncAllTables();
  } catch (e) { /* ignore on restricted simple trigger */ }
}

function setup() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  ensureDbSheet_('production');
  // Hapus tab sistem lama bila sudah dimigrasikan ke Database
  ['Data_Produksi', 'Meta_Produksi', 'Data_Uji_Coba', 'Meta_Uji_Coba'].forEach(function (name) {
    var old = ss.getSheetByName(name);
    if (old && ss.getSheets().length > 1) ss.deleteSheet(old);
  });
  syncAllTables();
  Logger.log('SAHATE siap. Sheet sistem digabung menjadi "Database".');
  Logger.log('TOKEN aktif: %s', CFG.TOKEN);
}

function resetDatabase() {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    writeChunks_('', 'production');
    writeMeta_(0, '', 'reset', 'production');
    syncReadableSheets_(emptyDb_(), 'production', '');
    Logger.log('Database produksi dikosongkan.');
  } finally {
    lock.releaseLock();
  }
}
