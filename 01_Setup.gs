function setupSpreadsheet() {
  return setupSpreadsheet_();
}

function setupYearlyTrigger() {
  return setupYearlyTrigger_();
}

function setupEmailQueueTrigger() {
  return setupEmailQueueTrigger_();
}

function migrateEmptyUnitKerja() {
  return migrateEmptyUnitKerja_();
}

function standardizeUnitKerja() {
  return migrateEmptyUnitKerja_();
}

function standardizePegawaiData() {
  return standardizePegawaiData_();
}

function setupSpreadsheet_() {
  var props = PropertiesService.getScriptProperties();
  var ss;

  // ── Coba ambil Spreadsheet yang sudah tersimpan dulu ──────────
  var savedId = props.getProperty('SPREADSHEET_ID');
  if (savedId) {
    try {
      ss = SpreadsheetApp.openById(savedId);
      Logger.log('Menggunakan spreadsheet yang sudah ada: ' + savedId);
    } catch(e) {
      Logger.log('ID tersimpan tidak valid, akan buat baru.');
      ss = null;
    }
  }

  // ── Coba ambil dari Active Spreadsheet (jika container-bound) ─
  if (!ss) {
    try {
      ss = SpreadsheetApp.getActiveSpreadsheet();
    } catch(e) {
      ss = null;
    }
  }

  // ── Jika standalone & belum ada → buat Spreadsheet baru ───────
  if (!ss) {
    ss = SpreadsheetApp.create('Sistem Kepegawaian BRMP — Data');
    Logger.log('Spreadsheet baru dibuat: ' + ss.getId());
  }

  // Simpan ID ke Script Properties
  props.setProperty('SPREADSHEET_ID', ss.getId());
  CONFIG.SPREADSHEET_ID = ss.getId();

  // ── Buat sheet jika belum ada ─────────────────────────────────
  var usersHeaders = _getUsersHeaders_();
  _ensureSheet_(ss, CONFIG.SH_USERS, usersHeaders);
  _ensureSheetColumns_(ss.getSheetByName(CONFIG.SH_USERS), usersHeaders);
  var pegawaiSheet = _ensureSheet_(ss, CONFIG.SH_PEGAWAI, _getPegawaiHeaders_());
  _ensureSheetColumns_(pegawaiSheet, _getPegawaiHeaders_());
  _ensureCutiSchema_(ss);
  _ensureEmailQueueSchema_(ss);
  migrateEmptyUnitKerja_(ss);

  // Seed akun Super Admin awal hanya jika tabel users kosong.
  // Untuk repo publik, credential diambil dari Script Properties bila tersedia.
  var usersSheet = ss.getSheetByName(CONFIG.SH_USERS);
  if (usersSheet.getLastRow() <= 1) {
    var adminUsername = props.getProperty('DEFAULT_ADMIN_USERNAME') || 'ADMIN';
    var adminName = props.getProperty('DEFAULT_ADMIN_NAME') || 'Administrator';
    var adminEmail = props.getProperty('DEFAULT_ADMIN_EMAIL') || '';
    var adminPassword = props.getProperty('DEFAULT_ADMIN_PASSWORD') || _generateTemporaryPassword_();
    _appendRowsWithPlainTextColumns_(usersSheet, usersHeaders, [[
      'USR001', adminUsername, adminName, adminEmail,
      'super_admin', _hashPassword_(adminPassword), true,
      new Date().toISOString()
    ]], ['nip']);
    Logger.log('Akun Super Admin awal dibuat. Username: ' + adminUsername);
    Logger.log('Password awal: ' + adminPassword + ' | Segera ganti setelah login pertama.');
  } else {
    Logger.log('Tabel users sudah ada data, skip seed admin.');
  }

  _cleanupDefaultSheet_(ss);

  var msg = 'Setup selesai!\n' +
            'Spreadsheet ID : ' + ss.getId() + '\n' +
            'Spreadsheet URL: ' + ss.getUrl() + '\n' +
            'Sheet dibuat   : users, pegawai, cuti, email_queue';
  Logger.log(msg);

  // Tampilkan URL spreadsheet sebagai alert di editor
  SpreadsheetApp.flush();
  return {
    ok      : true,
    message : msg,
    id      : ss.getId(),
    url     : ss.getUrl()
  };
}

function _ensureSheet_(ss, name, headers) {
  var sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.appendRow(headers);
    sh.getRange(1, 1, 1, headers.length)
      .setBackground('#1a3c2c').setFontColor('#ffffff').setFontWeight('bold');
  }
  return sh;
}

function _ensureSheetColumns_(sh, headers) {
  if (!sh) return null;
  if (sh.getLastRow() < 1) {
    sh.appendRow(headers);
    sh.getRange(1, 1, 1, headers.length)
      .setBackground('#1a3c2c').setFontColor('#ffffff').setFontWeight('bold');
    return sh;
  }

  var lastCol = Math.max(sh.getLastColumn(), 1);
  var existing = sh.getRange(1, 1, 1, lastCol).getValues()[0].map(function(h) {
    return String(h).trim();
  });
  var missing = headers.filter(function(h) { return existing.indexOf(h) === -1; });
  if (missing.length) {
    sh.getRange(1, existing.length + 1, 1, missing.length).setValues([missing]);
    sh.getRange(1, existing.length + 1, 1, missing.length)
      .setBackground('#1a3c2c').setFontColor('#ffffff').setFontWeight('bold');
  }
  return sh;
}

function _ensureCutiSchema_(ss) {
  ss = ss || _getSS_();
  var sh = _ensureSheet_(ss, CONFIG.SH_CUTI, _getCutiHeaders_());
  return _ensureSheetColumns_(sh, _getCutiHeaders_());
}

function _ensureEmailQueueSchema_(ss) {
  ss = ss || _getSS_();
  var sh = _ensureSheet_(ss, CONFIG.SH_EMAIL_QUEUE, _getEmailQueueHeaders_());
  return _ensureSheetColumns_(sh, _getEmailQueueHeaders_());
}

function _setPlainTextColumns_(sh, headers, startRow, rowCount, columnNames) {
  if (!sh || !headers || !rowCount || rowCount < 1) return;
  columnNames.forEach(function(columnName) {
    var col = headers.indexOf(columnName);
    if (col >= 0) sh.getRange(startRow, col + 1, rowCount, 1).setNumberFormat('@');
  });
}

function _writeRowsWithPlainTextColumns_(sh, headers, startRow, values, columnNames) {
  if (!values || !values.length) return;
  _setPlainTextColumns_(sh, headers, startRow, values.length, columnNames || []);
  sh.getRange(startRow, 1, values.length, values[0].length).setValues(values);
}

function _appendRowsWithPlainTextColumns_(sh, headers, values, columnNames) {
  if (!values || !values.length) return;
  _writeRowsWithPlainTextColumns_(sh, headers, sh.getLastRow() + 1, values, columnNames);
}

function _replaceColumnValueBatch_(sh, headers, columnName, oldValue, newValue, asPlainText) {
  if (!sh || sh.getLastRow() <= 1) return 0;
  var col = headers.indexOf(columnName);
  if (col < 0) return 0;

  var range = sh.getRange(2, col + 1, sh.getLastRow() - 1, 1);
  var values = range.getValues();
  var oldKey = _normalizePersonRef_(oldValue);
  var replaceMask = [];
  var changed = 0;
  values.forEach(function(row, index) {
    replaceMask[index] = _normalizePersonRef_(row[0]) === oldKey;
    if (replaceMask[index]) {
      row[0] = String(newValue);
      changed++;
    }
  });

  if (changed) {
    // Rewriting a vertical range should not turn unaffected formulas into static values.
    var formulas = range.getFormulas();
    values.forEach(function(row, index) {
      if (!replaceMask[index] && formulas[index][0]) row[0] = formulas[index][0];
    });
    if (asPlainText) range.setNumberFormat('@');
    range.setValues(values);
  }
  return changed;
}

function _cleanupDefaultSheet_(ss) {
  try {
    ['Sheet1', 'Sheet 1'].forEach(function(name) {
      var sh = ss.getSheetByName(name);
      if (sh && ss.getSheets().length > 1) {
        ss.deleteSheet(sh);
        Logger.log('Sheet default "' + name + '" dihapus.');
      }
    });
  } catch(e) {
    Logger.log('Gagal cleanup sheet default: ' + e.message);
  }
}

// ================================================================
//  YEARLY QUOTA RESET
// ================================================================

function _autoResetYearlyQuota_() {
  try {
    // Guard: Only execute in January (trigger may fire monthly/daily)
    var today = new Date();
    if (today.getMonth() !== 0) {
      Logger.log('autoResetYearlyQuota: Skipped — not January (month=' + today.getMonth() + ').');
      return { ok: true, msg: 'Skipped — not January.' };
    }

    var resetYear = today.getFullYear();
    var props = PropertiesService.getScriptProperties();
    var lastResetYear = props.getProperty('LAST_YEARLY_QUOTA_RESET_YEAR');
    if (String(lastResetYear) === String(resetYear)) {
      Logger.log('autoResetYearlyQuota: Skipped - already reset for ' + resetYear + '.');
      return { ok: true, msg: 'Skipped - reset tahunan ' + resetYear + ' sudah pernah dijalankan.' };
    }

    var ss  = _getSS_();
    var sh  = ss.getSheetByName(CONFIG.SH_PEGAWAI);
    var hdr = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(function(h) { return String(h).trim(); });
    var rows = sh.getDataRange().getValues();
    var iN1 = hdr.indexOf('N1');
    var iN2 = hdr.indexOf('N2');
    if (iN1 < 0 || iN2 < 0) {
      return { ok: false, msg: 'Kolom N1/N2 tidak ditemukan pada sheet pegawai.' };
    }

    // N1 stores previous-year balance. N2 stores current-year balance.
    var n1Values = [];
    var n2Values = [];
    for (var i = 1; i < rows.length; i++) {
      var currentYearRemaining = _capAnnualQuota_(rows[i][iN2]);
      n1Values.push([_calculateCarryoverQuota_(currentYearRemaining)]);
      n2Values.push([CUTI_TAHUNAN_QUOTA]);
    }

    if (n1Values.length > 0) {
      sh.getRange(2, iN1 + 1, n1Values.length, 1).setValues(n1Values);
      sh.getRange(2, iN2 + 1, n2Values.length, 1).setValues(n2Values);
    }

    props.setProperty('LAST_YEARLY_QUOTA_RESET_YEAR', String(resetYear));
    Logger.log('Yearly quota reset selesai untuk ' + n1Values.length + ' pegawai.');
    return { ok: true, msg: 'Reset kuota tahunan selesai untuk ' + n1Values.length + ' pegawai.' };
  } catch(e) { return { ok: false, msg: e.message }; }
}

function setupYearlyTrigger_() {
  // Hapus trigger lama jika ada
  ScriptApp.getProjectTriggers().forEach(function(t) {
    if (t.getHandlerFunction() === 'autoResetYearlyQuota' ||
        t.getHandlerFunction() === '_autoResetYearlyQuota_') ScriptApp.deleteTrigger(t);
  });
  // Apps Script does not provide a pure yearly trigger. This runs on day 1
  // and _autoResetYearlyQuota_ only executes once in January.
  ScriptApp.newTrigger('_autoResetYearlyQuota_')
    .timeBased()
    .onMonthDay(1)
    .atHour(1)
    .create();
  Logger.log('Yearly trigger terpasang.');
  return { ok: true, msg: 'Trigger autoResetYearlyQuota berhasil dipasang.' };
}

function setupEmailQueueTrigger_() {
  _ensureEmailQueueSchema_();
  ScriptApp.getProjectTriggers().forEach(function(t) {
    if (t.getHandlerFunction() === 'processEmailQueue' ||
        t.getHandlerFunction() === 'processEmailQueue_') {
      ScriptApp.deleteTrigger(t);
    }
  });
  ScriptApp.newTrigger('processEmailQueue_')
    .timeBased()
    .everyMinutes(5)
    .create();
  Logger.log('Email queue trigger terpasang.');
  return { ok: true, msg: 'Trigger email queue berhasil dipasang. Email diproses tiap 5 menit.' };
}

// ================================================================
//  MIGRATION HELPER — Run once
// ================================================================

function migratePegawaiData_() {
  try {
    var ss = _getSS_();
    var sh = ss.getSheetByName(CONFIG.SH_PEGAWAI);
    if (!sh) return { ok: false, msg: 'Sheet "' + CONFIG.SH_PEGAWAI + '" tidak ditemukan.' };

    var targetHeaders = _getPegawaiHeaders_();
    var data = sh.getDataRange().getValues();
    var oldHeaders = data.length
      ? data[0].map(function(h) { return String(h).trim(); })
      : [];
    var removeKeys = {
      'Masa Kerja Tahun': true,
      'Masa Kerja Bulan': true
    };

    var rowObjects = data.slice(1).filter(function(row) {
      return row.some(function(cell) { return cell !== '' && cell !== null && cell !== undefined; });
    }).map(function(row) {
      var obj = {};
      oldHeaders.forEach(function(h, i) {
        if (!h || removeKeys[h]) return;
        obj[h] = row[i];
      });
      return obj;
    });

    var matrix = [targetHeaders].concat(rowObjects.map(function(obj) {
      return targetHeaders.map(function(h) {
        if (h === 'Unit Kerja') return _defaultUnitKerja_(obj[h]);
        return obj[h] !== undefined && obj[h] !== null ? obj[h] : '';
      });
    }));

    sh.clearContents();
    if (sh.getMaxColumns() < targetHeaders.length) {
      sh.insertColumnsAfter(sh.getMaxColumns(), targetHeaders.length - sh.getMaxColumns());
    }
    if (matrix.length > 1) {
      _setPlainTextColumns_(sh, targetHeaders, 2, matrix.length - 1, ['NIP', 'Atasan 1', 'Atasan 2']);
    }
    sh.getRange(1, 1, matrix.length, targetHeaders.length).setValues(matrix);
    if (sh.getMaxColumns() > targetHeaders.length) {
      sh.deleteColumns(targetHeaders.length + 1, sh.getMaxColumns() - targetHeaders.length);
    }
    sh.getRange(1, 1, 1, targetHeaders.length)
      .setBackground('#1a3c2c').setFontColor('#ffffff').setFontWeight('bold');

    SpreadsheetApp.flush();
    return {
      ok: true,
      msg: 'Migrasi pegawai selesai. Kolom Masa Kerja Tahun/Bulan dihapus, data lain dipertahankan.',
      rows: rowObjects.length,
      headers: targetHeaders
    };
  } catch(e) { return { ok: false, msg: e.message }; }
}

function migrateEmptyUnitKerja_(ss) {
  try {
    ss = ss || _getSS_();
    var sh = ss.getSheetByName(CONFIG.SH_PEGAWAI);
    if (!sh) return { ok: false, msg: 'Sheet "' + CONFIG.SH_PEGAWAI + '" tidak ditemukan.' };

    _ensureSheetColumns_(sh, _getPegawaiHeaders_());

    var hdr = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(function(h) {
      return String(h).trim();
    });
    var unitCol = hdr.indexOf('Unit Kerja');
    if (unitCol < 0) return { ok: false, msg: 'Kolom Unit Kerja tidak ditemukan pada sheet pegawai.' };
    if (sh.getLastRow() <= 1) {
      return { ok: true, msg: 'Tidak ada data pegawai yang perlu dimigrasi.', updated: 0 };
    }

    var range = sh.getRange(2, unitCol + 1, sh.getLastRow() - 1, 1);
    var values = range.getValues();
    var updated = 0;
    values.forEach(function(row) {
      var before = String(row[0] == null ? '' : row[0]).trim().replace(/\s+/g, ' ');
      var after = _defaultUnitKerja_(row[0]);
      if (before !== after) {
        row[0] = after;
        updated++;
      }
    });

    if (updated) range.setValues(values);
    SpreadsheetApp.flush();
    return {
      ok: true,
      msg: updated
        ? 'Standarisasi Unit Kerja selesai. Baris diperbarui: ' + updated + '.'
        : 'Semua Unit Kerja pegawai sudah sesuai standar.',
      updated: updated
    };
  } catch(e) { return { ok: false, msg: e.message }; }
}

function migrateConflictingPegawaiJabatan_(ss) {
  return {
    ok: true,
    skipped: true,
    updated: 0,
    warnings: [],
    msg: 'Standarisasi jabatan dinonaktifkan agar data jabatan import tetap dipertahankan apa adanya.'
  };
}

function _generateTemporaryPassword_() {
  return 'Temp-' + Utilities.getUuid().slice(0, 8);
}

function standardizePegawaiData_(ss) {
  ss = ss || _getSS_();
  var unitResult = migrateEmptyUnitKerja_(ss);
  return {
    ok: !!(unitResult && unitResult.ok),
    msg: 'Standarisasi data pegawai selesai.',
    unitKerja: unitResult
  };
}

function migrateN1N2Quota_(force) {
  try {
    var props = PropertiesService.getScriptProperties();
    var migrationKey = 'N1_N2_QUOTA_MIGRATED';
    if (!force && props.getProperty(migrationKey) === 'true') {
      return { ok: true, skipped: true, msg: 'Migrasi N1/N2 sudah pernah dijalankan.' };
    }

    var ss = _getSS_();
    var sh = ss.getSheetByName(CONFIG.SH_PEGAWAI);
    if (!sh) return { ok: false, msg: 'Sheet "' + CONFIG.SH_PEGAWAI + '" tidak ditemukan.' };

    var hdr = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(function(h) { return String(h).trim(); });
    var rows = sh.getDataRange().getValues();
    var iN1 = hdr.indexOf('N1');
    var iN2 = hdr.indexOf('N2');
    if (iN1 < 0 || iN2 < 0) {
      return { ok: false, msg: 'Kolom N1/N2 tidak ditemukan pada sheet pegawai.' };
    }

    var n1Values = [];
    var n2Values = [];
    for (var i = 1; i < rows.length; i++) {
      var legacyCurrentYear = rows[i][iN1];
      var legacyPreviousYear = rows[i][iN2];
      n1Values.push([_capCarryoverQuota_(legacyPreviousYear)]);
      n2Values.push([_capAnnualQuota_(legacyCurrentYear)]);
    }

    if (n1Values.length > 0) {
      sh.getRange(2, iN1 + 1, n1Values.length, 1).setValues(n1Values);
      sh.getRange(2, iN2 + 1, n2Values.length, 1).setValues(n2Values);
    }

    props.setProperty(migrationKey, 'true');
    SpreadsheetApp.flush();
    return {
      ok: true,
      msg: 'Migrasi N1/N2 selesai. N1 kini tahun lalu, N2 kini tahun berjalan.',
      rows: n1Values.length
    };
  } catch(e) { return { ok: false, msg: e.message }; }
}

function migrateLegacyCutiStatus_() {
  try {
    var ss  = _getSS_();
    var sh  = ss.getSheetByName(CONFIG.SH_CUTI);
    var hdr = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(function(h) { return String(h).trim(); });
    var rows = sh.getDataRange().getValues();
    var iStatus = hdr.indexOf('status');
    var count = 0;

    for (var i = 1; i < rows.length; i++) {
      if (rows[i][iStatus] === 'PENDING') {
        sh.getRange(i + 1, iStatus + 1).setValue('PENDING_ATASAN_1');
        count++;
      }
    }
    Logger.log('Migrasi selesai: ' + count + ' record diubah dari PENDING ke PENDING_ATASAN_1.');
    return { ok: true, msg: 'Migrasi selesai. ' + count + ' record diubah.' };
  } catch(e) { return { ok: false, msg: e.message }; }
}
