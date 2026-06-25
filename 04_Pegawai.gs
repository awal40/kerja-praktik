function getPegawaiList(token) {
  try {
    var session = _verifySession_(token);
    if (!session || ['admin', 'super_admin'].indexOf(String(session.role || '')) === -1) {
      return { ok: false, msg: 'Akses ditolak. Hanya Admin atau Super Admin yang dapat melihat seluruh data pegawai.' };
    }
    var ss = _getSS_();
    var sh = ss.getSheetByName(CONFIG.SH_PEGAWAI);
    if (!sh) {
      var info = _getSpreadsheetInfo_(ss);
      return {
        ok: false,
        msg: 'Sheet "' + CONFIG.SH_PEGAWAI + '" tidak ditemukan. Spreadsheet yang sedang dibaca: ' +
             info.name + ' (' + info.url + '). Sheet tersedia: ' + info.sheets.join(', ')
      };
    }

    var data = _getSheetData_(CONFIG.SH_PEGAWAI).map(_normalizePegawaiForOutput_);
    var meta = _getSpreadsheetInfo_(ss);
    return {
      ok: true,
      data: data,
      meta: {
        spreadsheet_id: meta.id,
        spreadsheet_name: meta.name,
        spreadsheet_url: meta.url,
        sheet_name: CONFIG.SH_PEGAWAI,
        row_count: data.length,
        sheets: meta.sheets
      }
    };
  } catch(e) { return { ok: false, msg: e.message }; }
}

function getPegawaiByNip(token, nip) {
  try {
    var session = _verifySession_(token);
    if (!session) return { ok: false, msg: 'Sesi berakhir. Silakan login ulang.' };
    var targetNip = _normalizePersonRef_(nip);
    var mayReadOther = ['admin', 'super_admin'].indexOf(String(session.role || '')) !== -1;
    if (!mayReadOther && targetNip !== _normalizePersonRef_(session.nip)) {
      return { ok: false, msg: 'Akses ditolak. Anda hanya dapat melihat profil sendiri.' };
    }
    var p = _getPegawaiByNip_(nip);
    return p ? { ok: true, data: p } : { ok: false, msg: 'Pegawai tidak ditemukan.' };
  } catch(e) { return { ok: false, msg: e.message }; }
}

function _getPangkatGolonganPairs_() {
  return [
    { pangkat: 'Penata TK I', golongan: 'III/d' },
    { pangkat: 'Pengatur Muda', golongan: 'II/a' },
    { pangkat: 'Pengatur TK I', golongan: 'II/d' },
    { pangkat: 'Penata', golongan: 'III/c' },
    { pangkat: 'Penata Muda', golongan: 'III/a' },
    { pangkat: 'Penata Muda TK I', golongan: 'III/b' },
    { pangkat: 'Pembina', golongan: 'IV/a' },
    { pangkat: 'Pengatur', golongan: 'II/c' },
    { pangkat: 'Pembina Utama Muda', golongan: 'IV/c' },
    { pangkat: 'Juru TK I', golongan: 'I/d' },
    { pangkat: '-', golongan: 'VII' },
    { pangkat: '-', golongan: 'IX' },
    { pangkat: 'Pembina Utama Madya', golongan: 'IV/d' },
    { pangkat: 'Pembina TK I', golongan: 'IV/b' }
  ];
}

function _canonicalPangkatGolongan_(pangkat, golongan) {
  var p = String(pangkat == null ? '' : pangkat).trim().toUpperCase()
    .replace(/\bTINGKAT\s+I\b/g, 'TK I');
  if (!p) p = '-';
  var g = String(golongan == null ? '' : golongan).trim().toUpperCase();
  var pair = _getPangkatGolonganPairs_().find(function(item) {
    return item.pangkat.toUpperCase() === p && item.golongan.toUpperCase() === g;
  });
  return pair || null;
}

function _replaceNipReferences_(ss, oldNip, newNip) {
  var oldKey = _normalizePersonRef_(oldNip);
  var newValue = _normalizePersonRef_(newNip);
  var changed = { users: 0, atasan: 0, cuti: 0, email_queue: 0 };

  var replaceColumns = function(sheetName, columnNames, countKey) {
    var sh = ss.getSheetByName(sheetName);
    if (!sh || sh.getLastRow() <= 1) return;
    var hdr = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(function(h) { return String(h).trim(); });
    columnNames.forEach(function(columnName) {
      changed[countKey] += _replaceColumnValueBatch_(sh, hdr, columnName, oldKey, newValue, true);
    });
  };

  var shU = ss.getSheetByName(CONFIG.SH_USERS);
  if (shU && shU.getLastRow() > 1) {
    var userHdr = shU.getRange(1, 1, 1, shU.getLastColumn()).getValues()[0].map(function(h) { return String(h).trim(); });
    changed.users += _replaceColumnValueBatch_(shU, userHdr, 'nip', oldKey, newValue, true);
  }

  replaceColumns(CONFIG.SH_PEGAWAI, ['Atasan 1', 'Atasan 2'], 'atasan');
  replaceColumns(CONFIG.SH_CUTI, ['nip_pegawai', 'nip_atasan', 'nip_pejabat', 'nip_atasan1_target', 'nip_atasan2_target'], 'cuti');
  replaceColumns(CONFIG.SH_EMAIL_QUEUE, ['recipient_nip'], 'email_queue');
  return changed;
}

function savePegawai(token, data, originalNip) {
  var lock = null;
  try {
    var session = _verifySession_(token);
    if (!session || ['admin', 'super_admin'].indexOf(String(session.role || '')) === -1) {
      return { ok: false, msg: 'Akses ditolak. Hanya Admin atau Super Admin yang dapat menyimpan data pegawai.' };
    }

    data = data || {};
    data.NIP = String(data.NIP || '').trim();
    if (!/^[0-9]{18}$/.test(data.NIP)) {
      return { ok: false, msg: 'NIP wajib 18 digit angka' };
    }

    var pangkatGolongan = _canonicalPangkatGolongan_(
      data['Pangkat Pegawai Saat Ini'],
      data['Golongan Pegawai Saat Ini']
    );
    if (!pangkatGolongan) {
      return { ok: false, msg: 'Pasangan pangkat dan golongan tidak sesuai data referensi.' };
    }
    data['Pangkat Pegawai Saat Ini'] = pangkatGolongan.pangkat;
    data['Golongan Pegawai Saat Ini'] = pangkatGolongan.golongan;
    data['Unit Kerja'] = _defaultUnitKerja_(data['Unit Kerja']);

    var pegawaiLookup = _buildPegawaiLookup_();
    data['Atasan 1'] = _resolvePegawaiRefToNip_(data['Atasan 1'], pegawaiLookup);
    data['Atasan 2'] = _resolvePegawaiRefToNip_(data['Atasan 2'], pegawaiLookup);

    lock = LockService.getScriptLock();
    lock.waitLock(30000);

    var ss  = _getSS_();
    var sh  = ss.getSheetByName(CONFIG.SH_PEGAWAI);
    _ensureSheetColumns_(sh, _getPegawaiHeaders_());
    var hdr = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(function(h) { return String(h).trim(); });
    var rows = sh.getDataRange().getValues();
    var iNip = hdr.indexOf('NIP');
    if (iNip < 0) return { ok: false, msg: 'Kolom NIP tidak ditemukan pada sheet pegawai.' };
    var oldNip = String(originalNip || '').trim();
    var targetNip = oldNip || data.NIP;
    var targetRow = -1;
    var nipChanged = !!oldNip && _normalizePersonRef_(oldNip) !== _normalizePersonRef_(data.NIP);

    for (var rowIndex = 1; rowIndex < rows.length; rowIndex++) {
      if (_normalizePersonRef_(rows[rowIndex][iNip]) === _normalizePersonRef_(targetNip)) {
        targetRow = rowIndex;
        break;
      }
    }

    if (oldNip && targetRow < 0) {
      return { ok: false, msg: 'Data pegawai yang diedit tidak ditemukan. Muat ulang tabel lalu coba lagi.' };
    }

    for (var check = 1; check < rows.length; check++) {
      if (check !== targetRow && _normalizePersonRef_(rows[check][iNip]) === _normalizePersonRef_(data.NIP)) {
        return { ok: false, msg: 'NIP baru sudah digunakan oleh pegawai lain.' };
      }
    }

    if (!oldNip && targetRow >= 0) {
      return { ok: false, msg: 'NIP sudah terdaftar. Gunakan tombol edit untuk memperbarui data pegawai.' };
    }

    if (nipChanged) {
      var shUsers = ss.getSheetByName(CONFIG.SH_USERS);
      if (shUsers && shUsers.getLastRow() > 1) {
        var userHdr = shUsers.getRange(1, 1, 1, shUsers.getLastColumn()).getValues()[0].map(function(h) { return String(h).trim(); });
        var userRows = shUsers.getDataRange().getValues();
        var iUserNip = userHdr.indexOf('nip');
        var linkedOldAccounts = 0;
        for (var userIndex = 1; userIndex < userRows.length; userIndex++) {
          var userNip = _normalizePersonRef_(userRows[userIndex][iUserNip]);
          if (userNip === _normalizePersonRef_(oldNip)) linkedOldAccounts++;
          if (userNip === _normalizePersonRef_(data.NIP)) {
            return { ok: false, msg: 'NIP baru sudah digunakan oleh akun lain. Perubahan dibatalkan.' };
          }
        }
        if (linkedOldAccounts > 1) {
          return { ok: false, msg: 'Perubahan dibatalkan karena NIP lama terhubung ke lebih dari satu akun. Rapikan data user terlebih dahulu.' };
        }
      }
    }

    if (targetRow >= 0) {
      var updRow = hdr.map(function(h) {
        var value = data[h] !== undefined ? data[h] : rows[targetRow][hdr.indexOf(h)];
        if (h === 'N1') return _capCarryoverQuota_(value);
        if (h === 'N2') return _capAnnualQuota_(value);
        return value;
      });
      _writeRowsWithPlainTextColumns_(sh, hdr, targetRow + 1, [updRow], ['NIP', 'Atasan 1', 'Atasan 2']);
      var referenceUpdates = nipChanged ? _replaceNipReferences_(ss, oldNip, data.NIP) : null;
      _syncUserForPegawai_(data);
      SpreadsheetApp.flush();
      return {
        ok: true,
        nipChanged: nipChanged,
        referenceUpdates: referenceUpdates,
        msg: nipChanged
          ? 'Data pegawai dan referensi NIP berhasil diperbarui. Pengguna terkait perlu login ulang; PDF cuti lama dapat dicetak ulang bila diperlukan.'
          : 'Data pegawai diperbarui.'
      };
    }

    // Insert baru - N1 tahun lalu, N2 tahun berjalan.
    if (data.N1 === undefined || data.N1 === '') data.N1 = 0;
    if (data.N2 === undefined || data.N2 === '') data.N2 = CUTI_TAHUNAN_QUOTA;
    data.N1 = _capCarryoverQuota_(data.N1);
    data.N2 = _capAnnualQuota_(data.N2);
    var newRow = hdr.map(function(h) { return data[h] !== undefined ? data[h] : ''; });
    _appendRowsWithPlainTextColumns_(sh, hdr, [newRow], ['NIP', 'Atasan 1', 'Atasan 2']);

    // Feature 1: Auto-create/sync user account
    _syncUserForPegawai_(data);

    SpreadsheetApp.flush();
    return { ok: true, msg: 'Pegawai baru ditambahkan.' };
  } catch(e) { return { ok: false, msg: e.message }; }
  finally {
    if (lock && lock.hasLock()) lock.releaseLock();
  }
}

function deletePegawai(token, nip) {
  try {
    var session = _verifySession_(token);
    if (!session || session.role !== 'super_admin') {
      return { ok: false, msg: 'Akses ditolak. Hanya Super Admin yang dapat menghapus pegawai.' };
    }

    var targetNip = String(nip || '').trim();
    var ss = _getSS_();
    var shP = ss.getSheetByName(CONFIG.SH_PEGAWAI);
    var pegRows = shP.getDataRange().getValues();
    var pegHdr = pegRows[0].map(function(h) { return String(h).trim(); });
    var iPegNip = pegHdr.indexOf('NIP');
    var deletedPegawai = 0;
    var deletedUsers = 0;

    var shU = ss.getSheetByName(CONFIG.SH_USERS);
    if (shU) {
      var userRows = shU.getDataRange().getValues();
      var userHdr = userRows[0].map(function(h) { return String(h).trim(); });
      var iNip = userHdr.indexOf('nip');
      var iUserId = userHdr.indexOf('user_id');
      for (var guard = 1; guard < userRows.length; guard++) {
        if (String(userRows[guard][iNip]) === targetNip &&
            String(userRows[guard][iUserId]) === String(session.user_id)) {
          return { ok: false, msg: 'Tidak bisa menghapus akun sendiri.' };
        }
      }
    }

    for (var p = pegRows.length - 1; p >= 1; p--) {
      if (String(pegRows[p][iPegNip]) === targetNip) {
        shP.deleteRow(p + 1);
        deletedPegawai++;
      }
    }

    if (shU) {
      var userRows = shU.getDataRange().getValues();
      var userHdr = userRows[0].map(function(h) { return String(h).trim(); });
      var iNip = userHdr.indexOf('nip');
      var iRole = userHdr.indexOf('role');
      var iUserId = userHdr.indexOf('user_id');
      for (var u = userRows.length - 1; u >= 1; u--) {
        if (String(userRows[u][iNip]) === targetNip &&
            String(userRows[u][iRole]) !== 'super_admin' &&
            String(userRows[u][iUserId]) !== String(session.user_id)) {
          shU.deleteRow(u + 1);
          deletedUsers++;
        }
      }
    }

    SpreadsheetApp.flush();
    if (!deletedPegawai && !deletedUsers) return { ok: false, msg: 'Pegawai tidak ditemukan.' };
    return {
      ok: true,
      msg: 'Pegawai berhasil dihapus.',
      deletedPegawai: deletedPegawai,
      deletedUsers: deletedUsers
    };
  } catch(e) { return { ok: false, msg: e.message }; }
}

// ================================================================
//  BULK DELETE PEGAWAI
// ================================================================

function deleteAllPegawai(token) {
  try {
    var session = _verifySession_(token);
    if (!session || session.role !== 'super_admin') {
      return { ok: false, msg: 'Akses ditolak. Hanya Super Admin yang dapat menghapus semua pegawai.' };
    }

    var ss = _getSS_();
    var shP = ss.getSheetByName(CONFIG.SH_PEGAWAI);
    if (!shP || shP.getLastRow() <= 1) {
      return { ok: true, msg: 'Tidak ada data pegawai yang dapat dihapus.', deletedPegawai: 0, deletedUsers: 0 };
    }

    var pegRows = shP.getDataRange().getValues();
    var pegHdr = pegRows[0].map(function(h) { return String(h).trim(); });
    var iPegNip = pegHdr.indexOf('NIP');
    var nipMap = {};
    for (var p = 1; p < pegRows.length; p++) {
      if (iPegNip >= 0 && pegRows[p][iPegNip]) {
        nipMap[String(pegRows[p][iPegNip])] = true;
      }
    }

    var deletedPegawai = shP.getLastRow() - 1;
    if (deletedPegawai > 0) {
      shP.deleteRows(2, deletedPegawai);
    }

    var deletedUsers = 0;
    var shU = ss.getSheetByName(CONFIG.SH_USERS);
    if (shU && Object.keys(nipMap).length) {
      var userRows = shU.getDataRange().getValues();
      var userHdr = userRows[0].map(function(h) { return String(h).trim(); });
      var iNip = userHdr.indexOf('nip');
      var iRole = userHdr.indexOf('role');
      var iUserId = userHdr.indexOf('user_id');

      for (var u = userRows.length - 1; u >= 1; u--) {
        var userNip = String(userRows[u][iNip] || '');
        var role = String(userRows[u][iRole] || '');
        var userId = String(userRows[u][iUserId] || '');
        if (nipMap[userNip] && role !== 'super_admin' && userId !== String(session.user_id)) {
          shU.deleteRow(u + 1);
          deletedUsers++;
        }
      }
    }

    SpreadsheetApp.flush();
    return {
      ok: true,
      msg: 'Semua data pegawai berhasil dihapus.',
      deletedPegawai: deletedPegawai,
      deletedUsers: deletedUsers
    };
  } catch(e) { return { ok: false, msg: e.message }; }
}

// ================================================================
//  SALDO CUTI - N1 (Tahun Sebelumnya) & N2 (Tahun Berjalan) dari SH_PEGAWAI
// ================================================================

function _syncUserForPegawai_(data) {
  var ss = _getSS_();
  var sh = ss.getSheetByName(CONFIG.SH_USERS);
  _ensureSheetColumns_(sh, _getUsersHeaders_());
  var hdr = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(function(h) { return String(h).trim(); });
  var rows = sh.getDataRange().getValues();
  var nip = String(data.NIP || '').trim();
  var nama = data.Nama || '';
  var email = data.email || data.Email || '';
  var defaultPassword = _getDefaultUserPassword_();
  var defaultPasswordHash = defaultPassword ? _hashPassword_(defaultPassword) : '';

  var iNip = hdr.indexOf('nip');
  var iNama = hdr.indexOf('nama');
  var iEmail = hdr.indexOf('email');
  var iRole = hdr.indexOf('role');
  var iHash = hdr.indexOf('password_hash');
  var iAktif = hdr.indexOf('aktif');

  for (var i = 1; i < rows.length; i++) {
    if (String(rows[i][iNip]) === nip) {
      if (iNama >= 0) rows[i][iNama] = nama || rows[i][iNama];
      if (iEmail >= 0 && !rows[i][iEmail]) rows[i][iEmail] = email;
      if (iRole >= 0 && !rows[i][iRole]) rows[i][iRole] = 'pegawai';
      if (iHash >= 0 && !rows[i][iHash]) rows[i][iHash] = defaultPasswordHash;
      if (iAktif >= 0 && (rows[i][iAktif] === '' || rows[i][iAktif] === undefined)) rows[i][iAktif] = true;
      _writeRowsWithPlainTextColumns_(sh, hdr, i + 1, [rows[i]], ['nip']);
      return;
    }
  }

  _appendRowsWithPlainTextColumns_(sh, hdr, [_sheetRowFromObject_(hdr, {
    user_id: 'USR' + String(Date.now()) + String(Math.random()).slice(2, 6),
    nip: nip,
    nama: nama,
    email: email,
    role: 'pegawai',
    password_hash: defaultPasswordHash,
    aktif: true,
    created_at: new Date().toISOString()
  })], ['nip']);
}

function _normalizeImportText_(value) {
  if (value === null || value === undefined) return '';
  return String(value).trim().replace(/\s+/g, ' ');
}

function _canonicalImportHeaderName_(value) {
  return _normalizeImportText_(value).toLowerCase().replace(/[^a-z0-9]+/g, '');
}

function _getPegawaiImportHeaderMap_() {
  var map = {};
  _getPegawaiHeaders_().forEach(function(header) {
    map[_canonicalImportHeaderName_(header)] = header;
  });

  var aliases = _getPegawaiJabatanAliasGroups_();
  aliases.jft.forEach(function(alias) {
    map[_canonicalImportHeaderName_(alias)] = 'Jabatan Fungsional Tertentu';
  });
  aliases.jfu.forEach(function(alias) {
    map[_canonicalImportHeaderName_(alias)] = 'Jabatan Fungsional Umum';
  });
  aliases.struktural.forEach(function(alias) {
    map[_canonicalImportHeaderName_(alias)] = 'Jabatan Struktural';
  });
  return map;
}

function _normalizeImportHeaderName_(key) {
  var cleanKey = _normalizeImportText_(key);
  if (!cleanKey) return '';
  return _getPegawaiImportHeaderMap_()[_canonicalImportHeaderName_(cleanKey)] || cleanKey;
}

function _isNumericOnly_(value) {
  return /^[0-9]+$/.test(_normalizeImportText_(value));
}

function _shouldTitleCasePegawaiField_(fieldName, value) {
  var excluded = {
    'NIP': true,
    'Golongan Pegawai Saat Ini': true,
    'Pangkat Pegawai Saat Ini': true,
    'N1': true,
    'N2': true,
    'Atasan 1': true,
    'Atasan 2': true
  };
  return !excluded[fieldName] && !_isNumericOnly_(value);
}

function _cleanImportPegawaiRow_(row, hdr) {
  var clean = {};
  hdr.forEach(function(h) {
    var value = row[h];
    if (value === undefined || value === null) return;
    clean[h] = _shouldTitleCasePegawaiField_(h, value) ? _toTitleCase_(value) : _normalizeImportText_(value);
  });
  return clean;
}

function _normalizeImportRowKeys_(row) {
  var normalized = {};
  Object.keys(row || {}).forEach(function(key) {
    var cleanKey = _normalizeImportHeaderName_(key);
    if (!cleanKey || cleanKey.indexOf('__EMPTY') === 0) return;
    if (normalized[cleanKey] === undefined || normalized[cleanKey] === '') {
      normalized[cleanKey] = row[key];
    }
  });
  return normalized;
}

function _addNameKeyToNipMap_(map, key, nip) {
  if (!key || !nip) return;
  if (!map[key]) {
    map[key] = { nip: nip, ambiguous: false };
    return;
  }

  if (map[key].nip !== nip) {
    map[key].ambiguous = true;
  }
}

function _addNameToNipMap_(map, name, nip) {
  var cleanName = _toTitleCase_(name);
  var canonicalName = _canonicalPersonNameKey_(name);
  var cleanNip = _normalizeImportText_(nip);
  if (!cleanNip) return;

  _addNameKeyToNipMap_(map, cleanName, cleanNip);
  _addNameKeyToNipMap_(map, canonicalName, cleanNip);
}

function _buildAtasanUserLookup_(users) {
  var byNip = {};
  var byName = {};
  (users || []).forEach(function(user) {
    if (String(user.role || '').trim().toLowerCase() !== 'atasan') return;
    var nip = _normalizeImportText_(user.nip);
    if (!nip) return;
    byNip[nip] = user;
    _addNameToNipMap_(byName, user.nama, nip);
  });
  return { byNip: byNip, byName: byName };
}

function _formatAtasanUserOnlyWarning_(rowNumber, fieldName, label, user) {
  var userName = user && user.nama ? ' (' + _toTitleCase_(user.nama) + ')' : '';
  return 'Baris ' + rowNumber + ': ' + fieldName + ' "' + label + '"' + userName +
    ' ada sebagai user role atasan, tetapi belum ada di sheet pegawai. Akun user saja belum cukup; approver ini belum bisa menyetujui cuti sampai ditambahkan sebagai pegawai.';
}

function _resolveAtasanField_(value, nameToNip, warnings, rowNumber, fieldName, knownPegawaiNips, atasanUserLookup) {
  var raw = _normalizeImportText_(value);
  if (!raw) return '';
  knownPegawaiNips = knownPegawaiNips || {};
  atasanUserLookup = atasanUserLookup || { byNip: {}, byName: {} };

  if (_isNumericOnly_(raw)) {
    if (!knownPegawaiNips[raw]) {
      if (atasanUserLookup.byNip[raw]) {
        warnings.push(_formatAtasanUserOnlyWarning_(rowNumber, fieldName, raw, atasanUserLookup.byNip[raw]));
      } else {
        warnings.push('Baris ' + rowNumber + ': ' + fieldName + ' NIP "' + raw + '" belum ditemukan sebagai pegawai; approver ini perlu ditambahkan ke sheet pegawai agar bisa menyetujui cuti.');
      }
    }
    return raw;
  }

  var cleanName = _toTitleCase_(raw);
  var found = nameToNip[cleanName] || nameToNip[_canonicalPersonNameKey_(raw)];
  if (!found) {
    var userOnly = atasanUserLookup.byName[cleanName] || atasanUserLookup.byName[_canonicalPersonNameKey_(raw)];
    if (userOnly && !userOnly.ambiguous) {
      warnings.push(_formatAtasanUserOnlyWarning_(rowNumber, fieldName, cleanName, atasanUserLookup.byNip[userOnly.nip]));
      return cleanName;
    }
    if (userOnly && userOnly.ambiguous) {
      warnings.push('Baris ' + rowNumber + ': ' + fieldName + ' "' + cleanName + '" cocok dengan beberapa user role atasan, tetapi belum jelas pegawai mana yang dimaksud; disimpan sebagai nama dan perlu dicek manual.');
      return cleanName;
    }
    warnings.push('Baris ' + rowNumber + ': ' + fieldName + ' "' + cleanName + '" belum ditemukan sebagai pegawai; disimpan sebagai nama dan perlu dilengkapi agar bisa menjadi approver.');
    return cleanName;
  }
  if (found.ambiguous) {
    warnings.push('Baris ' + rowNumber + ': ' + fieldName + ' "' + cleanName + '" ambigu; disimpan sebagai nama dan perlu dicek manual.');
    return cleanName;
  }
  return found.nip;
}

// ================================================================
//  BULK IMPORT PEGAWAI (Feature 6)
// ================================================================

function importPegawaiMassal(token, dataArray) {
  var lock = null;
  try {
    lock = LockService.getScriptLock();
    lock.waitLock(30000);

    var session = _verifySession_(token);
    if (!session || ['admin', 'super_admin'].indexOf(String(session.role || '')) === -1) {
      return { ok: false, msg: 'Akses ditolak. Hanya Admin atau Super Admin yang dapat mengimpor data pegawai.' };
    }

    if (!dataArray || !dataArray.length) return { ok: false, msg: 'Data kosong.' };

    // Server-side hard limit to avoid Apps Script timeout on accidental huge uploads.
    var maxImportRows = 5000;
    if (dataArray.length > maxImportRows) {
      return { ok: false, msg: 'Maksimal ' + maxImportRows + ' baris per import. Data Anda: ' + dataArray.length + ' baris.' };
    }
    dataArray = dataArray.map(_normalizeImportRowKeys_);

    var ss  = _getSS_();
    var shP = ss.getSheetByName(CONFIG.SH_PEGAWAI);
    var shU = ss.getSheetByName(CONFIG.SH_USERS);
    _ensureSheetColumns_(shP, _getPegawaiHeaders_());
    _ensureSheetColumns_(shU, _getUsersHeaders_());
    var actualHdr = shP.getRange(1, 1, 1, shP.getLastColumn()).getValues()[0].map(function(h) { return String(h).trim(); });
    var userHdr = shU.getRange(1, 1, 1, shU.getLastColumn()).getValues()[0].map(function(h) { return String(h).trim(); });
    var hdr = _getPegawaiHeaders_();
    var actualIndex = {};
    actualHdr.forEach(function(h, i) { actualIndex[h] = i; });
    var getExistingPegawaiValue = function(rowIdx, headerName) {
      var idx = actualIndex[headerName];
      return idx === undefined ? '' : existingPegawai[rowIdx][idx];
    };

    // Read existing data ONCE
    var existingPegawai = shP.getDataRange().getValues();
    var existingUsers   = _getSheetData_(CONFIG.SH_USERS);
    var existingNips    = {};
    var nameToNip       = {};
    for (var e = 1; e < existingPegawai.length; e++) {
      var existingNip = _normalizeImportText_(getExistingPegawaiValue(e, 'NIP'));
      if (!existingNip) continue;
      existingNips[existingNip] = e; // NIP -> row index
      _addNameToNipMap_(nameToNip, getExistingPegawaiValue(e, 'Nama'), existingNip);
    }
    var existingUserNips = {};
    existingUsers.forEach(function(u) { existingUserNips[_normalizeImportText_(u.nip)] = true; });
    var atasanUserLookup = _buildAtasanUserLookup_(existingUsers);
    var knownPegawaiNips = {};
    Object.keys(existingNips).forEach(function(nip) {
      knownPegawaiNips[nip] = true;
    });

    var inserted = 0, updated = 0, usersCreated = 0, usersPreserved = 0, errors = [], warnings = [];
    var hasIgnoredAtasan3 = dataArray.some(function(rawRow) {
      return Object.keys(rawRow || {}).some(function(key) {
        return String(key || '').trim() === 'Atasan 3' && _normalizeImportText_(rawRow[key]);
      });
    });
    if (hasIgnoredAtasan3) {
      warnings.push('Kolom Atasan 3 terdeteksi dan diabaikan sesuai kebijakan sistem: approval hanya memakai Atasan 1 dan Atasan 2.');
    }
    var newPegawaiRows = []; // rows to append to SH_PEGAWAI
    var newUserRows    = []; // rows to append to SH_USERS
    var updateCells    = []; // { row, data[] } for in-place updates
    var cleanedRows    = [];
    var seenImportNips = {};
    var queueUserIfMissing = function(nipStr, nama) {
      if (existingUserNips[nipStr]) {
        usersPreserved++;
        return;
      }
      var now = new Date().toISOString();
      var newData = {
        user_id: 'USR' + String(Date.now()) + String(Math.random()).slice(2, 6),
        nip: nipStr,
        nama: nama || '',
        email: '',
        role: 'pegawai',
        password_hash: _getDefaultUserPassword_() ? _hashPassword_(_getDefaultUserPassword_()) : '',
        aktif: true,
        created_at: now
      };
      newUserRows.push(userHdr.map(function(header) {
        return newData[header] !== undefined ? newData[header] : '';
      }));
      existingUserNips[nipStr] = true;
      usersCreated++;
    };

    // Phase 1: clean all incoming rows and add incoming names to the dictionary.
    dataArray.forEach(function(rawRow, idx) {
      try {
        var rowNumber = idx + 1;
        var row = _cleanImportPegawaiRow_(rawRow, hdr);
        if (!row.NIP) { errors.push('Baris ' + rowNumber + ': NIP kosong'); return; }
        var nipStr = _normalizeImportText_(row.NIP);
        if (!/^[0-9]{18}$/.test(nipStr)) {
          errors.push('Baris ' + rowNumber + ': NIP wajib 18 digit angka.');
          return;
        }
        row.NIP = nipStr;

        // N1/N2 are finalized after detecting insert vs update, so blank import cells do not
        // overwrite existing balances.
        if (row.N1 !== undefined && row.N1 !== '') row.N1 = _capCarryoverQuota_(row.N1);
        if (row.N2 !== undefined && row.N2 !== '') row.N2 = _capAnnualQuota_(row.N2);

        cleanedRows.push({ rowNumber: rowNumber, data: row });
        _addNameToNipMap_(nameToNip, row.Nama, nipStr);
        knownPegawaiNips[nipStr] = true;
      } catch(e1) {
        errors.push('Baris ' + (idx+1) + ': ' + e1.message);
      }
    });

    // Phase 2: resolve Atasan by using the complete existing + incoming dictionary.
    cleanedRows.forEach(function(item) {
      try {
        var row = item.data;
        var nipStr = row.NIP;

        if (seenImportNips[nipStr]) {
          warnings.push('Baris ' + item.rowNumber + ': NIP ' + nipStr + ' duplikat dalam file import; baris dilewati.');
          return;
        }
        seenImportNips[nipStr] = true;

        var existingRowIdx = existingNips[nipStr];
        if (row.N1 === undefined || row.N1 === '') {
          row.N1 = existingRowIdx !== undefined ? getExistingPegawaiValue(existingRowIdx, 'N1') : 0;
        }
        if (row.N2 === undefined || row.N2 === '') {
          row.N2 = existingRowIdx !== undefined ? getExistingPegawaiValue(existingRowIdx, 'N2') : CUTI_TAHUNAN_QUOTA;
        }
        row.N1 = _capCarryoverQuota_(row.N1);
        row.N2 = _capAnnualQuota_(row.N2);

        var importPangkat = row['Pangkat Pegawai Saat Ini'] !== undefined
          ? row['Pangkat Pegawai Saat Ini']
          : (existingRowIdx !== undefined ? getExistingPegawaiValue(existingRowIdx, 'Pangkat Pegawai Saat Ini') : '');
        var importGolongan = row['Golongan Pegawai Saat Ini'] !== undefined
          ? row['Golongan Pegawai Saat Ini']
          : (existingRowIdx !== undefined ? getExistingPegawaiValue(existingRowIdx, 'Golongan Pegawai Saat Ini') : '');
        var pangkatGolongan = _canonicalPangkatGolongan_(importPangkat, importGolongan);
        if (!pangkatGolongan) {
          errors.push('Baris ' + item.rowNumber + ': pasangan Pangkat/Golongan tidak sesuai data referensi.');
          return;
        }
        row['Pangkat Pegawai Saat Ini'] = pangkatGolongan.pangkat;
        row['Golongan Pegawai Saat Ini'] = pangkatGolongan.golongan;
        if (existingRowIdx !== undefined && row['Unit Kerja'] === undefined) {
          row['Unit Kerja'] = _defaultUnitKerja_(getExistingPegawaiValue(existingRowIdx, 'Unit Kerja'));
        } else {
          row['Unit Kerja'] = _defaultUnitKerja_(row['Unit Kerja']);
        }

        row['Atasan 1'] = _resolveAtasanField_(row['Atasan 1'], nameToNip, warnings, item.rowNumber, 'Atasan 1', knownPegawaiNips, atasanUserLookup);
        row['Atasan 2'] = _resolveAtasanField_(row['Atasan 2'], nameToNip, warnings, item.rowNumber, 'Atasan 2', knownPegawaiNips, atasanUserLookup);

        if (existingNips[nipStr] !== undefined) {
          // UPDATE: build updated row
          var rowIdx = existingNips[nipStr];
          var updRow = actualHdr.map(function(h) { return row[h] !== undefined ? row[h] : getExistingPegawaiValue(rowIdx, h); });
          updateCells.push({ rowNum: rowIdx + 1, data: updRow });
          updated++;
          queueUserIfMissing(nipStr, row.Nama || getExistingPegawaiValue(rowIdx, 'Nama'));
        } else {
          // INSERT: build new row
          var newRow = actualHdr.map(function(h) { return row[h] !== undefined ? row[h] : ''; });
          newPegawaiRows.push(newRow);
          existingNips[nipStr] = true; // prevent duplicates within same batch

          // Auto-create user only when the NIP has no account yet.
          queueUserIfMissing(nipStr, row.Nama || '');
          inserted++;
        }
      } catch(e2) {
        errors.push('Baris ' + item.rowNumber + ': ' + e2.message);
      }
    });

    // BATCH WRITE: Updates (in-place), grouped by consecutive sheet rows.
    updateCells.sort(function(a, b) { return a.rowNum - b.rowNum; });
    var updateGroup = [];
    var updateGroupStart = null;
    var flushUpdateGroup = function() {
      if (!updateGroup.length) return;
      _writeRowsWithPlainTextColumns_(shP, actualHdr, updateGroupStart, updateGroup, ['NIP', 'Atasan 1', 'Atasan 2']);
      updateGroup = [];
      updateGroupStart = null;
    };
    updateCells.forEach(function(cell) {
      if (!updateGroup.length) {
        updateGroupStart = cell.rowNum;
        updateGroup.push(cell.data);
        return;
      }
      if (cell.rowNum === updateGroupStart + updateGroup.length) {
        updateGroup.push(cell.data);
      } else {
        flushUpdateGroup();
        updateGroupStart = cell.rowNum;
        updateGroup.push(cell.data);
      }
    });
    flushUpdateGroup();

    // BATCH WRITE: New pegawai rows
    if (newPegawaiRows.length > 0) {
      var lastRow = shP.getLastRow();
      _writeRowsWithPlainTextColumns_(shP, actualHdr, lastRow + 1, newPegawaiRows, ['NIP', 'Atasan 1', 'Atasan 2']);
    }

    // BATCH WRITE: New user rows
    if (newUserRows.length > 0) {
      var lastUserRow = shU.getLastRow();
      _writeRowsWithPlainTextColumns_(shU, userHdr, lastUserRow + 1, newUserRows, ['nip']);
    }

    SpreadsheetApp.flush();
    return {
      ok: true,
      msg: 'Import selesai. Ditambahkan: ' + inserted + ', Diperbarui: ' + updated +
           ', Dilewati: ' + (dataArray.length - inserted - updated) +
           (usersCreated ? ', User dibuat: ' + usersCreated : '') +
           (warnings.length ? ', Warning: ' + warnings.length : '') +
           (errors.length ? ', Error: ' + errors.length : ''),
      totalRows: dataArray.length,
      inserted: inserted,
      updated: updated,
      skipped: dataArray.length - inserted - updated,
      usersCreated: usersCreated,
      usersPreserved: usersPreserved,
      errors: errors,
      warnings: warnings
    };
  } catch(e) { return { ok: false, msg: e.message }; }
  finally {
    if (lock && lock.hasLock()) lock.releaseLock();
  }
}

// ================================================================
//  YEARLY RESET QUOTA (Feature 7)
// ================================================================
