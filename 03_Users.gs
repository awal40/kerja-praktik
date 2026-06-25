function getUsers(token) {
  try {
    var session = _verifySession_(token);
    if (!session || session.role !== 'super_admin') {
      return { ok: false, msg: 'Akses ditolak. Hanya Super Admin yang dapat melihat data user.' };
    }

    var safeUsers = _getSheetData_(CONFIG.SH_USERS).map(function(user) {
      var safeUser = {};
      Object.keys(user).forEach(function(key) {
        if (key !== 'password_hash') safeUser[key] = user[key];
      });
      return safeUser;
    });
    return { ok: true, data: safeUsers };
  } catch(e) { return { ok: false, msg: e.message }; }
}

function saveUser(token, data) {
  var lock = null;
  try {
    lock = LockService.getScriptLock();
    lock.waitLock(30000);

    var session = _verifySession_(token);
    if (!session || session.role !== 'super_admin') {
      return { ok: false, msg: 'Akses ditolak. Hanya Super Admin yang dapat menyimpan user.' };
    }

    data = data || {};
    data.nip = _normalizePersonRef_(data.nip);
    data.email = String(data.email || '').trim();
    data.role = String(data.role || '').trim().toLowerCase();
    var allowedRoles = ['super_admin', 'admin', 'pegawai', 'atasan'];
    if (allowedRoles.indexOf(data.role) === -1) {
      return { ok: false, msg: 'Role user tidak valid.' };
    }
    if (!data.nip) {
      return { ok: false, msg: 'NIP / Username wajib diisi.' };
    }
    if (data.role === 'pegawai' || data.role === 'atasan') {
      if (!/^[0-9]{18}$/.test(data.nip)) {
        return { ok: false, msg: 'NIP untuk Pegawai atau Atasan wajib 18 digit angka.' };
      }
    } else if (!/^[A-Za-z0-9._-]+$/.test(data.nip)) {
      return { ok: false, msg: 'Username Admin hanya boleh berisi huruf, angka, titik, underscore, atau tanda hubung.' };
    }
    if (data.email && !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(data.email)) {
      return { ok: false, msg: 'Format email tidak valid.' };
    }

    var ss  = _getSS_();
    var sh  = ss.getSheetByName(CONFIG.SH_USERS);
    _ensureSheetColumns_(sh, _getUsersHeaders_());
    var now = new Date().toISOString();
    var hdr = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(function(h) { return String(h).trim(); });
    var rows = sh.getDataRange().getValues();
    var iUserId = hdr.indexOf('user_id');
    var iNip = hdr.indexOf('nip');
    var iNama = hdr.indexOf('nama');
    var iEmail = hdr.indexOf('email');
    var iRole = hdr.indexOf('role');
    var iHash = hdr.indexOf('password_hash');
    var iAktif = hdr.indexOf('aktif');
    var targetRow = -1;

    if (data.user_id) {
      for (var i = 1; i < rows.length; i++) {
        if (String(rows[i][iUserId]) === String(data.user_id)) {
          targetRow = i;
          break;
        }
      }
      if (targetRow < 0) return { ok: false, msg: 'User tidak ditemukan.' };
      if (_normalizePersonRef_(rows[targetRow][iNip]) !== data.nip) {
        return { ok: false, msg: 'NIP / Username tidak dapat diubah dari menu Manajemen User. Gunakan Data Pegawai untuk perubahan NIP.' };
      }
    }

    for (var rowIndex = 1; rowIndex < rows.length; rowIndex++) {
      if (rowIndex !== targetRow && _normalizePersonRef_(rows[rowIndex][iNip]) === data.nip) {
        return { ok: false, msg: 'NIP / Username sudah digunakan oleh akun lain.' };
      }
    }

    if (targetRow >= 0) {
      if (iNama >= 0) rows[targetRow][iNama] = data.nama;
      if (iEmail >= 0) rows[targetRow][iEmail] = data.email;
      if (iRole >= 0) rows[targetRow][iRole] = data.role;
      if (iAktif >= 0) rows[targetRow][iAktif] = data.aktif !== undefined ? data.aktif : true;
      if (data.password && iHash >= 0) rows[targetRow][iHash] = _hashPassword_(data.password);
      _writeRowsWithPlainTextColumns_(sh, hdr, targetRow + 1, [rows[targetRow]], ['nip']);
      SpreadsheetApp.flush();
      return { ok: true, msg: 'User berhasil diperbarui.' };
    }

    var newId = 'USR' + String(Date.now()) + String(Math.random()).slice(2, 6);
    var initialPassword = data.password || _getDefaultUserPassword_();
    if (!initialPassword) {
      return {
        ok: false,
        msg: 'Password wajib diisi atau set Script Property DEFAULT_USER_PASSWORD terlebih dahulu.'
      };
    }

    var newData = {
      user_id: newId,
      nip: data.nip,
      nama: data.nama,
      email: data.email,
      role: data.role,
      password_hash: _hashPassword_(initialPassword),
      aktif: data.aktif !== undefined ? data.aktif : true,
      created_at: now
    };
    var newRow = hdr.map(function(header) {
      return newData[header] !== undefined ? newData[header] : '';
    });
    _appendRowsWithPlainTextColumns_(sh, hdr, [newRow], ['nip']);
    SpreadsheetApp.flush();
    return { ok: true, msg: 'User berhasil ditambahkan.', user_id: newId };
  } catch(e) { return { ok: false, msg: e.message }; }
  finally {
    if (lock && lock.hasLock()) lock.releaseLock();
  }
}

function deleteUser(token, userId) {
  try {
    var session = _verifySession_(token);
    if (!session || session.role !== 'super_admin') {
      return { ok: false, msg: 'Akses ditolak. Hanya Super Admin yang dapat menghapus user.' };
    }
    if (String(userId) === String(session.user_id)) {
      return { ok: false, msg: 'Tidak bisa menghapus akun sendiri.' };
    }

    var ss = _getSS_();
    var shU = ss.getSheetByName(CONFIG.SH_USERS);
    var userRows = shU.getDataRange().getValues();
    var userHdr = userRows[0].map(function(h) { return String(h).trim(); });
    var iUserId = userHdr.indexOf('user_id');
    var iNip = userHdr.indexOf('nip');
    var targetNip = '';
    var deletedUsers = 0;
    var deletedPegawai = 0;

    for (var i = 1; i < userRows.length; i++) {
      if (String(userRows[i][iUserId]) === String(userId)) {
        targetNip = String(userRows[i][iNip] || '');
        break;
      }
    }
    if (!targetNip) return { ok: false, msg: 'User tidak ditemukan.' };

    for (var u = userRows.length - 1; u >= 1; u--) {
      if (String(userRows[u][iUserId]) === String(userId)) {
        shU.deleteRow(u + 1);
        deletedUsers++;
      }
    }

    var shP = ss.getSheetByName(CONFIG.SH_PEGAWAI);
    if (shP && targetNip) {
      var pegRows = shP.getDataRange().getValues();
      var pegHdr = pegRows[0].map(function(h) { return String(h).trim(); });
      var iPegNip = pegHdr.indexOf('NIP');
      for (var p = pegRows.length - 1; p >= 1; p--) {
        if (String(pegRows[p][iPegNip]) === String(targetNip)) {
          shP.deleteRow(p + 1);
          deletedPegawai++;
        }
      }
    }

    SpreadsheetApp.flush();
    return {
      ok: true,
      msg: 'User berhasil dihapus.',
      deletedUsers: deletedUsers,
      deletedPegawai: deletedPegawai
    };
  } catch(e) { return { ok: false, msg: e.message }; }
}

function deleteAllUsers(token) {
  try {
    var session = _verifySession_(token);
    if (!session || session.role !== 'super_admin') {
      return { ok: false, msg: 'Akses ditolak. Hanya Super Admin yang dapat menghapus semua user.' };
    }

    var ss = _getSS_();
    var shU = ss.getSheetByName(CONFIG.SH_USERS);
    if (!shU || shU.getLastRow() <= 1) {
      return { ok: true, msg: 'Tidak ada user yang dapat dihapus.', deletedUsers: 0, keptSuperAdmins: 0 };
    }

    var userRows = shU.getDataRange().getValues();
    var userHdr = userRows[0].map(function(h) { return String(h).trim(); });
    var iUserId = userHdr.indexOf('user_id');
    var iNip = userHdr.indexOf('nip');
    var iRole = userHdr.indexOf('role');
    var deletedUserNips = {};
    var deletedUsers = 0;
    var deletedPegawai = 0;
    var keptSuperAdmins = 0;

    for (var u = userRows.length - 1; u >= 1; u--) {
      var role = String(userRows[u][iRole] || '');
      var userId = String(userRows[u][iUserId] || '');
      if (role === 'super_admin' || userId === String(session.user_id)) {
        keptSuperAdmins++;
        continue;
      }
      var nip = String(userRows[u][iNip] || '');
      if (nip) deletedUserNips[nip] = true;
      shU.deleteRow(u + 1);
      deletedUsers++;
    }

    var shP = ss.getSheetByName(CONFIG.SH_PEGAWAI);
    if (shP && Object.keys(deletedUserNips).length) {
      var pegRows = shP.getDataRange().getValues();
      var pegHdr = pegRows[0].map(function(h) { return String(h).trim(); });
      var iPegNip = pegHdr.indexOf('NIP');
      for (var p = pegRows.length - 1; p >= 1; p--) {
        if (deletedUserNips[String(pegRows[p][iPegNip] || '')]) {
          shP.deleteRow(p + 1);
          deletedPegawai++;
        }
      }
    }

    SpreadsheetApp.flush();
    return {
      ok: true,
      msg: 'Semua user non-super admin dan data pegawai terkait berhasil dihapus.',
      deletedUsers: deletedUsers,
      deletedPegawai: deletedPegawai,
      keptSuperAdmins: keptSuperAdmins
    };
  } catch(e) { return { ok: false, msg: e.message }; }
}

function resetPassword(token, userId) {
  try {
    var session = _verifySession_(token);
    if (!session || session.role !== 'super_admin') {
      return { ok: false, msg: 'Akses ditolak. Hanya Super Admin yang dapat reset password.' };
    }

    var ss   = _getSS_();
    var sh   = ss.getSheetByName(CONFIG.SH_USERS);
    _ensureSheetColumns_(sh, _getUsersHeaders_());
    var rows = sh.getDataRange().getValues();
    var hdr = rows[0].map(function(h) { return String(h).trim(); });
    var iUserId = hdr.indexOf('user_id');
    var iHash = hdr.indexOf('password_hash');
    if (iUserId < 0 || iHash < 0) {
      return { ok: false, msg: 'Kolom user_id/password_hash tidak ditemukan pada sheet users.' };
    }
    var defaultPassword = _getDefaultUserPassword_();
    if (!defaultPassword) {
      return {
        ok: false,
        msg: 'Reset password belum dikonfigurasi. Isi Script Property DEFAULT_USER_PASSWORD terlebih dahulu.'
      };
    }
    for (var i = 1; i < rows.length; i++) {
      if (String(rows[i][iUserId]) === String(userId)) {
        sh.getRange(i + 1, iHash + 1).setValue(_hashPassword_(defaultPassword));
        SpreadsheetApp.flush();
        return { ok: true, msg: 'Password berhasil dikembalikan ke password default yang dikonfigurasi.' };
      }
    }
    return { ok: false, msg: 'User tidak ditemukan.' };
  } catch(e) { return { ok: false, msg: e.message }; }
}

function updateSelfProfile(token, data) {
  try {
    var session = _verifySession_(token);
    if (!session) return { ok: false, msg: 'Sesi berakhir. Silakan login ulang.' };

    var email = String((data && data.email) || '').trim();
    if (email && !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) {
      return { ok: false, msg: 'Format email tidak valid.' };
    }

    var ss = _getSS_();
    var shU = ss.getSheetByName(CONFIG.SH_USERS);
    var hdrU = shU.getRange(1, 1, 1, shU.getLastColumn()).getValues()[0].map(function(h) { return String(h).trim(); });
    var rowsU = shU.getDataRange().getValues();
    var iUNip = hdrU.indexOf('nip');
    var iUEmail = hdrU.indexOf('email');
    var userUpdated = false;
    var changed = false;

    for (var i = 1; i < rowsU.length; i++) {
      if (String(rowsU[i][iUNip]) === String(session.nip)) {
        var currentUserEmail = iUEmail >= 0 ? String(rowsU[i][iUEmail] || '').trim() : '';
        if (iUEmail >= 0 && currentUserEmail !== email) {
          rowsU[i][iUEmail] = email;
          _writeRowsWithPlainTextColumns_(shU, hdrU, i + 1, [rowsU[i]], ['nip']);
          changed = true;
        }
        userUpdated = true;
        break;
      }
    }
    if (!userUpdated) return { ok: false, msg: 'User tidak ditemukan.' };

    var shP = ss.getSheetByName(CONFIG.SH_PEGAWAI);
    if (shP) {
      var hdrP = shP.getRange(1, 1, 1, shP.getLastColumn()).getValues()[0].map(function(h) { return String(h).trim(); });
      var rowsP = shP.getDataRange().getValues();
      var iPNip = hdrP.indexOf('NIP');
      var iPEmail = hdrP.indexOf('Email');
      if (iPEmail < 0) iPEmail = hdrP.indexOf('email');

      for (var p = 1; p < rowsP.length; p++) {
        if (String(rowsP[p][iPNip]) === String(session.nip)) {
          var currentPegawaiEmail = iPEmail >= 0 ? String(rowsP[p][iPEmail] || '').trim() : '';
          if (iPEmail >= 0 && currentPegawaiEmail !== email) {
            rowsP[p][iPEmail] = email;
            _writeRowsWithPlainTextColumns_(shP, hdrP, p + 1, [rowsP[p]], ['NIP', 'Atasan 1', 'Atasan 2']);
            changed = true;
          }
          break;
        }
      }
    }

    session.email = email;
    CacheService.getScriptCache().put('session_' + token, JSON.stringify(session), 21600);
    if (!changed) {
      return { ok: true, unchanged: true, msg: 'Alamat email masih sama. Tidak ada data yang diperbarui.', user: session };
    }
    SpreadsheetApp.flush();
    return { ok: true, unchanged: false, msg: 'Email berhasil diperbarui.', user: session };
  } catch(e) { return { ok: false, msg: e.message }; }
}

function changeUserPassword(token, currentPw, newPw) {
  try {
    var session = _verifySession_(token);
    if (!session) return { ok: false, msg: 'Sesi berakhir. Silakan login ulang.' };
    if (!newPw || String(newPw).length < 6) return { ok: false, msg: 'Password baru minimal 6 karakter.' };

    var ss = _getSS_();
    var sh = ss.getSheetByName(CONFIG.SH_USERS);
    var hdr = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(function(h) { return String(h).trim(); });
    var rows = sh.getDataRange().getValues();
    var iNip = hdr.indexOf('nip');
    var iHash = hdr.indexOf('password_hash');

    for (var i = 1; i < rows.length; i++) {
      if (String(rows[i][iNip]) === String(session.nip)) {
        if (!_verifyPassword_(currentPw || '', rows[i][iHash])) {
          return { ok: false, msg: 'Password lama salah!' };
        }
        rows[i][iHash] = _hashPassword_(String(newPw));
        _writeRowsWithPlainTextColumns_(sh, hdr, i + 1, [rows[i]], ['nip']);
        SpreadsheetApp.flush();
        return { ok: true, msg: 'Password berhasil diubah.' };
      }
    }
    return { ok: false, msg: 'User tidak ditemukan.' };
  } catch(e) { return { ok: false, msg: e.message }; }
}
