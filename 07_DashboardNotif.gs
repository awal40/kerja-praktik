function getDashboardStats(token) {
  try {
    var session = _verifySession_(token);
    if (!session) return { ok: false, msg: 'Sesi berakhir. Silakan login ulang.' };
    var role = String(session.role || '');
    var nip = session.nip;
    var pegawaiList = _getSheetData_(CONFIG.SH_PEGAWAI);
    var cutiList    = _getSheetData_(CONFIG.SH_CUTI);
    var userList    = _getSheetData_(CONFIG.SH_USERS);

    if (['pegawai', 'atasan', 'admin', 'super_admin'].indexOf(role) === -1) {
      return { ok: false, msg: 'Role pengguna tidak berwenang melihat dashboard.' };
    }

    var dashboardCutiList = cutiList;
    if (role !== 'admin' && role !== 'super_admin') {
      var ownNip = _normalizePersonRef_(nip);
      dashboardCutiList = cutiList.filter(function(r) {
        return _normalizePersonRef_(r.nip_pegawai) === ownNip;
      });
    }

    var approvalPendingForUser = 0;
    if (role === 'atasan') {
      var targetNip = _normalizePersonRef_(nip);
      var approvalResponse = _getCutiListForSession_(session, { view: 'approval' });
      if (approvalResponse.ok) {
        approvalPendingForUser = approvalResponse.data.filter(function(r) {
          var status = String(r.status || '').trim().toUpperCase();
          return (status === 'PENDING_ATASAN_1' && _normalizePersonRef_(r.nip_atasan1_target) === targetNip) ||
                 (status === 'PENDING_ATASAN_2' && _normalizePersonRef_(r.nip_atasan2_target) === targetNip);
        }).length;
      }
    }

    return { ok: true, data: {
      total_pegawai : pegawaiList.length,
      total_users   : userList.length,
      total_pengajuan: dashboardCutiList.length,
      cuti_pending  : dashboardCutiList.filter(function(r){ return r.status==='PENDING_ATASAN_1' || r.status==='PENDING_ATASAN_2'; }).length,
      cuti_approved : dashboardCutiList.filter(function(r){ return r.status==='APPROVED'; }).length,
      cuti_rejected : dashboardCutiList.filter(function(r){ return r.status==='REJECTED'; }).length,
      cuti_perubahan: dashboardCutiList.filter(function(r){ return r.status==='PERUBAHAN' || r.status==='REVISED'; }).length,
      cuti_ditangguhkan: dashboardCutiList.filter(function(r){ return r.status==='DITANGGUHKAN'; }).length,
      total_cuti    : dashboardCutiList.length,
      approval_pending_for_user: approvalPendingForUser,
      gender_summary: _dashboardGenderSummary_(pegawaiList),
      unit_summary: _dashboardUnitSummary_(pegawaiList),
      golongan_summary: _dashboardGolonganSummary_(pegawaiList),
      jabatan_summary: _dashboardJabatanSummary_(pegawaiList),
      cuti_status_summary: _dashboardCutiStatusSummary_(dashboardCutiList)
    }};
  } catch(e) { return { ok: false, msg: e.message }; }
}

// ================================================================
//  HELPERS INTERNAL
// ================================================================

function _dashboardGenderSummary_(pegawaiList) {
  var summary = { laki_laki: 0, perempuan: 0, lainnya: 0 };
  (pegawaiList || []).forEach(function(p) {
    var jk = String(p['Jenis Kelamin'] || '').trim().toUpperCase();
    if (jk === 'L' || jk === 'LAKI-LAKI' || jk === 'LAKI LAKI') summary.laki_laki++;
    else if (jk === 'P' || jk === 'PEREMPUAN') summary.perempuan++;
    else summary.lainnya++;
  });
  return summary;
}

function _dashboardUnitSummary_(pegawaiList) {
  var summary = { terisi: 0, belum_diisi: 0 };
  (pegawaiList || []).forEach(function(p) {
    if (_normalizePersonRef_(p['Unit Kerja']) === _defaultUnitKerja_()) summary.terisi++;
    else summary.belum_diisi++;
  });
  summary.total = summary.terisi + summary.belum_diisi;
  return summary;
}

function _dashboardCutiStatusSummary_(cutiList) {
  var summary = {
    disetujui: 0,
    menunggu: 0,
    ditolak: 0,
    ditangguhkan: 0,
    perubahan: 0,
    total: 0
  };
  (cutiList || []).forEach(function(r) {
    var status = String(r.status || '').trim().toUpperCase();
    summary.total++;
    if (status === 'APPROVED') summary.disetujui++;
    else if (status === 'PENDING_ATASAN_1' || status === 'PENDING_ATASAN_2' || status === 'PENDING') summary.menunggu++;
    else if (status === 'REJECTED') summary.ditolak++;
    else if (status === 'DITANGGUHKAN') summary.ditangguhkan++;
    else if (status === 'PERUBAHAN' || status === 'REVISED') summary.perubahan++;
  });
  return summary;
}

function _dashboardJabatanSummary_(pegawaiList) {
  var summary = { struktural: 0, fungsional_umum: 0, fungsional_tertentu: 0, belum_diisi: 0 };
  var aliases = _getPegawaiJabatanAliasGroups_();
  (pegawaiList || []).forEach(function(p) {
    var jft = _getObjectValueByHeaderAliases_(p, aliases.jft, _normalizePegawaiJabatanValue_);
    var jfu = _getObjectValueByHeaderAliases_(p, aliases.jfu, _normalizePegawaiJabatanValue_);
    var struktural = _getObjectValueByHeaderAliases_(p, aliases.struktural, _normalizePegawaiJabatanValue_);
    if (jft) summary.fungsional_tertentu++;
    else if (jfu) summary.fungsional_umum++;
    else if (struktural) summary.struktural++;
    else summary.belum_diisi++;
  });
  return summary;
}

function _dashboardGolonganSummary_(pegawaiList) {
  var counts = {};
  (pegawaiList || []).forEach(function(p) {
    var label = _dashboardGolonganLabel_(p['Golongan Pegawai Saat Ini']);
    counts[label] = (counts[label] || 0) + 1;
  });
  return Object.keys(counts).map(function(label) {
    return {
      label: label,
      value: counts[label],
      order: _dashboardGolonganOrder_(label)
    };
  }).sort(function(a, b) {
    if (a.order !== b.order) return a.order - b.order;
    return a.label < b.label ? -1 : (a.label > b.label ? 1 : 0);
  });
}

function _dashboardGolonganLabel_(value) {
  var raw = String(value || '').trim();
  if (!raw) return 'Belum Diisi';
  var group = raw.split('/')[0].trim().toUpperCase();
  var roman = group.match(/^(XIV|XIII|XII|XI|IX|VIII|VII|VI|IV|III|II|X|V|I)/);
  if (roman) return 'Golongan ' + roman[1];
  var numeric = group.match(/^([0-9]+)/);
  if (numeric) return 'Golongan ' + numeric[1];
  return 'Golongan ' + group;
}

function _dashboardGolonganOrder_(label) {
  var romanMap = { I: 1, II: 2, III: 3, IV: 4, V: 5, VI: 6, VII: 7, VIII: 8, IX: 9, X: 10, XI: 11, XII: 12, XIII: 13, XIV: 14 };
  var raw = String(label || '').replace('Golongan ', '').trim().toUpperCase();
  if (romanMap[raw]) return romanMap[raw];
  var numeric = parseInt(raw, 10);
  if (!isNaN(numeric)) return numeric;
  return 999;
}

function _notificationEventAt_(cutiRow) {
  return cutiRow && (cutiRow.updated_at || cutiRow.created_at || '');
}

function _isUnreadNotification_(eventAt, readAt) {
  var eventMs = new Date(eventAt || 0).getTime();
  if (!eventMs) return false;
  var readRaw = String(readAt || '').trim();
  if (!readRaw) return true;
  var readMs = new Date(readRaw).getTime();
  if (!readMs) return true;
  return eventMs > readMs;
}

function _isRecentNotification_(eventAt, days) {
  var eventMs = new Date(eventAt || 0).getTime();
  if (!eventMs) return false;
  var windowMs = (Number(days) || 30) * 24 * 60 * 60 * 1000;
  return eventMs >= new Date().getTime() - windowMs;
}

function _isPegawaiStatusNotification_(status) {
  status = String(status || '').trim().toUpperCase();
  return status === 'APPROVED' ||
         status === 'PERUBAHAN' ||
         status === 'DITANGGUHKAN' ||
         status === 'REJECTED';
}

function _getApprovalNotificationLevel_(cutiRow, targetNip, lookup) {
  var status = String(cutiRow && cutiRow.status || '').trim().toUpperCase();
  if (status !== 'PENDING_ATASAN_1' && status !== 'PENDING_ATASAN_2') return 0;

  targetNip = _normalizePersonRef_(targetNip);
  var applicantNip = _normalizePersonRef_(cutiRow.nip_pegawai);
  var pegawai = lookup && lookup.byNip ? lookup.byNip[applicantNip] : null;
  if (!pegawai) return 0;

  var target1 = _normalizePersonRef_(cutiRow.nip_atasan1_target);
  var target2 = _normalizePersonRef_(cutiRow.nip_atasan2_target);
  if (!target1) target1 = _resolvePegawaiRefToNip_(pegawai['Atasan 1'], lookup);
  if (!target2) target2 = _resolvePegawaiRefToNip_(pegawai['Atasan 2'], lookup);

  if (status === 'PENDING_ATASAN_1' && target1 === targetNip) return 1;
  if (status === 'PENDING_ATASAN_2' && target2 === targetNip) return 2;
  return 0;
}

function getNotifCount(token) {
  try {
    var session = _verifySession_(token);
    if (!session) return { ok: false, count: 0, approvalPendingCount: 0, msg: 'Sesi berakhir. Silakan login ulang.' };
    var role = String(session.role || '');
    var nip = session.nip;
    var cutiAll = _getSheetData_(CONFIG.SH_CUTI);
    var count = 0;
    var approvalPendingCount = 0;

    if (role === 'atasan') {
      var lookup = _buildPegawaiLookup_();
      var targetNip = _normalizePersonRef_(nip);
      cutiAll.forEach(function(c) {
        var level = _getApprovalNotificationLevel_(c, targetNip, lookup);
        if (!level) return;
        approvalPendingCount++;
        var readField = level === 1 ? 'notif_atasan1_read_at' : 'notif_atasan2_read_at';
        if (_isUnreadNotification_(_notificationEventAt_(c), c[readField])) count++;
      });
    } else if (role === 'admin' || role === 'super_admin') {
      count = 0;
    } else if (role === 'pegawai') {
      cutiAll.forEach(function(c) {
        var eventAt = _notificationEventAt_(c);
        if (_normalizePersonRef_(c.nip_pegawai) === _normalizePersonRef_(nip) &&
            _isPegawaiStatusNotification_(c.status) &&
            _isRecentNotification_(eventAt, 30) &&
            _isUnreadNotification_(eventAt, c.notif_pegawai_read_at)) {
          count++;
        }
      });
    }
    return { ok: true, count: count, approvalPendingCount: approvalPendingCount };
  } catch(e) { return { ok: false, count: 0, approvalPendingCount: 0, msg: e.message }; }
}

function markNotifRead(token) {
  var lock = null;
  try {
    var session = _verifySession_(token);
    if (!session) return { ok: false, count: 0, approvalPendingCount: 0, msg: 'Sesi berakhir. Silakan login ulang.' };

    var role = String(session.role || '');
    if (['pegawai', 'atasan', 'admin', 'super_admin'].indexOf(role) === -1) {
      return { ok: false, count: 0, approvalPendingCount: 0, msg: 'Role pengguna tidak valid.' };
    }
    if (role === 'admin' || role === 'super_admin') {
      return { ok: true, count: 0, approvalPendingCount: 0 };
    }

    lock = LockService.getScriptLock();
    lock.waitLock(30000);

    var ss = _getSS_();
    var sh = _ensureCutiSchema_(ss);
    var hdr = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(function(h) { return String(h).trim(); });
    var rows = sh.getDataRange().getValues();
    var now = new Date().toISOString();
    var nip = _normalizePersonRef_(session.nip);
    var lookup = role === 'atasan' ? _buildPegawaiLookup_() : null;

    var col = function(name) { return hdr.indexOf(name); };
    var rowVal = function(row, name) {
      var idx = col(name);
      return idx >= 0 ? row[idx] : '';
    };
    var setCell = function(rowIndex, name, value) {
      var idx = col(name);
      if (idx >= 0) sh.getRange(rowIndex + 1, idx + 1).setValue(value);
    };

    for (var i = 1; i < rows.length; i++) {
      var rowObj = {};
      hdr.forEach(function(name, idx) { rowObj[name] = rows[i][idx]; });

      if (role === 'pegawai') {
        var eventAt = _notificationEventAt_(rowObj);
        if (_normalizePersonRef_(rowVal(rows[i], 'nip_pegawai')) === nip &&
            _isPegawaiStatusNotification_(rowVal(rows[i], 'status')) &&
            _isRecentNotification_(eventAt, 30)) {
          setCell(i, 'notif_pegawai_read_at', now);
        }
      } else if (role === 'atasan') {
        var level = _getApprovalNotificationLevel_(rowObj, nip, lookup);
        if (level === 1) setCell(i, 'notif_atasan1_read_at', now);
        if (level === 2) setCell(i, 'notif_atasan2_read_at', now);
      }
    }

    SpreadsheetApp.flush();
    return getNotifCount(token);
  } catch(e) {
    return { ok: false, count: 0, approvalPendingCount: 0, msg: e.message };
  } finally {
    if (lock && lock.hasLock()) lock.releaseLock();
  }
}
