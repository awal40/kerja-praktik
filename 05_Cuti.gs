function _parseLeaveQuota_(value) {
  var parsed = parseInt(value, 10);
  return isNaN(parsed) ? 0 : Math.max(0, parsed);
}

function _capCarryoverQuota_(value) {
  return Math.min(_parseLeaveQuota_(value), CUTI_CARRYOVER_MAX);
}

function _calculateCarryoverQuota_(value) {
  return _capCarryoverQuota_(Math.floor(_parseLeaveQuota_(value) / 2));
}

function _capAnnualQuota_(value) {
  return Math.min(_parseLeaveQuota_(value), CUTI_TAHUNAN_QUOTA);
}

function _isCutiTahunan_(jenisCuti) {
  return String(jenisCuti || '').trim().toLowerCase() === 'cuti tahunan';
}

function _getSaldoCutiByNip_(nip) {
  try {
    var pegawai = _getPegawaiByNip_(nip);
    if (!pegawai) return { ok: false, msg: 'Pegawai tidak ditemukan.' };

    var n1 = _capCarryoverQuota_(pegawai.N1);
    var n2 = _capAnnualQuota_(pegawai.N2);
    var tahun = CONFIG.TAHUN;

    // Return format compatible with PDF generation
    return { ok: true, data: {
      'N'  : { tahun: tahun,     sisa: n2, jatah: CUTI_TAHUNAN_QUOTA, terpakai: CUTI_TAHUNAN_QUOTA - n2 },
      'N-1': { tahun: tahun - 1, sisa: n1, jatah: CUTI_CARRYOVER_MAX, terpakai: CUTI_CARRYOVER_MAX - n1 },
      'N-2': { tahun: tahun - 2, sisa: 0,  jatah: 0,  terpakai: 0 },
      N1: n1,
      N2: n2,
      total: n1 + n2
    }};
  } catch(e) { return { ok: false, msg: e.message }; }
}

function getSaldoCuti(token) {
  try {
    var session = _verifySession_(token);
    if (!session) return { ok: false, msg: 'Sesi berakhir. Silakan login ulang.' };
    return _getSaldoCutiByNip_(session.nip);
  } catch(e) { return { ok: false, msg: e.message }; }
}

/**
 * Deduct leave balance from SH_PEGAWAI. Priority: N1 (previous year) first, then N2 (current year).
 * Returns exact debit split so a later refund can restore the same buckets.
 */

function _deductLeaveBalance_(nip, days, jenisCuti) {
  try {
    if (!_isCutiTahunan_(jenisCuti)) {
      return { ok: true, skipped: true, reason: 'Saldo hanya dipotong untuk Cuti Tahunan.', deductedN1: 0, deductedN2: 0, unpaid: 0 };
    }

    var ss  = _getSS_();
    var sh  = ss.getSheetByName(CONFIG.SH_PEGAWAI);
    var hdr = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(function(h) { return String(h).trim(); });
    var rows = sh.getDataRange().getValues();
    var iNip = hdr.indexOf('NIP');
    var iN1 = hdr.indexOf('N1');
    var iN2 = hdr.indexOf('N2');
    if (iNip < 0 || iN1 < 0 || iN2 < 0) {
      return { ok: false, msg: 'Kolom NIP/N1/N2 tidak ditemukan pada sheet pegawai.' };
    }

    for (var i = 1; i < rows.length; i++) {
      if (_normalizePersonRef_(rows[i][iNip]) === _normalizePersonRef_(nip)) {
        var n1 = _capCarryoverQuota_(rows[i][iN1]);
        var n2 = _capAnnualQuota_(rows[i][iN2]);
        var remaining = _parseLeaveQuota_(days);
        var deductedN1 = 0;
        var deductedN2 = 0;
        if (remaining > n1 + n2) {
          return {
            ok: false,
            msg: 'Kuota cuti tahunan tidak mencukupi pada saat persetujuan final. Sisa kuota terkini ' +
              (n1 + n2) + ' hari (N1/tahun lalu: ' + n1 + ', N2/tahun ini: ' + n2 + ').'
          };
        }

        // Deduct from N1 first, then N2.
        if (remaining > 0) {
          var fromN1 = Math.min(n1, remaining);
          n1 -= fromN1;
          remaining -= fromN1;
          deductedN1 = fromN1;
        }
        if (n2 > 0 && remaining > 0) {
          var fromN2 = Math.min(n2, remaining);
          n2 -= fromN2;
          remaining -= fromN2;
          deductedN2 = fromN2;
        }

        sh.getRange(i + 1, iN1 + 1).setValue(n1);
        sh.getRange(i + 1, iN2 + 1).setValue(n2);
        return { ok: true, n1: n1, n2: n2, deductedN1: deductedN1, deductedN2: deductedN2, unpaid: remaining };
      }
    }
    return { ok: false, msg: 'Pegawai tidak ditemukan.' };
  } catch(e) { return { ok: false, msg: e.message }; }
}

function _refundLeaveBalance_(nip, n1Days, n2Days, jenisCuti) {
  try {
    if (!_isCutiTahunan_(jenisCuti)) {
      return { ok: true, skipped: true, reason: 'Saldo hanya dikembalikan untuk Cuti Tahunan.', refundedN1: 0, refundedN2: 0 };
    }

    n1Days = parseInt(n1Days, 10) || 0;
    n2Days = parseInt(n2Days, 10) || 0;
    if (n1Days <= 0 && n2Days <= 0) return { ok: true, refundedN1: 0, refundedN2: 0 };

    var ss  = _getSS_();
    var sh  = ss.getSheetByName(CONFIG.SH_PEGAWAI);
    var hdr = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(function(h) { return String(h).trim(); });
    var rows = sh.getDataRange().getValues();
    var iNip = hdr.indexOf('NIP');
    var iN1 = hdr.indexOf('N1');
    var iN2 = hdr.indexOf('N2');
    if (iNip < 0 || iN1 < 0 || iN2 < 0) {
      return { ok: false, msg: 'Kolom NIP/N1/N2 tidak ditemukan pada sheet pegawai.' };
    }

    for (var i = 1; i < rows.length; i++) {
      if (_normalizePersonRef_(rows[i][iNip]) === _normalizePersonRef_(nip)) {
        var n1 = _capCarryoverQuota_(_parseLeaveQuota_(rows[i][iN1]) + n1Days);
        var n2 = _capAnnualQuota_(_parseLeaveQuota_(rows[i][iN2]) + n2Days);
        sh.getRange(i + 1, iN1 + 1).setValue(n1);
        sh.getRange(i + 1, iN2 + 1).setValue(n2);
        return { ok: true, n1: n1, n2: n2, refundedN1: n1Days, refundedN2: n2Days };
      }
    }
    return { ok: false, msg: 'Pegawai tidak ditemukan.' };
  } catch(e) { return { ok: false, msg: e.message }; }
}

// ================================================================
//  KALENDER & PERHITUNGAN DURASI CUTI
// ================================================================

/**
 * Ambil tanggal merah dari Google Calendar Indonesia.
 * Mengembalikan array string "yyyy-MM-dd" untuk setiap hari libur di tahun tersebut.
 * Menggunakan Utilities.formatDate agar timezone-safe.
 */

function _getHolidays_(tahun) {
  tahun = parseInt(tahun, 10);
  if (!tahun) return [];

  var cache = CacheService.getScriptCache();
  var cacheKey = 'holidays_' + tahun;
  var cached = cache.get(cacheKey);
  if (cached) {
    try {
      return JSON.parse(cached);
    } catch (e) {
      // Continue to refetch if cached data is malformed.
    }
  }

  var holidays = [];
  try {
    if (!CONFIG.CALENDAR_HOLIDAY_ID) return holidays;

    var cal = CalendarApp.getCalendarById(CONFIG.CALENDAR_HOLIDAY_ID);
    if (!cal) return holidays;

    var tz     = Session.getScriptTimeZone();
    var start  = new Date(tahun, 0, 1);
    var end    = new Date(tahun, 11, 31, 23, 59, 59);
    var events = cal.getEvents(start, end);
    var seen = {};

    events.forEach(function(ev) {
      var d = ev.getAllDayStartDate();
      if (!d) return;
      var key = Utilities.formatDate(d, tz, 'yyyy-MM-dd');
      if (!seen[key]) {
        seen[key] = true;
        holidays.push(key);
      }
    });

    holidays.sort();
    cache.put(cacheKey, JSON.stringify(holidays), 21600);
    return holidays;
  } catch (e) {
    Logger.log('Gagal mengambil kalender libur nasional untuk tahun ' + tahun + ': ' + e.message);
    return holidays;
  }
}

/**
 * Hitung hari kerja antara dua tanggal (exclude Sabtu, Minggu, Tanggal Merah).
 */

function _hitungHariKerja_(tglMulai, tglSelesai) {
  var start = new Date(tglMulai);
  var end   = new Date(tglSelesai);
  var holidays = _getHolidays_(start.getFullYear());
  if (end.getFullYear() !== start.getFullYear()) {
    holidays = holidays.concat(_getHolidays_(end.getFullYear()));
  }
  var tz    = Session.getScriptTimeZone();
  var count = 0;
  var d = new Date(start.getFullYear(), start.getMonth(), start.getDate());
  var endNorm = new Date(end.getFullYear(), end.getMonth(), end.getDate());
  while (d <= endNorm) {
    var day    = d.getDay();
    var tglCek = Utilities.formatDate(d, tz, 'yyyy-MM-dd');
    if (day !== 0 && day !== 6 && holidays.indexOf(tglCek) === -1) {
      count++;
    }
    d.setDate(d.getDate() + 1);
  }
  return count;
}

/**
 * Hitung hari kalender (termasuk weekend & libur).
 */

function _hitungHariKalender_(tglMulai, tglSelesai) {
  var start = new Date(tglMulai);
  var end   = new Date(tglSelesai);
  return Math.round((end - start) / (1000 * 60 * 60 * 24)) + 1;
}

/**
 * Fungsi publik — dipanggil dari frontend via google.script.run.
 * Cuti Tahunan & Alasan Penting = Hari Kerja. Sisanya = Hari Kalender.
 */

function _hitungDurasiCuti_(jenisCuti, tglMulai, tglSelesai) {
  try {
    jenisCuti = String(jenisCuti || '').trim();
    var allowedTypes = [
      'Cuti Tahunan', 'Cuti Besar', 'Cuti Sakit',
      'Cuti Melahirkan', 'Cuti Alasan Penting', 'Cuti di Luar Tanggungan Negara'
    ];
    if (allowedTypes.indexOf(jenisCuti) === -1) {
      return { ok: false, msg: 'Jenis cuti tidak valid.' };
    }
    var start = new Date(tglMulai);
    var end = new Date(tglSelesai);
    if (isNaN(start.getTime()) || isNaN(end.getTime()) || start > end) {
      return { ok: false, msg: 'Rentang tanggal cuti tidak valid.' };
    }
    var hariKerjaTypes = ['Cuti Tahunan', 'Cuti Alasan Penting'];
    if (hariKerjaTypes.indexOf(jenisCuti) !== -1) {
      var hari = _hitungHariKerja_(tglMulai, tglSelesai);
      return { ok: true, jumlah: hari, satuan: 'Hari Kerja', display: hari + ' Hari Kerja' };
    } else {
      var diff = _hitungHariKalender_(tglMulai, tglSelesai);
      if (diff >= 30) {
        var bulan = Math.floor(diff / 30);
        var sisa  = diff % 30;
        var display = bulan + ' Bulan' + (sisa > 0 ? ' ' + sisa + ' Hari' : '');
        return { ok: true, jumlah: diff, satuan: 'Hari Kalender', display: display };
      }
      return { ok: true, jumlah: diff, satuan: 'Hari Kalender', display: diff + ' Hari Kalender' };
    }
  } catch(e) { return { ok: false, msg: e.message }; }
}

function hitungDurasiCuti(token, jenisCuti, tglMulai, tglSelesai) {
  var session = _verifySession_(token);
  if (!session) return { ok: false, msg: 'Sesi berakhir. Silakan login ulang.' };
  return _hitungDurasiCuti_(jenisCuti, tglMulai, tglSelesai);
}

// ================================================================
//  PENGAJUAN CUTI
// ================================================================

function _sortCutiRowsByNewest_(rows) {
  return (rows || []).slice().sort(function(a, b) {
    var dateA = new Date(a.created_at || a.updated_at || 0).getTime() || 0;
    var dateB = new Date(b.created_at || b.updated_at || 0).getTime() || 0;
    return dateB - dateA;
  });
}

function _getCutiListForSession_(session, request) {
  // request: { view: 'own' | 'approval' | 'all', status: string }
  try {
    request = request || {};
    var view = String(request.view || '').trim().toLowerCase();
    if (view === 'all' && ['admin', 'super_admin'].indexOf(String(session.role || '')) === -1) {
      return { ok: false, msg: 'Akses ditolak. Daftar seluruh cuti hanya tersedia untuk Admin.' };
    }
    if (view === 'approval' && String(session.role || '') !== 'atasan') {
      return { ok: false, msg: 'Akses ditolak. Daftar persetujuan hanya tersedia untuk Atasan.' };
    }
    if (['own', 'approval', 'all'].indexOf(view) === -1) {
      return { ok: false, msg: 'Tampilan data cuti tidak valid.' };
    }

    _ensureCutiSchema_();
    var all = _getSheetData_(CONFIG.SH_CUTI);
    var result = all;
    if (view === 'own') {
      var pegawaiNip = _normalizePersonRef_(session.nip);
      result = all.filter(function(r){ return _normalizePersonRef_(r.nip_pegawai) === pegawaiNip; });
    } else if (view === 'approval') {
      // Atasan melihat pengajuan yang menargetkan NIP-nya, dengan fallback master pegawai untuk data lama.
      var targetNip = _normalizePersonRef_(session.nip);
      var lookup = _buildPegawaiLookup_();
      var bawahanNips = _getBawahanNips_(targetNip);
      var waitingForMyReview = [];
      var otherApplications = [];

      all.forEach(function(r) {
        var nipPegawai = _normalizePersonRef_(r.nip_pegawai);
        var pegawai = lookup.byNip[nipPegawai] || null;
        if (!pegawai) return;
        var target1 = _normalizePersonRef_(r.nip_atasan1_target);
        var target2 = _normalizePersonRef_(r.nip_atasan2_target);
        if (!target1 && pegawai) target1 = _resolvePegawaiRefToNip_(pegawai['Atasan 1'], lookup);
        if (!target2 && pegawai) target2 = _resolvePegawaiRefToNip_(pegawai['Atasan 2'], lookup);

        var visibleForAtasan =
          bawahanNips.indexOf(nipPegawai) !== -1 ||
          target1 === targetNip ||
          target2 === targetNip;
        if (!visibleForAtasan) return;

        // Frontend memerlukan target efektif untuk menentukan tahap yang actionable.
        var approvalRow = {};
        Object.keys(r).forEach(function(key) { approvalRow[key] = r[key]; });
        approvalRow.nip_atasan1_target = target1;
        approvalRow.nip_atasan2_target = target2;

        var rowStatus = String(r.status || '').trim().toUpperCase();
        var waitingLevel1 = rowStatus === 'PENDING_ATASAN_1' && target1 === targetNip;
        var waitingLevel2 = rowStatus === 'PENDING_ATASAN_2' && target2 === targetNip;
        if (waitingLevel1 || waitingLevel2) {
          waitingForMyReview.push(approvalRow);
        } else {
          otherApplications.push(approvalRow);
        }
      });

      waitingForMyReview = _sortCutiRowsByNewest_(waitingForMyReview);
      otherApplications = _sortCutiRowsByNewest_(otherApplications);
      result = waitingForMyReview.concat(otherApplications);
    }
    if (view !== 'approval') result = _sortCutiRowsByNewest_(result);
    if (request.status) {
      var requestedStatus = String(request.status || '').trim().toUpperCase();
      result = result.filter(function(r) {
        var rowStatus = String(r.status || '').trim().toUpperCase();
        if (requestedStatus === 'PENDING') {
          return rowStatus === 'PENDING_ATASAN_1' || rowStatus === 'PENDING_ATASAN_2';
        }
        if (requestedStatus === 'REJECTED_OR_CHANGE') {
          return rowStatus === 'REJECTED' || rowStatus === 'PERUBAHAN' || rowStatus === 'REVISED';
        }
        if (requestedStatus === 'PERUBAHAN') {
          return rowStatus === 'PERUBAHAN' || rowStatus === 'REVISED';
        }
        return rowStatus === requestedStatus;
      });
    }
    return { ok: true, data: result };
  } catch(e) { return { ok: false, msg: e.message }; }
}

function getCutiList(token, request) {
  var session = _verifySession_(token);
  if (!session) return { ok: false, msg: 'Sesi berakhir. Silakan login ulang.' };
  return _getCutiListForSession_(session, request);
}

function getApprovalRouteInfo(token, nip) {
  try {
    var session = _verifySession_(token);
    if (!session) return { ok: false, msg: 'Sesi berakhir. Silakan login ulang.' };

    var targetNip = String(nip || session.nip || '').trim();
    if (!targetNip) return { ok: false, msg: 'NIP pegawai tidak ditemukan pada sesi.' };
    if (targetNip !== String(session.nip || '').trim() &&
        ['admin', 'super_admin'].indexOf(String(session.role || '')) === -1) {
      return { ok: false, msg: 'Akses ditolak. Anda hanya dapat mengecek jalur persetujuan sendiri.' };
    }

    var pegawai = _getPegawaiByNip_(targetNip);
    if (!pegawai) {
      return {
        ok: true,
        data: {
          canSubmit: false,
          msg: 'Data pegawai Anda belum terdaftar di sheet pegawai. Hubungi Admin Kepegawaian.'
        }
      };
    }

    var lookup = _buildPegawaiLookup_();
    var buildAtasan = function(fieldName) {
      var raw = _normalizePersonRef_(pegawai[fieldName]);
      var resolved = _resolvePegawaiRefToNip_(raw, lookup);
      var valid = !!(resolved && lookup.byNip[resolved]);
      return {
        field: fieldName,
        raw: raw,
        nip: valid ? resolved : '',
        nama: valid ? (lookup.byNip[resolved].Nama || '') : '',
        valid: valid
      };
    };

    var atasan1 = buildAtasan('Atasan 1');
    var atasan2 = buildAtasan('Atasan 2');
    var canSubmit = atasan1.valid || atasan2.valid;
    return {
      ok: true,
      data: {
        canSubmit: canSubmit,
        atasan1: atasan1,
        atasan2: atasan2,
        msg: canSubmit
          ? 'Jalur persetujuan cuti tersedia.'
          : 'Atasan 1 maupun Atasan 2 belum terdaftar sebagai pegawai di sistem. Pengajuan cuti belum bisa dikirim.'
      }
    };
  } catch(e) {
    return { ok: false, msg: e.message };
  }
}

function ajukanCuti(token, data) {
  var lock = null;
  try {
    var session = _verifySession_(token);
    if (!session || ['pegawai', 'atasan'].indexOf(String(session.role || '')) === -1) {
      return { ok: false, msg: 'Akses ditolak. Hanya Pegawai atau Atasan yang dapat mengajukan cuti.' };
    }
    data = data || {};
    var applicantNip = _normalizePersonRef_(session.nip);

    // Validasi input wajib
    if (!data.jenis_cuti || !data.alasan || !data.tgl_mulai || !data.tgl_selesai || !data.alamat_cuti) {
      return { ok: false, msg: 'Lengkapi semua kolom wajib (jenis, alasan, tanggal, alamat).' };
    }
    var telpRaw = String(data.telp_cuti || '').trim();
    if (telpRaw && /[^0-9+\s().-]/.test(telpRaw)) {
      return { ok: false, msg: 'No. Telepon hanya boleh berisi angka.' };
    }
    data.telp_cuti = telpRaw.replace(/[^0-9]/g, '');
    if (/^62[1-9]/.test(data.telp_cuti)) data.telp_cuti = '0' + data.telp_cuti.substring(2);

    // Validasi & hitung ulang durasi di backend (anti-tamper)
    var durasi = _hitungDurasiCuti_(data.jenis_cuti, data.tgl_mulai, data.tgl_selesai);
    if (!durasi.ok) return { ok: false, msg: 'Gagal menghitung durasi: ' + durasi.msg };
    var lamaHari = durasi.jumlah;
    data.jenis_cuti = String(data.jenis_cuti || '').trim();
    if (lamaHari <= 0) {
      return { ok: false, msg: 'Pengajuan ditolak: rentang tanggal tidak memiliki durasi cuti yang dapat diajukan.' };
    }

    // Ambil data pegawai otomatis
    var pegawai = _getPegawaiByNip_(applicantNip);
    if (!pegawai) {
      return { ok: false, msg: 'Pengajuan ditolak: data pegawai Anda tidak ditemukan di sistem. Harap hubungi Admin Kepegawaian.' };
    }

    if (_isCutiTahunan_(data.jenis_cuti)) {
      var saldoN1 = _capCarryoverQuota_(pegawai.N1);
      var saldoN2 = _capAnnualQuota_(pegawai.N2);
      var totalSaldoTahunan = saldoN1 + saldoN2;
      if (lamaHari > totalSaldoTahunan) {
        return {
          ok: false,
          msg: 'Kuota cuti tahunan tidak mencukupi. Sisa kuota Anda ' + totalSaldoTahunan +
            ' hari (N1/tahun lalu: ' + saldoN1 + ', N2/tahun ini: ' + saldoN2 + '), sedangkan pengajuan ' + lamaHari + ' hari.'
        };
      }
    }

    var pegawaiLookup = _buildPegawaiLookup_();
    var atasan1Nip = _resolvePegawaiRefToNip_(pegawai['Atasan 1'], pegawaiLookup);
    var atasan2Nip = _resolvePegawaiRefToNip_(pegawai['Atasan 2'], pegawaiLookup);
    var hasAtasan1 = !!(atasan1Nip && pegawaiLookup.byNip[atasan1Nip]);
    var hasAtasan2 = !!(atasan2Nip && pegawaiLookup.byNip[atasan2Nip]);
    if (!hasAtasan1 && !hasAtasan2) {
      return { ok: false, msg: 'Pengajuan ditolak: Anda tidak memiliki Atasan 1 maupun Atasan 2 yang terdaftar di sistem. Harap hubungi Admin Kepegawaian untuk melengkapi data hierarki Anda.' };
    }

    var initialStatus = hasAtasan1 ? 'PENDING_ATASAN_1' : 'PENDING_ATASAN_2';
    var initialAtasanNip = hasAtasan1 ? atasan1Nip : atasan2Nip;
    var initialAtasanLabel = hasAtasan1 ? 'Atasan 1' : 'Atasan 2';
    var applicantName = pegawai.Nama || session.nama || applicantNip;
    var jabatan = _getPegawaiJabatan_(pegawai);
    var masaKerjaTahun = parseInt(data.masa_kerja_tahun, 10);
    var masaKerjaBulan = parseInt(data.masa_kerja_bulan, 10);
    if (isNaN(masaKerjaTahun) || masaKerjaTahun < 0) masaKerjaTahun = 0;
    if (isNaN(masaKerjaBulan) || masaKerjaBulan < 0) masaKerjaBulan = 0;
    if (masaKerjaBulan > 11) {
      return { ok: false, msg: 'Masa kerja bulan harus antara 0 sampai 11.' };
    }

    lock = LockService.getScriptLock();
    lock.waitLock(30000);

    var ss  = _getSS_();
    var sh  = _ensureCutiSchema_(ss);
    var now = new Date().toISOString();
    var id  = 'CUT' + String(Date.now()) + '-' + Utilities.getUuid().slice(0, 8);
    var cutiHeaders = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(function(h) { return String(h).trim(); });
    var cutiData = {
      id: id,
      nip_pegawai: applicantNip,
      nama_pegawai: applicantName,
      jabatan: jabatan,
      unit_kerja: _defaultUnitKerja_(pegawai['Unit Kerja']),
      masa_kerja_tahun: masaKerjaTahun,
      masa_kerja_bulan: masaKerjaBulan,
      jenis_cuti: data.jenis_cuti,
      alasan: data.alasan,
      tgl_mulai: data.tgl_mulai,
      tgl_selesai: data.tgl_selesai,
      lama_hari: lamaHari,
      alamat_cuti: data.alamat_cuti,
      telp_cuti: data.telp_cuti,
      status: initialStatus,
      catatan_atasan: '',
      tgl_review_atasan: '',
      nip_atasan: '',
      nama_atasan: '',
      catatan_pejabat: '',
      tgl_keputusan: '',
      nip_pejabat: '',
      nama_pejabat: '',
      created_at: now,
      updated_at: now,
      pdf_url: '',
      nip_atasan1_target: hasAtasan1 ? atasan1Nip : '',
      nip_atasan2_target: hasAtasan2 ? atasan2Nip : '',
      kuota_deduct_n1: 0,
      kuota_deduct_n2: 0,
      kuota_sisa_n1_after: '',
      kuota_sisa_n2_after: '',
      kuota_tahun: CONFIG.TAHUN || new Date().getFullYear(),
      notif_pegawai_read_at: '',
      notif_atasan1_read_at: '',
      notif_atasan2_read_at: ''
    };
    var cutiRow = _sheetRowFromObject_(cutiHeaders, cutiData);
    _appendRowsWithPlainTextColumns_(sh, cutiHeaders, [cutiRow], [
      'nip_pegawai', 'nip_atasan', 'nip_pejabat',
      'nip_atasan1_target', 'nip_atasan2_target', 'telp_cuti'
    ]);
    _safeQueueCutiEmailNotification_(
      'CUTI_SUBMITTED_TO_APPROVER',
      id,
      initialAtasanNip,
      initialAtasanLabel
    );

    SpreadsheetApp.flush();
    return { ok: true, id: id, lama_hari: lamaHari, durasi_display: durasi.display, msg: 'Pengajuan cuti berhasil dikirim.' };
  } catch(e) { return { ok: false, msg: e.message }; }
  finally {
    if (lock && lock.hasLock()) lock.releaseLock();
  }
}

function reviewCutiAtasan(token, cutiId, keputusan, catatan) {
  // Action: APPROVE | CHANGE | POSTPONE | REJECT.
  var lock = null;
  try {
    var session = _verifySession_(token);
    if (!session || String(session.role || '') !== 'atasan') {
      return { ok: false, msg: 'Akses ditolak. Hanya Atasan yang dapat meninjau pengajuan cuti.' };
    }
    lock = LockService.getScriptLock();
    lock.waitLock(30000);

    var ss   = _getSS_();
    var sh   = _ensureCutiSchema_(ss);
    var hdr  = sh.getRange(1,1,1,sh.getLastColumn()).getValues()[0].map(function(h) { return String(h).trim(); });
    var rows = sh.getDataRange().getValues();
    var now  = new Date().toISOString();
    var action = String(keputusan || '').toUpperCase();
    if (action === 'APPROVED') action = 'APPROVE';
    if (action === 'REVISED') action = 'CHANGE';
    if (action === 'REJECTED') action = 'REJECT';
    if (['APPROVE','CHANGE','POSTPONE','REJECT'].indexOf(action) === -1) {
      return { ok: false, msg: 'Aksi persetujuan tidak dikenali.' };
    }
    if (action === 'CHANGE' && !String(catatan || '').trim()) {
      return { ok: false, msg: 'Catatan wajib diisi agar pegawai mengetahui bagian mana yang harus direvisi.' };
    }

    var col = function(name) { return hdr.indexOf(name); };
    var idCol = col('id');
    if (idCol < 0) return { ok: false, msg: 'Kolom id tidak ditemukan pada sheet cuti.' };
    var setCell = function(rowIndex, name, value) {
      var idx = col(name);
      if (idx >= 0) {
        var range = sh.getRange(rowIndex + 1, idx + 1);
        if (['nip_pegawai', 'nip_atasan', 'nip_pejabat', 'nip_atasan1_target', 'nip_atasan2_target'].indexOf(name) !== -1) {
          range.setNumberFormat('@');
          value = String(value == null ? '' : value);
        }
        range.setValue(value);
      }
    };
    var rowVal = function(row, name) {
      var idx = col(name);
      return idx >= 0 ? row[idx] : '';
    };

    for (var i = 1; i < rows.length; i++) {
      if (rows[i][idCol] === cutiId) {
        var currentStatus = String(rowVal(rows[i], 'status') || '');
        var jenisCuti     = String(rowVal(rows[i], 'jenis_cuti') || '').trim();
        var isCutiTahunan = _isCutiTahunan_(jenisCuti);
        var nipPegawai    = _normalizePersonRef_(rowVal(rows[i], 'nip_pegawai'));
        var pegawai       = _getPegawaiByNip_(nipPegawai);
        if (!pegawai) {
          return { ok: false, msg: 'Data pegawai pemohon tidak ditemukan. Pengajuan lama ini perlu dirapikan oleh Admin.' };
        }
        var lookup        = _buildPegawaiLookup_();
        var target1       = _normalizePersonRef_(rowVal(rows[i], 'nip_atasan1_target'));
        var target2       = _normalizePersonRef_(rowVal(rows[i], 'nip_atasan2_target'));
        if (!target1 && pegawai) target1 = _resolvePegawaiRefToNip_(pegawai['Atasan 1'], lookup);
        if (!target2 && pegawai) target2 = _resolvePegawaiRefToNip_(pegawai['Atasan 2'], lookup);
        var hasTarget1    = !!(target1 && lookup.byNip[target1]);
        var hasTarget2    = !!(target2 && lookup.byNip[target2]);
        var sameApprovalTarget = hasTarget1 && hasTarget2 && target1 === target2;
        var atasanNip     = _normalizePersonRef_(session.nip || '');

        var isLevel1 = currentStatus === 'PENDING_ATASAN_1';
        var isLevel2 = currentStatus === 'PENDING_ATASAN_2';
        var authorized =
          (isLevel1 && hasTarget1 && atasanNip === target1) ||
          (isLevel2 && hasTarget2 && atasanNip === target2);

        if (!authorized) {
          return { ok: false, msg: 'Anda tidak memiliki wewenang atau status pengajuan tidak sesuai.' };
        }

        var writeReviewer = function(level) {
          var writeAsLevel1 = level ? level === 1 : isLevel1;
          if (writeAsLevel1) {
            setCell(i, 'catatan_atasan', catatan || '');
            setCell(i, 'tgl_review_atasan', now);
            setCell(i, 'nip_atasan', atasanNip);
            setCell(i, 'nama_atasan', session.nama || '');
          } else {
            setCell(i, 'catatan_pejabat', catatan || '');
            setCell(i, 'tgl_keputusan', now);
            setCell(i, 'nip_pejabat', atasanNip);
            setCell(i, 'nama_pejabat', session.nama || '');
          }
        };

        var refundRecordedQuota = function() {
          if (!isCutiTahunan) return { ok: true, skipped: true };

          var deductN1 = parseInt(rowVal(rows[i], 'kuota_deduct_n1'), 10) || 0;
          var deductN2 = parseInt(rowVal(rows[i], 'kuota_deduct_n2'), 10) || 0;
          if (deductN1 > 0 || deductN2 > 0) {
            var refund = _refundLeaveBalance_(nipPegawai, deductN1, deductN2, jenisCuti);
            if (!refund.ok) return refund;
            setCell(i, 'kuota_deduct_n1', 0);
            setCell(i, 'kuota_deduct_n2', 0);
            setCell(i, 'kuota_sisa_n1_after', '');
            setCell(i, 'kuota_sisa_n2_after', '');
          }
          return { ok: true };
        };

        var isPostpone = action === 'POSTPONE';
        var isTerminalAction = action === 'CHANGE' || isPostpone || action === 'REJECT';
        if (isTerminalAction) {
          writeReviewer();
          if (sameApprovalTarget && isLevel1) writeReviewer(2);
          var refundResult = refundRecordedQuota();
          if (!refundResult.ok) return refundResult;
          var terminalStatus = action === 'CHANGE' ? 'PERUBAHAN' : (isPostpone ? 'DITANGGUHKAN' : 'REJECTED');
          setCell(i, 'status', terminalStatus);
          setCell(i, 'updated_at', now);
          _safeQueueCutiEmailNotification_(
            action === 'CHANGE'
              ? 'CUTI_CHANGE_REQUESTED'
              : (isPostpone ? 'CUTI_POSTPONED' : 'CUTI_REJECTED'),
            cutiId,
            nipPegawai,
            'pegawai'
          );
          SpreadsheetApp.flush();
          return {
            ok: true,
            msg: action === 'CHANGE'
              ? 'Pengajuan cuti ditandai perlu perubahan.'
              : (isPostpone ? 'Pengajuan cuti ditangguhkan.' : 'Pengajuan cuti tidak disetujui.')
          };
        }

        if (isLevel1) {
          writeReviewer(1);
          if (sameApprovalTarget) {
            writeReviewer(2);
          } else if (hasTarget2) {
            setCell(i, 'status', 'PENDING_ATASAN_2');
            setCell(i, 'updated_at', now);
            _safeQueueCutiEmailNotification_(
              'CUTI_FORWARDED_TO_ATASAN_2',
              cutiId,
              target2,
              'Atasan 2'
            );
            SpreadsheetApp.flush();
            return { ok: true, msg: 'Disetujui. Diteruskan ke Atasan 2.' };
          }
        } else if (isLevel2) {
          writeReviewer(2);
        }

        var lamaHari = parseInt(rowVal(rows[i], 'lama_hari'), 10) || 0;
        var recordedN1 = parseInt(rowVal(rows[i], 'kuota_deduct_n1'), 10) || 0;
        var recordedN2 = parseInt(rowVal(rows[i], 'kuota_deduct_n2'), 10) || 0;
        var quotaYear = parseInt(rowVal(rows[i], 'kuota_tahun'), 10) || (CONFIG.TAHUN || new Date().getFullYear());
        setCell(i, 'kuota_tahun', quotaYear);
        if (isCutiTahunan && lamaHari > 0 && recordedN1 === 0 && recordedN2 === 0) {
          var deduct = _deductLeaveBalance_(nipPegawai, lamaHari, jenisCuti);
          if (!deduct.ok) return deduct;
          setCell(i, 'kuota_deduct_n1', deduct.deductedN1 || 0);
          setCell(i, 'kuota_deduct_n2', deduct.deductedN2 || 0);
          setCell(i, 'kuota_sisa_n1_after', deduct.n1);
          setCell(i, 'kuota_sisa_n2_after', deduct.n2);
        } else if (isCutiTahunan && lamaHari > 0) {
          var currentPegawai = _getPegawaiByNip_(nipPegawai);
          if (currentPegawai) {
            setCell(i, 'kuota_sisa_n1_after', _capCarryoverQuota_(currentPegawai.N1));
            setCell(i, 'kuota_sisa_n2_after', _capAnnualQuota_(currentPegawai.N2));
          }
        }

        setCell(i, 'status', 'APPROVED');
        setCell(i, 'updated_at', now);
        _safeQueueCutiEmailNotification_('CUTI_APPROVED', cutiId, nipPegawai, 'pegawai');
        SpreadsheetApp.flush();
        try { _generatePdfCuti_(cutiId); } catch(pdfErr) { Logger.log('PDF gagal: ' + pdfErr.message); }
        return { ok: true, msg: 'Pengajuan cuti disetujui.' };
      }
    }
    return { ok: false, msg: 'Pengajuan cuti tidak ditemukan.' };
  } catch(e) { return { ok: false, msg: e.message }; }
  finally {
    if (lock && lock.hasLock()) lock.releaseLock();
  }
}

// ================================================================
//  GENERATE PDF FORMULIR CUTI — Hybrid (DocumentApp + HTML fallback)
// ================================================================
