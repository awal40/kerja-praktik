function _isUserActive_(value) {
  if (value === false) return false;
  var v = String(value).trim().toLowerCase();
  return !(v === 'false' || v === '0' || v === 'nonaktif' || v === 'inactive' || v === 'no');
}

function _createSession_(userData) {
  var token = Utilities.getUuid() + '-' + Utilities.getUuid();
  userData.timestamp = Date.now();
  CacheService.getScriptCache().put('session_' + token, JSON.stringify(userData), 21600);
  return token;
}

function _verifySession_(token) {
  if (!token) return null;
  var cache = CacheService.getScriptCache();
  var key = 'session_' + token;
  var raw = cache.get(key);
  if (!raw) return null;
  try {
    var session = JSON.parse(raw);
    var maxAgeMs = 6 * 60 * 60 * 1000;
    if (!session.timestamp || Date.now() - session.timestamp > maxAgeMs) {
      cache.remove(key);
      return null;
    }
    var users = _getSheetData_(CONFIG.SH_USERS);
    var currentUser = users.find(function(u) {
      if (session.user_id) return String(u.user_id || '') === String(session.user_id);
      return String(u.nip || '') === String(session.nip || '');
    });
    if (!currentUser || !_isUserActive_(currentUser.aktif)) {
      cache.remove(key);
      return null;
    }
    session.user_id = currentUser.user_id;
    session.nip = currentUser.nip;
    session.nama = currentUser.nama || session.nama;
    session.email = currentUser.email || session.email;
    session.role = currentUser.role || session.role;
    return session;
  } catch(e) {
    cache.remove(key);
    return null;
  }
}

function doServerLogout(token) {
  if (token) CacheService.getScriptCache().remove('session_' + String(token));
  return { ok: true, msg: 'Sesi telah diakhiri.' };
}

function getSession(token) {
  var session = _verifySession_(token);
  if (!session) return { ok: false, msg: 'Sesi berakhir. Silakan login ulang.' };
  return { ok: true, user: session };
}

function login(nip, password) {
  try {
    var users = _getSheetData_(CONFIG.SH_USERS);
    var user  = users.find(function(u) {
      return String(u.nip) === String(nip);
    });
    if (!user) return { ok: false, msg: 'NIP / Username tidak ditemukan.' };
    if (!_isUserActive_(user.aktif)) {
      return { ok: false, code: 'ACCOUNT_DISABLED', msg: 'Akun Anda dinonaktifkan. Hubungi Super Admin.' };
    }
    if (!_verifyPassword_(password, user.password_hash))
      return { ok: false, code: 'PASSWORD_WRONG', msg: 'Password salah.' };

    // Ambil data pegawai lengkap
    var pegawai = _getPegawaiByNip_(nip);

    var sessionData = {
      user_id : user.user_id,
      nip     : user.nip,
      nama    : user.nama || (pegawai ? pegawai.Nama : user.nip),
      email   : user.email,
      role    : user.role,
      jabatan : _getPegawaiJabatan_(pegawai),
      unit    : pegawai ? _defaultUnitKerja_(pegawai['Unit Kerja']) : _defaultUnitKerja_(''),
      golongan: pegawai ? pegawai['Golongan Pegawai Saat Ini'] : '-',
      pangkat : pegawai ? pegawai['Pangkat Pegawai Saat Ini'] : '-',
      isDefaultPassword: _isDefaultUserPasswordHash_(user.password_hash),
      n1      : pegawai ? _capCarryoverQuota_(pegawai.N1) : 0,
      n2      : pegawai ? _capAnnualQuota_(pegawai.N2) : CUTI_TAHUNAN_QUOTA
    };

    // Simpan session ke PropertiesService (per deployment – GAS limitation)
    // Untuk multi-user, gunakan token di client side
    var sessionToken = _createSession_(sessionData);
    return { ok: true, user: sessionData, sessionToken: sessionToken };
  } catch(e) {
    return { ok: false, msg: 'Error: ' + e.message };
  }
}

// ================================================================
//  MANAJEMEN USER (Super Admin)
// ================================================================

function _hashPassword_(password) {
  var salt = PropertiesService.getScriptProperties().getProperty('PASSWORD_HASH_SALT') ||
             'public-demo-salt-change-me';
  var bytes = Utilities.computeDigest(
    Utilities.DigestAlgorithm.SHA_256,
    salt + String(password),
    Utilities.Charset.UTF_8
  );
  return Utilities.base64Encode(bytes);
}

function _verifyPassword_(password, hash) {
  return _hashPassword_(password) === hash;
}

function _getDefaultUserPassword_() {
  return PropertiesService.getScriptProperties().getProperty('DEFAULT_USER_PASSWORD') || '';
}

function _isDefaultUserPasswordHash_(hash) {
  var defaultPassword = _getDefaultUserPassword_();
  return !!defaultPassword && _hashPassword_(defaultPassword) === hash;
}
