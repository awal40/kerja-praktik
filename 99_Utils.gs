function _getSS_() {
  // 1. Coba dari Script Properties (paling reliable)
  var id = PropertiesService.getScriptProperties().getProperty('SPREADSHEET_ID');
  if (id) {
    try { return SpreadsheetApp.openById(id); } catch(e) {}
  }
  // 2. Coba dari Active Spreadsheet (container-bound)
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    if (ss) return ss;
  } catch(e) {}
  // 3. Fallback: lempar error yang jelas
  throw new Error(
    'Spreadsheet belum dikonfigurasi. ' +
    'Jalankan fungsi setupSpreadsheet_() dari editor terlebih dahulu.'
  );
}

function _getSpreadsheetInfo_(ss) {
  return {
    id: ss.getId(),
    name: ss.getName(),
    url: ss.getUrl(),
    sheets: ss.getSheets().map(function(sh) { return sh.getName(); })
  };
}

function _normalizeSheetValue_(value) {
  if (value instanceof Date) {
    return Utilities.formatDate(value, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  }
  return value;
}

function _defaultUnitKerja_(value) {
  return CONFIG.DEFAULT_UNIT_KERJA || 'Balai Besar Pengembangan Sistem Modernisasi Pertanian';
}

function _sheetRowFromObject_(headers, obj) {
  obj = obj || {};
  return (headers || []).map(function(header) {
    return obj[header] !== undefined ? obj[header] : '';
  });
}

function _normalizePegawaiJabatanValue_(value) {
  var text = _normalizePersonRef_(value);
  if (!text) return '';
  var normalized = text.toLowerCase();
  if (normalized === '-' || normalized === '–' || normalized === '—' ||
      normalized === 'belum diisi' || normalized === 'tidak ada') {
    return '';
  }
  return text;
}

function _canonicalHeaderName_(value) {
  return _normalizePersonRef_(value).toLowerCase().replace(/[^a-z0-9]+/g, '');
}

function _getObjectValueByHeaderAliases_(obj, aliases, valueNormalizer) {
  obj = obj || {};
  aliases = aliases || [];
  valueNormalizer = valueNormalizer || function(value) { return value; };

  for (var i = 0; i < aliases.length; i++) {
    if (obj[aliases[i]] !== undefined) {
      var exact = valueNormalizer(obj[aliases[i]]);
      if (exact) return exact;
    }
  }

  var byCanonicalHeader = {};
  Object.keys(obj).forEach(function(key) {
    var canonical = _canonicalHeaderName_(key);
    if (!canonical || byCanonicalHeader[canonical]) return;
    var value = valueNormalizer(obj[key]);
    if (value) byCanonicalHeader[canonical] = value;
  });

  for (var j = 0; j < aliases.length; j++) {
    var aliasKey = _canonicalHeaderName_(aliases[j]);
    if (byCanonicalHeader[aliasKey]) return byCanonicalHeader[aliasKey];
  }
  return '';
}

function _getPegawaiJabatanAliasGroups_() {
  return {
    jft: [
      'Jabatan Fungsional Tertentu',
      'Jabatan Fungsional Tertentu (JFT)',
      'Nama Jabatan Fungsional Tertentu',
      'JFT',
      'Jabatan JFT'
    ],
    jfu: [
      'Jabatan Fungsional Umum',
      'Jabatan Fungsional Umum (JFU)',
      'Nama Jabatan Fungsional Umum',
      'JFU',
      'Jabatan JFU'
    ],
    struktural: [
      'Jabatan Struktural',
      'Nama Jabatan Struktural',
      'Struktural',
      'Jabatan'
    ]
  };
}

function _getPegawaiJabatan_(pegawai) {
  if (!pegawai) return '-';
  var aliases = _getPegawaiJabatanAliasGroups_();
  return _getObjectValueByHeaderAliases_(pegawai, aliases.jft, _normalizePegawaiJabatanValue_) ||
    _getObjectValueByHeaderAliases_(pegawai, aliases.jfu, _normalizePegawaiJabatanValue_) ||
    _getObjectValueByHeaderAliases_(pegawai, aliases.struktural, _normalizePegawaiJabatanValue_) ||
    '-';
}

function _normalizePegawaiJabatanFields_(data, warnings, rowNumber) {
  data = data || {};
  var fields = ['Jabatan Struktural', 'Jabatan Fungsional Tertentu', 'Jabatan Fungsional Umum'];
  fields.forEach(function(field) {
    if (data[field] !== undefined) data[field] = _normalizePegawaiJabatanValue_(data[field]);
  });
  return data;
}

function _normalizePegawaiForOutput_(pegawai) {
  if (!pegawai) return pegawai;
  var normalized = {};
  Object.keys(pegawai).forEach(function(key) {
    normalized[key] = pegawai[key];
  });
  var aliases = _getPegawaiJabatanAliasGroups_();
  normalized['Jabatan Fungsional Tertentu'] =
    _getObjectValueByHeaderAliases_(normalized, aliases.jft, _normalizePegawaiJabatanValue_);
  normalized['Jabatan Fungsional Umum'] =
    _getObjectValueByHeaderAliases_(normalized, aliases.jfu, _normalizePegawaiJabatanValue_);
  normalized['Jabatan Struktural'] =
    _getObjectValueByHeaderAliases_(normalized, aliases.struktural, _normalizePegawaiJabatanValue_);
  normalized.jabatan_display = _getPegawaiJabatan_(normalized);
  normalized.jabatan_kategori = normalized['Jabatan Fungsional Tertentu']
    ? 'Fungsional Tertentu (JFT)'
    : (normalized['Jabatan Fungsional Umum']
      ? 'Fungsional Umum (JFU)'
      : (normalized['Jabatan Struktural'] ? 'Struktural' : 'Belum diisi'));
  normalized['Unit Kerja'] = _defaultUnitKerja_(normalized['Unit Kerja']);
  return normalized;
}

function _getSheetData_(sheetName) {
  var sh   = _getSS_().getSheetByName(sheetName);
  if (!sh) return [];
  var data = sh.getDataRange().getValues();
  if (data.length <= 1) return [];
  var hdr  = data[0].map(function(h) { return String(h).trim(); });
  return data.slice(1).map(function(row) {
    var obj = {};
    hdr.forEach(function(h, i) {
      var value = _normalizeSheetValue_(row[i]);
      if (obj[h] === undefined || obj[h] === '' || obj[h] === null) obj[h] = value;
    });
    return obj;
  });
}

function _getPegawaiByNip_(nip) {
  var all = _getSheetData_(CONFIG.SH_PEGAWAI);
  var nipKey = _normalizePersonRef_(nip);
  var pegawai = all.find(function(r){ return _normalizePersonRef_(r.NIP) === nipKey; }) || null;
  return _normalizePegawaiForOutput_(pegawai);
}

function _normalizePersonRef_(value) {
  if (value === null || value === undefined) return '';
  return String(value).trim().replace(/^'/, '').replace(/\s+/g, ' ');
}

function _canonicalPersonNameKey_(value) {
  var raw = _normalizePersonRef_(value);
  if (!raw) return '';
  return _toTitleCase_(raw).toUpperCase().replace(/[^A-Z0-9]+/g, '');
}

function _addPegawaiLookupNameKey_(byName, key, nip) {
  if (!key || !nip) return;
  if (!byName[key]) {
    byName[key] = { nip: nip, ambiguous: false };
  } else if (byName[key].nip !== nip) {
    byName[key].ambiguous = true;
  }
}

function _buildPegawaiLookup_() {
  var pegawai = _getSheetData_(CONFIG.SH_PEGAWAI);
  var byNip = {};
  var byName = {};
  pegawai.forEach(function(p) {
    var nip = _normalizePersonRef_(p.NIP);
    var name = _toTitleCase_(_normalizePersonRef_(p.Nama));
    var canonicalName = _canonicalPersonNameKey_(p.Nama);
    if (nip) byNip[nip] = p;
    _addPegawaiLookupNameKey_(byName, name, nip);
    _addPegawaiLookupNameKey_(byName, canonicalName, nip);
  });
  return { list: pegawai, byNip: byNip, byName: byName };
}

function _resolvePegawaiRefToNip_(value, lookup) {
  var raw = _normalizePersonRef_(value);
  if (!raw) return '';
  lookup = lookup || _buildPegawaiLookup_();

  if (lookup.byNip[raw]) return raw;
  if (/^[0-9]+$/.test(raw)) return raw;

  var cleanName = _toTitleCase_(raw);
  var found = lookup.byName[cleanName] || lookup.byName[_canonicalPersonNameKey_(raw)];
  if (found && !found.ambiguous) return found.nip;
  return raw;
}

function _isSamePegawaiRef_(value, targetNip, lookup) {
  var target = _normalizePersonRef_(targetNip);
  if (!target) return false;
  return _normalizePersonRef_(_resolvePegawaiRefToNip_(value, lookup)) === target;
}

function _getBawahanNips_(atasanNip) {
  // Return NIPs of pegawai whose Atasan 1 or Atasan 2 matches atasanNip.
  // The atasan columns historically contain either NIP or nama lengkap, so support both.
  var lookup = _buildPegawaiLookup_();
  return lookup.list
    .filter(function(r){
      return _isSamePegawaiRef_(r['Atasan 1'], atasanNip, lookup) ||
             _isSamePegawaiRef_(r['Atasan 2'], atasanNip, lookup);
    })
    .map(function(r){ return _normalizePersonRef_(r.NIP); });
}

// ================================================================
//  IN-APP NOTIFICATIONS
// ================================================================

function _toTitleCase_(str) {
  if (str === null || str === undefined) return '';
  var cleaned = String(str).trim().replace(/\s+/g, ' ');
  if (!cleaned) return '';

  cleaned = cleaned
    .replace(/\bS\.\s*I\.\s*Kom\b/ig, 'S.I.Kom')
    .replace(/\bS\.\s*Kom\b/ig, 'S.Kom')
    .replace(/\bM\.\s*Kom\b/ig, 'M.Kom')
    .replace(/\bM\.\s*Si\b/ig, 'M.Si')
    .replace(/\bS\.\s*P\b/ig, 'S.P.')
    .replace(/\bS\.\s*T\b/ig, 'S.T.')
    .replace(/\bM\.\s*T\b/ig, 'M.T.')
    .replace(/\bPh\.\s*D\b/ig, 'Ph.D.');

  var acronymMap = {

    // --- BAGIAN 1: INSTANSI & UMUM ---
    BRMP   : 'BRMP',
    PNS    : 'PNS',
    PPPK   : 'PPPK',
    ASN    : 'ASN',
    UIKA   : 'UIKA',
    TNI    : 'TNI',
    POLRI  : 'POLRI',
    BIN    : 'BIN',
    BUMN   : 'BUMN',

    // --- BAGIAN 2: GELAR KEHORMATAN & DEPAN NAMA ---
    PROF   : 'Prof.',
    DR     : 'Dr.',       // Doktor (S3) ATAU Dokter Umum (dr.)
    DRG    : 'drg.',      // Dokter Gigi
    DRH    : 'drh.',      // Dokter Hewan
    IR     : 'Ir.',       // Insinyur
    H      : 'H.',        // Haji
    HJ     : 'Hj.',       // Hajjah
    DRS    : 'Drs.',      // Doctorandus
    DRA    : 'Dra.',      // Doctoranda
    MR     : 'Mr.',       // Meester in de Rechten
    DRTR   : 'Dr.Tr.',    // Doktor Terapan

    // --- BAGIAN 3: DIPLOMA VOKASI ---
    AP     : 'A.P.',      // D1
    AMA    : 'A.Ma.',     // D2 Ahli Muda (lama)
    AM     : 'A.M.',      // D2 Ahli Muda (baru)
    AMD    : 'A.Md.',     // D3 Ahli Madya (Umum)
    AMDKOM : 'A.Md.Kom.',
    AMDKEB : 'A.Md.Keb.',
    AMDKEP : 'A.Md.Kep.',
    AMDAK  : 'A.Md.Ak.',
    AMDKES : 'A.Md.Kes.',
    AMDPAR : 'A.Md.Par.',
    AMDPEL : 'A.Md.Pel.',
    AMDBIS : 'A.Md.Bis.',
    AMDGI  : 'A.Md.Gi.',
    AMDRAD : 'A.Md.Rad.',
    AMDFIS : 'A.Md.Fis.',
    AMDFARM: 'A.Md.Farm.',
    AMDPJJ : 'A.Md.P.J.',
    AMDTEK : 'A.Md.T.',
    AMDMAN : 'A.Md.Man.',
    AMDSN  : 'A.Md.Sn.',
    AMDPER : 'A.Md.Per.',
    AMDTAN : 'A.Md.Tan.',

    // --- BAGIAN 4: SARJANA TERAPAN (D4) & MAGISTER TERAPAN ---
    STR    : 'S.Tr.',
    STRKES : 'S.Tr.Kes.',
    STRKEB : 'S.Tr.Keb.',
    STRKEP : 'S.Tr.Kep.',
    STRFIS : 'S.Tr.Fis.',
    STRRAD : 'S.Tr.Rad.',
    STRGI  : 'S.Tr.Gi.',
    STRBIS : 'S.Tr.Bis.',
    STRMAN : 'S.Tr.Man.',
    STRPAR : 'S.Tr.Par.',
    STRLOG : 'S.Tr.Log.',
    STRTEK : 'S.Tr.T.',
    STRSTAT: 'S.Tr.Stat.',
    STRIP  : 'S.Tr.I.P.',
    STRPEL : 'S.Tr.Pel.',
    STRSN  : 'S.Tr.Sn.',
    STRAK  : 'S.Tr.Ak.',
    STRPERTANIAN: 'S.Tr.P.',
    MTR    : 'M.Tr.',
    MTRKES : 'M.Tr.Kes.',
    MTRBIS : 'M.Tr.Bis.',
    MTRTEK : 'M.Tr.T.',

    // --- BAGIAN 5: SARJANA (S1) NASIONAL ---
    SE     : 'S.E.',
    ST     : 'S.T.',
    SH     : 'S.H.',
    SP     : 'S.P.',
    SS     : 'S.S.',
    SI     : 'S.I.',
    SPD    : 'S.Pd.',
    SSOS   : 'S.Sos.',
    SKOM   : 'S.Kom.',
    SIKOM  : 'S.I.Kom.',
    SIP    : 'S.I.P.',    // Ilmu Pemerintahan / Ilmu Politik
    SPUST  : 'S.Pust.',   // Ilmu Perpustakaan
    SIPUST : 'S.I.Pust.', // Ilmu Perpustakaan (Varian)
    SIPI   : 'S.I.P.I.',  // Ilmu Perpustakaan & Informasi (Varian UIN)
    SKED   : 'S.Ked.',
    SKM    : 'S.K.M.',
    SKG    : 'S.K.G.',
    SKHEW  : 'S.K.H.',
    SKEP   : 'S.Kep.',
    SFARM  : 'S.Farm.',
    SGZ    : 'S.Gz.',
    SFIS   : 'S.Fis.',
    SHUT   : 'S.Hut.',
    SPI    : 'S.Pi.',
    SPSI   : 'S.Psi.',
    SAG    : 'S.Ag.',
    SPDI   : 'S.Pd.I.',
    STAT   : 'S.Stat.',
    SAB    : 'S.A.B.',
    SAP    : 'S.A.P.',
    SARS   : 'S.Ars.',
    SDES   : 'S.Ds.',
    SM     : 'S.M.',
    SEI    : 'S.E.I.',
    SHI    : 'S.H.I.',
    SHUM   : 'S.Hum.',
    STP    : 'S.T.P.',
    SAGRO  : 'S.Agro.',
    SANT   : 'S.Ant.',
    SMAT   : 'S.Mat.',
    SBIO   : 'S.Bio.',
    SKIM   : 'S.Kim.',
    SKEL   : 'S.Kel.',
    SINTEL : 'S.Intel.',
    SPOL   : 'S.I.Pol.',
    STHEO  : 'S.Th.',
    STHI   : 'S.Th.I.',
    SFIL   : 'S.Fil.',
    SFILI  : 'S.Fil.I.',
    SMAN   : 'S.Man.',
    SSN    : 'S.Sn.',
    SORS   : 'S.Or.',
    SAKS   : 'S.Ak.',
    SPUB   : 'S.Pub.',
    SHUB   : 'S.Hub.Int.',
    SKRIM  : 'S.Krim.',
    STROP  : 'S.T.Tp.',
    SPER   : 'S.Per.',
    SGEO   : 'S.Geo.',
    SAST   : 'S.Akt.',
    GR     : 'Gr.',

    // --- BAGIAN 6: MAGISTER (S2) NASIONAL ---
    MM     : 'M.M.',
    MT     : 'M.T.',
    MH     : 'M.H.',
    MPD    : 'M.Pd.',
    MSI    : 'M.Si.',
    MKOM   : 'M.Kom.',
    MKES   : 'M.Kes.',
    MP     : 'M.P.',
    MS     : 'M.S.',
    MKN    : 'M.Kn.',
    MARS   : 'MARS',
    MIKOM  : 'M.I.Kom.',
    MAG    : 'M.Ag.',
    MHUM   : 'M.Hum.',
    MFARM  : 'M.Farm.',
    MKEP   : 'M.Kep.',
    MGIZI  : 'M.Gz.',
    MGZ    : 'M.Gz.',
    MAR    : 'M.Ar.',
    MSN    : 'M.Sn.',
    MPD1   : 'M.Pd.I.',
    MPDHI  : 'M.H.I.',
    MEI    : 'M.E.I.',
    ME     : 'M.E.',
    MPSI   : 'M.Psi.',
    MFILI  : 'M.Fil.I.',
    MFIL   : 'M.Fil.',
    MBIOMED: 'M.Biomed.',
    MKEBID : 'M.Keb.',
    MAK    : 'M.Ak.',
    MPER   : 'M.Per.',
    MOR    : 'M.Or.',
    MDEF   : 'M.Def.',
    MSOSIO : 'M.Sosio.',
    MSTAT  : 'M.Stat.',
    MPAR   : 'M.Par.',
    MHUT   : 'M.Hut.',
    MBIOM  : 'M.Biom.',

    // --- BAGIAN 7: SPESIALIS (MEDIS & NON-MEDIS) ---
    NS       : 'Ns.',
    APT      : 'Apt.',
    BIDAN    : 'Bd.',
    AHG      : 'A.H.Gz.',
    RD       : 'R.D.',
    SPA      : 'Sp.A.',
    SPB      : 'Sp.B.',
    SPBA     : 'Sp.B.A.',
    SPBPRE   : 'Sp.B.P.R.E.',
    SPBS     : 'Sp.B.S.',
    SPBO     : 'Sp.B.O.',
    SPBU     : 'Sp.B.U.',
    SPBTKV   : 'Sp.B.T.K.V.',
    SPDVE    : 'Sp.D.V.E.',
    SPF      : 'Sp.F.',
    SPGK     : 'Sp.G.K.',
    SPJP     : 'Sp.J.P.',
    SPKJ     : 'Sp.K.J.',
    SPKN     : 'Sp.K.N.',
    SPKKP    : 'Sp.K.K.P.',
    SPKKLP   : 'Sp.K.K.L.P.',
    SPKKO    : 'Sp.K.K.O.',
    SPMK     : 'Sp.M.K.',
    SPOG     : 'Sp.O.G.',
    SPOT     : 'Sp.O.T.',
    SPM      : 'Sp.M.',
    SPPD     : 'Sp.P.D.',
    SPPAR    : 'Sp.Par.',
    SPPA     : 'Sp.P.A.',
    SPPK     : 'Sp.P.K.',
    SPRAD    : 'Sp.Rad.',
    SPRI     : 'Sp.R.I.',
    SPRM     : 'Sp.R.M.',
    SPSN     : 'Sp.S.',
    SPTAN    : 'Sp.An.',
    SPTHT    : 'Sp.T.H.T.B.K.L.',
    SPU      : 'Sp.U.',
    SPPARU   : 'Sp.P.',
    SPKGORT  : 'Sp.Ort.',
    SPKGPEDO : 'Sp.KGA.',
    SPKGPERIO: 'Sp.Perio.',
    SPKGPROS : 'Sp.Pros.',
    SPKGBM   : 'Sp.B.M.',
    SPKGKONS : 'Sp.KG.',
    SPKGRAD  : 'Sp.R.K.G.',
    SPKGPAT  : 'Sp.P.M.',
    SPHEWAN  : 'Sp.H.',

    // --- BAGIAN 8: PROFESI AKUNTANSI & AUDIT ---
    AK     : 'Ak.',
    CA     : 'C.A.',
    CPA    : 'CPA',
    CFP    : 'CFP',
    CFA    : 'CFA',
    CIA    : 'CIA',
    CISA   : 'CISA',
    CISSP  : 'CISSP',
    PMP    : 'PMP',
    CPL    : 'CPL.',
    CHRP   : 'CHRP',
    CMC    : 'CMC',
    QME    : 'Q.M.E.',
    IPM    : 'IPM.',
    IPU    : 'IPU.',

    // --- BAGIAN 9: GELAR INTERNASIONAL ---
    BA     : 'B.A.',
    BSC    : 'B.Sc.',
    BENG   : 'B.Eng.',
    BBA    : 'B.B.A.',
    LLB    : 'LL.B.',
    BCOM   : 'B.Com.',
    BNURS  : 'B.N.',
    BED    : 'B.Ed.',
    BFA    : 'B.F.A.',
    BMUS   : 'B.Mus.',
    BPHARM : 'B.Pharm.',
    BARCH  : 'B.Arch.',
    BTECH  : 'B.Tech.',
    BSOCSC : 'B.Soc.Sc.',
    BPUBH  : 'B.P.H.',
    BDES   : 'B.Des.',
    BPSY   : 'B.Psych.',
    BCS    : 'B.C.S.',
    MA     : 'M.A.',
    MSC    : 'M.Sc.',
    MENG   : 'M.Eng.',
    MBA    : 'M.B.A.',
    LLM    : 'LL.M.',
    MED    : 'M.Ed.',
    MPH    : 'M.P.H.',
    MFA    : 'M.F.A.',
    MMUS   : 'M.Mus.',
    MPHIL  : 'M.Phil.',
    MSW    : 'M.S.W.',
    MTECH  : 'M.Tech.',
    MARCH  : 'M.Arch.',
    MDES   : 'M.Des.',
    MPP    : 'M.P.P.',
    MPA    : 'M.P.A.',
    MFIN   : 'M.Fin.',
    MIS    : 'M.I.S.',
    MCOM   : 'M.Com.',
    MRES   : 'M.Res.',
    MNURS  : 'M.N.',
    MCLINPSY: 'M.Clin.Psych.',
    MCS    : 'M.C.S.',
    MIM    : 'M.I.M.',
    MDEV   : 'M.Dev.',
    PHD    : 'Ph.D.',
    EDD    : 'Ed.D.',
    DBA    : 'DBA',
    JD     : 'J.D.',
    MD     : 'M.D.',
    DPHIL  : 'D.Phil.',
    SJD    : 'S.J.D.',
    PSYD   : 'Psy.D.',
    DPT    : 'D.P.T.',
    PHARM_D: 'Pharm.D.',
    DMIN   : 'D.Min.',
    DARCH  : 'D.Arch.',
    ENGD   : 'Eng.D.',
    DNS    : 'D.N.S.',
    MDS    : 'M.D.S.',
    BDS    : 'B.D.S.',
    DPHARM : 'D.Pharm.',
    DVET   : 'D.V.M.',
    LLDJUR : 'LL.D.',
    DRRERNAT: 'Dr. rer. nat.',
    DRPHIL : 'Dr. phil.',
    DRING  : 'Dr.-Ing.',
    DRRERMED: 'Dr. rer. med.',
    DRREROECON: 'Dr. rer. oec.',
    HC     : 'H.C.',
    DRHC   : 'Dr. H.C.',

    // --- BAGIAN 10: AGAMA ISLAM (MA'HAD ALY & PESANTREN) ---
    SQUAL  : 'S.Q.U.',
    STUI   : 'S.T.U.',
    SHUI   : 'S.H.U.',
    SFUI   : 'S.F.U.',
    SAFI   : 'S.A.F.',
    STT    : 'S.T.T.',
    MQUAL  : 'M.Q.U.',
    MTUI   : 'M.T.U.',
    MHUID  : 'M.H.U.',
    MFUI   : 'M.F.U.',
    MAFI   : 'M.A.F.',
    MTTSF  : 'M.T.T.',
    KH     : 'K.H.',
    GUS    : 'Gus.',
    SYEKH  : 'Syekh.',
    BUYA   : 'Buya.',
    LCHAFIDZ: 'Lc.',
    LC     : 'Lc.'

  };

  return cleaned.split(' ').map(function(word) {
    var key = word.replace(/\./g, '').toUpperCase();
    if (acronymMap[key]) return acronymMap[key];

    if (word.indexOf('.') > -1) return word;

    return word.split('-').map(function(part) {
      if (!part) return part;
      return part.charAt(0).toUpperCase() + part.slice(1).toLowerCase();
    }).join('-');
  }).join(' ');
}
