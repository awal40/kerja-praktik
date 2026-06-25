function _sanitizeDriveFileName_(value) {
  return String(value == null ? '' : value)
    .replace(/[\\/:*?"<>|#]+/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
}

function _formatTanggalIndonesiaForFile_(value) {
  var d;
  if (Object.prototype.toString.call(value) === '[object Date]') {
    d = value;
  } else {
    var raw = String(value == null ? '' : value).trim();
    var iso = raw.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/);
    var slash = raw.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
    if (iso) {
      d = new Date(parseInt(iso[1], 10), parseInt(iso[2], 10) - 1, parseInt(iso[3], 10));
    } else if (slash) {
      d = new Date(parseInt(slash[3], 10), parseInt(slash[2], 10) - 1, parseInt(slash[1], 10));
    } else {
      d = value ? new Date(value) : new Date();
    }
  }
  if (isNaN(d.getTime())) d = new Date();
  var bulan = ['Januari','Februari','Maret','April','Mei','Juni',
               'Juli','Agustus','September','Oktober','November','Desember'];
  return d.getDate() + ' ' + bulan[d.getMonth()] + ' ' + d.getFullYear();
}

function _buildCutiPdfFileName_(cuti) {
  var nip = _sanitizeDriveFileName_(cuti.nip_pegawai || 'NIP');
  var jenis = _sanitizeDriveFileName_(String(cuti.jenis_cuti || 'Cuti').replace(/^Cuti\s+/i, ''));
  var nama = _sanitizeDriveFileName_(cuti.nama_pegawai || 'Pegawai');
  var tanggal = _formatTanggalIndonesiaForFile_(cuti.created_at || cuti.tgl_mulai);
  var id = _sanitizeDriveFileName_(cuti.id || 'ID');
  return nip + ' - Form Cuti ' + jenis + ' - ' + nama + ' - ' + tanggal + ' - #' + id + '.pdf';
}

function _getQrSigningSecret_() {
  var props = PropertiesService.getScriptProperties();
  var secret = props.getProperty('QR_SIGNING_SECRET');
  if (!secret) {
    secret = Utilities.getUuid() + '-' + Utilities.getUuid();
    props.setProperty('QR_SIGNING_SECRET', secret);
  }
  return secret;
}

function _hmacHex_(payload, secret) {
  var bytes = Utilities.computeHmacSha256Signature(payload, secret, Utilities.Charset.UTF_8);
  var hex = '';
  for (var i = 0; i < bytes.length; i++) {
    var v = bytes[i];
    if (v < 0) v += 256;
    var part = v.toString(16);
    hex += part.length === 1 ? '0' + part : part;
  }
  return hex;
}

function _constantTimeEqual_(a, b) {
  a = String(a || '');
  b = String(b || '');
  if (a.length !== b.length) return false;
  var diff = 0;
  for (var i = 0; i < a.length; i++) diff |= a.charCodeAt(i) ^ b.charCodeAt(i);
  return diff === 0;
}

function _getCutiVerificationBaseUrl_() {
  var base = String(CONFIG.VERIFY_BASE_URL || '').trim();
  if (!base) {
    try { base = String(ScriptApp.getService().getUrl() || '').trim(); } catch(e) {}
  }
  return _normalizeCutiVerificationBaseUrl_(base);
}

function _normalizeCutiVerificationBaseUrl_(base) {
  base = String(base || '').trim();
  if (!base) return '';

  base = base.split('?')[0].trim();

  // QR must point to the public web-app endpoint. The /dev URL only works
  // for script editors and usually fails when scanned from a phone.
  if (/^https:\/\/script\.google\.com\//i.test(base)) {
    base = base.replace(/\/dev$/i, '/exec');
  }
  if (/^https:\/\/script\.google\.com\/macros\/s\/[^\/]+$/i.test(base)) {
    base += '/exec';
  }
  if (/^https:\/\/script\.google\.com\/macros\/s\/[^\/]+\/exec$/i.test(base)) {
    return base;
  }

  // Production can use a neutral HTTPS verification/proxy domain, e.g.
  // https://verifikasi.example.go.id/cuti, so users do not depend on
  // their current Google login/cookie state when scanning the QR.
  if (/^https:\/\/script\.google\.com\//i.test(base)) return '';
  return /^https:\/\/[^?#\s]+$/i.test(base) ? base.replace(/\/+$/g, '') : '';
}

function _getCutiQrConfigStatus_() {
  var configured = String(CONFIG.VERIFY_BASE_URL || '').trim();
  var detected = '';
  try { detected = String(ScriptApp.getService().getUrl() || '').trim(); } catch(e) {}
  var base = _getCutiVerificationBaseUrl_();
  var mode = /^https:\/\/script\.google\.com\/macros\/s\/[^\/]+\/exec$/i.test(base)
    ? 'apps_script'
    : (base ? 'custom_https' : '');
  return {
    ok: !!base,
    mode: mode,
    base_url: base,
    configured_url: configured,
    detected_url: detected,
    msg: base
      ? (mode === 'custom_https' ? 'Base URL verifikasi QR custom HTTPS tersedia.' : 'Base URL verifikasi QR Apps Script tersedia.')
      : 'VERIFY_BASE_URL belum diisi dan URL web app tidak terdeteksi. Deploy sebagai Web app, lalu isi Script Property VERIFY_BASE_URL dengan URL /exec atau URL proxy HTTPS custom.'
  };
}

function checkCutiQrConfig() {
  var result = _getCutiQrConfigStatus_();
  Logger.log(JSON.stringify(result, null, 2));
  return result;
}

function checkCutiQrImageFetch() {
  var sampleUrl = _getCutiVerificationBaseUrl_() || 'https://example.com/verify';
  var sampleContent = sampleUrl + (sampleUrl.indexOf('?') === -1 ? '?' : '&') + 'verify=TEST&signer=PEGAWAI&sig=TEST';
  var urls = _getQrImageUrls_(sampleContent, 180);
  var results = urls.map(function(url) {
    try {
      var response = UrlFetchApp.fetch(url, {
        muteHttpExceptions: true,
        followRedirects: true
      });
      return {
        ok: response.getResponseCode() >= 200 && response.getResponseCode() < 300,
        code: response.getResponseCode(),
        content_type: String(response.getHeaders()['Content-Type'] || response.getHeaders()['content-type'] || ''),
        url: url
      };
    } catch(e) {
      return { ok: false, error: e.message, url: url };
    }
  });
  var result = {
    ok: results.some(function(r) { return r.ok; }),
    base: _getCutiVerificationBaseUrl_(),
    results: results
  };
  Logger.log(JSON.stringify(result, null, 2));
  return result;
}

function checkCutiVerifyEndpoint() {
  var base = _getCutiVerificationBaseUrl_();
  var url = base + (base.indexOf('?') === -1 ? '?' : '&') + 'verify=TEST&signer=PEGAWAI&sig=TEST';
  var result = {
    ok: false,
    base: base,
    url: url
  };
  try {
    var response = UrlFetchApp.fetch(url, {
      muteHttpExceptions: true,
      followRedirects: true
    });
    var text = response.getContentText() || '';
    result.code = response.getResponseCode();
    result.content_type = String(response.getHeaders()['Content-Type'] || response.getHeaders()['content-type'] || '');
    result.preview = text.substring(0, 240);
    result.ok = result.code >= 200 && result.code < 300 && text.indexOf('Verifikasi Tidak Valid') !== -1;
  } catch(e) {
    result.error = e.message;
  }
  Logger.log(JSON.stringify(result, null, 2));
  return result;
}

function checkCutiQrAuthorization() {
  var scopes = ['https://www.googleapis.com/auth/script.external_request'];
  var result = {
    ok: false,
    status: '',
    authorization_url: ''
  };
  try {
    var info = ScriptApp.getAuthorizationInfo(ScriptApp.AuthMode.FULL, scopes);
    result.status = String(info.getAuthorizationStatus());
    result.authorization_url = info.getAuthorizationUrl() || '';
    result.ok = result.status === String(ScriptApp.AuthorizationStatus.NOT_REQUIRED);
  } catch(e) {
    result.error = e.message;
  }
  Logger.log(JSON.stringify(result, null, 2));
  return result;
}

function _safePayloadPart_(value) {
  return String(value == null ? '' : value).replace(/\|/g, '/').trim();
}

function _getCutiSignerContext_(cuti, signerKey) {
  if (!cuti) return null;
  signerKey = String(signerKey || '').trim().toUpperCase().replace(/[^A-Z0-9_]/g, '');

  var lookup = null;
  var lookupName = function(nip) {
    if (!nip) return '';
    if (!lookup) lookup = _buildPegawaiLookup_();
    return lookup.byNip[_normalizePersonRef_(nip)] ? (lookup.byNip[_normalizePersonRef_(nip)].Nama || '') : '';
  };
  var status = String(cuti.status || '').trim().toUpperCase();
  var ctx = null;

  if (signerKey === 'PEGAWAI') {
    ctx = {
      key: 'PEGAWAI',
      label: 'Pegawai / Pemohon',
      nip: cuti.nip_pegawai || '',
      nama: cuti.nama_pegawai || lookupName(cuti.nip_pegawai),
      signedAt: cuti.created_at || '',
      decision: 'Diajukan'
    };
  } else if (signerKey === 'ATASAN_1') {
    var hasAtasan1Review = !!(cuti.nip_atasan || cuti.nama_atasan || cuti.tgl_review_atasan);
    if (!hasAtasan1Review) return null;
    var hasAtasan2Review = !!(cuti.nip_pejabat || cuti.nama_pejabat || cuti.tgl_keputusan);
    ctx = {
      key: 'ATASAN_1',
      label: 'Atasan 1',
      nip: cuti.nip_atasan || cuti.nip_atasan1_target || '',
      nama: cuti.nama_atasan || lookupName(cuti.nip_atasan || cuti.nip_atasan1_target),
      signedAt: cuti.tgl_review_atasan || '',
      decision: status === 'DITANGGUHKAN' && !hasAtasan2Review ? 'Ditangguhkan' : 'Disetujui'
    };
  } else if (signerKey === 'ATASAN_2') {
    var hasAtasan2ReviewOnly = !!(cuti.nip_pejabat || cuti.nama_pejabat || cuti.tgl_keputusan);
    if (!hasAtasan2ReviewOnly) return null;
    ctx = {
      key: 'ATASAN_2',
      label: 'Atasan 2',
      nip: cuti.nip_pejabat || cuti.nip_atasan2_target || '',
      nama: cuti.nama_pejabat || lookupName(cuti.nip_pejabat || cuti.nip_atasan2_target),
      signedAt: cuti.tgl_keputusan || '',
      decision: status === 'DITANGGUHKAN' ? 'Ditangguhkan' : 'Disetujui'
    };
  }

  if (!ctx || !ctx.nip || !ctx.signedAt) return null;
  ctx.cutiId = cuti.id || '';
  ctx.status = status;
  ctx.payload = [
    'v1',
    _safePayloadPart_(ctx.cutiId),
    _safePayloadPart_(ctx.key),
    _safePayloadPart_(ctx.nip),
    _safePayloadPart_(ctx.nama),
    _safePayloadPart_(ctx.signedAt),
    _safePayloadPart_(ctx.decision),
    _safePayloadPart_(ctx.status)
  ].join('|');
  return ctx;
}

function _signCutiSignerContext_(ctx) {
  return _hmacHex_(ctx.payload, _getQrSigningSecret_());
}

function _buildCutiVerificationUrl_(cuti, signerKey) {
  var ctx = _getCutiSignerContext_(cuti, signerKey);
  if (!ctx) return '';
  var sig = _signCutiSignerContext_(ctx);
  var base = _getCutiVerificationBaseUrl_();
  var query = 'verify=' + encodeURIComponent(ctx.cutiId) +
    '&signer=' + encodeURIComponent(ctx.key) +
    '&sig=' + encodeURIComponent(sig);
  if (!base) return 'BRMP-CUTI-VERIFY|' + query;
  return base + (base.indexOf('?') === -1 ? '?' : '&') + query;
}

function _getQrImageUrl_(content, size) {
  size = size || 140;
  return _getQrImageUrls_(content, size)[0];
}

function _getQrImageUrls_(content, size) {
  size = size || 140;
  var encoded = encodeURIComponent(content || '');
  return [
    'https://api.qrserver.com/v1/create-qr-code/?size=' + size + 'x' + size + '&margin=1&format=png&data=' + encoded,
    'https://quickchart.io/qr?margin=1&size=' + size + '&text=' + encoded,
    'https://chart.googleapis.com/chart?cht=qr&chs=' + size + 'x' + size + '&choe=UTF-8&chl=' + encoded
  ];
}

function _fetchQrBlob_(content, name) {
  if (!content) return null;
  var urls = _getQrImageUrls_(content, 180);
  for (var i = 0; i < urls.length; i++) {
    try {
      var response = UrlFetchApp.fetch(urls[i], {
        muteHttpExceptions: true,
        followRedirects: true
      });
      if (response.getResponseCode() >= 200 && response.getResponseCode() < 300) {
        return response.getBlob().setName((name || 'qr') + '.png');
      }
      Logger.log('Provider QR gagal (' + response.getResponseCode() + '): ' + urls[i]);
    } catch(e) {
      Logger.log('Gagal membuat QR dari provider ' + (i + 1) + ': ' + e.message);
    }
  }
  return null;
}

function _replaceTagWithInlineImage_(body, tag, blob, sizePt) {
  if (!body || !tag || !blob) return 0;
  var escaped = String(tag).replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  var patterns = [
    '\\{\\s*' + escaped + '\\s*\\}',
    '\\{\\{\\s*' + escaped + '\\s*\\}\\}'
  ];
  var replaced = 0;

  patterns.forEach(function(pattern) {
    var range = null;
    while ((range = body.findText(pattern, range)) !== null) {
      var text = range.getElement().asText();
      var start = range.getStartOffset();
      var end = range.getEndOffsetInclusive();
      text.deleteText(start, end);

      var parent = text.getParent();
      var image = null;
      if (parent && parent.getType && parent.getType() === DocumentApp.ElementType.PARAGRAPH) {
        image = parent.asParagraph().insertInlineImage(parent.asParagraph().getChildIndex(text) + 1, blob.copyBlob());
      } else if (parent && parent.getType && parent.getType() === DocumentApp.ElementType.LIST_ITEM) {
        image = parent.asListItem().insertInlineImage(parent.asListItem().getChildIndex(text) + 1, blob.copyBlob());
      }
      if (image) {
        image.setWidth(sizePt || 72);
        image.setHeight(sizePt || 72);
        replaced++;
      }
    }
  });

  return replaced;
}

function _replaceAnyTagWithInlineImage_(body, tags, blob, sizePt) {
  var total = 0;
  (tags || []).forEach(function(tag) {
    total += _replaceTagWithInlineImage_(body, tag, blob, sizePt);
  });
  return total;
}

function _formatVerifyDateTime_(value) {
  if (!value) return '-';
  var d = new Date(value);
  if (isNaN(d.getTime())) return String(value);
  return Utilities.formatDate(d, Session.getScriptTimeZone(), 'dd MMMM yyyy HH:mm');
}

function _renderCutiVerification_(e) {
  var p = (e && e.parameter) || {};
  var cutiId = String(p.verify || '').trim();
  var signer = String(p.signer || '').trim().toUpperCase();
  var sig = String(p.sig || '').trim();
  var cuti = null;
  try {
    cuti = _getSheetData_(CONFIG.SH_CUTI).find(function(r) { return String(r.id || '') === cutiId; }) || null;
  } catch(err) {}

  var ctx = _getCutiSignerContext_(cuti, signer);
  var expected = ctx ? _signCutiSignerContext_(ctx) : '';
  var valid = !!(ctx && sig && _constantTimeEqual_(sig, expected));
  var title = valid ? 'Dokumen Cuti Valid' : 'Verifikasi Tidak Valid';
  var color = valid ? '#166534' : '#991b1b';
  var bg = valid ? '#f0fdf4' : '#fef2f2';
  var border = valid ? '#bbf7d0' : '#fecaca';
  var rows = ctx ? [
    ['ID Cuti', ctx.cutiId],
    ['Penandatangan', ctx.label],
    ['Nama', ctx.nama],
    ['NIP', ctx.nip],
    ['Keputusan', ctx.decision],
    ['Status Dokumen', ctx.status],
    ['Waktu', _formatVerifyDateTime_(ctx.signedAt)]
  ] : [
    ['ID Cuti', cutiId || '-'],
    ['Penandatangan', signer || '-'],
    ['Status', 'Data tanda tangan tidak ditemukan atau QR tidak sesuai.']
  ];

  var htmlRows = rows.map(function(row) {
    return '<tr><td>' + _escapeHtml_(row[0]) + '</td><td>' + _escapeHtml_(row[1]) + '</td></tr>';
  }).join('');

  var html = '<!doctype html><html><head><meta charset="utf-8">' +
    '<meta name="viewport" content="width=device-width,initial-scale=1">' +
    '<title>' + _escapeHtml_(title) + '</title>' +
    '<style>body{margin:0;font-family:Arial,sans-serif;background:#f8fafc;color:#0f172a}' +
    '.wrap{max-width:680px;margin:0 auto;padding:28px 16px}.card{background:#fff;border:1px solid #e2e8f0;border-radius:12px;overflow:hidden;box-shadow:0 10px 30px rgba(15,23,42,.08)}' +
    '.head{background:' + bg + ';border-bottom:1px solid ' + border + ';padding:20px 22px;color:' + color + '}' +
    'h1{font-size:22px;margin:0 0 6px}.sub{font-size:14px;color:#475569}.body{padding:20px 22px}' +
    'table{width:100%;border-collapse:collapse}td{border-bottom:1px solid #e2e8f0;padding:11px 0;font-size:14px;vertical-align:top}td:first-child{width:38%;color:#64748b;font-weight:700}' +
    '.foot{font-size:12px;color:#64748b;line-height:1.5;margin-top:16px}</style></head><body>' +
    '<div class="wrap"><div class="card"><div class="head"><h1>' + _escapeHtml_(title) + '</h1>' +
    '<div class="sub">' + (valid ? 'QR ini cocok dengan catatan persetujuan di Sistem Kepegawaian BRMP.' : 'QR tidak cocok dengan catatan aktif di sistem.') + '</div></div>' +
    '<div class="body"><table>' + htmlRows + '</table>' +
    '</div></div></div></body></html>';

  return HtmlService.createHtmlOutput(html)
    .setTitle(title)
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function _canReadCuti_(session, cuti) {
  if (!session || !cuti) return false;
  if (['admin', 'super_admin'].indexOf(String(session.role || '')) !== -1) return true;
  var nip = _normalizePersonRef_(session.nip);
  if (_normalizePersonRef_(cuti.nip_pegawai) === nip) return true;
  if (String(session.role || '') !== 'atasan') return false;
  var lookup = _buildPegawaiLookup_();
  var pegawai = lookup.byNip[_normalizePersonRef_(cuti.nip_pegawai)] || null;
  var target1 = _normalizePersonRef_(cuti.nip_atasan1_target);
  var target2 = _normalizePersonRef_(cuti.nip_atasan2_target);
  if (!target1 && pegawai) target1 = _resolvePegawaiRefToNip_(pegawai['Atasan 1'], lookup);
  if (!target2 && pegawai) target2 = _resolvePegawaiRefToNip_(pegawai['Atasan 2'], lookup);
  return nip === target1 || nip === target2;
}

function generatePdfCuti(token, cutiId) {
  var session = _verifySession_(token);
  if (!session) return { ok: false, msg: 'Sesi berakhir. Silakan login ulang.' };
  var cuti = _getSheetData_(CONFIG.SH_CUTI).find(function(r){ return r.id === cutiId; });
  if (!_canReadCuti_(session, cuti)) {
    return { ok: false, msg: 'Akses ditolak. Anda tidak berwenang mencetak formulir ini.' };
  }
  return _generatePdfCuti_(cutiId);
}

function _generatePdfCuti_(cutiId) {
  try {
    var ss   = _getSS_();
    _ensureCutiSchema_(ss);
    var all  = _getSheetData_(CONFIG.SH_CUTI);
    var cuti = all.find(function(r){ return r.id === cutiId; });
    if (!cuti) return { ok: false, msg: 'Data cuti tidak ditemukan.' };
    if (cuti.status !== 'APPROVED' && cuti.status !== 'DITANGGUHKAN') {
      return { ok: false, msg: 'PDF tidak dapat dicetak karena status pengajuan belum memenuhi syarat.' };
    }

    var pegawai = _getPegawaiByNip_(cuti.nip_pegawai);
    var saldo   = _getSaldoCutiByNip_(cuti.nip_pegawai);

    var blob;
    var templateId = CONFIG.TEMPLATE_CUTI_ID;

    if (templateId) {
      // ── METODE 1: DocumentApp Template ──
      blob = _generatePdfFromTemplate_(templateId, cuti, pegawai, saldo.data);
    } else {
      // ── METODE 2: HTML Fallback ──
      var html = _buildFormulirHtml_(cuti, pegawai, saldo.data);
      blob = HtmlService.createHtmlOutput(html).getAs('application/pdf');
    }

    var fileName = _buildCutiPdfFileName_(cuti);
    blob.setName(fileName);

    // Tentukan folder target
    var targetFolder;
    if (CONFIG.FOLDER_PDF_ID) {
      try { targetFolder = DriveApp.getFolderById(CONFIG.FOLDER_PDF_ID); } catch(e3) {}
    }
    if (!targetFolder) {
      var folderIt = DriveApp.getFoldersByName('FormulirCutiSistemBRMP');
      targetFolder = folderIt.hasNext() ? folderIt.next() : DriveApp.createFolder('FormulirCutiSistemBRMP');
    }

    // Hapus file lama jika ada
    if (cuti.pdf_url) {
      try {
        var existingId = String(cuti.pdf_url).match(/[-\w]{25,}/);
        if (existingId) DriveApp.getFileById(existingId[0]).setTrashed(true);
      } catch(e2) {}
    }

    var file   = targetFolder.createFile(blob);
    var pdfUrl = file.getUrl();
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);

    // Simpan URL ke sheet
    var sh   = ss.getSheetByName(CONFIG.SH_CUTI);
    var rows = sh.getDataRange().getValues();
    var hdrs = rows[0].map(function(h) { return String(h).trim(); });
    var iId = hdrs.indexOf('id');
    var iPdfUrl = hdrs.indexOf('pdf_url');
    var iUpdatedAt = hdrs.indexOf('updated_at');
    if (iId < 0) throw new Error('Kolom id tidak ditemukan pada sheet cuti.');
    for (var i = 1; i < rows.length; i++) {
      if (iId >= 0 && rows[i][iId] === cutiId) {
        if (iPdfUrl >= 0) sh.getRange(i+1, iPdfUrl+1).setValue(pdfUrl);
        if (iUpdatedAt >= 0) sh.getRange(i+1, iUpdatedAt+1).setValue(new Date().toISOString());
        break;
      }
    }

    return { ok: true, url: pdfUrl, fileName: fileName, msg: 'PDF berhasil digenerate.' };
  } catch(e) {
    return { ok: false, msg: 'Gagal generate PDF: ' + e.message };
  }
}

/**
 * Generate PDF menggunakan Google Docs Template.
 * Copy template → replace placeholder tags → export as PDF → hapus copy.
 */

function _buildCutiSaldoDisplay_(cuti, saldo) {
  var hasValue = function(value) {
    return value !== null && value !== undefined && String(value).trim() !== '';
  };
  var quota = function(value, fallback) {
    return _parseLeaveQuota_(hasValue(value) ? value : fallback);
  };
  var pad2 = function(value) {
    value = quota(value, 0);
    return value < 10 ? '0' + value : String(value);
  };
  var formula = function(after, deducted, useFormula) {
    after = quota(after, 0);
    deducted = quota(deducted, 0);
    if (!useFormula || deducted <= 0) return String(after);
    return pad2(after + deducted) + ' - ' + pad2(deducted) + ' = ' + String(after);
  };
  var quotaYear = parseInt(cuti && cuti.kuota_tahun, 10);
  if (!quotaYear) quotaYear = parseInt(saldo && saldo['N'] && saldo['N'].tahun, 10);
  if (!quotaYear) quotaYear = CONFIG.TAHUN || new Date().getFullYear();

  var saldoN2 = saldo && saldo['N-2'] ? saldo['N-2'] : { tahun: quotaYear - 2, sisa: 0 };
  var saldoN1 = saldo && saldo['N-1'] ? saldo['N-1'] : { tahun: quotaYear - 1, sisa: 0 };
  var saldoN  = saldo && saldo['N']   ? saldo['N']   : { tahun: quotaYear, sisa: CUTI_TAHUNAN_QUOTA };
  var isAnnual = _isCutiTahunan_(cuti && cuti.jenis_cuti);
  var deductN1 = isAnnual ? quota(cuti && cuti.kuota_deduct_n1, 0) : 0;
  var deductN2 = isAnnual ? quota(cuti && cuti.kuota_deduct_n2, 0) : 0;
  var afterN1 = isAnnual ? quota(cuti && cuti.kuota_sisa_n1_after, saldoN1.sisa) : quota(saldoN1.sisa, 0);
  var afterN  = isAnnual ? quota(cuti && cuti.kuota_sisa_n2_after, saldoN.sisa) : quota(saldoN.sisa, CUTI_TAHUNAN_QUOTA);
  var n2Sisa = quota(saldoN2.sisa, 0);
  var n2Display = String(n2Sisa);
  var n1Display = formula(afterN1, deductN1, isAnnual);
  var nDisplay = formula(afterN, deductN2, isAnnual);

  return {
    tahun: quotaYear,
    n2: {
      tahun: quotaYear - 2,
      sisa: n2Sisa,
      display: n2Display,
      displayWithUnit: n2Display + ' hari',
      deducted: 0,
      before: n2Sisa
    },
    n1: {
      tahun: quotaYear - 1,
      sisa: afterN1,
      display: n1Display,
      displayWithUnit: n1Display + ' hari',
      deducted: deductN1,
      before: afterN1 + deductN1
    },
    n: {
      tahun: quotaYear,
      sisa: afterN,
      display: nDisplay,
      displayWithUnit: nDisplay + ' hari',
      deducted: deductN2,
      before: afterN + deductN2
    }
  };
}

function _generatePdfFromTemplate_(templateId, cuti, pegawai, saldo) {
  var tglFormat = function(str) {
    if (!str) return '-';
    var d = new Date(str);
    var bulan = ['Januari','Februari','Maret','April','Mei','Juni',
                 'Juli','Agustus','September','Oktober','November','Desember'];
    return d.getDate() + ' ' + bulan[d.getMonth()] + ' ' + d.getFullYear();
  };

  if (cuti.status !== 'APPROVED' && cuti.status !== 'DITANGGUHKAN') {
    throw new Error('PDF tidak dapat dicetak karena status pengajuan belum memenuhi syarat.');
  }

  var getJabatan = function(row) {
    return _getPegawaiJabatan_(row);
  };
  var getJabatanAtasan = function(row) {
    return row ? (row.Ketua || row['Jabatan Struktural'] || _getPegawaiJabatan_(row) || '') : '';
  };
  var namaPegawai = cuti.nama_pegawai || (pegawai ? pegawai.Nama : '');
  var nipPegawai  = cuti.nip_pegawai  || '';
  var jabatan     = cuti.jabatan || getJabatan(pegawai);
  var unitKerja   = _defaultUnitKerja_(cuti.unit_kerja || (pegawai ? pegawai['Unit Kerja'] : ''));
  var mkTahun     = parseInt(cuti.masa_kerja_tahun, 10) || 0;
  var mkBulan     = parseInt(cuti.masa_kerja_bulan, 10) || 0;
  var lookup = _buildPegawaiLookup_();
  var atasan1Target = _normalizePersonRef_(cuti.nip_atasan1_target);
  var atasan2Target = _normalizePersonRef_(cuti.nip_atasan2_target);
  if (!atasan1Target && pegawai) atasan1Target = _resolvePegawaiRefToNip_(pegawai['Atasan 1'], lookup);
  if (!atasan2Target && pegawai) atasan2Target = _resolvePegawaiRefToNip_(pegawai['Atasan 2'], lookup);
  var hasAtasan1 = !!(atasan1Target && lookup.byNip[atasan1Target]);
  var hasAtasan2 = !!(atasan2Target && lookup.byNip[atasan2Target]);
  var atasanName = function(nip) {
    return nip && lookup.byNip[nip] ? (lookup.byNip[nip].Nama || '') : '';
  };
  var level1Reviewed = hasAtasan1 && !!(cuti.nip_atasan || cuti.nama_atasan || cuti.catatan_atasan || cuti.tgl_review_atasan);
  var level2Reviewed = hasAtasan2 && !!(cuti.nip_pejabat || cuti.nama_pejabat || cuti.catatan_pejabat || cuti.tgl_keputusan);
  var a1Marks = { setuju: '', ubah: '', tangguh: '' };
  var a2Marks = { setuju: '', ubah: '', tangguh: '' };
  var finalIsChange = cuti.status === 'PERUBAHAN' || cuti.status === 'REVISED';
  var finalIsPostpone = cuti.status === 'DITANGGUHKAN';
  if (cuti.status === 'APPROVED') {
    if (level1Reviewed) a1Marks.setuju = '✓';
    if (level2Reviewed || (!hasAtasan1 && hasAtasan2)) a2Marks.setuju = '✓';
  } else if (finalIsChange) {
    if (level2Reviewed || (!hasAtasan1 && hasAtasan2)) {
      if (level1Reviewed) a1Marks.setuju = '✓';
      a2Marks.ubah = '✓';
    } else if (level1Reviewed) {
      a1Marks.ubah = '✓';
    }
  } else if (finalIsPostpone) {
    if (level2Reviewed || (!hasAtasan1 && hasAtasan2)) {
      if (level1Reviewed) a1Marks.setuju = '✓';
      a2Marks.tangguh = '✓';
    } else if (level1Reviewed) {
      a1Marks.tangguh = '✓';
    }
  }
  if (cuti.status === 'PENDING_ATASAN_2' && level1Reviewed) {
    a1Marks.setuju = '✓';
  }
  var atasan1Nama = hasAtasan1 && level1Reviewed ? (cuti.nama_atasan || atasanName(atasan1Target)) : '';
  var atasan1Nip  = hasAtasan1 && level1Reviewed ? (cuti.nip_atasan || atasan1Target) : '';
  var atasan2Nama = hasAtasan2 && level2Reviewed ? (cuti.nama_pejabat || atasanName(atasan2Target)) : '';
  var atasan2Nip  = hasAtasan2 && level2Reviewed ? (cuti.nip_pejabat || atasan2Target) : '';
  var jabatanAtasan1 = hasAtasan1 && level1Reviewed ? getJabatanAtasan(lookup.byNip[atasan1Target]) : '';
  var jabatanAtasan2 = hasAtasan2 && level2Reviewed ? getJabatanAtasan(lookup.byNip[atasan2Target]) : '';
  var ttdAtasan1  = atasan1Nama ? 'Disetujui via Sistem' : '';
  var ttdAtasan2  = atasan2Nama ? 'Disetujui via Sistem' : '';
  var qrPegawaiContent = _buildCutiVerificationUrl_(cuti, 'PEGAWAI');
  var qrAtasan1Content = _buildCutiVerificationUrl_(cuti, 'ATASAN_1');
  var qrAtasan2Content = _buildCutiVerificationUrl_(cuti, 'ATASAN_2');
  var qrPegawaiBlob = _fetchQrBlob_(qrPegawaiContent, 'QR_Pegawai_' + cuti.id);
  var qrAtasan1Blob = _fetchQrBlob_(qrAtasan1Content, 'QR_Atasan1_' + cuti.id);
  var qrAtasan2Blob = _fetchQrBlob_(qrAtasan2Content, 'QR_Atasan2_' + cuti.id);
  var jenisCuti = cuti.jenis_cuti || '';
  var lamaWaktu = String(cuti.lama_hari || '-').trim();
  if (/^\d+$/.test(lamaWaktu)) lamaWaktu += ' hari';
  var saldoDisplay = _buildCutiSaldoDisplay_(cuti, saldo);
  var tahunIni = saldoDisplay.tahun;
  var jenisMarks = {
    c_tahunan: jenisCuti === 'Cuti Tahunan' ? '✓' : '',
    c_besar: jenisCuti === 'Cuti Besar' ? '✓' : '',
    c_sakit: jenisCuti === 'Cuti Sakit' ? '✓' : '',
    c_lahir: jenisCuti === 'Cuti Melahirkan' ? '✓' : '',
    c_penting: jenisCuti === 'Cuti Alasan Penting' ? '✓' : '',
    c_cltn: jenisCuti === 'Cuti di Luar Tanggungan Negara' ? '✓' : ''
  };
  var saldoN2 = saldoDisplay.n2;
  var saldoN1 = saldoDisplay.n1;
  var saldoN  = saldoDisplay.n;

  // Copy template
  var copy = DriveApp.getFileById(templateId).makeCopy('Temp_Cuti_' + cuti.id);
  var doc  = DocumentApp.openById(copy.getId());
  var body = doc.getBody();

  // Lock cloned template to Legal paper size and BKN form margins before PDF export.
  body.setPageWidth(612);
  body.setPageHeight(1008);
  body.setMarginTop(105);
  body.setMarginBottom(0);
  body.setMarginLeft(50);
  body.setMarginRight(50);

  var replaceTag = function(tag, value) {
    value = value === null || value === undefined ? '' : String(value);
    var escaped = String(tag).replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    body.replaceText('\\{\\s*' + escaped + '\\s*\\}', value);
    body.replaceText('\\{\\{\\s*' + escaped + '\\s*\\}\\}', value);
  };

  // Replace placeholder tags - BKN template
  replaceTag('nama_pegawai', namaPegawai);
  replaceTag('nip_pegawai', nipPegawai);
  replaceTag('jabatan_pegawai', jabatan);
  replaceTag('unit_kerja', unitKerja);
  replaceTag('masa_kerja', mkTahun + ' Tahun ' + mkBulan + ' Bulan');
  replaceTag('alasan_cuti', cuti.alasan || '');
  replaceTag('lama_waktu', lamaWaktu);
  replaceTag('tgl_mulai', tglFormat(cuti.tgl_mulai));
  replaceTag('tgl_selesai', tglFormat(cuti.tgl_selesai));
  replaceTag('tanggal', tglFormat(cuti.created_at));
  replaceTag('alamat_cuti', cuti.alamat_cuti || '');
  replaceTag('telp_cuti', cuti.telp_cuti || '');
  replaceTag('tahun_ini', tahunIni);
  replaceTag('tahun_lalu', tahunIni - 1);
  replaceTag('tahun_berjalan', tahunIni);
  replaceTag('tahun_sebelumnya', tahunIni - 1);
  replaceTag('tahun_n', tahunIni);
  replaceTag('tahun_n1', tahunIni - 1);
  replaceTag('tahun_n2', tahunIni - 2);
  // Placeholder utama template saat ini: N1 = tahun lalu, N2/N = tahun ini.
  replaceTag('sisa_tahun_ini', saldoN.display);
  replaceTag('sisa_tahun_lalu', saldoN1.display);
  replaceTag('sisa_tahun_ini_display', saldoN.display);
  replaceTag('sisa_tahun_lalu_display', saldoN1.display);
  replaceTag('sisa_tahun_ini_akhir', saldoN.sisa);
  replaceTag('sisa_tahun_lalu_akhir', saldoN1.sisa);

  // Alias kompatibilitas; template utama tidak perlu memakai placeholder ini.
  replaceTag('sisa_n1', saldoN1.display);
  replaceTag('sisa_n2', saldoN.display);
  replaceTag('sisa_n2_sheet', saldoN.display);
  replaceTag('sisa_n1_sheet', saldoN1.display);
  replaceTag('saldo_n_display', saldoN.display);
  replaceTag('saldo_n1_display', saldoN1.display);
  replaceTag('saldo_n2_display', saldoN2.display);
  replaceTag('sisa_n_akhir', saldoN.sisa);
  replaceTag('sisa_n1_akhir', saldoN1.sisa);
  replaceTag('sisa_n2_akhir', saldoN2.sisa);
  replaceTag('pengurangan_n', saldoN.deducted || '');
  replaceTag('pengurangan_n1', saldoN1.deducted || '');
  replaceTag('pengurangan_tahun_ini', saldoN.deducted || '');
  replaceTag('pengurangan_tahun_lalu', saldoN1.deducted || '');
  Object.keys(jenisMarks).forEach(function(tag) { replaceTag(tag, jenisMarks[tag]); });
  replaceTag('ket_besar', jenisCuti === 'Cuti Besar' ? lamaWaktu : '');
  replaceTag('ket_sakit', jenisCuti === 'Cuti Sakit' ? lamaWaktu : '');
  replaceTag('ket_lahir', jenisCuti === 'Cuti Melahirkan' ? lamaWaktu : '');
  replaceTag('ket_penting', jenisCuti === 'Cuti Alasan Penting' ? lamaWaktu : '');
  replaceTag('ket_cltn', jenisCuti === 'Cuti di Luar Tanggungan Negara' ? lamaWaktu : '');
  replaceTag('ket_n1', '-');
  replaceTag('ket_n', '-');
  var qrSize = 66;
  var pegawaiQrInserted = _replaceAnyTagWithInlineImage_(body, ['qr_pegawai', 'ttd_pegawai', 'QR_PEGAWAI', 'TTD_PEGAWAI'], qrPegawaiBlob, qrSize);
  if (!pegawaiQrInserted) {
    replaceTag('qr_pegawai', qrPegawaiContent ? 'Terverifikasi via QR' : 'Diajukan via Sistem');
    replaceTag('ttd_pegawai', qrPegawaiContent ? 'Terverifikasi via QR' : 'Diajukan via Sistem');
    replaceTag('QR_PEGAWAI', qrPegawaiContent ? 'Terverifikasi via QR' : 'Diajukan via Sistem');
    replaceTag('TTD_PEGAWAI', qrPegawaiContent ? 'Terverifikasi via QR' : 'Diajukan via Sistem');
  }
  replaceTag('a1_setuju', a1Marks.setuju);
  replaceTag('a1_ubah', a1Marks.ubah);
  replaceTag('a1_tangguh', a1Marks.tangguh);
  replaceTag('nama_atasan1', atasan1Nama);
  replaceTag('nip_atasan1', atasan1Nip);
  replaceTag('jabatan_atasan1', jabatanAtasan1);
  var atasan1QrInserted = _replaceAnyTagWithInlineImage_(body, ['qr_atasan1', 'ttd_atasan1', 'QR_ATASAN1', 'TTD_ATASAN1'], qrAtasan1Blob, qrSize);
  if (!atasan1QrInserted) {
    replaceTag('qr_atasan1', qrAtasan1Content ? 'Terverifikasi via QR' : ttdAtasan1);
    replaceTag('ttd_atasan1', qrAtasan1Content ? 'Terverifikasi via QR' : ttdAtasan1);
    replaceTag('QR_ATASAN1', qrAtasan1Content ? 'Terverifikasi via QR' : ttdAtasan1);
    replaceTag('TTD_ATASAN1', qrAtasan1Content ? 'Terverifikasi via QR' : ttdAtasan1);
  }
  replaceTag('a2_setuju', a2Marks.setuju);
  replaceTag('a2_ubah', a2Marks.ubah);
  replaceTag('a2_tangguh', a2Marks.tangguh);
  replaceTag('nama_atasan2', atasan2Nama);
  replaceTag('nip_atasan2', atasan2Nip);
  replaceTag('jabatan_atasan2', jabatanAtasan2);
  var atasan2QrInserted = _replaceAnyTagWithInlineImage_(body, ['qr_atasan2', 'ttd_atasan2', 'QR_ATASAN2', 'TTD_ATASAN2'], qrAtasan2Blob, qrSize);
  if (!atasan2QrInserted) {
    replaceTag('qr_atasan2', qrAtasan2Content ? 'Terverifikasi via QR' : ttdAtasan2);
    replaceTag('ttd_atasan2', qrAtasan2Content ? 'Terverifikasi via QR' : ttdAtasan2);
    replaceTag('QR_ATASAN2', qrAtasan2Content ? 'Terverifikasi via QR' : ttdAtasan2);
    replaceTag('TTD_ATASAN2', qrAtasan2Content ? 'Terverifikasi via QR' : ttdAtasan2);
  }

  // Legacy double-brace template tags
  body.replaceText('{{NAMA}}',        namaPegawai);
  body.replaceText('{{NIP}}',         nipPegawai);
  body.replaceText('{{JABATAN}}',     jabatan);
  body.replaceText('{{MASA_KERJA}}',  mkTahun + ' tahun ' + mkBulan + ' bulan');
  body.replaceText('{{SISA_N}}',      String(saldoN.display));
  body.replaceText('{{SISA_N1}}',     String(saldoN1.display));
  body.replaceText('{{SISA_N2}}',     String(saldoN2.display));
  body.replaceText('{{SISA_N_RAW}}',  String(saldoN.sisa));
  body.replaceText('{{SISA_N1_RAW}}', String(saldoN1.sisa));
  body.replaceText('{{JENIS_CUTI}}',  cuti.jenis_cuti || '');
  body.replaceText('{{ALASAN}}',      cuti.alasan || '');
  body.replaceText('{{TGL_MULAI}}',   tglFormat(cuti.tgl_mulai));
  body.replaceText('{{TGL_SELESAI}}', tglFormat(cuti.tgl_selesai));
  body.replaceText('{{SELAMA}}',      lamaWaktu);
  body.replaceText('{{ALAMAT}}',      cuti.alamat_cuti || '-');
  body.replaceText('{{TELP}}',        cuti.telp_cuti || '-');
  body.replaceText('{{TGL_PENGAJUAN}}', tglFormat(cuti.created_at));
  body.replaceText('{{NAMA_ATASAN}}',  atasan1Nama || atasan2Nama || '');
  body.replaceText('{{STATUS_ATASAN}}', cuti.status || '');

  doc.saveAndClose();

  // Export sebagai PDF
  var pdfBlob = DriveApp.getFileById(copy.getId()).getAs('application/pdf');

  // Hapus copy temporary
  copy.setTrashed(true);

  return pdfBlob;
}

// ================================================================
//  BUILD HTML FORMULIR CUTI (untuk di-convert ke PDF)
// ================================================================

function _escapeHtml_(value) {
  return String(value == null ? '' : value)
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#39;');
}

function _getFallbackLogoDataUri_() {
  try {
    var html = HtmlService.createHtmlOutputFromFile('partial-login').getContent();
    var match = String(html || '').match(/<img\s+src="([^"]+)"/i);
    return match ? match[1] : '';
  } catch(e) {
    return '';
  }
}

function _buildFormulirHtml_(cuti, pegawai, saldo) {
  var tahun = CONFIG.TAHUN || new Date().getFullYear();
  var kotaRaw = CONFIG.KOTA || 'Bogor';
  var tglFormat = function(str) {
    if (!str) return '-';
    var d = new Date(str);
    if (isNaN(d.getTime())) return String(str);
    var bulan = ['Januari','Februari','Maret','April','Mei','Juni',
                 'Juli','Agustus','September','Oktober','November','Desember'];
    return d.getDate() + ' ' + bulan[d.getMonth()] + ' ' + d.getFullYear();
  };
  var getJabatan = function(row) {
    return _getPegawaiJabatan_(row);
  };
  var getJabatanAtasan = function(row) {
    return row ? (row.Ketua || row['Jabatan Struktural'] || getJabatan(row) || '') : '';
  };
  var esc = _escapeHtml_;
  var checked = '&#10003;';
  var empty = '&nbsp;';
  var mark = function(value) { return value ? checked : empty; };
  var text = function(value, fallback) {
    value = value === null || value === undefined ? '' : String(value).trim();
    return esc(value || fallback || '');
  };

  var namaPegawai = cuti.nama_pegawai || (pegawai ? pegawai.Nama : '');
  var nipPegawai = cuti.nip_pegawai || '';
  var jabatan = cuti.jabatan || getJabatan(pegawai);
  var unitKerja = _defaultUnitKerja_(cuti.unit_kerja || (pegawai ? pegawai['Unit Kerja'] : ''));
  var mkTahun = parseInt(cuti.masa_kerja_tahun, 10) || 0;
  var mkBulan = parseInt(cuti.masa_kerja_bulan, 10) || 0;
  var masaKerja = mkTahun + ' Tahun ' + mkBulan + ' Bulan';
  var jenisCuti = cuti.jenis_cuti || '';
  var lamaWaktu = String(cuti.lama_hari || '-').trim();
  if (/^\d+$/.test(lamaWaktu)) lamaWaktu += ' hari';
  var tanggalPengajuan = tglFormat(cuti.created_at || new Date().toISOString());

  var lookup = _buildPegawaiLookup_();
  var atasan1Target = _normalizePersonRef_(cuti.nip_atasan1_target);
  var atasan2Target = _normalizePersonRef_(cuti.nip_atasan2_target);
  if (!atasan1Target && pegawai) atasan1Target = _resolvePegawaiRefToNip_(pegawai['Atasan 1'], lookup);
  if (!atasan2Target && pegawai) atasan2Target = _resolvePegawaiRefToNip_(pegawai['Atasan 2'], lookup);
  var hasAtasan1 = !!(atasan1Target && lookup.byNip[atasan1Target]);
  var hasAtasan2 = !!(atasan2Target && lookup.byNip[atasan2Target]);
  var atasanName = function(nip) {
    return nip && lookup.byNip[nip] ? (lookup.byNip[nip].Nama || '') : '';
  };
  var level1Reviewed = hasAtasan1 && !!(cuti.nip_atasan || cuti.nama_atasan || cuti.catatan_atasan || cuti.tgl_review_atasan);
  var level2Reviewed = hasAtasan2 && !!(cuti.nip_pejabat || cuti.nama_pejabat || cuti.catatan_pejabat || cuti.tgl_keputusan);
  var status = String(cuti.status || '').toUpperCase();
  var a1Marks = { setuju: '', ubah: '', tangguh: '', tolak: '' };
  var a2Marks = { setuju: '', ubah: '', tangguh: '', tolak: '' };
  if (status === 'APPROVED') {
    if (level1Reviewed) a1Marks.setuju = '1';
    if (level2Reviewed || (!hasAtasan1 && hasAtasan2)) a2Marks.setuju = '1';
  } else if (status === 'PERUBAHAN' || status === 'REVISED') {
    if (level2Reviewed || (!hasAtasan1 && hasAtasan2)) {
      if (level1Reviewed) a1Marks.setuju = '1';
      a2Marks.ubah = '1';
    } else if (level1Reviewed) {
      a1Marks.ubah = '1';
    }
  } else if (status === 'DITANGGUHKAN') {
    if (level2Reviewed || (!hasAtasan1 && hasAtasan2)) {
      if (level1Reviewed) a1Marks.setuju = '1';
      a2Marks.tangguh = '1';
    } else if (level1Reviewed) {
      a1Marks.tangguh = '1';
    }
  } else if (status === 'REJECTED') {
    if (level2Reviewed || (!hasAtasan1 && hasAtasan2)) {
      if (level1Reviewed) a1Marks.setuju = '1';
      a2Marks.tolak = '1';
    } else if (level1Reviewed) {
      a1Marks.tolak = '1';
    }
  }
  if (status === 'PENDING_ATASAN_2' && level1Reviewed) a1Marks.setuju = '1';

  var atasan1Nama = hasAtasan1 && level1Reviewed ? (cuti.nama_atasan || atasanName(atasan1Target)) : '';
  var atasan1Nip = hasAtasan1 && level1Reviewed ? (cuti.nip_atasan || atasan1Target) : '';
  var atasan2Nama = hasAtasan2 && level2Reviewed ? (cuti.nama_pejabat || atasanName(atasan2Target)) : '';
  var atasan2Nip = hasAtasan2 && level2Reviewed ? (cuti.nip_pejabat || atasan2Target) : '';
  var jabatanAtasan1 = hasAtasan1 && level1Reviewed ? getJabatanAtasan(lookup.byNip[atasan1Target]) : '';
  var jabatanAtasan2 = hasAtasan2 && level2Reviewed ? getJabatanAtasan(lookup.byNip[atasan2Target]) : '';

  var saldoDisplay = _buildCutiSaldoDisplay_(cuti, saldo);
  tahun = saldoDisplay.tahun;
  var saldoN2 = saldoDisplay.n2;
  var saldoN1 = saldoDisplay.n1;
  var saldoN = saldoDisplay.n;
  var qrPegawaiContent = _buildCutiVerificationUrl_(cuti, 'PEGAWAI');
  var qrAtasan1Content = atasan1Nip ? _buildCutiVerificationUrl_(cuti, 'ATASAN_1') : '';
  var qrAtasan2Content = atasan2Nip ? _buildCutiVerificationUrl_(cuti, 'ATASAN_2') : '';
  var qrImg = function(content) {
    if (!content) return '<div class="qr-placeholder">&nbsp;</div>';
    return '<div class="qr-ttd"><img src="' + esc(_getQrImageUrl_(content, 116)) + '" alt="QR Verifikasi"/><div>Scan QR</div></div>';
  };
  var logoUri = _getFallbackLogoDataUri_();
  var logoHtml = logoUri
    ? '<img class="doc-logo" src="' + esc(logoUri) + '" alt="Logo BRMP"/>'
    : '<div class="doc-logo-empty"></div>';
  var jenisMark = function(label) { return mark(jenisCuti === label); };
  var jenisKet = function(label) { return jenisCuti === label ? lamaWaktu : '-'; };
  var keputusanTable = function(title, marks, jabatanSigner, qrContent, namaSigner, nipSigner) {
    return '<table class="form-table decision-table">' +
      '<tr><td colspan="5" class="section-title">' + title + '</td></tr>' +
      '<tr class="decision-head">' +
      '<td>DISETUJUI</td><td>PERUBAHAN****</td><td>DITANGGUHKAN****</td><td>TIDAK DISETUJUI****</td><td></td>' +
      '</tr>' +
      '<tr class="decision-body">' +
      '<td>' + mark(marks.setuju) + '</td>' +
      '<td>' + mark(marks.ubah) + '</td>' +
      '<td>' + mark(marks.tangguh) + '</td>' +
      '<td>' + mark(marks.tolak) + '</td>' +
      '<td class="signature-cell">' +
      '<div>' + (text(jabatanSigner) || '&nbsp;') + '</div>' +
      qrImg(qrContent) +
      '<div>(' + text(namaSigner, '..............................') + ')</div>' +
      '<div>NIP ' + text(nipSigner, '..........................') + '</div>' +
      '</td>' +
      '</tr>' +
      '</table>';
  };

  return '<!DOCTYPE html><html><head><meta charset="UTF-8"/>' +
    '<style>' +
    '@page{size:8.5in 14in;margin:0;}' +
    'body{font-family:"Times New Roman",Times,serif;font-size:10pt;margin:0;padding:0;color:#000;}' +
    '.page{width:8.5in;min-height:14in;margin:0 auto;padding:12mm 17mm 10mm 20mm;box-sizing:border-box;}' +
    'table{width:100%;border-collapse:collapse;table-layout:fixed;}' +
    'td,th{font-size:9.5pt;line-height:1.15;vertical-align:top;padding:2px 4px;}' +
    '.top td{border:none;padding:0 0 4px 0;}' +
    '.doc-logo{width:58px;height:auto;display:block;}' +
    '.doc-logo-empty{width:58px;height:58px;}' +
    '.letter-to{width:48%;font-size:10pt;line-height:1.25;}' +
    '.title{text-align:center;font-weight:bold;text-decoration:underline;font-size:12pt;margin:8px 0 6px;}' +
    '.form-table td,.form-table th{border:1px solid #000;}' +
    '.section-title{font-weight:bold;background:#d9d9d9;text-align:left;}' +
    '.label{width:16%;}.sep{width:3%;text-align:center;}.value{font-weight:normal;}' +
    '.center{text-align:center;}.bold{font-weight:bold;}' +
    '.h30{height:30px;}.h42{height:42px;}.h54{height:54px;}' +
    '.jenis td{height:24px;}.check{width:7%;text-align:center;font-weight:bold;font-size:12pt;}' +
    '.notes-small{font-size:8.5pt;line-height:1.15;}' +
    '.address-cell{height:72px;}.signature-cell{text-align:center;line-height:1.15;}' +
    '.qr-ttd{display:inline-block;margin:2px 0;text-align:center;font-size:7pt;line-height:1.05;}' +
    '.qr-ttd img{width:52px;height:52px;display:block;margin:0 auto 1px;}' +
    '.qr-placeholder{height:56px;}' +
    '.decision-head td{text-align:center;font-weight:bold;height:24px;vertical-align:middle;}' +
    '.decision-body td{text-align:center;height:78px;vertical-align:middle;font-size:13pt;font-weight:bold;}' +
    '.decision-body .signature-cell{font-size:9.5pt;font-weight:normal;}' +
    '.footnote{font-size:8.4pt;line-height:1.15;margin-top:5px;}' +
    '</style></head><body><div class="page">' +

    '<table class="top"><tr>' +
    '<td style="width:52%;">' + logoHtml + '</td>' +
    '<td class="letter-to">' +
    text(kotaRaw) + ', ' + text(tanggalPengajuan) + '<br/>' +
    'Kepada<br/>' +
    'Yth. Kepala Balai Besar BBPSMP<br/>' +
    'melalui Ketua Kelompok Penerapan Kerja Sama<br/>' +
    'di ' + text(kotaRaw) +
    '</td></tr></table>' +

    '<div class="title">FORMULIR PERMINTAAN DAN PEMBERIAN CUTI</div>' +

    '<table class="form-table">' +
    '<tr><td colspan="5" class="section-title">I. DATA PEGAWAI</td></tr>' +
    '<tr><td class="label">Nama</td><td class="sep">:</td><td class="value">' + text(namaPegawai) + '</td><td style="width:15%;">NIP</td><td>' + text(nipPegawai) + '</td></tr>' +
    '<tr><td>Jabatan</td><td class="sep">:</td><td>' + text(jabatan) + '</td><td>Masa Kerja</td><td>' + text(masaKerja) + '</td></tr>' +
    '<tr><td>Unit Kerja</td><td class="sep">:</td><td colspan="3">' + text(unitKerja) + '</td></tr>' +
    '</table>' +

    '<table class="form-table jenis">' +
    '<tr><td colspan="4" class="section-title">II. JENIS CUTI YANG DIAMBIL **</td></tr>' +
    '<tr><td class="check">' + jenisMark('Cuti Tahunan') + '</td><td>1. Cuti Tahunan</td><td class="check">' + jenisMark('Cuti Besar') + '</td><td>2. Cuti Besar</td></tr>' +
    '<tr><td class="check">' + jenisMark('Cuti Sakit') + '</td><td>3. Cuti Sakit</td><td class="check">' + jenisMark('Cuti Melahirkan') + '</td><td>4. Cuti Melahirkan</td></tr>' +
    '<tr><td class="check">' + jenisMark('Cuti Alasan Penting') + '</td><td>5. Cuti Alasan Penting</td><td class="check">' + jenisMark('Cuti di Luar Tanggungan Negara') + '</td><td>6. Cuti di Luar Tanggungan Negara</td></tr>' +
    '</table>' +

    '<table class="form-table">' +
    '<tr><td class="section-title">III. ALASAN CUTI</td></tr>' +
    '<tr><td class="h42">' + text(cuti.alasan, '-') + '</td></tr>' +
    '</table>' +

    '<table class="form-table">' +
    '<tr><td colspan="6" class="section-title">IV. LAMANYA CUTI</td></tr>' +
    '<tr><td style="width:13%;">Selama</td><td style="width:24%;">' + text(lamaWaktu) + '</td><td style="width:13%;">Mulai Tgl</td><td style="width:22%;">' + text(tglFormat(cuti.tgl_mulai)) + '</td><td style="width:7%;">s/d</td><td>' + text(tglFormat(cuti.tgl_selesai)) + '</td></tr>' +
    '</table>' +

    '<table class="form-table notes-small">' +
    '<tr><td colspan="6" class="section-title">V. CATATAN CUTI ***</td></tr>' +
    '<tr><td colspan="3" class="bold center">1. CUTI TAHUNAN</td><td colspan="3">2. CUTI BESAR&nbsp;&nbsp;&nbsp;&nbsp;' + text(jenisKet('Cuti Besar')) + '</td></tr>' +
    '<tr><td class="center bold">Tahun</td><td class="center bold">Sisa</td><td class="center bold">Keterangan</td><td colspan="3">3. CUTI SAKIT&nbsp;&nbsp;&nbsp;&nbsp;' + text(jenisKet('Cuti Sakit')) + '</td></tr>' +
    '<tr><td>N-2</td><td>' + text(saldoN2.displayWithUnit) + '</td><td>-</td><td colspan="3">4. CUTI MELAHIRKAN&nbsp;&nbsp;&nbsp;&nbsp;' + text(jenisKet('Cuti Melahirkan')) + '</td></tr>' +
    '<tr><td>N-1&nbsp;&nbsp;' + text(saldoN1.tahun || (tahun - 1)) + '</td><td>' + text(saldoN1.displayWithUnit) + '</td><td>-</td><td colspan="3">5. CUTI KARENA ALASAN PENTING&nbsp;&nbsp;&nbsp;&nbsp;' + text(jenisKet('Cuti Alasan Penting')) + '</td></tr>' +
    '<tr><td>N&nbsp;&nbsp;&nbsp;&nbsp;' + text(saldoN.tahun || tahun) + '</td><td>' + text(saldoN.displayWithUnit) + '</td><td>-</td><td colspan="3">6. CUTI DI LUAR TANGGUNGAN NEGARA&nbsp;&nbsp;&nbsp;&nbsp;' + text(jenisKet('Cuti di Luar Tanggungan Negara')) + '</td></tr>' +
    '</table>' +

    '<table class="form-table">' +
    '<tr><td colspan="4" class="section-title">VI. ALAMAT SELAMA MENJALANKAN CUTI</td></tr>' +
    '<tr><td style="width:18%;">Alamat Lengkap</td><td style="width:42%;">' + text(cuti.alamat_cuti, '-') + '</td><td rowspan="2" class="signature-cell" style="width:40%;">Hormat saya,<br/>' + qrImg(qrPegawaiContent) + '<div>(' + text(namaPegawai) + ')</div><div>NIP ' + text(nipPegawai) + '</div></td></tr>' +
    '<tr><td>Telpon</td><td>' + text(cuti.telp_cuti, '-') + '</td></tr>' +
    '</table>' +

    keputusanTable('VII. PERTIMBANGAN ATASAN LANGSUNG**', a1Marks, jabatanAtasan1, qrAtasan1Content, atasan1Nama, atasan1Nip) +
    keputusanTable('VIII. KEPUTUSAN PEJABAT YANG BERWENANG MEMBERIKAN CUTI**', a2Marks, jabatanAtasan2, qrAtasan2Content, atasan2Nama, atasan2Nip) +

    '<div class="footnote">' +
    'Catatan: * Coret yang tidak perlu &nbsp; ** Pilih salah satu dengan memberi tanda centang ( V ) &nbsp; ' +
    '*** Diisi oleh pejabat yang menangani bidang kepegawaian sebelum PNS mengajukan cuti &nbsp; ' +
    '**** diberi tanda centang dan alasannya.<br/>' +
    'N = Cuti tahun berjalan &nbsp;&nbsp; N-1 = Sisa cuti 1 tahun sebelumnya &nbsp;&nbsp; N-2 = Sisa cuti 2 tahun sebelumnya' +
    '</div>' +
    '</div></body></html>';
}
