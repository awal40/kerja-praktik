var EMAIL_QUEUE_BATCH_SIZE = 20;
var EMAIL_QUEUE_MAX_ATTEMPTS = 3;
var EMAIL_QUEUE_STALE_SENDING_MINUTES = 15;
var EMAIL_QUEUE_FINAL_WINDOW_DAYS = 30;

function processEmailQueue(maxItems) {
  return processEmailQueue_(maxItems);
}

function _buildEmailQueueEventKey_(cutiId, eventType, recipientNip) {
  return [
    _normalizePersonRef_(cutiId),
    String(eventType || '').trim().toUpperCase(),
    _normalizePersonRef_(recipientNip) || 'NO_TARGET'
  ].join(':');
}

function _safeQueueCutiEmailNotification_(eventType, cutiId, recipientNip, recipientRole) {
  try {
    return _queueCutiEmailNotification_(eventType, cutiId, recipientNip, recipientRole);
  } catch(e) {
    Logger.log('Gagal membuat antrean email cuti ' + cutiId + ': ' + e.message);
    return { ok: false, msg: e.message };
  }
}

function _queueCutiEmailNotification_(eventType, cutiId, recipientNip, recipientRole) {
  var cleanCutiId = _normalizePersonRef_(cutiId);
  var cleanEventType = String(eventType || '').trim().toUpperCase();
  var cleanRecipientNip = _normalizePersonRef_(recipientNip);
  var now = new Date().toISOString();

  if (!cleanCutiId || !cleanEventType) {
    return { ok: false, msg: 'cuti_id dan event_type wajib diisi untuk antrean email.' };
  }

  var ss = _getSS_();
  var sh = _ensureEmailQueueSchema_(ss);
  var hdr = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(function(h) {
    return String(h).trim();
  });
  var rows = sh.getDataRange().getValues();
  var iEventKey = hdr.indexOf('event_key');
  var eventKey = _buildEmailQueueEventKey_(cleanCutiId, cleanEventType, cleanRecipientNip);

  if (iEventKey >= 0) {
    for (var i = 1; i < rows.length; i++) {
      if (String(rows[i][iEventKey] || '') === eventKey) {
        return { ok: true, duplicate: true, event_key: eventKey };
      }
    }
  }

  var status = cleanRecipientNip ? 'QUEUED' : 'SKIPPED_NO_TARGET';
  var row = _sheetRowFromObject_(hdr, {
    id: 'EML' + String(Date.now()) + '-' + Utilities.getUuid().slice(0, 8),
    event_key: eventKey,
    cuti_id: cleanCutiId,
    event_type: cleanEventType,
    recipient_nip: cleanRecipientNip,
    recipient_role: String(recipientRole || '').trim(),
    status: status,
    attempt_count: 0,
    last_error: cleanRecipientNip ? '' : 'NIP penerima kosong.',
    last_checked_at: '',
    created_at: now,
    sent_at: '',
    sent_to: '',
    subject_sent: '',
    body_sent: ''
  });
  _appendRowsWithPlainTextColumns_(sh, hdr, [row], ['id', 'event_key', 'cuti_id', 'recipient_nip']);
  return { ok: true, queued: status === 'QUEUED', status: status, event_key: eventKey };
}

function processEmailQueue_(maxItems) {
  var lock = null;
  try {
    lock = LockService.getScriptLock();
    if (!lock.tryLock(30000)) {
      return { ok: false, msg: 'Email queue sedang diproses oleh eksekusi lain.' };
    }

    var limit = parseInt(maxItems, 10);
    if (isNaN(limit) || limit < 1) limit = EMAIL_QUEUE_BATCH_SIZE;

    var ss = _getSS_();
    var sh = _ensureEmailQueueSchema_(ss);
    if (sh.getLastRow() <= 1) {
      return { ok: true, processed: 0, sent: 0, waiting: 0, failed: 0, skipped: 0 };
    }

    var hdr = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(function(h) {
      return String(h).trim();
    });
    var rows = sh.getDataRange().getValues();
    var cutiById = _buildCutiEmailLookup_();
    var usersByNip = _buildUserEmailLookup_();
    var now = new Date().toISOString();
    var counts = { processed: 0, sent: 0, waiting: 0, failed: 0, skipped: 0 };

    for (var i = 1; i < rows.length && counts.processed < limit; i++) {
      var rowObj = _emailQueueRowToObject_(hdr, rows[i]);
      if (!_shouldProcessEmailQueueRow_(rowObj)) continue;

      var rowNumber = i + 1;
      var attempts = parseInt(rowObj.attempt_count, 10) || 0;
      if (attempts >= EMAIL_QUEUE_MAX_ATTEMPTS && String(rowObj.status || '').toUpperCase() === 'FAILED_RETRY') {
        _setEmailQueueRowFields_(sh, hdr, rowNumber, {
          status: 'FAILED_FINAL',
          last_error: 'Batas retry pengiriman email tercapai.',
          last_checked_at: now
        });
        counts.processed++;
        counts.failed++;
        continue;
      }

      _setEmailQueueRowFields_(sh, hdr, rowNumber, {
        status: 'SENDING',
        last_checked_at: now
      });
      SpreadsheetApp.flush();

      var result;
      try {
        result = _processEmailQueueRow_(rowObj, cutiById, usersByNip);
      } catch(e) {
        attempts++;
        result = {
          status: attempts >= EMAIL_QUEUE_MAX_ATTEMPTS ? 'FAILED_FINAL' : 'FAILED_RETRY',
          attempt_count: attempts,
          last_error: e.message || String(e)
        };
      }

      var update = {
        status: result.status,
        last_error: result.last_error || '',
        last_checked_at: new Date().toISOString()
      };
      if (result.attempt_count !== undefined) update.attempt_count = result.attempt_count;
      if (result.sent_at) update.sent_at = result.sent_at;
      if (result.sent_to) update.sent_to = result.sent_to;
      if (result.subject_sent) update.subject_sent = result.subject_sent;
      if (result.body_sent) update.body_sent = result.body_sent;
      _setEmailQueueRowFields_(sh, hdr, rowNumber, update);

      counts.processed++;
      if (result.status === 'SENT') counts.sent++;
      else if (result.status === 'WAITING_VALID_EMAIL') counts.waiting++;
      else if (result.status === 'FAILED_RETRY' || result.status === 'FAILED_FINAL') counts.failed++;
      else if (String(result.status || '').indexOf('SKIPPED_') === 0) counts.skipped++;
    }

    SpreadsheetApp.flush();
    return {
      ok: true,
      processed: counts.processed,
      sent: counts.sent,
      waiting: counts.waiting,
      failed: counts.failed,
      skipped: counts.skipped
    };
  } catch(e) {
    return { ok: false, msg: e.message };
  } finally {
    if (lock && lock.hasLock()) lock.releaseLock();
  }
}

function _emailQueueRowToObject_(headers, row) {
  var obj = {};
  headers.forEach(function(h, i) {
    obj[h] = _normalizeSheetValue_(row[i]);
  });
  return obj;
}

function _setEmailQueueRowFields_(sh, headers, rowNumber, fields) {
  Object.keys(fields || {}).forEach(function(name) {
    var idx = headers.indexOf(name);
    if (idx < 0) return;
    var range = sh.getRange(rowNumber, idx + 1);
    if (['id', 'event_key', 'cuti_id', 'recipient_nip'].indexOf(name) !== -1) {
      range.setNumberFormat('@');
    }
    range.setValue(fields[name]);
  });
}

function _shouldProcessEmailQueueRow_(row) {
  var status = String(row.status || '').trim().toUpperCase();
  if (status === 'QUEUED' || status === 'WAITING_VALID_EMAIL' || status === 'FAILED_RETRY') return true;
  if (status !== 'SENDING') return false;

  var checkedMs = new Date(row.last_checked_at || 0).getTime();
  if (!checkedMs) return true;
  var staleMs = EMAIL_QUEUE_STALE_SENDING_MINUTES * 60 * 1000;
  return checkedMs <= new Date().getTime() - staleMs;
}

function _buildCutiEmailLookup_() {
  var map = {};
  _getSheetData_(CONFIG.SH_CUTI).forEach(function(cuti) {
    var id = _normalizePersonRef_(cuti.id);
    if (id) map[id] = cuti;
  });
  return map;
}

function _buildUserEmailLookup_() {
  var map = {};
  _getSheetData_(CONFIG.SH_USERS).forEach(function(user) {
    var nip = _normalizePersonRef_(user.nip);
    if (!nip) return;
    if (!map[nip] || (!_isUserActive_(map[nip].aktif) && _isUserActive_(user.aktif))) {
      map[nip] = user;
    }
  });
  return map;
}

function _processEmailQueueRow_(queueRow, cutiById, usersByNip) {
  var recipientNip = _normalizePersonRef_(queueRow.recipient_nip);
  var attempts = parseInt(queueRow.attempt_count, 10) || 0;
  if (!recipientNip) {
    return { status: 'SKIPPED_NO_TARGET', last_error: 'NIP penerima kosong.' };
  }

  var cuti = cutiById[_normalizePersonRef_(queueRow.cuti_id)];
  if (!cuti) {
    return { status: 'SKIPPED_STALE', last_error: 'Data cuti tidak ditemukan.' };
  }

  var relevance = _isCutiEmailEventStillRelevant_(queueRow, cuti);
  if (!relevance.ok) {
    return { status: 'SKIPPED_STALE', last_error: relevance.msg };
  }

  var user = usersByNip[recipientNip];
  if (!user) {
    return {
      status: 'WAITING_VALID_EMAIL',
      last_error: 'Akun penerima dengan NIP ' + recipientNip + ' belum ditemukan.'
    };
  }
  if (!_isUserActive_(user.aktif)) {
    return {
      status: 'WAITING_VALID_EMAIL',
      last_error: 'Akun penerima sedang nonaktif.'
    };
  }

  var emailCheck = _getDeliverableEmail_(user.email, recipientNip);
  if (!emailCheck.ok) {
    return { status: 'WAITING_VALID_EMAIL', last_error: emailCheck.msg };
  }

  if (MailApp.getRemainingDailyQuota() <= 0) {
    return {
      status: 'FAILED_RETRY',
      attempt_count: attempts,
      last_error: 'Kuota email harian MailApp habis. Akan dicoba lagi pada pemrosesan berikutnya.'
    };
  }

  var payload = _buildCutiEmailPayload_(String(queueRow.event_type || ''), cuti, user);
  MailApp.sendEmail({
    to: emailCheck.email,
    subject: payload.subject,
    body: payload.body,
    htmlBody: payload.htmlBody,
    name: 'SIMPEG BRMP'
  });

  return {
    status: 'SENT',
    last_error: '',
    sent_at: new Date().toISOString(),
    sent_to: emailCheck.email,
    subject_sent: payload.subject,
    body_sent: payload.body
  };
}

function _getDeliverableEmail_(email, nip) {
  var cleanEmail = String(email == null ? '' : email).trim();
  var cleanNip = _normalizePersonRef_(nip);
  if (!cleanEmail) return { ok: false, msg: 'Email penerima kosong.' };
  if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(cleanEmail)) {
    return { ok: false, msg: 'Format email penerima tidak valid: ' + cleanEmail };
  }

  var emailParts = cleanEmail.toLowerCase().split('@');
  var isPlaceholder = cleanNip &&
    emailParts.length === 2 &&
    emailParts[0] === cleanNip.toLowerCase() &&
    (emailParts[1] === 'example.invalid' || emailParts[1] === 'example.com');
  if (isPlaceholder) {
    return { ok: false, msg: 'Email penerima masih placeholder dan belum valid.' };
  }
  return { ok: true, email: cleanEmail };
}

function _isCutiEmailEventStillRelevant_(queueRow, cuti) {
  var eventType = String(queueRow.event_type || '').trim().toUpperCase();
  var recipientNip = _normalizePersonRef_(queueRow.recipient_nip);
  var status = String(cuti.status || '').trim().toUpperCase();
  var target1 = _normalizePersonRef_(cuti.nip_atasan1_target);
  var target2 = _normalizePersonRef_(cuti.nip_atasan2_target);
  var applicantNip = _normalizePersonRef_(cuti.nip_pegawai);

  if (eventType === 'CUTI_SUBMITTED_TO_APPROVER') {
    if (status === 'PENDING_ATASAN_1' && recipientNip === target1) return { ok: true };
    if (status === 'PENDING_ATASAN_2' && recipientNip === target2) return { ok: true };
    return { ok: false, msg: 'Pengajuan tidak lagi menunggu penerima ini.' };
  }

  if (eventType === 'CUTI_FORWARDED_TO_ATASAN_2') {
    if (status === 'PENDING_ATASAN_2' && recipientNip === target2) return { ok: true };
    return { ok: false, msg: 'Pengajuan tidak lagi menunggu Atasan 2 ini.' };
  }

  var finalStatusByEvent = {
    CUTI_APPROVED: 'APPROVED',
    CUTI_REJECTED: 'REJECTED',
    CUTI_CHANGE_REQUESTED: 'PERUBAHAN',
    CUTI_POSTPONED: 'DITANGGUHKAN'
  };
  var expectedStatus = finalStatusByEvent[eventType];
  if (expectedStatus) {
    if (recipientNip !== applicantNip) {
      return { ok: false, msg: 'Penerima bukan pegawai pemohon.' };
    }
    if (status !== expectedStatus) {
      return { ok: false, msg: 'Status cuti sudah berubah dari event email.' };
    }
    if (!_isEmailEventRecent_(cuti.updated_at || cuti.created_at, EMAIL_QUEUE_FINAL_WINDOW_DAYS)) {
      return { ok: false, msg: 'Event final sudah melewati batas waktu pengiriman email.' };
    }
    return { ok: true };
  }

  return { ok: false, msg: 'Jenis event email tidak dikenali.' };
}

function _isEmailEventRecent_(eventAt, days) {
  var eventMs = new Date(eventAt || 0).getTime();
  if (!eventMs) return false;
  return eventMs >= new Date().getTime() - ((Number(days) || 30) * 24 * 60 * 60 * 1000);
}

function _buildCutiEmailPayload_(eventType, cuti, recipientUser) {
  eventType = String(eventType || '').trim().toUpperCase();
  var statusLabel = _emailStatusLabelForEvent_(eventType);
  var isApproval = eventType === 'CUTI_SUBMITTED_TO_APPROVER' ||
    eventType === 'CUTI_FORWARDED_TO_ATASAN_2';
  var recipientName = recipientUser.nama || recipientUser.nip || 'Bapak/Ibu';
  var title = isApproval
    ? '[SIMPEG] Pengajuan cuti menunggu persetujuan'
    : '[SIMPEG] Update status pengajuan cuti: ' + statusLabel;
  var intro = isApproval
    ? 'Ada pengajuan cuti yang menunggu persetujuan Anda.'
    : 'Status pengajuan cuti Anda telah diperbarui.';

  var lines = [
    'Yth. ' + recipientName + ',',
    '',
    intro,
    '',
    'ID Cuti: ' + (cuti.id || '-'),
    'Nama Pegawai: ' + (cuti.nama_pegawai || '-'),
    'NIP Pegawai: ' + (cuti.nip_pegawai || '-'),
    'Jenis Cuti: ' + (cuti.jenis_cuti || '-'),
    'Tanggal: ' + _formatEmailDate_(cuti.tgl_mulai) + ' s.d. ' + _formatEmailDate_(cuti.tgl_selesai),
    'Lama Cuti: ' + (cuti.lama_hari || '-') + ' hari',
    'Status: ' + (statusLabel || cuti.status || '-')
  ];

  var note = _getCutiEmailDecisionNote_(eventType, cuti);
  if (note) lines.push('Catatan: ' + note);
  if (isApproval && cuti.alasan) lines.push('Alasan: ' + cuti.alasan);

  lines = lines.concat([
    '',
    'Silakan buka aplikasi SIMPEG untuk melihat detail dan menindaklanjuti pengajuan.',
    '',
    'Email ini dikirim otomatis oleh SIMPEG BRMP.'
  ]);

  var body = lines.join('\n');
  var htmlBody = _buildCutiEmailHtml_(title, lines);
  return { subject: title, body: body, htmlBody: htmlBody };
}

function _emailStatusLabelForEvent_(eventType) {
  var map = {
    CUTI_SUBMITTED_TO_APPROVER: 'Menunggu Persetujuan',
    CUTI_FORWARDED_TO_ATASAN_2: 'Menunggu Persetujuan Atasan 2',
    CUTI_APPROVED: 'Disetujui',
    CUTI_REJECTED: 'Ditolak',
    CUTI_CHANGE_REQUESTED: 'Perlu Perubahan',
    CUTI_POSTPONED: 'Ditangguhkan'
  };
  return map[eventType] || '';
}

function _getCutiEmailDecisionNote_(eventType, cuti) {
  if (eventType === 'CUTI_CHANGE_REQUESTED' || eventType === 'CUTI_REJECTED') {
    return cuti.catatan_atasan || cuti.catatan_pejabat || '';
  }
  if (eventType === 'CUTI_POSTPONED') {
    return cuti.catatan_pejabat || cuti.catatan_atasan || '';
  }
  return '';
}

function _formatEmailDate_(value) {
  if (!value) return '-';
  var d = new Date(value);
  if (isNaN(d.getTime())) return String(value);
  return Utilities.formatDate(d, Session.getScriptTimeZone(), 'dd/MM/yyyy');
}

function _buildCutiEmailHtml_(title, lines) {
  var paragraphs = [];
  var current = [];
  lines.forEach(function(line) {
    if (line === '') {
      if (current.length) {
        paragraphs.push(current);
        current = [];
      }
    } else {
      current.push(line);
    }
  });
  if (current.length) paragraphs.push(current);

  var html = '<div style="font-family:Arial,sans-serif;color:#0f172a;line-height:1.5;font-size:14px;">' +
    '<h2 style="margin:0 0 14px;color:#14532d;font-size:18px;">' + _escapeHtml_(title) + '</h2>';
  paragraphs.forEach(function(group) {
    html += '<p style="margin:0 0 12px;">' + group.map(_escapeHtml_).join('<br>') + '</p>';
  });
  html += '</div>';
  return html;
}
