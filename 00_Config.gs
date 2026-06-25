var CONFIG = {
  SPREADSHEET_ID   : PropertiesService.getScriptProperties().getProperty('SPREADSHEET_ID') || '',
  TEMPLATE_CUTI_ID : PropertiesService.getScriptProperties().getProperty('TEMPLATE_CUTI_ID') || '',
  FOLDER_PDF_ID    : PropertiesService.getScriptProperties().getProperty('FOLDER_PDF_ID') || '',
  VERIFY_BASE_URL  : PropertiesService.getScriptProperties().getProperty('VERIFY_BASE_URL') || '',
  // Sheet names
  SH_PEGAWAI     : 'pegawai',
  SH_USERS       : 'users',
  SH_CUTI        : 'cuti',
  SH_EMAIL_QUEUE : 'email_queue',
  // Instansi
  NAMA_INSTANSI  : 'Badan Perakitan dan Modernisasi Pertanian (BRMP)',
  DEFAULT_UNIT_KERJA: 'Balai Besar Pengembangan Sistem Modernisasi Pertanian',
  KOTA           : 'Bogor',
  TAHUN          : new Date().getFullYear(),
  // Kalender Libur Nasional Indonesia
  CALENDAR_HOLIDAY_ID : 'id.indonesian#holiday@group.v.calendar.google.com'
};

function _getUsersHeaders_() {
  return [
    'user_id','nip','nama','email','role','password_hash','aktif','created_at'
  ];
}

function _getPegawaiHeaders_() {
  return [
    'NIP','Nama','Ketua','Tempat Lahir','Tanggal Lahir','Jenis Kelamin',
    'Jabatan Struktural','Jabatan Fungsional Umum','Jabatan Fungsional Tertentu',
    'TMT Fungsional Tertentu','TMT Jabatan','Pangkat Pegawai Saat Ini',
    'Golongan Pegawai Saat Ini','TMT Golongan Saat Ini','N1','N2',
    'Atasan 1','Atasan 2','Unit Kerja'
  ];
}

function _getCutiHeaders_() {
  return [
    'id','nip_pegawai','nama_pegawai','jabatan','unit_kerja','masa_kerja_tahun','masa_kerja_bulan',
    'jenis_cuti','alasan','tgl_mulai','tgl_selesai','lama_hari',
    'alamat_cuti','telp_cuti',
    'status',
    'catatan_atasan','tgl_review_atasan','nip_atasan','nama_atasan',
    'catatan_pejabat','tgl_keputusan','nip_pejabat','nama_pejabat',
    'created_at','updated_at','pdf_url',
    'nip_atasan1_target','nip_atasan2_target','kuota_deduct_n1','kuota_deduct_n2',
    'kuota_sisa_n1_after','kuota_sisa_n2_after','kuota_tahun',
    'notif_pegawai_read_at','notif_atasan1_read_at','notif_atasan2_read_at'
  ];
}

function _getEmailQueueHeaders_() {
  return [
    'id','event_key','cuti_id','event_type','recipient_nip','recipient_role',
    'status','attempt_count','last_error','last_checked_at','created_at',
    'sent_at','sent_to','subject_sent','body_sent'
  ];
}

var CUTI_TAHUNAN_QUOTA = 12;

var CUTI_CARRYOVER_MAX = 6;
