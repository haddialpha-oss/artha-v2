/**
 * ============================================================
 *  ARTHA v.2 — Code.gs (Fase 2A: Perencanaan)
 *  Gabungan ARUNDA + ANGULA · basis skema ANGULA · tema ungu
 *  Multi-tenant: data tiap guru di Google Drive-nya sendiri.
 *  Deploy rilis: Execute as "User accessing" + "Anyone with Google account".
 * ============================================================
 */
const APP_NAME = 'ARTHA';
const APP_VERSION = '2.0.0 — Fase 2A';
const ARTHA_FOLDER_NAME_ = 'ARTHA';
const DB_FILE_NAME_ = 'Artha_database';
const FOTO_FOLDER_NAME_ = 'Folder foto';
const BACKUP_FOLDER_NAME_ = 'Backup';
const PROP_SS_ID_ = 'ARTHA_SPREADSHEET_ID';
const PROP_MEDIA_FOLDER_ = 'ARTHA_MEDIA_FOLDER_ID';
const TZ_DEFAULT_ = 'Asia/Jakarta';

const SHEET_NAMES = {
  SETTINGS: 'Settings', TAHUN_AJARAN: 'TahunAjaran', ROMBEL: 'Rombel',
  MURID: 'Murid', RIWAYAT_MURID: 'RiwayatMurid', KURIKULER: 'Kurikuler',
  MASTER_MAPEL: 'MasterMapel', PENGORGANISASIAN: 'Pengorganisasian',
  PENJADWALAN: 'Penjadwalan', PRESENSI: 'Presensi', KAIH: 'KAIH7',
  JURNAL: 'JurnalKelas', TP_INTRA: 'TPIntrakurikuler', DPL_KOKU: 'DPLKokurikuler',
  KOMP_EKSKUL: 'KompetensiEkskul', NILAI_INTRA: 'NilaiIntrakurikuler',
  NILAI_KOKU: 'NilaiKokurikuler', NILAI_EKSKUL: 'NilaiEkstrakurikuler',
  RAPOR_MURID: 'RaporMurid', DOKUMEN: 'DokumenKelas',
  ELEMEN_CP: 'ElemenCP', ATP: 'ATP', PROTA: 'Prota', PROMES: 'Promes'
};

const KAIH_HEADERS_ = ['ID','KelasID','TahunAjaran','Semester','Tanggal','MuridID','K1','K2','K3','K4','K5','K6','K7','Catatan','UpdatedAt'];
const JURNAL_HEADERS_ = ['ID','KelasID','TahunAjaran','Semester','Tanggal','EntriesJson','CatatanUmum','TindakLanjut','UpdatedAt'];
const NILAI_BASE_ = ['ID','KelasID','TahunAjaran','Semester','MuridID'];
const NILAI_HEADERS_ = {
  intra: NILAI_BASE_.concat(['KurikulerID','KKTP','NilaiTPJson','STS','SAS','DeskripsiTP','NilaiMapel','DeskripsiMapel','UpdatedAt']),
  koku: NILAI_BASE_.concat(['CapaianJson','UpdatedAt']),
  ekskul: NILAI_BASE_.concat(['NilaiJson','UpdatedAt'])
};
const RAPOR_HEADERS_ = ['ID','KelasID','TahunAjaran','Semester','MuridID','CatatanWali','Keputusan','KelasTujuan','KeputusanCatatan','TglSerah','Penerima','Hubungan','KetSerah','UpdatedAt','DeskripsiKoku'];
const DOKUMEN_HEADERS_ = ['ID','KelasID','TahunAjaran','Jenis','DataJson','UpdatedAt'];
const PEMBIMBINGAN_SCHEMAS_ = {
  prestasi: { sheet:'PrestasiMurid', prefix:'PRS', fields:[['Bidang',60],['NamaKegiatan',200],['Tingkat',60],['Peringkat',100],['Penyelenggara',200],['Keterangan',600]] },
  bimbingan:{ sheet:'BimbinganMurid', prefix:'BMB', fields:[['Kategori',60],['Permasalahan',1000],['TindakanBimbingan',1000],['HasilTindakLanjut',1000],['Status',30]] },
  panggilan:{ sheet:'PanggilanOrangtua', prefix:'PGL', fields:[['Waktu',20],['Alasan',1000],['YangHadir',120],['Kehadiran',30],['HasilPertemuan',1000],['TindakLanjut',1000]] },
  homevisit:{ sheet:'HomeVisit', prefix:'HVS', fields:[['Alamat',300],['Tujuan',600],['Temuan',1200],['Tindakan',1000],['TindakLanjut',1000],['Pendamping',150]] }
};
const PEMBIMBINGAN_BASE_ = ['ID','KelasID','MuridID','TahunAjaran','Semester','Tanggal'];

/* ================= UTILITAS ================= */
let SS_CACHE_ = null, TZ_CACHE_ = null;

function withLock_(fn) {
  const lock = LockService.getUserLock();
  try { lock.waitLock(30000); }
  catch (e) { throw new Error('Sistem sedang sibuk memproses data lain. Coba lagi sebentar.'); }
  try { return fn(); }
  finally {
    try { SpreadsheetApp.flush(); } catch (e) {}
    lock.releaseLock();
  }
}
function normStr_(s) { return s == null ? '' : String(s).toLowerCase().trim().replace(/\s+/g, ' '); }
function eqNorm_(a, b) { return normStr_(a) === normStr_(b); }
function numOr_(v, d) { const n = Number(v); return (v === '' || v == null || isNaN(n)) ? d : n; }
function parseJsonSafe_(s, fb) { if (!s) return fb; try { return JSON.parse(String(s)); } catch (e) { return fb; } }
function nilaiAngka_(v) {
  if (v === '' || v == null) return '';
  const n = Number(String(v).replace(',', '.'));
  if (isNaN(n) || n < 0 || n > 100) return '';
  return Math.round(n * 100) / 100;
}
function cmpKode_(a, b) {
  const pa = String(a).split('.'), pb = String(b).split('.');
  for (let i = 0; i < Math.max(pa.length, pb.length); i++) {
    const x = parseInt(pa[i], 10) || 0, y = parseInt(pb[i], 10) || 0;
    if (x !== y) return x - y;
  }
  return 0;
}
function getTz_() {
  if (TZ_CACHE_) return TZ_CACHE_;
  try { TZ_CACHE_ = getSpreadsheet_().getSpreadsheetTimeZone(); } catch (e) {}
  TZ_CACHE_ = TZ_CACHE_ || TZ_DEFAULT_;
  return TZ_CACHE_;
}
function formatDateYMD_(val) {
  if (!val) return '';
  if (Object.prototype.toString.call(val) === '[object Date]' && !isNaN(val.getTime()))
    return Utilities.formatDate(val, getTz_(), 'yyyy-MM-dd');
  const s = String(val).trim();
  if (/^\d{4}-\d{2}-\d{2}/.test(s)) return s.slice(0, 10);
  const p = new Date(s);
  return isNaN(p.getTime()) ? s : Utilities.formatDate(p, getTz_(), 'yyyy-MM-dd');
}
function findRowById_(sh, id) {
  const last = sh.getLastRow();
  if (last < 2) return -1;
  const ids = sh.getRange(2, 1, last - 1, 1).getValues();
  for (let i = 0; i < ids.length; i++) if (String(ids[i][0]) === String(id)) return i + 2;
  return -1;
}
function deleteRowsBatch_(sh, rowNums) {
  if (!rowNums || !rowNums.length) return;
  const rows = rowNums.slice().sort((a, b) => b - a);
  if (sh.getMaxRows() - rows.length <= sh.getFrozenRows()) sh.insertRowsAfter(sh.getMaxRows(), 1);
  let start = rows[0], count = 1;
  for (let i = 1; i < rows.length; i++) {
    if (rows[i] === start - 1) { start = rows[i]; count++; }
    else { sh.deleteRows(start, count); start = rows[i]; count = 1; }
  }
  sh.deleteRows(start, count);
}
function barisBerbeda_(lama, baru, skipIdx, kolomTanggal) {
  for (let j = 0; j < baru.length; j++) {
    if (j === skipIdx) continue;
    let a = lama[j];
    if (j === kolomTanggal) a = formatDateYMD_(a);
    a = String(a == null ? '' : a).trim();
    const b = String(baru[j] == null ? '' : baru[j]).trim();
    if (a !== b) return true;
  }
  return false;
}

/* ================= SPREADSHEET & SKEMA ================= */
function getSpreadsheet_() {
  if (SS_CACHE_) return SS_CACHE_;
  SS_CACHE_ = getSpreadsheet_raw_();
  return SS_CACHE_;
}
function getSpreadsheet_raw_() {
  const id = PropertiesService.getUserProperties().getProperty(PROP_SS_ID_);
  if (!id) throw new Error('WORKSPACE_BELUM_SIAP');
  try {
    if (DriveApp.getFileById(id).isTrashed()) throw new Error('trashed');
    return SpreadsheetApp.openById(id);
  } catch (e) { throw new Error('WORKSPACE_BELUM_SIAP'); }
}
function requiredSheetNames_() {
  const names = [
    SHEET_NAMES.SETTINGS, SHEET_NAMES.TAHUN_AJARAN, SHEET_NAMES.ROMBEL, SHEET_NAMES.MURID,
    SHEET_NAMES.RIWAYAT_MURID, SHEET_NAMES.KURIKULER, SHEET_NAMES.MASTER_MAPEL,
    SHEET_NAMES.PENGORGANISASIAN, SHEET_NAMES.PENJADWALAN, SHEET_NAMES.PRESENSI,
    SHEET_NAMES.KAIH, SHEET_NAMES.JURNAL, SHEET_NAMES.TP_INTRA, SHEET_NAMES.DPL_KOKU,
    SHEET_NAMES.KOMP_EKSKUL, SHEET_NAMES.NILAI_INTRA, SHEET_NAMES.NILAI_KOKU,
    SHEET_NAMES.NILAI_EKSKUL, SHEET_NAMES.RAPOR_MURID, SHEET_NAMES.DOKUMEN,
    SHEET_NAMES.ELEMEN_CP, SHEET_NAMES.ATP, SHEET_NAMES.PROTA, SHEET_NAMES.PROMES
  ];
  Object.keys(PEMBIMBINGAN_SCHEMAS_).forEach(j => names.push(PEMBIMBINGAN_SCHEMAS_[j].sheet));
  return names;
}
function getOrCreateSheet_(ss, name, headers) {
  let sh = ss.getSheetByName(name);
  if (!sh) sh = ss.insertSheet(name);
  if (headers && headers.length) {
    if (sh.getLastRow() === 0) {
      sh.getRange(1, 1, 1, headers.length).setValues([headers]);
    } else {
      const lastCol = Math.max(sh.getLastColumn(), 1);
      const cur = sh.getRange(1, 1, 1, lastCol).getValues()[0].map(h => String(h || '').trim());
      const missing = headers.filter(h => cur.indexOf(h) === -1);
      if (missing.length) {
        let lastUsed = 0;
        cur.forEach((h, i) => { if (h !== '') lastUsed = i + 1; });
        sh.getRange(1, lastUsed + 1, 1, missing.length).setValues([missing]);
      }
    }
  }
  return sh;
}
function readSheetObjects_(ss, name, headers) {
  const sh = getOrCreateSheet_(ss, name, headers);
  const lr = sh.getLastRow();
  if (lr <= 1) return [];
  const lc = sh.getLastColumn();
  const hdrs = sh.getRange(1, 1, 1, lc).getValues()[0];
  const data = sh.getRange(2, 1, lr - 1, lc).getValues();
  return data.filter(r => r.some(c => String(c == null ? '' : c).trim() !== '')).map(r => {
    const o = {};
    hdrs.forEach((h, i) => {
      if (!h) return;
      let v = r[i];
      if (Object.prototype.toString.call(v) === '[object Date]')
        v = isNaN(v.getTime()) ? '' : Utilities.formatDate(v, getTz_(), 'yyyy-MM-dd');
      o[h] = v == null ? '' : v;
    });
    return o;
  });
}
function ensureSheetsInitialized_() {
  const ss = getSpreadsheet_();
  const cacheKey = 'artha_schema_' + APP_VERSION + '_' + ss.getId();
  try {
    const ada = {};
    ss.getSheets().forEach(s => { ada[s.getName()] = true; });
    if (requiredSheetNames_().every(n => ada[n]) && CacheService.getUserCache().get(cacheKey)) return;
  } catch (e) {}

  const shSet = getOrCreateSheet_(ss, SHEET_NAMES.SETTINGS, ['Key', 'Value']);
  if (shSet.getLastRow() <= 1) {
    const defaults = [
      ['NamaSekolah',''],['NPSN',''],['NSS',''],['Jenjang',''],['JenisSekolah','Sekolah Reguler'],
      ['AlamatSekolah',''],['Desa',''],['Kecamatan',''],['Kabupaten',''],['Provinsi',''],['KodePos',''],
      ['EmailSekolah',''],['NamaKepsek',''],['NIPKepsek',''],
      ['NamaGuru',''],['NIP',''],['NUPTK',''],['JenisKelaminGuru',''],['Penugasan','Guru Kelas'],
      ['NoHPGuru',''],['EmailGuru',''],['Sosmed',''],['TempatTTD',''],['TanggalTTD',''],
      ['TahunAjaranAktif',''],['SemesterAktif','Ganjil'],['KelasAktif',''],
      ['LogoUrl',''],['LogoFileId',''],['FotoGuruUrl',''],['FotoGuruFileId',''],
      ['TtdGuruUrl',''],['TtdGuruFileId',''],['LogoDinasUrl',''],['LogoDinasFileId',''],
      ['LogoTutWuriUrl',''],['LogoTutWuriFileId',''],
      ['KKTPScaleJson',''],['RaporCatatanJson',''],['LiburKalender','']
    ];
    shSet.getRange(2, 1, defaults.length, 2).setValues(defaults);
  }
  getOrCreateSheet_(ss, SHEET_NAMES.TAHUN_AJARAN, ['ID','Tahun','Semester','TglMulai','TglSelesai','Status','Catatan','UpdatedAt']);
  getOrCreateSheet_(ss, SHEET_NAMES.ROMBEL, ['ID','NamaKelas','Fase','Tingkat','Jenjang','JenisSekolah','TahunAjaran','Semester','WaliKelas','Catatan','UpdatedAt']);
  getOrCreateSheet_(ss, SHEET_NAMES.MURID, [
    'ID','NamaPesertaDidik','NIPD','NISN','JenisKelamin','Agama','TempatLahir','TanggalLahir',
    'JenisKebutuhanKhusus','PendidikanSebelumnya','AlamatPesertaDidik','KelasID','StatusMurid',
    'TahunAjaran','Semester','NamaAyah','PekerjaanAyah','NoHPAyah','NamaIbu','PekerjaanIbu','NoHPIbu',
    'AlamatOrangTua','NamaWali','PekerjaanWali','NoHPWali','AlamatWali','FotoUrl','FotoFileId','Catatan','UpdatedAt'
  ]);
  getOrCreateSheet_(ss, SHEET_NAMES.RIWAYAT_MURID, ['ID','MuridID','JenisPeristiwa','KelasID','NamaKelas','TahunAjaran','Semester','TanggalMulai','Status','Catatan','CreatedAt']);
  getOrCreateSheet_(ss, SHEET_NAMES.KURIKULER, ['ID','Jenis','Fase','Tingkat','NamaKurikuler','Kode','GuruMapel','AlokasiIntra','AlokasiKoku','TotalJP','MenitJP','KKTP','RombelTerkait','Catatan','UpdatedAt']);
  const shMapel = getOrCreateSheet_(ss, SHEET_NAMES.MASTER_MAPEL, ['ID','NamaMapel','Kategori','Sumber']);
  if (shMapel.getLastRow() <= 1) seedMasterMapel_(shMapel);
  getOrCreateSheet_(ss, SHEET_NAMES.PENGORGANISASIAN, ['ID','KelasID','TahunAjaran','MingguSem1','MingguSem2','IntraSem1','IntraSem2','MatrixJson','EkskulJson','Catatan','UpdatedAt']);
  getOrCreateSheet_(ss, SHEET_NAMES.PENJADWALAN, ['ID','KelasID','TahunAjaran','Semester','PolaJadwal','ConfigJson','GridJson','UpdatedAt']);
  getOrCreateSheet_(ss, SHEET_NAMES.PRESENSI, ['ID','KelasID','TahunAjaran','Semester','SesiID','Tanggal','Label','MuridID','Status','UpdatedAt']);
  getOrCreateSheet_(ss, SHEET_NAMES.KAIH, KAIH_HEADERS_);
  getOrCreateSheet_(ss, SHEET_NAMES.JURNAL, JURNAL_HEADERS_);
  getOrCreateSheet_(ss, SHEET_NAMES.TP_INTRA, ['ID','KelasID','TahunAjaran','Semester','KurikulerID','KodeTP','DeskripsiTP','Urutan','UpdatedAt']);
  getOrCreateSheet_(ss, SHEET_NAMES.DPL_KOKU, ['ID','KelasID','TahunAjaran','Semester','DplJson','UpdatedAt']);
  getOrCreateSheet_(ss, SHEET_NAMES.KOMP_EKSKUL, ['ID','KelasID','TahunAjaran','Semester','NamaEkskul','KompetensiJson','UpdatedAt']);
  getOrCreateSheet_(ss, SHEET_NAMES.NILAI_INTRA, NILAI_HEADERS_.intra);
  getOrCreateSheet_(ss, SHEET_NAMES.NILAI_KOKU, NILAI_HEADERS_.koku);
  getOrCreateSheet_(ss, SHEET_NAMES.NILAI_EKSKUL, NILAI_HEADERS_.ekskul);
  getOrCreateSheet_(ss, SHEET_NAMES.RAPOR_MURID, RAPOR_HEADERS_);
  getOrCreateSheet_(ss, SHEET_NAMES.DOKUMEN, DOKUMEN_HEADERS_);
  getOrCreateSheet_(ss, SHEET_NAMES.ELEMEN_CP, ['ID','KurikulerID','NoEl','Elemen','CP','Prompt','UpdatedAt']);
  getOrCreateSheet_(ss, SHEET_NAMES.ATP, ['ID','KurikulerID','ElemenID','TP','LingkupMateri','NoUrut','UpdatedAt']);
  getOrCreateSheet_(ss, SHEET_NAMES.PROTA, ['ID','KurikulerID','AtpID','Semester','JumlahMinggu','Keterangan','UpdatedAt']);
  getOrCreateSheet_(ss, SHEET_NAMES.PROMES, ['ID','KurikulerID','AtpID','Semester','MingguJson','UpdatedAt']);
  Object.keys(PEMBIMBINGAN_SCHEMAS_).forEach(j => {
    const sc = PEMBIMBINGAN_SCHEMAS_[j];
    getOrCreateSheet_(ss, sc.sheet, PEMBIMBINGAN_BASE_.concat(sc.fields.map(f => f[0]), ['UpdatedAt']));
  });
  try { CacheService.getUserCache().put(cacheKey, '1', 21600); } catch (e) {}
}

/* ================= WORKSPACE ================= */
function doGet() {
  const out = HtmlService.createTemplateFromFile('Index').evaluate()
    .setTitle('ARTHA v.2 — Administrasi & Perencanaan Guru')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
  try {
    out.setFaviconUrl('data:image/svg+xml,' + encodeURIComponent(
      '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 64 64"><rect width="64" height="64" rx="14" fill="#2E1065"/><path d="M32 47 15 30a10 10 0 0 1 14-14l3 3 3-3a10 10 0 0 1 14 14Z" fill="#A78BFA"/></svg>'));
  } catch (e) {}
  return out;
}
function getSetupStatus() {
  let email = '';
  try { email = Session.getActiveUser().getEmail() || Session.getEffectiveUser().getEmail() || ''; } catch (e) {}
  try {
    getSpreadsheet_();
    return { ready: true, email: email, appName: APP_NAME, appVersion: APP_VERSION };
  } catch (e) {
    if (String(e && e.message) === 'WORKSPACE_BELUM_SIAP') return { ready: false, email: email, appName: APP_NAME, appVersion: APP_VERSION };
    throw e;
  }
}
function setupWorkspace() {
  return withLock_(() => {
    const props = PropertiesService.getUserProperties();
    const root = wisnuEnsureParentFolder();
    const appFolder = wisnuEnsureSubFolder(root, ARTHA_FOLDER_NAME_);
    const fotoFolder = wisnuEnsureSubFolder(appFolder, FOTO_FOLDER_NAME_);
    props.setProperty(PROP_MEDIA_FOLDER_, fotoFolder.getId());
    let ss = null, baru = false;
    const files = appFolder.getFilesByName(DB_FILE_NAME_);
    while (files.hasNext()) {
      const f = files.next();
      if (f.getMimeType() === MimeType.GOOGLE_SHEETS && !f.isTrashed()) { ss = SpreadsheetApp.openById(f.getId()); break; }
    }
    if (!ss) {
      ss = SpreadsheetApp.create(DB_FILE_NAME_);
      DriveApp.getFileById(ss.getId()).moveTo(appFolder);
      try { ss.setSpreadsheetTimeZone(TZ_DEFAULT_); } catch (e) {}
      baru = true;
    }
    props.setProperty(PROP_SS_ID_, ss.getId());
    SS_CACHE_ = null; TZ_CACHE_ = null;
    ensureSheetsInitialized_();
    if (baru) {
      const perlu = {};
      requiredSheetNames_().forEach(n => { perlu[n] = true; });
      ss.getSheets().forEach(sh => {
        if (!perlu[sh.getName()] && sh.getLastRow() === 0 && ss.getSheets().length > 1) {
          try { ss.deleteSheet(sh); } catch (e) {}
        }
      });
    }
    return { ok: true, baru: baru, folderUrl: appFolder.getUrl(), databaseUrl: ss.getUrl() };
  });
}
function getWorkspaceInfo() {
  ensureSheetsInitialized_();
  const ss = getSpreadsheet_();
  let folderUrl = '';
  try { folderUrl = wisnuEnsureAppFolder(ARTHA_FOLDER_NAME_).getUrl(); } catch (e) {}
  let backupCount = 0;
  try { backupCount = backupDaftar_().length; } catch (e) {}
  return {
    email: (Session.getActiveUser().getEmail() || Session.getEffectiveUser().getEmail() || ''),
    version: APP_VERSION, databaseUrl: ss.getUrl(), folderUrl: folderUrl, backupCount: backupCount
  };
}

/* ================= SETTINGS & MEDIA ================= */
function getSettingsMap_(ss) {
  const sh = getOrCreateSheet_(ss, SHEET_NAMES.SETTINGS, ['Key', 'Value']);
  const map = {};
  if (sh.getLastRow() > 1) {
    sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues().forEach(r => {
      const k = String(r[0] || '').trim();
      if (k) map[k] = r[1] == null ? '' : String(r[1]);
    });
  }
  return map;
}
function saveSettingsMap_(ss, map) {
  const sh = getOrCreateSheet_(ss, SHEET_NAMES.SETTINGS, ['Key', 'Value']);
  const rows = Object.keys(map).map(k => {
    let v = map[k] == null ? '' : String(map[k]);
    if (v.length > 45000 || v.indexOf('data:') === 0) v = '';
    return [k, v];
  });
  const oldLast = sh.getLastRow();
  if (rows.length) sh.getRange(2, 1, rows.length, 2).setValues(rows);
  if (oldLast > rows.length + 1) sh.getRange(rows.length + 2, 1, oldLast - rows.length - 1, 2).clearContent();
}
function saveSettings(payload) {
  return withLock_(() => {
    ensureSheetsInitialized_();
    const ss = getSpreadsheet_();
    const cur = getSettingsMap_(ss);
    const allowed = [
      'NamaSekolah','NPSN','NSS','Jenjang','JenisSekolah','AlamatSekolah','Desa','Kecamatan',
      'Kabupaten','Provinsi','KodePos','EmailSekolah','NamaKepsek','NIPKepsek','NamaGuru','NIP',
      'NUPTK','JenisKelaminGuru','Penugasan','NoHPGuru','EmailGuru','Sosmed','TempatTTD','TanggalTTD'
    ];
    allowed.forEach(k => {
      if (payload && Object.prototype.hasOwnProperty.call(payload, k)) cur[k] = String(payload[k] || '').trim();
    });
    saveSettingsMap_(ss, cur);
    return hydrateSettingsMedia_(cur);
  });
}
const MEDIA_TARGETS_ = {
  logo:        { id:'LogoFileId',        url:'LogoUrl',        mime:'image/png'  },
  logoDinas:   { id:'LogoDinasFileId',   url:'LogoDinasUrl',   mime:'image/png'  },
  logoTutWuri: { id:'LogoTutWuriFileId', url:'LogoTutWuriUrl', mime:'image/png'  },
  fotoGuru:    { id:'FotoGuruFileId',    url:'FotoGuruUrl',    mime:'image/jpeg' },
  ttdGuru:     { id:'TtdGuruFileId',     url:'TtdGuruUrl',     mime:'image/png'  }
};
function hydrateSettingsMedia_(settings) {
  Object.keys(MEDIA_TARGETS_).forEach(t => {
    const m = MEDIA_TARGETS_[t];
    if (settings[m.id]) {
      const u = driveFileToDataUrl_(settings[m.id], m.mime);
      if (u) settings[m.url] = u;
    }
  });
  return settings;
}
/* Validasi gambar (port ARUNDA): MIME whitelist, maks 5MB, cocokkan signature byte. */
const IMG_MIME_EXT_ = { 'image/jpeg':'jpg', 'image/png':'png', 'image/webp':'webp' };
const IMG_MAX_BYTES_ = 5 * 1024 * 1024;
function gambarSesuaiMime_(bytes, mime) {
  const at = i => (bytes[i] === undefined ? -1 : (bytes[i] & 0xff));
  const sig = (off, arr) => arr.every((v, i) => at(off + i) === v);
  if (mime === 'image/jpeg') return sig(0, [0xFF, 0xD8, 0xFF]);
  if (mime === 'image/png')  return sig(0, [0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A]);
  if (mime === 'image/webp') return sig(0, [0x52, 0x49, 0x46, 0x46]) && sig(8, [0x57, 0x45, 0x42, 0x50]);
  return false;
}
function validasiGambarBase64_(dataUrl) {
  if (typeof dataUrl !== 'string') return { ok:false, error:'Format gambar tidak valid.' };
  const s = dataUrl.trim();
  if (s.length > 8 * 1024 * 1024) return { ok:false, error:'Ukuran gambar melebihi 5 MB.' };
  const m = /^data:(image\/[a-z0-9.+-]+);base64,([A-Za-z0-9+/=\s]+)$/i.exec(s);
  if (!m) return { ok:false, error:'Gunakan gambar JPG, PNG, atau WebP.' };
  const mime = m[1].toLowerCase();
  if (!IMG_MIME_EXT_[mime]) return { ok:false, error:'Jenis gambar tidak didukung (JPG/PNG/WebP).' };
  let bytes;
  try { bytes = Utilities.base64Decode(m[2].replace(/\s+/g, '')); }
  catch (e) { return { ok:false, error:'Data gambar rusak.' }; }
  if (!bytes || !bytes.length) return { ok:false, error:'Gambar kosong.' };
  if (bytes.length > IMG_MAX_BYTES_) return { ok:false, error:'Ukuran gambar melebihi 5 MB.' };
  if (!gambarSesuaiMime_(bytes, mime)) return { ok:false, error:'Isi file tidak sesuai dengan jenis gambarnya.' };
  return { ok:true, bytes:bytes, mime:mime, ext:IMG_MIME_EXT_[mime] };
}
function getOrCreateDriveFolder_() {
  const props = PropertiesService.getUserProperties();
  const ada = wisnuFolderAktif(props.getProperty(PROP_MEDIA_FOLDER_));
  if (ada) return ada;
  const f = wisnuEnsureSubFolder(wisnuEnsureAppFolder(ARTHA_FOLDER_NAME_), FOTO_FOLDER_NAME_);
  props.setProperty(PROP_MEDIA_FOLDER_, f.getId());
  return f;
}
/* Cache data URL gambar dipecah < 90.000 karakter (batas entri CacheService 100.000). */
const IMG_CACHE_PART_ = 90000, IMG_CACHE_MAX_ = 1200000;
function imgCacheGet_(key) {
  const c = CacheService.getUserCache();
  const meta = c.get(key + '__n');
  if (meta == null) return null;
  if (meta === '!') return '';
  const n = Number(meta);
  if (!n || isNaN(n) || n < 1) return null;
  const keys = [];
  for (let i = 0; i < n; i++) keys.push(key + '__' + i);
  const parts = c.getAll(keys);
  let out = '';
  for (let i = 0; i < n; i++) {
    const v = parts[key + '__' + i];
    if (v == null) return null;
    out += v;
  }
  return out;
}
function imgCachePut_(key, value) {
  if (!value || value.length > IMG_CACHE_MAX_) return false;
  const c = CacheService.getUserCache();
  const n = Math.ceil(value.length / IMG_CACHE_PART_);
  for (let i = 0; i < n; i++) c.put(key + '__' + i, value.substr(i * IMG_CACHE_PART_, IMG_CACHE_PART_), 21600);
  c.put(key + '__n', String(n), 21600);
  return true;
}
function imgCacheClear_(key) {
  const c = CacheService.getUserCache();
  let n = 0;
  try { n = Number(c.get(key + '__n')) || 0; } catch (e) {}
  const keys = [key + '__n'];
  for (let i = 0; i < n; i++) keys.push(key + '__' + i);
  try { c.removeAll(keys); } catch (e) {}
}
function driveFileToDataUrl_(fileId, fallbackMime) {
  if (!fileId) return '';
  const ck = 'imgcache_' + fileId;
  try { const hit = imgCacheGet_(ck); if (hit !== null) return hit; } catch (e) {}
  try {
    const blob = DriveApp.getFileById(fileId).getBlob();
    const mime = blob.getContentType() || fallbackMime || 'image/png';
    const url = 'data:' + mime + ';base64,' + Utilities.base64Encode(blob.getBytes());
    try { imgCachePut_(ck, url); } catch (e) {}
    return url;
  } catch (e) {
    try { CacheService.getUserCache().put(ck + '__n', '!', 21600); } catch (e2) {}
    return '';
  }
}
function deleteDriveFileSafe_(fileId) {
  if (!fileId) return;
  try { imgCacheClear_('imgcache_' + fileId); } catch (e) {}
  try { DriveApp.getFileById(fileId).setTrashed(true); } catch (e) {}
}
function saveBase64Media_(prefix, dataUrl, oldFileId) {
  const v = validasiGambarBase64_(dataUrl);
  if (!v.ok) throw new Error(v.error);
  const name = prefix + '_' + Date.now() + '.' + v.ext;
  const file = getOrCreateDriveFolder_().createFile(Utilities.newBlob(v.bytes, v.mime, name));
  if (oldFileId) deleteDriveFileSafe_(oldFileId);
  return { fileId: file.getId(), url: 'data:' + v.mime + ';base64,' + Utilities.base64Encode(v.bytes) };
}
function uploadFile(payload) {
  return withLock_(() => {
    ensureSheetsInitialized_();
    const ss = getSpreadsheet_();
    const cur = getSettingsMap_(ss);
    const m = MEDIA_TARGETS_[payload && payload.target];
    if (!m) throw new Error('Target unggahan tidak valid.');
    const saved = saveBase64Media_(payload.target, payload.dataUrl, cur[m.id]);
    cur[m.id] = saved.fileId; cur[m.url] = '';
    saveSettingsMap_(ss, cur);
    return { url: saved.url, fileId: saved.fileId };
  });
}
function hapusFile(target) {
  return withLock_(() => {
    ensureSheetsInitialized_();
    const ss = getSpreadsheet_();
    const cur = getSettingsMap_(ss);
    const m = MEDIA_TARGETS_[target];
    if (m) { deleteDriveFileSafe_(cur[m.id]); cur[m.id] = ''; cur[m.url] = ''; }
    saveSettingsMap_(ss, cur);
    return hydrateSettingsMedia_(cur);
  });
}

/* ================= DASHBOARD ================= */
function getDashboardData() {
  ensureSheetsInitialized_();
  const ss = getSpreadsheet_();
  const settings = hydrateSettingsMedia_(getSettingsMap_(ss));
  const ta = readSheetObjects_(ss, SHEET_NAMES.TAHUN_AJARAN);
  const rombel = getRombelList();
  const murid = readSheetObjects_(ss, SHEET_NAMES.MURID);
  const kurikuler = readSheetObjects_(ss, SHEET_NAMES.KURIKULER);
  const perKelas = {};
  murid.forEach(m => {
    if (String(m.StatusMurid || 'Aktif') !== 'Aktif') return;
    const k = String(m.KelasID || '');
    perKelas[k] = (perKelas[k] || 0) + 1;
  });
  const cek = ['NamaSekolah','NPSN','AlamatSekolah','NamaKepsek','NamaGuru','NIP','TempatTTD','LogoFileId','FotoGuruFileId','TtdGuruFileId'];
  const terisi = cek.filter(k => String(settings[k] || '').trim() !== '').length;
  let backupTerakhir = null;
  try { backupTerakhir = dashBackupTerakhir_(ss); } catch (e) {}
  return {
    appVersion: APP_VERSION,
    settings: settings,
    counts: {
      tahunAjaran: ta.length, rombel: rombel.length,
      muridAktif: murid.filter(m => String(m.StatusMurid || 'Aktif') === 'Aktif').length,
      muridTotal: murid.length, kurikuler: kurikuler.length
    },
    rombelRingkas: rombel.map(r => ({
      id: r.id, nama: r.namaKelas, fase: r.fase, tingkat: r.tingkat,
      tahunAjaran: r.tahunAjaran, semester: r.semester, jumlahMurid: perKelas[r.id] || 0
    })),
    profilPersen: Math.round(terisi / cek.length * 100),
    backupTerakhir: backupTerakhir
  };
}
function dashBackupTerakhir_(ss) {
  try {
    const cache = CacheService.getUserCache();
    const key = 'artha_dash_bk_' + ss.getId();
    const hit = cache.get(key);
    if (hit !== null) return hit === '' ? null : Number(hit);
    const list = backupDaftar_().filter(b => !b.otomatis);
    const ms = list.length ? list[0].created : null;
    cache.put(key, ms === null ? '' : String(ms), 1800);
    return ms;
  } catch (e) { return null; }
}

/* ================= TAHUN AJARAN ================= */
const TA_HEADERS_ = ['ID','Tahun','Semester','TglMulai','TglSelesai','Status','Catatan','UpdatedAt'];
function getTahunAjaranList() {
  ensureSheetsInitialized_();
  return readSheetObjects_(getSpreadsheet_(), SHEET_NAMES.TAHUN_AJARAN, TA_HEADERS_).map(r => ({
    id: String(r.ID || ''), tahun: String(r.Tahun || ''), semester: String(r.Semester || 'Ganjil'),
    tglMulai: formatDateYMD_(r.TglMulai), tglSelesai: formatDateYMD_(r.TglSelesai),
    status: String(r.Status || 'Nonaktif'), catatan: String(r.Catatan || '')
  }));
}
function syncPeriodeAktif_(ss, tahun, semester) {
  const s = getSettingsMap_(ss);
  s.TahunAjaranAktif = tahun; s.SemesterAktif = semester;
  saveSettingsMap_(ss, s);
}
function saveTahunAjaran(payload) {
  return withLock_(() => {
    ensureSheetsInitialized_();
    const ss = getSpreadsheet_();
    const sh = getOrCreateSheet_(ss, SHEET_NAMES.TAHUN_AJARAN, TA_HEADERS_);
    const list = getTahunAjaranList();
    const id = String(payload.id || '').trim() || ('TA-' + Date.now());
    const tahun = String(payload.tahun || '').trim();
    const semester = String(payload.semester || 'Ganjil').trim();
    if (!/^\d{4}\/\d{4}$/.test(tahun)) throw new Error('Format tahun ajaran harus seperti 2026/2027.');
    if (Number(tahun.slice(5)) !== Number(tahun.slice(0, 4)) + 1) throw new Error('Tahun kedua harus setahun setelah tahun pertama.');
    const dup = list.find(x => x.id !== id && x.tahun === tahun && x.semester === semester);
    if (dup) throw new Error('Periode ' + tahun + ' ' + semester + ' sudah ada.');
    const idx = list.findIndex(x => x.id === id);
    const status = idx >= 0 ? list[idx].status : (list.length === 0 ? 'Aktif' : 'Nonaktif');
    const item = {
      ID: id, Tahun: tahun, Semester: semester,
      TglMulai: formatDateYMD_(payload.tglMulai), TglSelesai: formatDateYMD_(payload.tglSelesai),
      Status: status, Catatan: String(payload.catatan || '').trim(), UpdatedAt: new Date().toISOString()
    };
    if (idx >= 0) sh.getRange(findRowById_(sh, id), 1, 1, TA_HEADERS_.length).setValues([TA_HEADERS_.map(h => item[h])]);
    else sh.appendRow(TA_HEADERS_.map(h => item[h]));
    if (status === 'Aktif') syncPeriodeAktif_(ss, tahun, semester);
    return getTahunAjaranList();
  });
}
function setAktifTahunAjaran(id) {
  return withLock_(() => {
    ensureSheetsInitialized_();
    const ss = getSpreadsheet_();
    const sh = getOrCreateSheet_(ss, SHEET_NAMES.TAHUN_AJARAN, TA_HEADERS_);
    const list = getTahunAjaranList();
    let selected = null;
    const rows = list.map(it => {
      const target = it.id === id;
      if (target) selected = it;
      return [it.id, it.tahun, it.semester, it.tglMulai, it.tglSelesai, target ? 'Aktif' : 'Nonaktif', it.catatan, new Date().toISOString()];
    });
    if (rows.length) sh.getRange(2, 1, rows.length, TA_HEADERS_.length).setValues(rows);
    if (selected) syncPeriodeAktif_(ss, selected.tahun, selected.semester);
    return getTahunAjaranList();
  });
}
function deleteTahunAjaran(id) {
  return withLock_(() => {
    ensureSheetsInitialized_();
    const ss = getSpreadsheet_();
    const sh = getOrCreateSheet_(ss, SHEET_NAMES.TAHUN_AJARAN, TA_HEADERS_);
    const list = getTahunAjaranList();
    const target = list.find(x => x.id === id);
    const row = findRowById_(sh, id);
    if (row > 1) sh.deleteRow(row);
    const remaining = list.filter(x => x.id !== id);
    const s = getSettingsMap_(ss);
    const aktifTerhapus = !!(target && (target.status === 'Aktif' ||
      (eqNorm_(s.TahunAjaranAktif, target.tahun) && eqNorm_(s.SemesterAktif, target.semester))));
    if (aktifTerhapus) {
      const pengganti = remaining.find(x => x.status === 'Aktif') || remaining[0] || null;
      if (!pengganti) { s.TahunAjaranAktif = ''; s.SemesterAktif = ''; }
      else {
        if (pengganti.status !== 'Aktif') {
          const r = findRowById_(sh, pengganti.id);
          if (r > 1) sh.getRange(r, 1, 1, TA_HEADERS_.length).setValues([[
            pengganti.id, pengganti.tahun, pengganti.semester, pengganti.tglMulai,
            pengganti.tglSelesai, 'Aktif', pengganti.catatan, new Date().toISOString()
          ]]);
        }
        s.TahunAjaranAktif = pengganti.tahun; s.SemesterAktif = pengganti.semester;
      }
      saveSettingsMap_(ss, s);
    }
    return getTahunAjaranList();
  });
}

/* ================= ROMBEL ================= */
const ROMBEL_HEADERS_ = ['ID','NamaKelas','Fase','Tingkat','Jenjang','JenisSekolah','TahunAjaran','Semester','WaliKelas','Catatan','UpdatedAt'];
function getRombelList() {
  ensureSheetsInitialized_();
  return readSheetObjects_(getSpreadsheet_(), SHEET_NAMES.ROMBEL, ROMBEL_HEADERS_).map(r => ({
    id: String(r.ID || ''), namaKelas: String(r.NamaKelas || ''), fase: String(r.Fase || ''),
    tingkat: String(r.Tingkat || ''), jenjang: String(r.Jenjang || ''),
    jenisSekolah: String(r.JenisSekolah || 'Sekolah Reguler'), tahunAjaran: String(r.TahunAjaran || ''),
    semester: String(r.Semester || 'Ganjil'), waliKelas: String(r.WaliKelas || ''), catatan: String(r.Catatan || '')
  }));
}
function saveRombel(payload) {
  return withLock_(() => {
    ensureSheetsInitialized_();
    const ss = getSpreadsheet_();
    const sh = getOrCreateSheet_(ss, SHEET_NAMES.ROMBEL, ROMBEL_HEADERS_);
    const list = getRombelList();
    const id = String(payload.id || '').trim() || ('RMB-' + Date.now());
    const namaKelas = String(payload.namaKelas || '').trim();
    const tahunAjaran = String(payload.tahunAjaran || '').trim();
    const semester = String(payload.semester || 'Ganjil').trim();
    if (!namaKelas) throw new Error('Nama kelas / rombel wajib diisi.');
    const bentrok = list.find(x => x.id !== id && eqNorm_(x.namaKelas, namaKelas) &&
      eqNorm_(x.tahunAjaran, tahunAjaran) && eqNorm_(x.semester, semester));
    if (bentrok) throw new Error('Rombel "' + namaKelas + '" pada ' + (tahunAjaran || '-') + ' ' + semester + ' sudah ada.');
    const obj = {
      ID: id, NamaKelas: namaKelas, Fase: String(payload.fase || '').trim(),
      Tingkat: String(payload.tingkat || '').trim(), Jenjang: String(payload.jenjang || '').trim(),
      JenisSekolah: String(payload.jenisSekolah || 'Sekolah Reguler').trim(),
      TahunAjaran: tahunAjaran, Semester: semester,
      WaliKelas: String(payload.waliKelas || '').trim(), Catatan: String(payload.catatan || '').trim(),
      UpdatedAt: new Date().toISOString()
    };
    if (list.some(x => x.id === id)) sh.getRange(findRowById_(sh, id), 1, 1, ROMBEL_HEADERS_.length).setValues([ROMBEL_HEADERS_.map(h => obj[h])]);
    else sh.appendRow(ROMBEL_HEADERS_.map(h => obj[h]));
    return getRombelList();
  });
}
function deleteRombel(id) {
  return withLock_(() => {
    ensureSheetsInitialized_();
    const ss = getSpreadsheet_();
    const sh = getOrCreateSheet_(ss, SHEET_NAMES.ROMBEL, ROMBEL_HEADERS_);
    const masihAda = readSheetObjects_(ss, SHEET_NAMES.MURID).filter(m => String(m.KelasID || '') === String(id));
    if (masihAda.length) throw new Error('Rombel ini masih memiliki ' + masihAda.length + ' murid. Pindahkan atau hapus murid terlebih dahulu.');
    const row = findRowById_(sh, id);
    if (row > 1) sh.deleteRow(row);
    return getRombelList();
  });
}

/* ================= MURID & RIWAYAT ================= */
const MURID_HEADERS_ = [
  'ID','NamaPesertaDidik','NIPD','NISN','JenisKelamin','Agama','TempatLahir','TanggalLahir',
  'JenisKebutuhanKhusus','PendidikanSebelumnya','AlamatPesertaDidik','KelasID','StatusMurid',
  'TahunAjaran','Semester','NamaAyah','PekerjaanAyah','NoHPAyah','NamaIbu','PekerjaanIbu','NoHPIbu',
  'AlamatOrangTua','NamaWali','PekerjaanWali','NoHPWali','AlamatWali','FotoUrl','FotoFileId','Catatan','UpdatedAt'
];
const RIWAYAT_HEADERS_ = ['ID','MuridID','JenisPeristiwa','KelasID','NamaKelas','TahunAjaran','Semester','TanggalMulai','Status','Catatan','CreatedAt'];
function getMuridListMapped_(ss, rombelList) {
  const rombels = rombelList || getRombelList();
  const peta = {};
  rombels.forEach(r => { peta[r.id] = r.namaKelas; });
  return readSheetObjects_(ss, SHEET_NAMES.MURID, MURID_HEADERS_).map(r => ({
    id: String(r.ID || ''), namaPesertaDidik: String(r.NamaPesertaDidik || ''),
    nipd: String(r.NIPD || ''), nisn: String(r.NISN || ''), jenisKelamin: String(r.JenisKelamin || ''),
    agama: String(r.Agama || ''), tempatLahir: String(r.TempatLahir || ''), tanggalLahir: formatDateYMD_(r.TanggalLahir),
    jenisKebutuhanKhusus: String(r.JenisKebutuhanKhusus || 'Tidak Ada'),
    pendidikanSebelumnya: String(r.PendidikanSebelumnya || ''), alamatPesertaDidik: String(r.AlamatPesertaDidik || ''),
    kelasId: String(r.KelasID || ''), namaKelas: peta[String(r.KelasID || '')] || '',
    statusMurid: String(r.StatusMurid || 'Aktif'), tahunAjaran: String(r.TahunAjaran || ''), semester: String(r.Semester || 'Ganjil'),
    namaAyah: String(r.NamaAyah || ''), pekerjaanAyah: String(r.PekerjaanAyah || ''), noHPAyah: String(r.NoHPAyah || ''),
    namaIbu: String(r.NamaIbu || ''), pekerjaanIbu: String(r.PekerjaanIbu || ''), noHPIbu: String(r.NoHPIbu || ''),
    alamatOrangTua: String(r.AlamatOrangTua || ''), namaWali: String(r.NamaWali || ''),
    pekerjaanWali: String(r.PekerjaanWali || ''), noHPWali: String(r.NoHPWali || ''), alamatWali: String(r.AlamatWali || ''),
    fotoFileId: String(r.FotoFileId || ''), catatan: String(r.Catatan || '')
  }));
}
function getRiwayatMuridMapped_(ss) {
  return readSheetObjects_(ss, SHEET_NAMES.RIWAYAT_MURID, RIWAYAT_HEADERS_).map(r => ({
    id: String(r.ID || ''), muridId: String(r.MuridID || ''), jenisPeristiwa: String(r.JenisPeristiwa || ''),
    kelasId: String(r.KelasID || ''), namaKelas: String(r.NamaKelas || ''), tahunAjaran: String(r.TahunAjaran || ''),
    semester: String(r.Semester || ''), tanggalMulai: formatDateYMD_(r.TanggalMulai),
    status: String(r.Status || ''), catatan: String(r.Catatan || '')
  }));
}
function getMuridData() {
  ensureSheetsInitialized_();
  const ss = getSpreadsheet_();
  const rombelList = getRombelList();
  return { muridList: getMuridListMapped_(ss, rombelList), riwayatList: getRiwayatMuridMapped_(ss), rombelList: rombelList };
}
/** Foto murid satu rombel, dimuat terpisah agar daftar murid tetap ringan. */
function getFotoMurid(kelasId) {
  ensureSheetsInitialized_();
  const ss = getSpreadsheet_();
  const out = {};
  readSheetObjects_(ss, SHEET_NAMES.MURID, MURID_HEADERS_).forEach(r => {
    if (String(r.KelasID || '') !== String(kelasId)) return;
    const fid = String(r.FotoFileId || '');
    if (fid) {
      const u = driveFileToDataUrl_(fid, 'image/jpeg');
      if (u) out[String(r.ID || '')] = u;
    }
  });
  return out;
}
function muridRowObj_(base, payload) {
  const o = Object.assign({}, base);
  const fieldMap = {
    namaPesertaDidik:'NamaPesertaDidik', nipd:'NIPD', nisn:'NISN', jenisKelamin:'JenisKelamin', agama:'Agama',
    tempatLahir:'TempatLahir', jenisKebutuhanKhusus:'JenisKebutuhanKhusus', pendidikanSebelumnya:'PendidikanSebelumnya',
    alamatPesertaDidik:'AlamatPesertaDidik', kelasId:'KelasID', statusMurid:'StatusMurid',
    tahunAjaran:'TahunAjaran', semester:'Semester', namaAyah:'NamaAyah', pekerjaanAyah:'PekerjaanAyah',
    noHPAyah:'NoHPAyah', namaIbu:'NamaIbu', pekerjaanIbu:'PekerjaanIbu', noHPIbu:'NoHPIbu',
    alamatOrangTua:'AlamatOrangTua', namaWali:'NamaWali', pekerjaanWali:'PekerjaanWali',
    noHPWali:'NoHPWali', alamatWali:'AlamatWali', catatan:'Catatan'
  };
  Object.keys(fieldMap).forEach(k => {
    if (Object.prototype.hasOwnProperty.call(payload, k)) o[fieldMap[k]] = String(payload[k] || '').trim();
  });
  if (Object.prototype.hasOwnProperty.call(payload, 'tanggalLahir')) o.TanggalLahir = formatDateYMD_(payload.tanggalLahir);
  o.FotoUrl = '';
  o.UpdatedAt = new Date().toISOString();
  return o;
}
function saveMurid(payload) {
  return withLock_(() => {
    ensureSheetsInitialized_();
    const ss = getSpreadsheet_();
    const sh = getOrCreateSheet_(ss, SHEET_NAMES.MURID, MURID_HEADERS_);
    const list = getMuridListMapped_(ss);
    const id = String(payload.id || '').trim() || ('MRD-' + Date.now());
    const existing = list.find(x => x.id === id);
    const nama = String(payload.namaPesertaDidik || '').trim();
    if (!nama) throw new Error('Nama peserta didik wajib diisi.');
    const kelasId = String(payload.kelasId || '').trim();
    if (!kelasId || !getRombelList().some(r => r.id === kelasId)) throw new Error('Pilih rombel yang valid.');
    const lain = list.filter(x => x.id !== id);
    const nipd = String(payload.nipd || '').trim(), nisn = String(payload.nisn || '').trim();
    if (nipd && lain.some(x => eqNorm_(x.nipd, nipd))) throw new Error('NIPD ' + nipd + ' sudah dipakai murid lain.');
    if (nisn && lain.some(x => eqNorm_(x.nisn, nisn))) throw new Error('NISN ' + nisn + ' sudah dipakai murid lain.');
    let fotoFileId = existing ? existing.fotoFileId : '';
    if (payload.hapusFoto) { deleteDriveFileSafe_(fotoFileId); fotoFileId = ''; }
    else if (payload.fotoDataUrl) fotoFileId = saveBase64Media_('murid_' + id, payload.fotoDataUrl, fotoFileId).fileId;
    const base = {};
    MURID_HEADERS_.forEach(h => { base[h] = ''; });
    if (existing) {
      const rev = { NamaPesertaDidik:existing.namaPesertaDidik, NIPD:existing.nipd, NISN:existing.nisn,
        JenisKelamin:existing.jenisKelamin, Agama:existing.agama, TempatLahir:existing.tempatLahir,
        TanggalLahir:existing.tanggalLahir, JenisKebutuhanKhusus:existing.jenisKebutuhanKhusus,
        PendidikanSebelumnya:existing.pendidikanSebelumnya, AlamatPesertaDidik:existing.alamatPesertaDidik,
        KelasID:existing.kelasId, StatusMurid:existing.statusMurid, TahunAjaran:existing.tahunAjaran,
        Semester:existing.semester, NamaAyah:existing.namaAyah, PekerjaanAyah:existing.pekerjaanAyah,
        NoHPAyah:existing.noHPAyah, NamaIbu:existing.namaIbu, PekerjaanIbu:existing.pekerjaanIbu,
        NoHPIbu:existing.noHPIbu, AlamatOrangTua:existing.alamatOrangTua, NamaWali:existing.namaWali,
        PekerjaanWali:existing.pekerjaanWali, NoHPWali:existing.noHPWali, AlamatWali:existing.alamatWali,
        Catatan:existing.catatan };
      Object.assign(base, rev);
    }
    base.ID = id; base.FotoFileId = fotoFileId;
    if (!existing) { base.StatusMurid = 'Aktif'; base.JenisKebutuhanKhusus = 'Tidak Ada'; base.Semester = 'Ganjil'; }
    const obj = muridRowObj_(base, payload);
    if (existing) sh.getRange(findRowById_(sh, id), 1, 1, MURID_HEADERS_.length).setValues([MURID_HEADERS_.map(h => obj[h])]);
    else {
      sh.appendRow(MURID_HEADERS_.map(h => obj[h]));
      const rm = getRombelList().find(r => r.id === obj.KelasID);
      getOrCreateSheet_(ss, SHEET_NAMES.RIWAYAT_MURID, RIWAYAT_HEADERS_).appendRow([
        'RWY-' + Date.now(), id, 'Masuk / Terdaftar', obj.KelasID, rm ? rm.namaKelas : '',
        obj.TahunAjaran, obj.Semester, formatDateYMD_(new Date()), obj.StatusMurid,
        'Pendaftaran awal murid', new Date().toISOString()
      ]);
    }
    return { muridList: getMuridListMapped_(ss), riwayatList: getRiwayatMuridMapped_(ss) };
  });
}
function mutasiMurid(payload) {
  return withLock_(() => {
    ensureSheetsInitialized_();
    const ss = getSpreadsheet_();
    const sh = getOrCreateSheet_(ss, SHEET_NAMES.MURID, MURID_HEADERS_);
    const list = getMuridListMapped_(ss);
    const m = list.find(x => x.id === String(payload.muridId || ''));
    if (!m) throw new Error('Data murid tidak ditemukan.');
    const statusBaru = String(payload.statusMurid || m.statusMurid || 'Aktif').trim();
    const targetKelasId = statusBaru === 'Aktif' ? String(payload.targetKelasId || m.kelasId || '').trim() : '';
    if (statusBaru === 'Aktif' && !getRombelList().some(r => r.id === targetKelasId)) throw new Error('Rombel tujuan tidak valid.');
    const row = readSheetObjects_(ss, SHEET_NAMES.MURID, MURID_HEADERS_).find(r => String(r.ID) === m.id);
    const obj = {};
    MURID_HEADERS_.forEach(h => { obj[h] = row[h] == null ? '' : row[h]; });
    obj.KelasID = targetKelasId; obj.StatusMurid = statusBaru;
    obj.TahunAjaran = String(payload.tahunAjaran || m.tahunAjaran || '').trim();
    obj.Semester = String(payload.semester || m.semester || 'Ganjil').trim();
    obj.TanggalLahir = formatDateYMD_(obj.TanggalLahir);
    obj.FotoUrl = ''; obj.UpdatedAt = new Date().toISOString();
    sh.getRange(findRowById_(sh, m.id), 1, 1, MURID_HEADERS_.length).setValues([MURID_HEADERS_.map(h => obj[h])]);
    const rm = getRombelList().find(r => r.id === targetKelasId);
    getOrCreateSheet_(ss, SHEET_NAMES.RIWAYAT_MURID, RIWAYAT_HEADERS_).appendRow([
      'RWY-' + Date.now(), m.id, String(payload.jenisAksi || 'Mutasi').trim(), targetKelasId,
      rm ? rm.namaKelas : '', obj.TahunAjaran, obj.Semester,
      formatDateYMD_(payload.tanggal || new Date()), statusBaru,
      String(payload.catatan || '').trim(), new Date().toISOString()
    ]);
    return { muridList: getMuridListMapped_(ss), riwayatList: getRiwayatMuridMapped_(ss) };
  });
}
function deleteMurid(id) {
  return withLock_(() => {
    ensureSheetsInitialized_();
    const ss = getSpreadsheet_();
    const sh = getOrCreateSheet_(ss, SHEET_NAMES.MURID, MURID_HEADERS_);
    const target = getMuridListMapped_(ss).find(x => x.id === id);
    if (target && target.fotoFileId) deleteDriveFileSafe_(target.fotoFileId);
    const row = findRowById_(sh, id);
    if (row > 1) sh.deleteRow(row);
    return { muridList: getMuridListMapped_(ss), riwayatList: getRiwayatMuridMapped_(ss) };
  });
}

/* ================= KURIKULER & MASTER MAPEL ================= */
const KURIKULER_HEADERS_ = ['ID','Jenis','Fase','Tingkat','NamaKurikuler','Kode','GuruMapel','AlokasiIntra','AlokasiKoku','TotalJP','MenitJP','KKTP','RombelTerkait','Catatan','UpdatedAt'];
const MAPEL_HEADERS_ = ['ID','NamaMapel','Kategori','Sumber'];
function seedMasterMapel_(sh) {
  const S = 'Standar', L = 'Muatan Lokal', K = 'Keterampilan SLB', P = 'Program Khusus';
  const seed = [
    ['Pendidikan Agama dan Budi Pekerti',S],['Pendidikan Agama Islam dan Budi Pekerti',S],
    ['Pendidikan Agama Kristen dan Budi Pekerti',S],['Pendidikan Agama Katolik dan Budi Pekerti',S],
    ['Pendidikan Agama Buddha dan Budi Pekerti',S],['Pendidikan Agama Hindu dan Budi Pekerti',S],
    ['Pendidikan Agama Khonghucu dan Budi Pekerti',S],['Pendidikan Pancasila',S],
    ['Bahasa Indonesia',S],['Matematika',S],['Ilmu Pengetahuan Alam dan Sosial (IPAS)',S],
    ['Ilmu Pengetahuan Alam (IPA)',S],['Ilmu Pengetahuan Sosial (IPS)',S],['Bahasa Inggris',S],
    ['Pendidikan Jasmani, Olahraga, dan Kesehatan (PJOK)',S],['Seni dan Budaya',S],
    ['Informatika / Koding & Kecerdasan Artifisial',S],['Sejarah',S],
    ['Seni Musik',S],['Seni Rupa',S],['Seni Teater',S],['Seni Tari',S],
    ['Prakarya: Budi Daya',S],['Prakarya: Kerajinan',S],['Prakarya: Rekayasa',S],['Prakarya: Pengolahan',S],
    ['Koding dan Kecerdasan Artifisial',S],['Matematika Tingkat Lanjut',S],['Fisika',S],['Kimia',S],
    ['Biologi',S],['Geografi',S],['Sejarah Tingkat Lanjut',S],['Sosiologi',S],['Ekonomi',S],
    ['Bahasa Indonesia Tingkat Lanjut',S],['Bahasa Inggris Tingkat Lanjut',S],
    ['Bahasa Arab',S],['Bahasa Jepang',S],['Bahasa Jerman',S],['Bahasa Korea',S],['Bahasa Mandarin',S],['Bahasa Prancis',S],
    ['Antropologi',S],['Prakarya dan Kewirausahaan',S],['Kreativitas, Inovasi, dan Kewirausahaan',S],
    ['Mata Pelajaran Pilihan',S],['Praktik Kerja Lapangan',S],
    ['Seni dan Budaya: Seni Musik',S],['Seni dan Budaya: Seni Rupa',S],['Seni dan Budaya: Seni Teater',S],['Seni dan Budaya: Seni Tari',S],
    ['Muatan Lokal',L],['Muatan Lokal: Keminangkabauan',L],
    ['Program Kebutuhan Khusus',P],
    ['Pengembangan orientasi, mobilitas, sosial, dan komunikasi (disabilitas netra)',P],
    ['Pengembangan komunikasi, persepsi bunyi, dan irama (disabilitas rungu)',P],
    ['Pengembangan diri (disabilitas intelektual)',P],
    ['Pengembangan diri dan pengembangan gerak (disabilitas fisik)',P],
    ['Pengembangan komunikasi, interaksi sosial, dan perilaku (disabilitas mental)',P],
    ['Kelompok Keterampilan',K],['Kelompok Keterampilan: Tata Busana',K],['Kelompok Keterampilan: Tata Boga',K],
    ['Kelompok Keterampilan: Tata Kecantikan',K],['Kelompok Keterampilan: Tata Gerha',K],
    ['Kelompok Keterampilan: Teknologi Informasi Komunikasi',K],['Kelompok Keterampilan: Perbengkelan Sepeda Motor',K],
    ['Kelompok Keterampilan: Cetak Saring/Sablon',K],['Kelompok Keterampilan: Seni Membatik',K],
    ['Kelompok Keterampilan: Suvenir',K],['Kelompok Keterampilan: Budidaya Tanaman Hortikultura',K],
    ['Kelompok Keterampilan: Pijat/Akupresur',K],['Kelompok Keterampilan: Teknik Penyiaran Radio',K],
    ['Kelompok Keterampilan: Seni Musik',K],['Kelompok Keterampilan: Fotografi',K],
    ['Kelompok Keterampilan: Desain Grafis',K],['Kelompok Keterampilan: Seni Tari',K],
    ['Kelompok Keterampilan: Seni Lukis',K],['Kelompok Keterampilan: Elektronika Alat Rumah Tangga',K],
    ['Kelompok Keterampilan: Budidaya Perikanan',K],['Kelompok Keterampilan: Budidaya Peternakan',K],
    ['Kelompok Keterampilan: Koding dan Kecerdasan Artifisial',K]
  ];
  const seen = {}, rows = [];
  seed.forEach(x => {
    const nama = String(x[0]).replace(/\s+/g, ' ').trim();
    const key = normStr_(nama);
    if (seen[key]) return;
    seen[key] = true;
    rows.push(['MP-' + ('00' + (rows.length + 1)).slice(-3), nama, x[1], 'Sistem']);
  });
  sh.getRange(2, 1, rows.length, 4).setValues(rows);
}
function getMasterMapelList_(ss) {
  return readSheetObjects_(ss, SHEET_NAMES.MASTER_MAPEL, MAPEL_HEADERS_).map(r => ({
    id: String(r.ID || ''), namaMapel: String(r.NamaMapel || ''),
    kategori: String(r.Kategori || 'Standar'), sumber: String(r.Sumber || 'Sistem')
  }));
}
function getKurikulerItemsMapped_(ss, rombelList) {
  const rombels = rombelList || getRombelList();
  return readSheetObjects_(ss, SHEET_NAMES.KURIKULER, KURIKULER_HEADERS_).map(r => {
    const fase = String(r.Fase || ''), tingkat = String(r.Tingkat || '');
    let terkait = String(r.RombelTerkait || '');
    if (!terkait && (fase || tingkat)) {
      terkait = rombels.filter(rm => {
        const rf = normStr_(rm.fase), rt = normStr_(rm.tingkat);
        if (fase && tingkat) return rf === normStr_(fase) && rt === normStr_(tingkat);
        if (tingkat) return rt === normStr_(tingkat);
        return rf === normStr_(fase);
      }).map(rm => rm.namaKelas).join(', ');
    }
    const intra = numOr_(r.AlokasiIntra, 0), koku = numOr_(r.AlokasiKoku, 0);
    return {
      id: String(r.ID || ''), jenis: String(r.Jenis || 'Intrakurikuler'), fase: fase, tingkat: tingkat,
      namaKurikuler: String(r.NamaKurikuler || ''), kode: String(r.Kode || ''), guruMapel: String(r.GuruMapel || ''),
      alokasiIntra: intra, alokasiKoku: koku,
      totalJP: (r.TotalJP !== '' && r.TotalJP != null) ? numOr_(r.TotalJP, intra + koku) : intra + koku,
      menitJP: numOr_(r.MenitJP, 0), kktp: String(r.KKTP || ''), rombelTerkait: terkait, catatan: String(r.Catatan || '')
    };
  });
}
function getKurikulerData() {
  ensureSheetsInitialized_();
  const ss = getSpreadsheet_();
  const rombelList = getRombelList();
  return { items: getKurikulerItemsMapped_(ss, rombelList), masterMapel: getMasterMapelList_(ss), rombelList: rombelList };
}
function saveKurikuler(payload) {
  return withLock_(() => {
    ensureSheetsInitialized_();
    const ss = getSpreadsheet_();
    const sh = getOrCreateSheet_(ss, SHEET_NAMES.KURIKULER, KURIKULER_HEADERS_);
    const list = getKurikulerItemsMapped_(ss);
    const id = String(payload.id || '').trim() || ('KRK-' + Date.now());
    const nama = String(payload.namaKurikuler || '').trim();
    if (!nama) throw new Error('Nama kurikuler / mapel wajib diisi.');
    const intra = numOr_(payload.alokasiIntra, 0), koku = numOr_(payload.alokasiKoku, 0);
    const obj = {
      ID: id, Jenis: String(payload.jenis || 'Intrakurikuler').trim(),
      Fase: String(payload.fase || '').trim(), Tingkat: String(payload.tingkat || '').trim(),
      NamaKurikuler: nama, Kode: String(payload.kode || '').trim(), GuruMapel: String(payload.guruMapel || '').trim(),
      AlokasiIntra: intra, AlokasiKoku: koku, TotalJP: intra + koku, MenitJP: numOr_(payload.menitJP, 0),
      KKTP: String(payload.kktp || '').trim(), RombelTerkait: '',
      Catatan: String(payload.catatan || '').trim(), UpdatedAt: new Date().toISOString()
    };
    if (list.some(x => x.id === id)) sh.getRange(findRowById_(sh, id), 1, 1, KURIKULER_HEADERS_.length).setValues([KURIKULER_HEADERS_.map(h => obj[h])]);
    else sh.appendRow(KURIKULER_HEADERS_.map(h => obj[h]));
    return { items: getKurikulerItemsMapped_(ss), masterMapel: getMasterMapelList_(ss) };
  });
}
function deleteKurikuler(id) {
  return withLock_(() => {
    ensureSheetsInitialized_();
    const ss = getSpreadsheet_();
    const sh = getOrCreateSheet_(ss, SHEET_NAMES.KURIKULER, KURIKULER_HEADERS_);
    const row = findRowById_(sh, id);
    if (row > 1) sh.deleteRow(row);
    return { items: getKurikulerItemsMapped_(ss) };
  });
}
function addMasterMapel(payload) {
  return withLock_(() => {
    ensureSheetsInitialized_();
    const ss = getSpreadsheet_();
    const sh = getOrCreateSheet_(ss, SHEET_NAMES.MASTER_MAPEL, MAPEL_HEADERS_);
    const nama = String(payload.namaMapel || '').trim();
    if (!nama) throw new Error('Nama mata pelajaran wajib diisi.');
    const existing = getMasterMapelList_(ss);
    if (existing.some(m => eqNorm_(m.namaMapel, nama))) throw new Error('"' + nama + '" sudah ada di database.');
    sh.appendRow(['MP-CST-' + Date.now(), nama, String(payload.kategori || 'Muatan Lokal').trim(), 'Custom']);
    return { masterMapel: getMasterMapelList_(ss) };
  });
}
function deleteMasterMapel(id) {
  return withLock_(() => {
    ensureSheetsInitialized_();
    const ss = getSpreadsheet_();
    const sh = getOrCreateSheet_(ss, SHEET_NAMES.MASTER_MAPEL, MAPEL_HEADERS_);
    const item = getMasterMapelList_(ss).find(m => m.id === id);
    if (item && item.sumber === 'Custom') {
      const row = findRowById_(sh, id);
      if (row > 1) sh.deleteRow(row);
    }
    return { masterMapel: getMasterMapelList_(ss) };
  });
}

/* ================= BACKUP & RESTORE ================= */
const BACKUP_PREFIX_ = 'Artha_database_backup_';
const BACKUP_FILE_FORMAT_ = 'ARTHA_BACKUP';
function getBackupFolder_() { return wisnuEnsureSubFolder(wisnuEnsureAppFolder(ARTHA_FOLDER_NAME_), BACKUP_FOLDER_NAME_); }
function backupDaftar_() {
  const it = getBackupFolder_().getFiles();
  const out = [];
  while (it.hasNext()) {
    const f = it.next();
    if (f.isTrashed() || f.getMimeType() !== MimeType.GOOGLE_SHEETS) continue;
    const nama = f.getName();
    out.push({ id: f.getId(), name: nama, created: f.getDateCreated().getTime(), url: f.getUrl(), otomatis: nama.indexOf('sebelum_restore') !== -1 });
  }
  out.sort((a, b) => b.created - a.created);
  return out;
}
function backupBuatInternal_(label) {
  const ss = getSpreadsheet_();
  SpreadsheetApp.flush();
  const stamp = Utilities.formatDate(new Date(), getTz_(), 'yyyy-MM-dd_HHmmss');
  const bersih = String(label || '').replace(/[^a-zA-Z0-9_-]/g, '');
  const nama = BACKUP_PREFIX_ + stamp + (bersih ? '_' + bersih : '');
  const file = DriveApp.getFileById(ss.getId()).makeCopy(nama, getBackupFolder_());
  try { CacheService.getUserCache().remove('artha_dash_bk_' + ss.getId()); } catch (e) {}
  return { id: file.getId(), name: nama };
}
function getDaftarBackup() { return backupDaftar_(); }
function buatBackupData() {
  return withLock_(() => { const b = backupBuatInternal_(''); return { ok: true, id: b.id, name: b.name }; });
}
function hapusBackupData(backupId) {
  return withLock_(() => {
    if (!backupDaftar_().some(b => b.id === backupId)) throw new Error('Backup tidak ditemukan di folder Backup Anda.');
    DriveApp.getFileById(backupId).setTrashed(true);
    try { CacheService.getUserCache().remove('artha_dash_bk_' + getSpreadsheet_().getId()); } catch (e) {}
    return backupDaftar_();
  });
}
function restoreDataDariBackup(backupId) {
  return withLock_(() => {
    if (!backupDaftar_().some(b => b.id === backupId)) throw new Error('Backup tidak ditemukan di folder Backup Anda.');
    const src = SpreadsheetApp.openById(backupId);
    if (!src.getSheetByName(SHEET_NAMES.SETTINGS) || !src.getSheetByName(SHEET_NAMES.ROMBEL))
      throw new Error('File ini bukan backup ARTHA/ANGULA yang valid.');
    const ss = getSpreadsheet_();
    const pengaman = backupBuatInternal_('sebelum_restore');
    const srcSheets = src.getSheets();
    const ada = {};
    srcSheets.forEach(s => { ada[s.getName()] = true; });
    srcSheets.forEach(s => {
      const nama = s.getName();
      const lama = ss.getSheetByName(nama);
      const posisi = lama ? lama.getIndex() : ss.getSheets().length + 1;
      const salin = s.copyTo(ss);
      if (lama) ss.deleteSheet(lama);
      salin.setName(nama);
      try { ss.setActiveSheet(salin); ss.moveActiveSheet(Math.min(posisi, ss.getSheets().length)); } catch (e) {}
    });
    ss.getSheets().forEach(s => {
      if (!ada[s.getName()] && ss.getSheets().length > 1) { try { ss.deleteSheet(s); } catch (e) {} }
    });
    try { CacheService.getUserCache().remove('artha_schema_' + APP_VERSION + '_' + ss.getId()); } catch (e) {}
    ensureSheetsInitialized_();
    SpreadsheetApp.flush();
    return { ok: true, pengaman: pengaman.name, jumlahSheet: srcSheets.length };
  });
}
function backupSerialisasi_(ss) {
  const sheets = ss.getSheets().map(sh => {
    const lr = sh.getLastRow(), lc = sh.getLastColumn();
    if (lr < 1 || lc < 1) return { name: sh.getName(), values: [], formats: [] };
    const rng = sh.getRange(1, 1, lr, lc);
    return {
      name: sh.getName(),
      values: rng.getValues().map(row => row.map(v => (v instanceof Date) ? { date: v.getTime() } : v)),
      formats: rng.getNumberFormats()
    };
  });
  return { format: BACKUP_FILE_FORMAT_, versiFile: 1, appVersion: APP_VERSION, dibuat: new Date().toISOString(), sheets: sheets };
}
function unduhBackupData(backupId) {
  let ss, label = '';
  if (backupId) {
    if (!backupDaftar_().some(b => b.id === backupId)) throw new Error('Backup tidak ditemukan di folder Backup Anda.');
    ss = SpreadsheetApp.openById(backupId); label = '_dari_drive';
  } else { SpreadsheetApp.flush(); ss = getSpreadsheet_(); }
  const stamp = Utilities.formatDate(new Date(), getTz_(), 'yyyy-MM-dd_HHmmss');
  return { filename: BACKUP_PREFIX_ + stamp + label + '.json', json: JSON.stringify(backupSerialisasi_(ss)) };
}
function restoreDataDariFile(jsonText) {
  return withLock_(() => {
    let data;
    try { data = JSON.parse(jsonText); }
    catch (e) { throw new Error('File tidak terbaca. Pilih file .json hasil unduhan backup ARTHA.'); }
    if (!data || (data.format !== BACKUP_FILE_FORMAT_ && data.format !== 'ANGULA_BACKUP') || !Array.isArray(data.sheets))
      throw new Error('File ini bukan backup ARTHA/ANGULA yang valid.');
    const ada = {};
    data.sheets.forEach(s => { if (s && s.name) ada[s.name] = true; });
    if (!ada[SHEET_NAMES.SETTINGS] || !ada[SHEET_NAMES.ROMBEL])
      throw new Error('Sheet inti (Settings/Rombel) tidak ditemukan di file backup.');
    if (data.sheets.length > 60) throw new Error('Jumlah sheet di backup terlalu banyak.');
    let totalSel = 0;
    data.sheets.forEach(s => {
      if (!Array.isArray(s.values)) throw new Error('Isi sheet "' + s.name + '" rusak.');
      if (s.values.length > 50000) throw new Error('Sheet "' + s.name + '" melebihi 50.000 baris.');
      const lebar = s.values.length ? s.values[0].length : 0;
      if (lebar > 80) throw new Error('Sheet "' + s.name + '" terlalu banyak kolom.');
      s.values.forEach(r => {
        if (!Array.isArray(r) || r.length !== lebar) throw new Error('Isi sheet "' + s.name + '" rusak (baris tidak seragam).');
        totalSel += r.length;
      });
    });
    if (totalSel > 500000) throw new Error('Jumlah sel di backup terlalu besar.');
    const ss = getSpreadsheet_();
    const pengaman = backupBuatInternal_('sebelum_restore');
    data.sheets.forEach(s => {
      const sh = ss.getSheetByName(s.name) || ss.insertSheet(s.name);
      sh.clearContents();
      const nr = s.values.length, nc = nr ? s.values[0].length : 0;
      if (!nr || !nc) return;
      if (sh.getMaxRows() < nr) sh.insertRowsAfter(sh.getMaxRows(), nr - sh.getMaxRows());
      if (sh.getMaxColumns() < nc) sh.insertColumnsAfter(sh.getMaxColumns(), nc - sh.getMaxColumns());
      const rng = sh.getRange(1, 1, nr, nc);
      if (Array.isArray(s.formats) && s.formats.length === nr && s.formats[0].length === nc) rng.setNumberFormats(s.formats);
      rng.setValues(s.values.map(row => row.map(v => (v && typeof v === 'object' && v.date !== undefined) ? new Date(v.date) : v)));
    });
    ss.getSheets().forEach(sh => {
      if (!ada[sh.getName()] && ss.getSheets().length > 1) { try { ss.deleteSheet(sh); } catch (e) {} }
    });
    try { CacheService.getUserCache().remove('artha_schema_' + APP_VERSION + '_' + ss.getId()); } catch (e) {}
    ensureSheetsInitialized_();
    SpreadsheetApp.flush();
    return { ok: true, pengaman: pengaman.name, jumlahSheet: data.sheets.length };
  });
}

/* ================= WISNULIB (folder bersama) ================= */
const WISNU_PARENT_NAME = '💝_WISNU_untuk_GURU_INDONESIA';
const WISNU_PARENT_PROP = 'WISNU_PARENT_FOLDER_ID';
function wisnuFolderAktif(id) {
  if (!id) return null;
  try { const f = DriveApp.getFolderById(id); return f.isTrashed() ? null : f; } catch (e) { return null; }
}
function wisnuEnsureParentFolder() {
  const props = PropertiesService.getUserProperties();
  const tersimpan = wisnuFolderAktif(props.getProperty(WISNU_PARENT_PROP));
  if (tersimpan) return tersimpan;
  let folder = null;
  const diRoot = DriveApp.getRootFolder().getFoldersByName(WISNU_PARENT_NAME);
  if (diRoot.hasNext()) folder = diRoot.next();
  if (!folder) {
    const saya = String(Session.getEffectiveUser().getEmail() || '').toLowerCase();
    const semua = DriveApp.getFoldersByName(WISNU_PARENT_NAME);
    while (semua.hasNext()) {
      const f = semua.next();
      let pemilik = '';
      try { pemilik = String(f.getOwner().getEmail() || '').toLowerCase(); } catch (e) {}
      if (!f.isTrashed() && pemilik && pemilik === saya) { folder = f; break; }
    }
  }
  if (!folder) folder = DriveApp.createFolder(WISNU_PARENT_NAME);
  props.setProperty(WISNU_PARENT_PROP, folder.getId());
  return folder;
}
function wisnuEnsureSubFolder(parent, nama) {
  const it = parent.getFoldersByName(nama);
  return it.hasNext() ? it.next() : parent.createFolder(nama);
}
function wisnuEnsureAppFolder(namaApp) { return wisnuEnsureSubFolder(wisnuEnsureParentFolder(), namaApp); }

/* ============================================================
   FASE 2A — PERENCANAAN: CP → TP/ATP → PROTA → PROMES → KKTP
   Semua kunci data memakai KurikulerID (ID-based, bukan nama).
   ============================================================ */
const ELEMEN_HEADERS_ = ['ID','KurikulerID','NoEl','Elemen','CP','Prompt','UpdatedAt'];
const ATP_HEADERS_    = ['ID','KurikulerID','ElemenID','TP','LingkupMateri','NoUrut','UpdatedAt'];
const PROTA_HEADERS_  = ['ID','KurikulerID','AtpID','Semester','JumlahMinggu','Keterangan','UpdatedAt'];
const PROMES_HEADERS_ = ['ID','KurikulerID','AtpID','Semester','MingguJson','UpdatedAt'];

const ALOKASI_REGULER_ = {
  'I':{total:36,ganjil:20,genap:16},'II':{total:36,ganjil:20,genap:16},'III':{total:36,ganjil:20,genap:16},
  'IV':{total:36,ganjil:20,genap:16},'V':{total:36,ganjil:20,genap:16},'VI':{total:32,ganjil:20,genap:12},
  'VII':{total:36,ganjil:20,genap:16},'VIII':{total:36,ganjil:20,genap:16},'IX':{total:32,ganjil:20,genap:12},
  'X':{total:36,ganjil:20,genap:16},'XI':{total:36,ganjil:20,genap:16},'XII':{total:32,ganjil:20,genap:12}
};
const ALOKASI_SLB_ = {
  'I':{total:36,ganjil:20,genap:16},'II':{total:36,ganjil:20,genap:16},'III':{total:36,ganjil:20,genap:16},
  'IV':{total:36,ganjil:20,genap:16},'V':{total:36,ganjil:20,genap:16},'VI':{total:32,ganjil:20,genap:12},
  'VII':{total:27,ganjil:15,genap:12},'VIII':{total:27,ganjil:15,genap:12},'IX':{total:24,ganjil:15,genap:9},
  'X':{total:27,ganjil:15,genap:12},'XI':{total:27,ganjil:15,genap:12},'XII':{total:24,ganjil:15,genap:9}
};
function alokasiMinggu_(jenisSekolah, tingkat) {
  const slb = /luar biasa|slb/i.test(String(jenisSekolah || ''));
  const tbl = slb ? ALOKASI_SLB_ : ALOKASI_REGULER_;
  return tbl[String(tingkat || '').trim().toUpperCase()] || null;
}
/** Hapus baris milik kurikuler ini yang ID-nya tidak ada di daftar valid (cascade). */
function pruneByIds_(sh, headers, kurId, kolomId, validIds) {
  const lr = sh.getLastRow();
  if (lr < 2) return;
  const nCol = Math.max(sh.getLastColumn(), headers.length);
  const hdrs = sh.getRange(1, 1, 1, nCol).getValues()[0].map(h => String(h || '').trim());
  const iKur = hdrs.indexOf('KurikulerID'), iId = hdrs.indexOf(kolomId);
  if (iKur === -1 || iId === -1) return;
  const vals = sh.getRange(2, 1, lr - 1, nCol).getValues();
  const del = [];
  vals.forEach((r, i) => {
    if (String(r[iKur]) !== String(kurId)) return;
    if (!validIds[String(r[iId])]) del.push(i + 2);
  });
  deleteRowsBatch_(sh, del);
}
/** Ganti seluruh baris milik satu kurikuler di sebuah sheet ( tulis dulu pola aman: kumpulkan → hapus → append ). */
function replaceRowsKur_(sh, headers, kurId, rowsObjs) {
  const lr = sh.getLastRow();
  if (lr > 1) {
    const ids = sh.getRange(2, 1, lr - 1, Math.max(sh.getLastColumn(), headers.length)).getValues();
    const hdrs = sh.getRange(1, 1, 1, Math.max(sh.getLastColumn(), headers.length)).getValues()[0].map(h => String(h || '').trim());
    const iKur = hdrs.indexOf('KurikulerID');
    const del = [];
    ids.forEach((r, i) => { if (String(r[iKur]) === String(kurId)) del.push(i + 2); });
    deleteRowsBatch_(sh, del);
  }
  if (rowsObjs.length) {
    const start = sh.getLastRow() + 1;
    const butuh = start + rowsObjs.length - 1;
    if (sh.getMaxRows() < butuh) sh.insertRowsAfter(sh.getMaxRows(), butuh - sh.getMaxRows());
    const rng = sh.getRange(start, 1, rowsObjs.length, headers.length);
    rng.setNumberFormat('@');
    rng.setValues(rowsObjs.map(o => headers.map(h => (o[h] === undefined ? '' : String(o[h])))));
  }
}
/** Hitung nomor ATP (noEl.noTp) dari NoUrut — port logika ARUNDA, kini per KurikulerID. */
function atpHitung_(ss, kurId) {
  const elemen = readSheetObjects_(ss, 'ElemenCP', ELEMEN_HEADERS_)
    .filter(r => String(r.KurikulerID) === String(kurId))
    .map(r => ({ id: String(r.ID), noEl: numOr_(r.NoEl, 0), elemen: String(r.Elemen || ''), cp: String(r.CP || ''), prompt: String(r.Prompt || '') }))
    .sort((a, b) => a.noEl - b.noEl);
  const atp = readSheetObjects_(ss, 'ATP', ATP_HEADERS_)
    .filter(r => String(r.KurikulerID) === String(kurId))
    .map(r => ({ id: String(r.ID), elemenId: String(r.ElemenID || ''), tp: String(r.TP || ''), lingkupMateri: String(r.LingkupMateri || ''), noUrut: numOr_(r.NoUrut, 0) }));
  const grup = {};
  elemen.forEach(e => { grup[e.id] = { el: e, tp: [] }; });
  atp.forEach(a => { if (grup[a.elemenId]) grup[a.elemenId].tp.push(a); });
  const urut = elemen.filter(e => grup[e.id].tp.length);
  urut.forEach(e => {
    grup[e.id].tp.sort((a, b) => a.noUrut - b.noUrut);
    grup[e.id].minUrut = grup[e.id].tp[0].noUrut;
  });
  urut.sort((a, b) => grup[a.id].minUrut - grup[b.id].minUrut);
  const rows = [];
  urut.forEach((e, ei) => {
    grup[e.id].tp.forEach((t, ti) => {
      rows.push({ id: t.id, elemenId: e.id, noEl: ei + 1, noTp: ti + 1, atpNo: (ei + 1) + '.' + (ti + 1),
        elemen: e.elemen, cp: e.cp, tp: t.tp, lingkupMateri: t.lingkupMateri, noUrut: t.noUrut });
    });
  });
  rows.sort((a, b) => a.noUrut - b.noUrut);
  return { elemenList: elemen, rows: rows };
}

/* ---------- ELEMEN & CP ---------- */
function getElemenCP(kurikulerId) {
  ensureSheetsInitialized_();
  const ss = getSpreadsheet_();
  getOrCreateSheet_(ss, 'ElemenCP', ELEMEN_HEADERS_);
  return { items: atpHitung_(ss, kurikulerId).elemenList };
}
function saveElemenCP(payload) {
  return withLock_(() => {
    ensureSheetsInitialized_();
    const ss = getSpreadsheet_();
    const kurId = String(payload.kurikulerId || '').trim();
    if (!kurId) throw new Error('Kurikuler belum dipilih.');
    const sh = getOrCreateSheet_(ss, 'ElemenCP', ELEMEN_HEADERS_);
    const lama = readSheetObjects_(ss, 'ElemenCP', ELEMEN_HEADERS_).filter(r => String(r.KurikulerID) === kurId);
    const promptLama = {};
    lama.forEach(r => { promptLama[normStr_(r.Elemen) + '|' + normStr_(r.CP)] = String(r.Prompt || ''); });
    const items = (Array.isArray(payload.items) ? payload.items : []).slice(0, 10);
    const now = new Date().toISOString();
    const objs = [];
    const validEl = {};
    items.forEach((it, i) => {
      const elemen = String(it.elemen || '').trim();
      const cp = String(it.cp || '').trim();
      if (!elemen && !cp) return;
      const id = String(it.id || '').trim() || ('EL-' + Date.now() + '-' + i);
      validEl[id] = true;
      objs.push({ ID: id, KurikulerID: kurId, NoEl: i + 1, Elemen: elemen, CP: cp,
        Prompt: String(it.prompt || '').trim() || promptLama[normStr_(elemen) + '|' + normStr_(cp)] || '', UpdatedAt: now });
    });
    replaceRowsKur_(sh, ELEMEN_HEADERS_, kurId, objs);
    // Cascade: ATP yatim (elemennya dihapus) ikut dibersihkan, lalu Prota/Promes-nya.
    const shAtp = getOrCreateSheet_(ss, 'ATP', ATP_HEADERS_);
    pruneByIds_(shAtp, ATP_HEADERS_, kurId, 'ElemenID', validEl);
    const validAtp = {};
    readSheetObjects_(ss, 'ATP', ATP_HEADERS_).forEach(r => { if (String(r.KurikulerID) === kurId) validAtp[String(r.ID)] = true; });
    pruneByIds_(getOrCreateSheet_(ss, 'Prota', PROTA_HEADERS_), PROTA_HEADERS_, kurId, 'AtpID', validAtp);
    pruneByIds_(getOrCreateSheet_(ss, 'Promes', PROMES_HEADERS_), PROMES_HEADERS_, kurId, 'AtpID', validAtp);
    return { items: atpHitung_(ss, kurId).elemenList };
  });
}

/* ---------- ANALISIS CP → TP → ATP ---------- */
function getAnalisisATP(kurikulerId) {
  ensureSheetsInitialized_();
  const ss = getSpreadsheet_();
  getOrCreateSheet_(ss, 'ATP', ATP_HEADERS_);
  return atpHitung_(ss, kurikulerId);
}
function saveAnalisisATP(payload) {
  return withLock_(() => {
    ensureSheetsInitialized_();
    const ss = getSpreadsheet_();
    const kurId = String(payload.kurikulerId || '').trim();
    if (!kurId) throw new Error('Kurikuler belum dipilih.');
    const items = (Array.isArray(payload.items) ? payload.items : []);
    const seen = {}, dop = [];
    items.forEach(it => {
      const n = parseInt(it.noUrut, 10);
      if (!isNaN(n) && String(it.tp || '').trim()) {
        if (seen[n]) dop.push(n); else seen[n] = true;
      }
    });
    if (dop.length) throw new Error('No Urut TP duplikat: ' + dop.join(', ') + '. Setiap TP harus unik.');
    const sh = getOrCreateSheet_(ss, 'ATP', ATP_HEADERS_);
    const now = new Date().toISOString();
    const objs = [];
    const validAtp = {};
    items.forEach((it, i) => {
      const tp = String(it.tp || '').trim();
      if (!tp) return;
      const id = String(it.id || '').trim() || ('ATP-' + Date.now() + '-' + i);
      validAtp[id] = true;
      objs.push({ ID: id, KurikulerID: kurId, ElemenID: String(it.elemenId || '').trim(), TP: tp,
        LingkupMateri: String(lingkupFix_(it.lingkupMateri)).trim(), NoUrut: numOr_(it.noUrut, i + 1), UpdatedAt: now });
    });
    replaceRowsKur_(sh, ATP_HEADERS_, kurId, objs);
    pruneByIds_(getOrCreateSheet_(ss, 'Prota', PROTA_HEADERS_), PROTA_HEADERS_, kurId, 'AtpID', validAtp);
    pruneByIds_(getOrCreateSheet_(ss, 'Promes', PROMES_HEADERS_), PROMES_HEADERS_, kurId, 'AtpID', validAtp);
    return atpHitung_(ss, kurId);
  });
}
function lingkupFix_(v) { return v == null ? '' : String(v); }

/* ---------- PROGRAM TAHUNAN ---------- */
function getProtaData(kurikulerId) {
  ensureSheetsInitialized_();
  const ss = getSpreadsheet_();
  const kurId = String(kurikulerId || '').trim();
  const kur = getKurikulerItemsMapped_(ss).find(k => k.id === kurId);
  if (!kur) throw new Error('Kurikuler tidak ditemukan.');
  const settings = getSettingsMap_(ss);
  const alok = alokasiMinggu_(settings.JenisSekolah, kur.tingkat);
  const hit = atpHitung_(ss, kurId);
  const saved = readSheetObjects_(ss, 'Prota', PROTA_HEADERS_)
    .filter(r => String(r.KurikulerID) === kurId)
    .map(r => ({ id: String(r.ID), atpId: String(r.AtpID), semester: String(r.Semester || ''),
      jumlahMinggu: numOr_(r.JumlahMinggu, 0), keterangan: String(r.Keterangan || '') }));
  const terpakai = { Ganjil: 0, Genap: 0 };
  saved.forEach(s => { if (terpakai[s.semester] !== undefined) terpakai[s.semester] += s.jumlahMinggu; });
  return { kurikuler: kur, alokasi: alok, jenisSekolah: settings.JenisSekolah || 'Sekolah Reguler',
    rows: hit.rows, saved: saved, terpakai: terpakai };
}
function saveProtaData(payload) {
  return withLock_(() => {
    ensureSheetsInitialized_();
    const ss = getSpreadsheet_();
    const kurId = String(payload.kurikulerId || '').trim();
    if (!kurId) throw new Error('Kurikuler belum dipilih.');
    const sh = getOrCreateSheet_(ss, 'Prota', PROTA_HEADERS_);
    const now = new Date().toISOString();
    const objs = [];
    const validPair = {};
    (Array.isArray(payload.items) ? payload.items : []).forEach((it, i) => {
      const sem = String(it.semester || '').trim();
      if (sem !== 'Ganjil' && sem !== 'Genap') return;
      const atpId = String(it.atpId || '').trim();
      if (!atpId) return;
      validPair[atpId + '|' + sem] = true;
      objs.push({ ID: 'PRT-' + Date.now() + '-' + i, KurikulerID: kurId, AtpID: atpId, Semester: sem,
        JumlahMinggu: Math.max(0, numOr_(it.jumlahMinggu, 0)), Keterangan: String(it.keterangan || '').trim().slice(0, 300), UpdatedAt: now });
    });
    replaceRowsKur_(sh, PROTA_HEADERS_, kurId, objs);
    // Promes yatim (prota dihapus / pindah semester) dibersihkan.
    const shP = getOrCreateSheet_(ss, 'Promes', PROMES_HEADERS_);
    const lr = shP.getLastRow();
    if (lr > 1) {
      const nCol = Math.max(shP.getLastColumn(), PROMES_HEADERS_.length);
      const hdrs = shP.getRange(1, 1, 1, nCol).getValues()[0].map(h => String(h || '').trim());
      const iK = hdrs.indexOf('KurikulerID'), iA = hdrs.indexOf('AtpID'), iS = hdrs.indexOf('Semester');
      const vals = shP.getRange(2, 1, lr - 1, nCol).getValues();
      const del = [];
      vals.forEach((r, i) => {
        if (String(r[iK]) !== kurId) return;
        if (!validPair[String(r[iA]) + '|' + String(r[iS])]) del.push(i + 2);
      });
      deleteRowsBatch_(shP, del);
    }
    return getProtaData(kurId);
  });
}

/* ---------- PROGRAM SEMESTER ---------- */
function getPromesData(kurikulerId, semester) {
  ensureSheetsInitialized_();
  const ss = getSpreadsheet_();
  const kurId = String(kurikulerId || '').trim();
  const sem = String(semester || 'Ganjil').trim();
  const hit = atpHitung_(ss, kurId);
  const peta = {};
  hit.rows.forEach(r => { peta[r.id] = r; });
  const prota = readSheetObjects_(ss, 'Prota', PROTA_HEADERS_)
    .filter(r => String(r.KurikulerID) === kurId && String(r.Semester) === sem);
  const saved = {};
  readSheetObjects_(ss, 'Promes', PROMES_HEADERS_)
    .forEach(r => { if (String(r.KurikulerID) === kurId && String(r.Semester) === sem) saved[String(r.AtpID)] = parseJsonSafe_(r.MingguJson, []); });
  const rows = prota.map(p => {
    const a = peta[String(p.AtpID)] || {};
    const src = Array.isArray(saved[String(p.AtpID)]) ? saved[String(p.AtpID)] : [];
    const checks = [];
    for (let i = 0; i < 30; i++) checks.push(src[i] === 1 || src[i] === true ? 1 : 0);
    return { atpId: String(p.AtpID), atpNo: a.atpNo || '', tp: a.tp || '', elemen: a.elemen || '',
      jumlahMingguProta: numOr_(p.JumlahMinggu, 0), checks: checks };
  }).sort((a, b) => cmpKode_(a.atpNo, b.atpNo));
  return { semester: sem, rows: rows };
}
function savePromesData(payload) {
  return withLock_(() => {
    ensureSheetsInitialized_();
    const ss = getSpreadsheet_();
    const kurId = String(payload.kurikulerId || '').trim();
    const sem = String(payload.semester || 'Ganjil').trim();
    if (!kurId) throw new Error('Kurikuler belum dipilih.');
    const sh = getOrCreateSheet_(ss, 'Promes', PROMES_HEADERS_);
    const now = new Date().toISOString();
    const objs = [];
    (Array.isArray(payload.rows) ? payload.rows : []).forEach(r => {
      const atpId = String(r.atpId || '').trim();
      if (!atpId) return;
      const checks = [];
      for (let i = 0; i < 30; i++) checks.push((r.checks && (r.checks[i] === 1 || r.checks[i] === true)) ? 1 : 0);
      objs.push({ ID: 'PRM-' + kurId + '-' + sem + '-' + atpId, KurikulerID: kurId, AtpID: atpId, Semester: sem,
        MingguJson: JSON.stringify(checks), UpdatedAt: now });
    });
    // Hapus seluruh baris kurikuler+semester ini, lalu tulis ulang dari objs.
    const lr = sh.getLastRow();
    if (lr > 1) {
      const nCol = Math.max(sh.getLastColumn(), PROMES_HEADERS_.length);
      const hdrs = sh.getRange(1, 1, 1, nCol).getValues()[0].map(h => String(h || '').trim());
      const iK = hdrs.indexOf('KurikulerID'), iS = hdrs.indexOf('Semester');
      const vals = sh.getRange(2, 1, lr - 1, nCol).getValues();
      const del = [];
      vals.forEach((r, i) => {
        if (String(r[iK]) === kurId && String(r[iS]) === sem) del.push(i + 2);
      });
      deleteRowsBatch_(sh, del);
    }
    if (objs.length) {
      const start = sh.getLastRow() + 1;
      if (sh.getMaxRows() < start + objs.length - 1) sh.insertRowsAfter(sh.getMaxRows(), start + objs.length - 1 - sh.getMaxRows());
      const rng = sh.getRange(start, 1, objs.length, PROMES_HEADERS_.length);
      rng.setNumberFormat('@');
      rng.setValues(objs.map(o => PROMES_HEADERS_.map(h => o[h])));
    }
    return getPromesData(kurId, sem);
  });
}

/* ---------- SKALA KKTP (kini di Settings → ikut backup) ---------- */
function getKKTPScale() {
  ensureSheetsInitialized_();
  const s = getSettingsMap_(getSpreadsheet_());
  const scale = parseJsonSafe_(s.KKTPScaleJson, null);
  return { scale: (Array.isArray(scale) && scale.length === 4) ? scale : null };
}
function saveKKTPScale(scale) {
  return withLock_(() => {
    ensureSheetsInitialized_();
    if (!Array.isArray(scale) || scale.length !== 4) throw new Error('Skala harus 4 kategori.');
    const clean = scale.map(x => ({ min: parseInt(x && x.min, 10), max: parseInt(x && x.max, 10) }));
    for (let i = 0; i < 4; i++) {
      if (isNaN(clean[i].min) || isNaN(clean[i].max)) throw new Error('Kategori ' + (i + 1) + ': min/max tidak valid.');
      if (clean[i].min < 0 || clean[i].max > 100) throw new Error('Kategori ' + (i + 1) + ': rentang harus 0–100.');
      if (clean[i].min > clean[i].max) throw new Error('Kategori ' + (i + 1) + ': min tidak boleh melebihi max.');
      if (i > 0 && clean[i].min <= clean[i - 1].max) throw new Error('Rentang kategori ' + i + ' & ' + (i + 1) + ' tumpang tindih.');
    }
    const ss = getSpreadsheet_();
    const s = getSettingsMap_(ss);
    s.KKTPScaleJson = JSON.stringify(clean);
    saveSettingsMap_(ss, s);
    return { scale: clean };
  });
}
