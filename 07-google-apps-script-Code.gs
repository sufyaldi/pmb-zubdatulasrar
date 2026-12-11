/**
 * PMB Online — Pondok Pesantren Zubdatul Asrar NU Kota Parepare
 * Backend Google Apps Script (Google Sheets + Google Drive)
 * Alur bisnis mengikuti baseline psb.alkhoirot.com:
 *   1) Isi Formulir  2) Unggah Berkas  3) Verifikasi Panitia  4) Pengumuman (via Portal Pendaftar)
 *
 * Endpoint Web App:
 *   GET  ?action=config                                 -> pengaturan, gelombang, program
 *   POST {action:'daftar', data, files, hp}             -> simpan pendaftar, return nomor
 *   POST {action:'portal', no, tgl}                     -> login portal (nomor + tanggal lahir)
 *   POST {action:'upload', no, tgl, files}              -> unggah berkas susulan dari portal
 *   POST {action:'admin_info', token}                   -> ringkasan untuk halaman Admin PSB
 *   POST {action:'tahun_baru', token, ta?, buka?}        -> buat spreadsheet + folder tahun ajaran baru
 *   POST {action:'set_buka', token, buka}               -> buka/tutup pendaftaran
 *
 * Langkah awal: buka spreadsheet baru → Extensions → Apps Script → tempel file ini →
 * jalankan fungsi setup() sekali → Deploy sebagai Web App (Execute as: Me, Access: Anyone).
 */

const SH_PENDAFTAR = 'Pendaftar';
const SH_GELOMBANG = 'Gelombang';
const SH_PROGRAM = 'Program';
const SH_PENGATURAN = 'Pengaturan';
const MAX_FILE_BYTES = 2 * 1024 * 1024;
const ALLOWED_MIME = ['image/jpeg', 'image/png', 'image/webp', 'application/pdf'];
const TZ = 'Asia/Makassar';

// [Judul kolom, key formulir]
const FIELDS = [
  ['Pilihan Program', 'program'],
  ['Nama Lengkap', 'nama_lengkap'],
  ['Jenis Kelamin', 'jenis_kelamin'],
  ['NIK', 'nik'],
  ['No. KK', 'no_kk'],
  ['Tempat Lahir', 'tempat_lahir'],
  ['Tanggal Lahir', 'tanggal_lahir'],
  ['Asal Sekolah', 'asal_sekolah'],
  ['NISN', 'nisn'],
  ['Nama Ayah', 'nama_ayah'],
  ['Nama Ibu', 'nama_ibu'],
  ['No. WhatsApp', 'wa'],
  ['Provinsi', 'provinsi'],
  ['Kabupaten/Kota', 'kabupaten'],
  ['Kecamatan', 'kecamatan'],
  ['Desa/Kelurahan', 'desa'],
  ['Alamat Detail', 'alamat'],
];
// [Judul kolom, key, wajib?]
const FILES = [
  ['Berkas KK', 'kk', true],
  ['Berkas Akta Kelahiran', 'akta', false],
  ['Berkas Ijazah/SKL', 'ijazah', false],
  ['Berkas Pas Foto', 'foto', false],
  ['Berkas KTP Ayah', 'ktp_ayah', false],
  ['Berkas KTP Ibu', 'ktp_ibu', false],
  ['Berkas Surat Pindah', 'surat_pindah', false],
];
const META = ['Timestamp', 'Nomor Pendaftaran', 'Tahun Ajaran', 'Gelombang', 'Status', 'Catatan Panitia', 'Jadwal Kedatangan'];
const STATUS_LIST = ['Menunggu Verifikasi', 'Berkas Kurang', 'Terverifikasi', 'Diterima', 'Tidak Diterima', 'Mengundurkan Diri'];

/* =============================== SETUP =============================== */
const DEFAULT_GELOMBANG = [
  ['Penerimaan Santri Baru Gelombang 1', '2026-12-15', '2027-03-31', 'GRATIS', '', 'Gelombang utama'],
  ['Penerimaan Santri Baru Gelombang 2', '2027-04-01', '2027-06-30', 'GRATIS', '', 'Gelombang lanjutan'],
];
const DEFAULT_PROGRAM = [
  ['wusta', 'Diniyah Wusta (setingkat SMP/MTs)', 'Pendidikan Diniyah', 'Jenjang menengah pertama: ilmu agama dan ilmu pengetahuan umum terpadu.', 'YA'],
  ['ulya', 'Diniyah Ulya (setingkat SMA/MA)', 'Pendidikan Diniyah', 'Jenjang menengah atas: pendalaman ilmu agama, kitab kuning, dan keislaman kontemporer.', 'YA'],
  ['tahfidz', 'Tahfidz Al-Qur\'an', 'Program Pesantren', 'Program hafalan Al-Qur\'an dengan setoran dan muraja\'ah terbimbing.', 'YA'],
];
const DEFAULT_PENGATURAN = [
  ['tahun_ajaran', '2027/2028', 'Tampil di website & nomor pendaftaran'],
  ['prefix_nomor', 'ZA', 'Awalan nomor, contoh ZA-2027-0001'],
  ['pendaftaran_dibuka', 'YA', 'YA / TIDAK — saklar utama formulir'],
  ['wa_panitia', '6281354990841', 'Format 62xxx tanpa + / spasi'],
  ['email_panitia', '', 'Notifikasi pendaftar baru (kosongkan jika tidak perlu)'],
  ['santri_aktif', '180', 'Statistik homepage'],
  ['santri_putra', '150', 'Statistik homepage'],
  ['santri_putri', '30', 'Statistik homepage'],
  ['tahun_berdiri', '2018', 'Statistik homepage'],
  ['pengumuman_umum', '', 'Tampil di Portal Pendaftar untuk semua pendaftar'],
];

/**
 * Jalankan SEKALI dari editor Apps Script (spreadsheet tahun ajaran pertama).
 * Membuat sheet, folder Drive, dan token admin (lihat di Execution log).
 */
function setup() {
  const ss = SpreadsheetApp.getActive();
  const props = PropertiesService.getScriptProperties();
  initSpreadsheet_(ss, DEFAULT_GELOMBANG, DEFAULT_PROGRAM, DEFAULT_PENGATURAN);
  const ta = DEFAULT_PENGATURAN[0][1];
  const parent = getParentFolder_();
  const folder = parent.createFolder('Berkas PSB ' + ta.replace('/', '-'));
  try { DriveApp.getFileById(ss.getId()).moveTo(parent); } catch (e) {}
  props.setProperty('ACTIVE_SS_ID', ss.getId());
  props.setProperty('FOLDER_ID', folder.getId());
  props.setProperty('ARSIP', JSON.stringify([{ ta: ta, ss_id: ss.getId(), url: ss.getUrl(), folder_id: folder.getId(), dibuat: now_() }]));
  if (!props.getProperty('ADMIN_TOKEN')) props.setProperty('ADMIN_TOKEN', Utilities.getUuid().replace(/-/g, '').slice(0, 20));
  Logger.log('Setup selesai.\nSpreadsheet aktif: ' + ss.getUrl() + '\nFolder berkas: ' + folder.getUrl() +
    '\nTOKEN ADMIN (simpan, dipakai di halaman Admin PSB): ' + props.getProperty('ADMIN_TOKEN'));
}

/** Menampilkan ulang / mengganti token admin dari editor Apps Script. */
function tampilkanTokenAdmin() { Logger.log(PropertiesService.getScriptProperties().getProperty('ADMIN_TOKEN')); }
function gantiTokenAdmin() {
  const t = Utilities.getUuid().replace(/-/g, '').slice(0, 20);
  PropertiesService.getScriptProperties().setProperty('ADMIN_TOKEN', t);
  Logger.log('Token admin baru: ' + t);
}

function initSpreadsheet_(ss, gelombang, program, pengaturan) {
  const headers = META.concat(FIELDS.map(f => f[0]), ['Folder Berkas'], FILES.map(f => f[0]));
  const sh = ss.getSheetByName(SH_PENDAFTAR) || ss.insertSheet(SH_PENDAFTAR);
  if (sh.getLastRow() === 0) {
    sh.appendRow(headers);
    sh.getRange(1, 1, 1, headers.length).setFontWeight('bold').setBackground('#0e5a32').setFontColor('#ffffff');
    sh.setFrozenRows(1); sh.setFrozenColumns(2);
    sh.getRange(2, 1, 3000, headers.length).setNumberFormat('@');
    sh.getRange(2, headers.indexOf('Status') + 1, 3000, 1).setDataValidation(
      SpreadsheetApp.newDataValidation().requireValueInList(STATUS_LIST, true).build());
  }
  const g = ss.getSheetByName(SH_GELOMBANG) || ss.insertSheet(SH_GELOMBANG);
  if (g.getLastRow() === 0) {
    g.appendRow(['Nama Gelombang', 'Mulai (YYYY-MM-DD)', 'Selesai (YYYY-MM-DD)', 'Biaya Pendaftaran', 'Kuota', 'Keterangan']);
    g.getRange(2, 1, 100, 6).setNumberFormat('@');
    gelombang.forEach(r => g.appendRow(r.map(String)));
    g.getRange(1, 1, 1, 6).setFontWeight('bold');
  }
  const pr = ss.getSheetByName(SH_PROGRAM) || ss.insertSheet(SH_PROGRAM);
  if (pr.getLastRow() === 0) {
    pr.appendRow(['Kode', 'Nama Program (tampil di formulir)', 'Kategori', 'Deskripsi', 'Buka Pendaftaran (YA/TIDAK)']);
    program.forEach(r => pr.appendRow(r.map(String)));
    pr.getRange(1, 1, 1, 5).setFontWeight('bold');
  }
  const p = ss.getSheetByName(SH_PENGATURAN) || ss.insertSheet(SH_PENGATURAN);
  if (p.getLastRow() === 0) {
    p.appendRow(['Kunci', 'Nilai', 'Keterangan']);
    p.getRange(2, 2, 100, 1).setNumberFormat('@');
    pengaturan.forEach(r => p.appendRow(r.map(String)));
    p.getRange(1, 1, 1, 3).setFontWeight('bold');
  }
  // hapus sheet kosong bawaan ("Sheet1"/"Lembar1") bila ada
  ss.getSheets().forEach(x => {
    if ([SH_PENDAFTAR, SH_GELOMBANG, SH_PROGRAM, SH_PENGATURAN].indexOf(x.getName()) < 0 && x.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(x);
  });
}

/* =============================== HTTP =============================== */
function doGet(e) {
  try {
    const action = String(e.parameter.action || 'config').toLowerCase();
    if (action === 'config') return json_(Object.assign({ ok: true }, publicConfig_()));
    return json_({ ok: false, message: 'Aksi tidak dikenal' });
  } catch (err) { return json_({ ok: false, message: 'Kesalahan server: ' + err.message }); }
}

function doPost(e) {
  try {
    const body = JSON.parse((e.postData && e.postData.contents) || '{}');
    switch (body.action) {
      case 'daftar': return json_(daftar_(body));
      case 'portal': return json_(portal_(body.no, body.tgl));
      case 'upload': return json_(uploadSusulan_(body));
      case 'admin_info': return json_(adminInfo_(body));
      case 'tahun_baru': return json_(tahunBaru_(body));
      case 'set_buka': return json_(setBuka_(body));
      default: return json_({ ok: false, message: 'Aksi tidak dikenal' });
    }
  } catch (err) { return json_({ ok: false, message: err.message }); }
}

/* =============================== PENDAFTARAN =============================== */
function daftar_(body) {
  if (body.hp) return { ok: true, nomor: '-' }; // honeypot
  const cfg = fullConfig_();
  if (String(cfg.pengaturan.pendaftaran_dibuka).toUpperCase() !== 'YA') return { ok: false, message: 'Pendaftaran sedang ditutup.' };
  const gel = cfg.gelombang.find(x => x.status === 'buka');
  if (!gel) return { ok: false, message: 'Tidak ada gelombang pendaftaran yang sedang dibuka.' };

  const d = sanitize_(body.data || {});
  const prog = cfg.program.find(x => x.kode === d.program && x.buka);
  if (!prog) return { ok: false, message: 'Pilihan program tidak valid atau sedang tidak dibuka.' };
  d.program = prog.nama;

  const wajib = ['nama_lengkap', 'jenis_kelamin', 'tempat_lahir', 'tanggal_lahir', 'asal_sekolah', 'nama_ayah', 'nama_ibu', 'wa',
    'provinsi', 'kabupaten', 'kecamatan', 'desa', 'alamat'];
  const kurang = wajib.filter(k => !d[k]);
  if (kurang.length) return { ok: false, message: 'Data wajib belum lengkap: ' + kurang.join(', ') };
  if (d.nik && !/^\d{16}$/.test(d.nik)) return { ok: false, message: 'NIK harus 16 angka.' };
  if (d.no_kk && !/^\d{16}$/.test(d.no_kk)) return { ok: false, message: 'Nomor KK harus 16 angka.' };
  if (!/^\d{4}-\d{2}-\d{2}$/.test(d.tanggal_lahir)) return { ok: false, message: 'Format tanggal lahir tidak valid.' };
  if (!/^628\d{7,12}$/.test(d.wa)) return { ok: false, message: 'Nomor WhatsApp tidak valid.' };
  const files = body.files || {};
  FILES.filter(f => f[2]).forEach(f => { if (!files[f[1]] || !files[f[1]].data) throw new Error(f[0] + ' wajib diunggah.'); });

  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const sh = ss_().getSheetByName(SH_PENDAFTAR);
    const headers = headers_(sh);
    const rows = sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, headers.length).getDisplayValues() : [];
    const H = n => headers.indexOf(n);
    const ta = cfg.pengaturan.tahun_ajaran || '';

    // Cegah dobel: NIK sama, atau nama + tanggal lahir sama, di tahun ajaran yang sama
    const dup = rows.find(r => r[H('Tahun Ajaran')] === ta && (
      (d.nik && r[H('NIK')] === d.nik) ||
      (r[H('Nama Lengkap')].toLowerCase() === d.nama_lengkap.toLowerCase() && r[H('Tanggal Lahir')] === d.tanggal_lahir)));
    if (dup) return { ok: false, message: 'Calon santri ini sudah terdaftar dengan nomor ' + dup[H('Nomor Pendaftaran')] + '. Silakan masuk ke Portal Pendaftar.' };

    const tahun = (ta.match(/\d{4}/) || [new Date().getFullYear()])[0];
    const urut = rows.filter(r => r[H('Tahun Ajaran')] === ta).length + 1;
    const nomor = (cfg.pengaturan.prefix_nomor || 'PSB') + '-' + tahun + '-' + ('000' + urut).slice(-4);

    const folder = getRootFolder_().createFolder(nomor + ' - ' + d.nama_lengkap);
    const links = saveFiles_(folder, files);
    const now = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm:ss');
    const rec = {
      'Timestamp': now, 'Nomor Pendaftaran': nomor, 'Tahun Ajaran': ta, 'Gelombang': gel.nama,
      'Status': 'Menunggu Verifikasi', 'Catatan Panitia': '', 'Jadwal Kedatangan': '', 'Folder Berkas': folder.getUrl(),
    };
    FIELDS.forEach(([h, k]) => rec[h] = d[k] || '');
    FILES.forEach(([h, k]) => rec[h] = links[k] || '');
    sh.appendRow(headers.map(h => rec[h] !== undefined ? String(rec[h]) : ''));
    SpreadsheetApp.flush();
    notifyPanitia_(nomor, gel.nama, d, folder.getUrl());
    return { ok: true, nomor, nama: d.nama_lengkap, program: d.program, gelombang: gel.nama, tahun_ajaran: ta, waktu: now };
  } finally { lock.releaseLock(); }
}

/* =============================== PORTAL =============================== */
function findRow_(no, tgl) {
  no = String(no || '').trim().toUpperCase();
  tgl = String(tgl || '').trim();
  if (!no || !tgl) return null;
  const sh = ss_().getSheetByName(SH_PENDAFTAR);
  if (sh.getLastRow() < 2) return null;
  const headers = headers_(sh);
  const vals = sh.getRange(2, 1, sh.getLastRow() - 1, headers.length).getDisplayValues();
  const iNo = headers.indexOf('Nomor Pendaftaran'), iTgl = headers.indexOf('Tanggal Lahir');
  for (let i = 0; i < vals.length; i++) {
    if (vals[i][iNo].toUpperCase() === no && toYmd_(vals[i][iTgl]) === tgl) return { sh, headers, row: i + 2, v: vals[i] };
  }
  return null;
}

function portal_(no, tgl) {
  const f = findRow_(no, tgl);
  if (!f) return { ok: false, message: 'Nomor pendaftaran atau tanggal lahir tidak cocok.' };
  const H = n => f.v[f.headers.indexOf(n)] || '';
  const cfg = fullConfig_();
  return {
    ok: true,
    nomor: H('Nomor Pendaftaran'), nama: H('Nama Lengkap'), program: H('Pilihan Program'),
    jenis_kelamin: H('Jenis Kelamin'), tempat_lahir: H('Tempat Lahir'), tanggal_lahir: H('Tanggal Lahir'),
    asal_sekolah: H('Asal Sekolah'), nama_ayah: H('Nama Ayah'), nama_ibu: H('Nama Ibu'), wa: H('No. WhatsApp'),
    gelombang: H('Gelombang'), tahun_ajaran: H('Tahun Ajaran'), waktu_daftar: H('Timestamp'),
    status: H('Status') || 'Menunggu Verifikasi', catatan: H('Catatan Panitia'), jadwal_kedatangan: H('Jadwal Kedatangan'),
    pengumuman_umum: cfg.pengaturan.pengumuman_umum || '',
    berkas: FILES.map(([h, k, w]) => ({ key: k, label: h.replace('Berkas ', ''), wajib: w, ada: !!H(h) })),
  };
}

function uploadSusulan_(body) {
  const f = findRow_(body.no, body.tgl);
  if (!f) return { ok: false, message: 'Sesi tidak valid. Silakan masuk ulang.' };
  const status = f.v[f.headers.indexOf('Status')];
  if (['Diterima', 'Tidak Diterima', 'Mengundurkan Diri'].indexOf(status) > -1) return { ok: false, message: 'Pendaftaran sudah final, unggah berkas ditutup.' };
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    const folderUrl = f.v[f.headers.indexOf('Folder Berkas')];
    const m = String(folderUrl).match(/folders\/([\w-]+)/);
    const folder = m ? DriveApp.getFolderById(m[1]) : getRootFolder_();
    const links = saveFiles_(folder, body.files || {});
    const keys = Object.keys(links);
    if (!keys.length) return { ok: false, message: 'Tidak ada berkas yang diunggah.' };
    FILES.forEach(([h, k]) => { if (links[k]) f.sh.getRange(f.row, f.headers.indexOf(h) + 1).setValue(links[k]); });
    if (status === 'Berkas Kurang') f.sh.getRange(f.row, f.headers.indexOf('Status') + 1).setValue('Menunggu Verifikasi');
    SpreadsheetApp.flush();
    return Object.assign(portal_(body.no, body.tgl), { uploaded: keys.length });
  } finally { lock.releaseLock(); }
}

/* =============================== CONFIG =============================== */
function fullConfig_() {
  const ss = ss_();
  const pengaturan = {};
  const p = ss.getSheetByName(SH_PENGATURAN);
  if (p && p.getLastRow() > 1) p.getRange(2, 1, p.getLastRow() - 1, 2).getDisplayValues()
    .forEach(r => { if (r[0]) pengaturan[r[0].trim()] = String(r[1]).trim(); });

  const today = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd');
  const gelombang = [];
  const g = ss.getSheetByName(SH_GELOMBANG);
  if (g && g.getLastRow() > 1) g.getRange(2, 1, g.getLastRow() - 1, 6).getValues().forEach(r => {
    if (!r[0]) return;
    const mulai = toYmd_(r[1]), selesai = toYmd_(r[2]);
    gelombang.push({ nama: String(r[0]), mulai, selesai, biaya: String(r[3]), kuota: String(r[4]), keterangan: String(r[5]),
      status: today < mulai ? 'segera' : (today > selesai ? 'tutup' : 'buka') });
  });

  const program = [];
  const pr = ss.getSheetByName(SH_PROGRAM);
  if (pr && pr.getLastRow() > 1) pr.getRange(2, 1, pr.getLastRow() - 1, 5).getDisplayValues().forEach(r => {
    if (r[0]) program.push({ kode: r[0].trim(), nama: r[1], kategori: r[2], deskripsi: r[3], buka: String(r[4]).toUpperCase() !== 'TIDAK' });
  });
  return { pengaturan, gelombang, program, hari_ini: today };
}

function publicConfig_() {
  const c = fullConfig_();
  delete c.pengaturan.email_panitia;
  delete c.pengaturan.pengumuman_umum;
  return c;
}

/* =============================== ADMIN (dipanggil dari halaman Admin PSB di Odoo) =============================== */
function auth_(token) {
  const cache = CacheService.getScriptCache();
  const fails = Number(cache.get('admin_fails') || 0);
  if (fails >= 10) throw new Error('Terlalu banyak percobaan token salah. Coba lagi 15 menit lagi.');
  const real = PropertiesService.getScriptProperties().getProperty('ADMIN_TOKEN');
  if (!real || String(token || '') !== real) {
    cache.put('admin_fails', String(fails + 1), 900);
    throw new Error('Token admin salah.');
  }
}

function adminInfo_(body) {
  auth_(body.token);
  const props = PropertiesService.getScriptProperties();
  const ss = ss_();
  const cfg = fullConfig_();
  const sh = ss.getSheetByName(SH_PENDAFTAR);
  const headers = headers_(sh);
  const rows = sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, headers.length).getDisplayValues() : [];
  const per = (col) => rows.reduce((o, r) => { const k = r[headers.indexOf(col)] || '-'; o[k] = (o[k] || 0) + 1; return o; }, {});
  const folderId = props.getProperty('FOLDER_ID');
  return {
    ok: true,
    tahun_ajaran: cfg.pengaturan.tahun_ajaran || '',
    pendaftaran_dibuka: String(cfg.pengaturan.pendaftaran_dibuka).toUpperCase() === 'YA',
    spreadsheet_url: ss.getUrl(),
    folder_url: folderId ? 'https://drive.google.com/drive/folders/' + folderId : '',
    total: rows.length,
    per_status: per('Status'),
    per_program: per('Pilihan Program'),
    per_gelombang: per('Gelombang'),
    gelombang: cfg.gelombang,
    usulan_ta_baru: nextTa_(cfg.pengaturan.tahun_ajaran),
    arsip: JSON.parse(props.getProperty('ARSIP') || '[]').slice().reverse(),
  };
}

/** Membuat spreadsheet + folder berkas tahun ajaran baru, menyalin Program/Pengaturan/Gelombang (tanggal +1 tahun). */
function tahunBaru_(body) {
  auth_(body.token);
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const props = PropertiesService.getScriptProperties();
    const old = ss_();
    const cfg = fullConfig_();
    const curTa = cfg.pengaturan.tahun_ajaran || '';
    let ta = String(body.ta || '').trim() || nextTa_(curTa);
    if (!/^\d{4}\/\d{4}$/.test(ta) || Number(ta.slice(5)) !== Number(ta.slice(0, 4)) + 1)
      throw new Error('Format tahun ajaran harus YYYY/YYYY berurutan, contoh 2028/2029.');
    const arsip = JSON.parse(props.getProperty('ARSIP') || '[]');
    if (arsip.some(a => a.ta === ta)) throw new Error('Spreadsheet tahun ajaran ' + ta + ' sudah pernah dibuat.');
    const curStart = Number((curTa.match(/\d{4}/) || [Number(ta.slice(0, 4)) - 1])[0]);
    const shift = Number(ta.slice(0, 4)) - curStart;

    const read = (name, n) => {
      const sh = old.getSheetByName(name);
      return sh && sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, n).getDisplayValues().filter(r => r[0]) : [];
    };
    const swapTa = v => curTa ? String(v).split(curTa).join(ta) : String(v);
    const gel = read(SH_GELOMBANG, 6).map(r => [swapTa(r[0]), shiftYmd_(toYmd_(r[1]), shift), shiftYmd_(toYmd_(r[2]), shift), r[3], r[4], swapTa(r[5])]);
    const prog = read(SH_PROGRAM, 5);
    const peng = read(SH_PENGATURAN, 3).map(r => {
      if (r[0] === 'tahun_ajaran') return [r[0], ta, r[2]];
      if (r[0] === 'pendaftaran_dibuka') return [r[0], body.buka ? 'YA' : 'TIDAK', r[2]];
      if (r[0] === 'pengumuman_umum') return [r[0], '', r[2]];
      return r;
    });

    const parent = getParentFolder_();
    const ss = SpreadsheetApp.create('PSB Zubdatul Asrar ' + ta.replace('/', '-'));
    DriveApp.getFileById(ss.getId()).moveTo(parent);
    initSpreadsheet_(ss, gel.length ? gel : DEFAULT_GELOMBANG, prog.length ? prog : DEFAULT_PROGRAM, peng.length ? peng : DEFAULT_PENGATURAN);
    const folder = parent.createFolder('Berkas PSB ' + ta.replace('/', '-'));

    if (body.tutup_lama !== false) setPengaturan_(old, 'pendaftaran_dibuka', 'TIDAK');
    if (!arsip.some(a => a.ss_id === old.getId()))
      arsip.push({ ta: curTa, ss_id: old.getId(), url: old.getUrl(), folder_id: props.getProperty('FOLDER_ID') || '', dibuat: '' });
    arsip.push({ ta: ta, ss_id: ss.getId(), url: ss.getUrl(), folder_id: folder.getId(), dibuat: now_() });
    props.setProperties({ ACTIVE_SS_ID: ss.getId(), FOLDER_ID: folder.getId(), ARSIP: JSON.stringify(arsip) });

    return Object.assign(adminInfo_(body), { message: 'Tahun ajaran ' + ta + ' berhasil dibuat dan sekarang aktif.' });
  } finally { lock.releaseLock(); }
}

function setBuka_(body) {
  auth_(body.token);
  setPengaturan_(ss_(), 'pendaftaran_dibuka', body.buka ? 'YA' : 'TIDAK');
  return Object.assign(adminInfo_(body), { message: body.buka ? 'Pendaftaran dibuka.' : 'Pendaftaran ditutup.' });
}

function setPengaturan_(ss, key, val) {
  const p = ss.getSheetByName(SH_PENGATURAN);
  if (!p) return;
  const vals = p.getLastRow() > 1 ? p.getRange(2, 1, p.getLastRow() - 1, 1).getDisplayValues() : [];
  const i = vals.findIndex(r => r[0] === key);
  if (i > -1) p.getRange(i + 2, 2).setValue(val); else p.appendRow([key, val, '']);
}

function nextTa_(ta) {
  const m = String(ta || '').match(/(\d{4})\D+(\d{4})/);
  return m ? (Number(m[1]) + 1) + '/' + (Number(m[2]) + 1) : '';
}

function shiftYmd_(ymd, years) {
  const m = String(ymd).match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (!m || !years) return ymd;
  const y = Number(m[1]) + years;
  let d = m[3];
  if (m[2] === '02' && d === '29' && !((y % 4 === 0 && y % 100 !== 0) || y % 400 === 0)) d = '28';
  return y + '-' + m[2] + '-' + d;
}

/* =============================== UTIL =============================== */
function saveFiles_(folder, files) {
  const out = {};
  FILES.forEach(([label, key]) => {
    const f = files[key];
    if (!f || !f.data) return;
    if (ALLOWED_MIME.indexOf(f.mimeType) < 0) throw new Error('Format ' + label + ' harus JPG, PNG, atau PDF.');
    const bytes = Utilities.base64Decode(f.data);
    if (bytes.length > MAX_FILE_BYTES) throw new Error(label + ' melebihi 2 MB.');
    const ext = { 'image/jpeg': 'jpg', 'image/png': 'png', 'image/webp': 'webp', 'application/pdf': 'pdf' }[f.mimeType];
    const name = label.replace('Berkas ', '').replace(/[^\w ]/g, '') + ' ' + Utilities.formatDate(new Date(), TZ, 'yyyyMMdd-HHmmss') + '.' + ext;
    out[key] = folder.createFile(Utilities.newBlob(bytes, f.mimeType, name)).getUrl();
  });
  return out;
}

function notifyPanitia_(nomor, gel, d, folderUrl) {
  const email = fullConfig_().pengaturan.email_panitia;
  if (!email) return;
  try {
    MailApp.sendEmail(email, '[PSB] Pendaftar baru ' + nomor + ' - ' + d.nama_lengkap,
      'Nomor: ' + nomor + '\nGelombang: ' + gel + '\nProgram: ' + d.program + '\nNama: ' + d.nama_lengkap +
      '\nAsal: ' + d.kabupaten + ', ' + d.provinsi + '\nWhatsApp: ' + d.wa + '\nBerkas: ' + folderUrl +
      '\n\nSpreadsheet: ' + ss_().getUrl());
  } catch (err) { Logger.log('Email gagal: ' + err.message); }
}

function ss_() {
  const id = PropertiesService.getScriptProperties().getProperty('ACTIVE_SS_ID');
  return id ? SpreadsheetApp.openById(id) : SpreadsheetApp.getActive();
}

function getParentFolder_() {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('PARENT_FOLDER_ID');
  if (id) { try { return DriveApp.getFolderById(id); } catch (e) {} }
  const f = DriveApp.createFolder('PSB Zubdatul Asrar');
  props.setProperty('PARENT_FOLDER_ID', f.getId());
  return f;
}

function getRootFolder_() { // folder berkas tahun ajaran aktif
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('FOLDER_ID');
  if (id) { try { return DriveApp.getFolderById(id); } catch (e) {} }
  const f = getParentFolder_().createFolder('Berkas PSB');
  props.setProperty('FOLDER_ID', f.getId());
  return f;
}

function now_() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm:ss'); }

function headers_(sh) { return sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(String); }

function sanitize_(obj) {
  const out = {};
  FIELDS.forEach(([, k]) => {
    let v = obj[k] == null ? '' : String(obj[k]).trim().slice(0, 300);
    if (/^[=+\-@]/.test(v)) v = "'" + v; // cegah formula injection
    out[k] = v;
  });
  ['nik', 'no_kk', 'nisn'].forEach(k => out[k] = out[k].replace(/\D/g, ''));
  let wa = out.wa.replace(/\D/g, '');
  if (wa.startsWith('0')) wa = '62' + wa.slice(1);
  if (wa.startsWith('8')) wa = '62' + wa;
  out.wa = wa;
  return out;
}

function toYmd_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, TZ, 'yyyy-MM-dd');
  const s = String(v || '').trim();
  const m = s.match(/^(\d{1,2})[\/\-](\d{1,2})[\/\-](\d{4})$/);
  return m ? m[3] + '-' + ('0' + m[2]).slice(-2) + '-' + ('0' + m[1]).slice(-2) : s;
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
