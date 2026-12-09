// =====================================================================
// WEBSITE KELAS 5B – Apps Script (siswa / orang tua + guru)
// Pasang: Ekstensi > Apps Script > hapus isi lama > tempel > Simpan
//         > Terapkan > Penerapan baru > Aplikasi web
//         (Jalankan sebagai: Saya | Yang memiliki akses: Siapa saja)
//
// Tab dibaca : Pengaturan, Jadwal, Pengumuman, Data Siswa, Catatan Perilaku, Misi Kelas,
//              Nilai SAS, Nilai Ulangan Harian 5B, Keaktifan siswa,
//              Extra Kurikuler, Login Harian, Jurnal Siswa, Target Siswa, Izin, Pengingat
// Tab ditulis: Login Harian, Jurnal Siswa, Target Siswa, Izin (siswa);
//              PR, Pengumuman, Catatan Perilaku, Data Siswa, Misi Kelas,
//              Pengingat, Tindak Lanjut, Log Guru (guru)
// GURU: Project Settings > Script Properties > tambah GURU_PASSWORD = kata sandi Mang.
// TUGAS MINGGUAN (AI): Script Properties > GEMINI_KEY = kunci dari aistudio.google.com
//         (opsional GEMINI_MODEL, bawaan gemini-3.5-flash-lite).
//         Tab Tugas & Tugas Jawaban dibuat otomatis. Tes dulu dengan fungsi cobaGemini.
// SUPER ADMIN (menu Admin guru): kunci fitur/nilai disimpan di Script Properties ADMIN (otomatis).
//         Tab baru dibuat otomatis: XP Manual, Aktivitas Siswa.
// Tab Jurnal & Disiplin lama TIDAK pernah dibaca.
// =====================================================================

var TZ = 'Asia/Makassar';
var SESI_DETIK = 7200, MAKS_GAGAL = 5, KUNCI_DETIK = 900;
var XP = { keaktifan: 10, hadir: 5, positif: 20, jurnal: 10, login: 5, ingat: 1 };
var TUGAS_XP = { 1: 10, 2: 20, 3: 30 }; // XP maksimal tugas menurut tingkat (bintang) dari AI
var TUGAS_HARI = 7;                     // lama tugas bisa dikerjakan sejak diterbitkan
var PERAN = ['Pelaku', 'Korban', 'Saksi', 'Terlibat', 'Positif', 'Terlambat', 'Lupa tugas/perlengkapan', 'Perlu perhatian khusus', 'Prestasi'];
var KATEGORI_INGAT = ['Tugas', 'Perlengkapan', 'Ulangan', 'Kegiatan', 'Iuran', 'Lainnya'];
var XP_PER_LEVEL = 100;
var GELAR = ['Pemula', 'Pejuang', 'Penjelajah', 'Bintang', 'Juara', 'Legenda'];
var MIN_HURUF_JURNAL = 20;
// Pengali skala nilai ulangan (mapel|bab, huruf kecil). Matematika Bab 4 = skor dari 20.
var SKALA_ULANGAN = { 'matematika|bab 4': 5 };

// ---------------------------------------------------------------- util
function norm_(s) {
  return String(s == null ? '' : s).normalize('NFD').replace(/[̀-ͯ]/g, '')
    .toLowerCase().replace(/[^a-z0-9 ]/g, ' ').replace(/\s+/g, ' ').trim();
}
function angka_(v) {
  if (v === '' || v === null || v === undefined || v === true || v === false) return null;
  var n = parseFloat(String(v).replace(',', '.'));
  return isNaN(n) ? null : Math.round(n * 100) / 100;
}
function tgl_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, TZ, 'yyyy-MM-dd');
  var s = String(v == null ? '' : v).trim(), m;
  if ((m = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/))) return m[1] + '-' + ('0' + m[2]).slice(-2) + '-' + ('0' + m[3]).slice(-2);
  if ((m = s.match(/^(\d{1,2})[\/\-.](\d{1,2})[\/\-.](\d{4})/))) return m[3] + '-' + ('0' + m[2]).slice(-2) + '-' + ('0' + m[1]).slice(-2);
  return '';
}
function bersih_(s, maks) {
  s = String(s == null ? '' : s).trim().slice(0, maks || 500);
  return /^[=+\-@]/.test(s) ? "'" + s : s;
}
function hariIni_() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd'); }
function hariSekolah_(tglStr) { // Senin-Jumat
  var d = new Date(tglStr + 'T12:00:00Z').getUTCDay();
  return d >= 1 && d <= 5;
}
function geser_(tglStr, hari) {
  var d = new Date(tglStr + 'T12:00:00Z'); d.setUTCDate(d.getUTCDate() + hari);
  return d.toISOString().slice(0, 10);
}
function hariSekolahSebelum_(tglStr) {
  var t = geser_(tglStr, -1);
  while (!hariSekolah_(t)) t = geser_(t, -1);
  return t;
}
function hariSekolahSesudah_(tglStr) {
  var t = geser_(tglStr, 1);
  while (!hariSekolah_(t)) t = geser_(t, 1);
  return t;
}
function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

var _tab = {};
function tab_(nama) {
  if (!_tab[nama]) {
    var sh = SpreadsheetApp.getActive().getSheetByName(nama);
    _tab[nama] = sh ? sh.getDataRange().getValues() : [];
  }
  return _tab[nama];
}
function sheetAda_(nama, head) {
  var ss = SpreadsheetApp.getActive(), sh = ss.getSheetByName(nama);
  if (!sh) { sh = ss.insertSheet(nama); sh.appendRow(head); }
  return sh;
}
function tulis_(fn) {
  var lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try { return fn(); } finally { lock.releaseLock(); }
}

// ---------------------------------------------------------------- sesi
function buatSesi_(no, guru, pratinjau) {
  var token = Utilities.getUuid() + Utilities.getUuid().slice(0, 8);
  CacheService.getScriptCache().put('s_' + token, JSON.stringify(guru ? { guru: true } : (pratinjau ? { no: no, pratinjau: true } : { no: no })), SESI_DETIK);
  return token;
}
function sesi_(token) {
  if (!token) return null;
  var v = CacheService.getScriptCache().get('s_' + String(token).slice(0, 80));
  return v ? JSON.parse(v) : null;
}
function terkunci_(k) { return parseInt(CacheService.getScriptCache().get(k) || '0', 10) >= MAKS_GAGAL; }
function gagal_(k) {
  var c = CacheService.getScriptCache(), n = parseInt(c.get(k) || '0', 10);
  c.put(k, String(n + 1), KUNCI_DETIK);
}

// ---------------------------------------------------------------- router
function doGet() { return out_({ ok: true, pesan: 'API Kelas 5B' }); }

function doPost(e) {
  var p;
  try { p = JSON.parse(e.postData.contents); } catch (x) { return out_({ ok: false, pesan: 'Permintaan tidak valid.' }); }
  try {
    if (p.aksi === 'masuk') return out_(masuk_(p));
    if (p.aksi === 'masuk_guru') return out_(masukGuru_(p));
    if (p.aksi === 'pengaturan') return out_({ ok: true, pengaturan: pengaturan_() });
    var s = sesi_(p.token);
    if (!s) return out_({ ok: false, kadaluarsa: true, pesan: 'Sesi habis. Silakan masuk lagi.' });
    var adaG = String(p.aksi).indexOf('g_') === 0;
    if (adaG !== !!s.guru && p.aksi !== 'keluar') return out_({ ok: false, pesan: 'Aksi tidak tersedia.' });
    if (adaG) return out_(guruRouter_(p));
    // Mode guru (guru masuk sebagai siswa): tidak ada yang ditulis ke Sheet dan XP tidak bertambah.
    var pv = s.pratinjau ? String(p.token).slice(0, 80) : '';
    if (pv && ['ingat_kirim', 'jurnal_simpan', 'target_baru', 'target_nilai', 'izin_kirim'].indexOf(p.aksi) >= 0)
      return out_({ ok: false, pesan: '👀 Mode guru: tidak disimpan dan tidak menambah XP siswa.' });
    var fit = AKSI_FITUR[p.aksi];
    if (fit && kunciSiswa_(s.no).indexOf(fit) >= 0) return out_({ ok: false, terkunci: true, pesan: '🔒 ' + FITUR[fit] + ' sedang dikunci Pak Guru.' });
    switch (p.aksi) {
      case 'keluar': CacheService.getScriptCache().remove('s_' + p.token); return out_({ ok: true });
      case 'beranda': return out_({ ok: true, info: info_(), misi: misi_(), kategori: KATEGORI_INGAT, ambang: pengaturan_().ambang, paksa: paksaUntuk_(s.no, pv) });
      case 'profil': return out_(profilSiswa_(s.no));
      case 'paksa_baca': if (!pv) tulis_(function () { paksaBaca_(s.no, p.id); }); return out_({ ok: true });
      case 'ingat_kirim': return out_(tulis_(function () { return ingatKirim_(s.no, p); }));
      case 'jurnal_simpan': return out_(tulis_(function () { return jurnalSimpan_(s.no, p); }));
      case 'target_baru': return out_(tulis_(function () { return targetBaru_(s.no, p); }));
      case 'target_nilai': return out_(tulis_(function () { return targetNilai_(s.no, p); }));
      case 'izin_kirim': return out_(tulis_(function () { return izinKirim_(s.no, p); }));
      case 't_list': return out_(tList_(s.no, pv));
      case 't_buka': return out_(tBuka_(s.no, p, pv));
      case 't_jawab': return out_(pv ? tJawab_(s.no, p, pv) : tulis_(function () { return tJawab_(s.no, p); }));
    }
    return out_({ ok: false, pesan: 'Aksi tidak tersedia.' });
  } catch (err) {
    return out_({ ok: false, pesan: 'Terjadi kesalahan di server.' });
  }
}

// ---------------------------------------------------------------- login
// Data Siswa: No | Nama | Panggilan | Tanggal Lahir | Target Minggu Ini | Target Tercapai | Kata Guru
function dataSiswa_() {
  var d = tab_('Data Siswa'), hasil = [];
  for (var i = 1; i < d.length; i++) {
    var no = parseInt(d[i][0], 10);
    if (!no || !d[i][1]) continue;
    hasil.push({ baris: i + 1, no: no, nama: String(d[i][1]).trim(), panggilan: String(d[i][2] || '').trim(),
      lahir: tgl_(d[i][3]), targetGuru: String(d[i][4] || '').trim(), tercapaiGuru: String(d[i][5] || '').trim(),
      kata: String(d[i][6] || '').trim() });
  }
  return hasil;
}

function masuk_(p) {
  var cari = norm_(p.nama), lahir = tgl_(p.lahir);
  if (cari.split(' ').length < 2 || !lahir) return { ok: false, pesan: 'Isi nama lengkap dan tanggal lahir.' };
  var kunci = 'gagal_' + cari.replace(/ /g, '_').slice(0, 80);
  if (terkunci_(kunci)) return { ok: false, pesan: 'Terlalu banyak percobaan. Coba lagi 15 menit lagi.' };
  var daftar = dataSiswa_();
  for (var i = 0; i < daftar.length; i++) {
    if (norm_(daftar[i].nama) === cari && daftar[i].lahir === lahir) {
      CacheService.getScriptCache().remove(kunci);
      var xpBaru = tulis_(function () { aktivitas_(daftar[i].no, 'Login'); return catatLogin_(daftar[i].no); });
      return { ok: true, token: buatSesi_(daftar[i].no), nama: daftar[i].nama, xpBaru: xpBaru };
    }
  }
  gagal_(kunci);
  return { ok: false, pesan: 'Nama atau tanggal lahir tidak cocok.' };
}

// XP login: sekali per hari sekolah (Senin-Jumat)
function catatLogin_(no) {
  var hari = hariIni_();
  if (!hariSekolah_(hari)) return 0;
  var sh = sheetAda_('Login Harian', ['No Absen', 'Tanggal']);
  var d = sh.getDataRange().getValues();
  for (var i = d.length - 1; i >= 1 && i >= d.length - 400; i--) {
    if (parseInt(d[i][0], 10) === no && tgl_(d[i][1]) === hari) return 0;
  }
  sh.appendRow([no, hari]);
  return XP.login;
}

// ---------------------------------------------------------------- data gabungan
function setTanggal_(arr) { var o = {}; arr.forEach(function (t) { if (t) o[t] = true; }); return o; }

function rentetan_(setTgl) { // streak hari sekolah beruntun yang masih berjalan
  var hari = hariIni_(), c = hariSekolah_(hari) ? hari : hariSekolahSebelum_(hari);
  if (!setTgl[c]) c = hariSekolahSebelum_(c); // hari ini belum, jangan putus dulu
  var n = 0;
  while (setTgl[c]) { n++; c = hariSekolahSebelum_(c); }
  return n;
}
function rentetanTerbaik_(setTgl) {
  var tgl = Object.keys(setTgl).filter(hariSekolah_).sort(), best = 0, cur = 0, prev = null;
  tgl.forEach(function (t) {
    cur = (prev && hariSekolahSesudah_(prev) === t) ? cur + 1 : 1;
    if (cur > best) best = cur;
    prev = t;
  });
  return best;
}

var _muat = null;
function muat_() {
  if (_muat) return _muat;
  var m = { aktif: {}, hadir: {}, perilaku: {}, ekskul: {}, sas: {}, ulangan: {}, login: {}, jurnal: {}, jurnalSemua: {}, target: {} };

  // Keaktifan siswa
  var k = tab_('Keaktifan siswa');
  if (k.length) {
    for (var c = 4; c < k[0].length; c++) {
      var key = norm_(k[0][c]); if (!key) continue;
      var total = 0, perMapel = {}, hadir = 0, jml = 0;
      for (var r = 1; r < k.length; r++) {
        var mapel = String(k[r][2] || '').trim(); if (!mapel) continue;
        var v = angka_(k[r][c]);
        if (/^kehadiran$/i.test(mapel)) { if (k[r][c] !== '' && k[r][c] !== null) { jml++; if (v >= 1) hadir++; } }
        else if (v > 0) { total += v; perMapel[mapel] = (perMapel[mapel] || 0) + v; }
      }
      m.aktif[key] = { total: total, perMapel: perMapel };
      m.hadir[key] = { hadir: hadir, total: jml };
    }
  }

  // Catatan Perilaku
  var cp = tab_('Catatan Perilaku');
  for (var r3 = 1; r3 < cp.length; r3++) {
    var no3 = parseInt(cp[r3][1], 10); if (!no3) continue;
    var o = m.perilaku[no3] || (m.perilaku[no3] = { positif: 0, bina: 0, perhatian: 0 });
    var jn = norm_(cp[r3][3]);
    if (/^pos/.test(jn) || jn === 'prestasi') o.positif++;
    else if (jn === 'pelaku' || jn === 'pembinaan') o.bina++;
    else if (jn === 'perlu perhatian khusus') o.perhatian++;
  }

  // Extra Kurikuler
  var ek = tab_('Extra Kurikuler');
  for (var r4 = 1; r4 < ek.length; r4++) {
    var n4 = norm_(ek[r4][1]); if (!n4) continue;
    m.ekskul[n4] = [ek[r4][2], ek[r4][3], ek[r4][4]].map(function (x) { return String(x || '').trim(); }).filter(Boolean);
  }

  // Nilai SAS
  var s = tab_('Nilai SAS');
  if (s.length) {
    var head = s[0], kn = head.indexOf('Nama'), mk = [];
    for (var c5 = kn + 1; c5 < head.length; c5++) if (String(head[c5]).trim() !== '') mk.push({ kol: c5, nama: String(head[c5]).trim() });
    for (var r5 = 1; r5 < s.length; r5++) {
      var n5 = norm_(s[r5][kn]); if (!n5) continue;
      var nilai = mk.map(function (mm) { return { mapel: mm.nama, nilai: angka_(s[r5][mm.kol]) }; });
      var isi = nilai.filter(function (x) { return x.nilai !== null; });
      m.sas[n5] = { nilai: nilai, rata: isi.length ? Math.round(isi.reduce(function (a, x) { return a + x.nilai; }, 0) / isi.length * 10) / 10 : null };
    }
  }

  // Ulangan harian: baris 1 = mapel (sel gabungan), baris 2 = Bab. Kolom tanpa label Bab dilewati.
  var u = tab_('Nilai Ulangan Harian 5B');
  if (u.length > 2) {
    var kolU = [], mapelAktif = '';
    for (var c6 = 2; c6 < u[0].length; c6++) {
      if (String(u[0][c6]).trim() !== '') mapelAktif = String(u[0][c6]).trim();
      var bab = String(u[1][c6] || '').trim();
      if (mapelAktif && bab) kolU.push({ kol: c6, mapel: mapelAktif, bab: bab,
        skala: SKALA_ULANGAN[norm_(mapelAktif) + '|' + norm_(bab)] || 1 });
    }
    for (var r6 = 2; r6 < u.length; r6++) {
      var n6 = norm_(u[r6][1]); if (!n6) continue;
      var per = {}, urut = [];
      kolU.forEach(function (ku) {
        var v = angka_(u[r6][ku.kol]);
        if (!per[ku.mapel]) { per[ku.mapel] = []; urut.push(ku.mapel); }
        per[ku.mapel].push({ label: ku.bab, nilai: v === null ? null : Math.min(100, Math.round(v * ku.skala * 10) / 10) });
      });
      m.ulangan[n6] = urut.map(function (mp) { return { mapel: mp, titik: per[mp] }; })
        .filter(function (x) { return x.titik.some(function (q) { return q.nilai !== null; }); });
    }
  }

  // Login Harian
  var lg = tab_('Login Harian'), tmpL = {};
  for (var r7 = 1; r7 < lg.length; r7++) {
    var n7 = parseInt(lg[r7][0], 10), t7 = tgl_(lg[r7][1]); if (!n7 || !t7) continue;
    (tmpL[n7] || (tmpL[n7] = {}))[t7] = true;
  }
  m.login = tmpL;

  // Jurnal Siswa: Tanggal | No | Nama | Materi | Disukai | Kurang Disukai | Saran | Dibaca
  var js = tab_('Jurnal Siswa'), tmpJ = {};
  for (var r8 = 1; r8 < js.length; r8++) {
    var n8 = parseInt(js[r8][1], 10), t8 = tgl_(js[r8][0]); if (!n8 || !t8) continue;
    (m.jurnalSemua[n8] || (m.jurnalSemua[n8] = [])).push({ baris: r8 + 1, tanggal: t8, materi: String(js[r8][3] || ''), suka: String(js[r8][4] || ''), tidak: String(js[r8][5] || ''), saran: String(js[r8][6] || ''), dibaca: String(js[r8][7] || '').trim() });
    if (hariSekolah_(t8) && String(js[r8][3] || '').trim().length >= MIN_HURUF_JURNAL) (tmpJ[n8] || (tmpJ[n8] = {}))[t8] = true;
  }
  m.jurnal = tmpJ;

  // Target Siswa: Tanggal | No | Target | Tercapai  (ambil yang terbaru)
  var ts = tab_('Target Siswa');
  for (var r9 = 1; r9 < ts.length; r9++) {
    var n9 = parseInt(ts[r9][1], 10); if (!n9) continue;
    m.target[n9] = { baris: r9 + 1, tanggal: tgl_(ts[r9][0]), teks: String(ts[r9][2] || ''), tercapai: String(ts[r9][3] || '') };
  }
  // Pengingat dari siswa: jika sudah jadi pengumuman, sebanyak 'ambang' pengirim pertama dapat XP
  m.ingat = {};
  var amb = pengaturan_().ambang;
  klasterIngat_().forEach(function (c) {
    if (c.nos.length >= amb) c.nos.slice(0, amb).forEach(function (no) { m.ingat[no] = (m.ingat[no] || 0) + 1; });
  });
  // Tugas mingguan
  m.tugas = tugasXp_();
  // XP manual dari guru (bonus/potongan): Tanggal | No | Nama | XP | Alasan
  m.xpManual = {}; m.xpManualList = {};
  var xm = tab_('XP Manual');
  for (var r10 = 1; r10 < xm.length; r10++) {
    var n10 = parseInt(xm[r10][1], 10), v10 = parseInt(xm[r10][3], 10); if (!n10 || isNaN(v10)) continue;
    m.xpManual[n10] = (m.xpManual[n10] || 0) + v10;
    (m.xpManualList[n10] || (m.xpManualList[n10] = [])).push({ tanggal: tgl_(xm[r10][0]), xp: v10, alasan: String(xm[r10][4] || '') });
  }
  _muat = m;
  return m;
}

// ---------------------------------------------------------------- profil
function lencana_(a) {
  function tingkat(v, b) { var t = 0; for (var i = 0; i < b.length; i++) if (v >= b[i]) t = i + 1; return t; }
  var nm = ['', 'Perunggu', 'Perak', 'Emas'], L = [];
  function tambah(id, ikon, judul, t, cara) { L.push({ id: id, ikon: ikon, judul: judul, tingkat: nm[t] || (t ? 'Aktif' : ''), dapat: t > 0, cara: cara }); }
  tambah('aktif', '🙋', 'Aktif Belajar', tingkat(a.aktif, [5, 15, 30]), 'Poin keaktifan: 5 / 15 / 30');
  tambah('prilaku', '🌟', 'Bintang Perilaku', tingkat(a.positif, [1, 3, 5]), 'Catatan perilaku positif: 1 / 3 / 5');
  tambah('hadir', '📅', 'Hadir Setia', (a.totalHadir >= 3 && a.hadir === a.totalHadir) ? 1 : 0, 'Hadir di semua pencatatan (minimal 3)');
  tambah('nilai', '🏅', 'Nilai Tinggi', (a.rata !== null && a.rata >= 85) ? 1 : 0, 'Rata-rata nilai SAS 85 ke atas');
  tambah('cek', '🔑', 'Rajin Cek', tingkat(a.loginTerbaik, [3, 7, 14]), 'Login hari sekolah beruntun: 3 / 7 / 14');
  tambah('suara', '🗣️', 'Suara Kelas', tingkat(a.hariJurnal, [3, 7, 14]), 'Hari menulis jurnal: 3 / 7 / 14');
  return L;
}

function profil_(no) {
  var s = dataSiswa_().filter(function (x) { return x.no === no; })[0];
  if (!s) return { ok: false, pesan: 'Data siswa tidak ditemukan.' };
  var m = muat_(), kp = norm_(s.panggilan), kn = norm_(s.nama), hari = hariIni_();
  var ak = m.aktif[kp] || { total: 0, perMapel: {} }, hd = m.hadir[kp] || { hadir: 0, total: 0 };
  var pl = m.perilaku[no] || { positif: 0, bina: 0, perhatian: 0 };
  var sas = m.sas[kn] || { nilai: [], rata: null };
  var lg = m.login[no] || {}, jr = m.jurnal[no] || {};
  var hariLogin = Object.keys(lg).filter(hariSekolah_).length, hariJurnal = Object.keys(jr).length;
  var rinci = { keaktifan: ak.total * XP.keaktifan, ingat: (m.ingat[no] || 0) * XP.ingat, hadir: hd.hadir * XP.hadir,
    positif: pl.positif * XP.positif, jurnal: hariJurnal * XP.jurnal, login: hariLogin * XP.login,
    tugas: m.tugas[no] || 0, guru: m.xpManual[no] || 0 };
  var xp = 0; for (var q in rinci) xp += rinci[q];
  xp = Math.max(0, xp);
  var level = Math.floor(xp / XP_PER_LEVEL) + 1;
  var a = { aktif: ak.total, positif: pl.positif, hadir: hd.hadir, totalHadir: hd.total, rata: sas.rata,
    loginTerbaik: rentetanTerbaik_(lg), hariJurnal: hariJurnal };
  var riwayat = (m.jurnalSemua[no] || []).slice(-7).reverse();
  var hariIniJ = riwayat.filter(function (x) { return x.tanggal === hari; })[0] || null;
  var t = m.target[no] || null;
  return { ok: true, profil: {
    nama: s.nama, panggilan: s.panggilan || s.nama.split(' ')[0], no: no, xp: xp, level: level, gelar: GELAR[Math.min(level - 1, GELAR.length - 1)],
    xpLevel: xp % XP_PER_LEVEL, xpPerLevel: XP_PER_LEVEL, xpRinci: rinci, xpAturan: XP, xpTugas: TUGAS_XP,
    hadir: hd, aktif: ak, positif: pl.positif, pembinaan: pl.bina, perhatian: pl.perhatian || 0,
    ekskul: m.ekskul[kn] || [], nilai: sas.nilai, rata: sas.rata, ulangan: m.ulangan[kn] || [],
    lencana: lencana_(a), rentetanLogin: rentetan_(lg), rentetanJurnal: rentetan_(jr),
    targetGuru: s.targetGuru, tercapaiGuru: s.tercapaiGuru, kata: s.kata,
    targetSaya: t ? { teks: t.teks, tercapai: t.tercapai, tanggal: t.tanggal } : null,
    jurnalHariIni: hariIniJ, jurnalRiwayat: riwayat.map(function (x) { return { tanggal: x.tanggal, materi: x.materi, suka: x.suka, tidak: x.tidak, saran: x.saran }; }),
    hariSekolah: hariSekolah_(hari), xpGuru: (m.xpManualList[no] || []).slice(-5).reverse()
  } };
}

// ---------------------------------------------------------------- info umum
function info_() {
  var jadwal = [], j = tab_('Jadwal');
  for (var i = 1; i < j.length; i++) if (j[i][0] && j[i][3])
    jadwal.push({ hari: String(j[i][0]).trim(), waktu: String(j[i][1]).trim(), durasi: String(j[i][2]).trim(), kegiatan: String(j[i][3]).trim() });
  var inf = [], g = tab_('Pengumuman');
  for (var b = 1; b < g.length; b++) if (g[b][1] || g[b][2])
    inf.push({ tanggal: tgl_(g[b][0]), judul: String(g[b][1]).trim(), isi: String(g[b][2]).trim() });
  inf.sort(function (x, y) { return x.tanggal < y.tanggal ? 1 : -1; });
  return { jadwal: jadwal, pengumuman: inf.slice(0, 20) };
}

// Misi Kelas: Judul | Target | Progres | Hadiah Kelas | Aktif (Ya/Tidak)
function misi_() {
  var d = tab_('Misi Kelas'), hasil = [];
  for (var i = 1; i < d.length; i++) {
    if (!d[i][0] || !/^ya/i.test(String(d[i][4]).trim())) continue;
    var target = angka_(d[i][1]) || 0, progres = angka_(d[i][2]) || 0;
    hasil.push({ judul: String(d[i][0]).trim(), target: target, progres: Math.min(progres, target || progres),
      hadiah: String(d[i][3] || '').trim(), selesai: target > 0 && progres >= target });
  }
  return hasil;
}

// ---------------------------------------------------------------- tulis (siswa)
function namaDari_(no) {
  var s = dataSiswa_().filter(function (x) { return x.no === no; })[0];
  return s ? s.nama : '';
}

function jurnalSimpan_(no, p) {
  var f = { materi: bersih_(p.materi, 600), suka: bersih_(p.suka, 600), tidak: bersih_(p.tidak, 600), saran: bersih_(p.saran, 600) };
  if (!f.materi && !f.suka && !f.tidak && !f.saran) return { ok: false, pesan: 'Isi minimal satu bagian jurnal.' };
  var hari = hariIni_();
  var sh = sheetAda_('Jurnal Siswa', ['Tanggal', 'No Absen', 'Nama', 'Materi Diingat', 'Yang Disukai', 'Yang Kurang Disukai', 'Saran/Kritik', 'Sudah Dibaca']);
  var d = sh.getDataRange().getValues(), baris = 0;
  for (var i = d.length - 1; i >= 1 && i >= d.length - 300; i--) {
    if (parseInt(d[i][1], 10) === no && tgl_(d[i][0]) === hari) { baris = i + 1; break; }
  }
  var sebelum = baris ? String(d[baris - 1][3] || '').trim().length >= MIN_HURUF_JURNAL : false;
  if (baris) sh.getRange(baris, 4, 1, 4).setValues([[f.materi, f.suka, f.tidak, f.saran]]);
  else sh.appendRow([hari, no, namaDari_(no), f.materi, f.suka, f.tidak, f.saran, '']);
  aktivitas_(no, baris ? 'Memperbarui jurnal' : 'Menulis jurnal');
  var layak = f.materi.length >= MIN_HURUF_JURNAL && hariSekolah_(hari);
  var pesan = layak ? (sebelum ? 'Jurnal diperbarui. XP hari ini sudah kamu dapat.' : 'Jurnal tersimpan! +' + XP.jurnal + ' XP')
    : (f.materi.length < MIN_HURUF_JURNAL ? 'Jurnal tersimpan. Tulis materi minimal ' + MIN_HURUF_JURNAL + ' huruf untuk dapat XP.'
      : 'Jurnal tersimpan. XP hanya untuk hari sekolah (Senin-Jumat).');
  return { ok: true, pesan: pesan, xpBaru: (layak && !sebelum) ? XP.jurnal : 0 };
}

function targetBaru_(no, p) {
  var teks = bersih_(p.teks, 200);
  if (teks.length < 5) return { ok: false, pesan: 'Tulis targetmu (minimal 5 huruf).' };
  var sh = sheetAda_('Target Siswa', ['Tanggal', 'No Absen', 'Target', 'Tercapai']);
  sh.appendRow([hariIni_(), no, teks, '']);
  aktivitas_(no, 'Membuat target: ' + teks);
  return { ok: true, pesan: 'Target tersimpan. Semangat!' };
}

function targetNilai_(no, p) {
  var tercapai = ['Ya', 'Belum'].indexOf(p.tercapai) >= 0 ? p.tercapai : '';
  var sh = sheetAda_('Target Siswa', ['Tanggal', 'No Absen', 'Target', 'Tercapai']);
  var d = sh.getDataRange().getValues();
  for (var i = d.length - 1; i >= 1; i--) {
    if (parseInt(d[i][1], 10) === no) { sh.getRange(i + 1, 4).setValue(tercapai); return { ok: true, pesan: 'Tersimpan.' }; }
  }
  return { ok: false, pesan: 'Belum ada target.' };
}

function izinKirim_(no, p) {
  var jenis = p.jenis === 'Sakit' ? 'Sakit' : (p.jenis === 'Izin' ? 'Izin' : '');
  if (!jenis) return { ok: false, pesan: 'Pilih Sakit atau Izin.' };
  var ket = bersih_(p.ket, 300);
  if (ket.length < 5) return { ok: false, pesan: 'Tulis keterangan singkat.' };
  var untuk = tgl_(p.tanggal) || hariIni_();
  var sh = sheetAda_('Izin', ['Tanggal', 'No Absen', 'Nama', 'Jenis', 'Keterangan', 'Diproses']);
  var d = sh.getDataRange().getValues(), hari = hariIni_(), n = 0;
  for (var i = d.length - 1; i >= 1 && i >= d.length - 200; i--) if (parseInt(d[i][1], 10) === no && tgl_(d[i][0]) === hari) n++;
  if (n >= 3) return { ok: false, pesan: 'Batas kiriman izin hari ini sudah tercapai.' };
  sh.appendRow([hari, no, namaDari_(no), jenis, '[Untuk ' + untuk + '] ' + ket, '']);
  aktivitas_(no, 'Mengirim ' + jenis.toLowerCase() + ' untuk ' + untuk);
  return { ok: true, pesan: 'Izin terkirim ke wali kelas.' };
}

// =====================================================================
// GURU
// =====================================================================
function masukGuru_(p) {
  var kunci = 'gagal_guru';
  if (terkunci_(kunci)) return { ok: false, pesan: 'Terlalu banyak percobaan. Coba lagi 15 menit lagi.' };
  var pw = PropertiesService.getScriptProperties().getProperty('GURU_PASSWORD');
  if (!pw) return { ok: false, pesan: 'Kata sandi guru belum diatur di Apps Script (Script Properties).' };
  if (String(p.sandi || '') !== pw) { gagal_(kunci); return { ok: false, pesan: 'Kata sandi salah.' }; }
  CacheService.getScriptCache().remove(kunci);
  ensurePengaturan_();
  return { ok: true, token: buatSesi_(0, true) };
}

// Guru masuk sebagai siswa (mode guru): tanpa XP login, tanpa catatan login.
function gSebagai_(p) {
  var no = parseInt(p.no, 10), s = dataSiswa_().filter(function (x) { return x.no === no; })[0];
  if (!s) return { ok: false, pesan: 'Siswa tidak ditemukan.' };
  return { ok: true, token: buatSesi_(no, false, true), nama: s.nama, panggilan: s.panggilan || s.nama.split(' ')[0] };
}

function logGuru_(aksi, detail) {
  var sh = sheetAda_('Log Guru', ['Waktu', 'Aksi', 'Detail']);
  sh.appendRow([Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm'), aksi, bersih_(detail, 300)]);
}

function guruRouter_(p) {
  switch (p.aksi) {
    case 'g_ringkasan': return gRingkasan_();
    case 'g_jurnal': return gJurnal_();
    case 'g_jurnal_baca': return tulis_(function () { return gJurnalBaca_(p); });
    case 'g_izin': return gIzin_();
    case 'g_izin_proses': return tulis_(function () { return gIzinProses_(p); });
    case 'g_aktif': return gAktif_();
    case 'g_aktif_simpan': return tulis_(function () { return gAktifSimpan_(p); });
    case 'g_catat': return tulis_(function () { return gCatat_(p); });
    case 'g_ingat_list': return gIngatList_();
    case 'g_info': return tulis_(function () { return gInfo_(p); });
    case 'g_target': return tulis_(function () { return gTarget_(p); });
    case 'g_misi': return tulis_(function () { return gMisi_(p); });
    case 'g_ai': return gAi_(p);
    case 'g_ai_simpan': return tulis_(function () { return gAiSimpan_(p); });
    case 'g_log': return gLog_();
    case 'g_sebagai': return gSebagai_(p);
    case 'g_t_list': return gTList_();
    case 'g_t_buat': return gTBuat_(p);
    case 'g_t_ubah': return tulis_(function () { return gTUbah_(p); });
    case 'g_t_rekap': return gTRekap_();
    case 'g_admin': return gAdmin_();
    case 'g_fitur': return tulis_(function () { return gFitur_(p); });
    case 'g_paksa': return tulis_(function () { return gPaksa_(p); });
    case 'g_xp': return tulis_(function () { return gXp_(p); });
    case 'g_xp_list': return gXpList_();
    case 'g_xp_hapus': return tulis_(function () { return gXpHapus_(p); });
    case 'g_t_reset': return tulis_(function () { return gTReset_(p); });
    case 'g_aktivitas': return gAktivitas_(p);
    case 'g_akun': return tulis_(function () { return gAkun_(p); });
  }
  return { ok: false, pesan: 'Aksi tidak tersedia.' };
}

function hariSekolahTerakhir_(n) {
  var h = hariIni_(), t = hariSekolah_(h) ? h : hariSekolahSebelum_(h), a = [];
  while (a.length < n) { a.push(t); t = hariSekolahSebelum_(t); }
  return a;
}
function siswaMap_() { var o = {}; dataSiswa_().forEach(function (s) { o[s.no] = s; }); return o; }

function izinSemua_() {
  var d = tab_('Izin'), h = [];
  for (var i = 1; i < d.length; i++) {
    var no = parseInt(d[i][1], 10); if (!no) continue;
    h.push({ baris: i + 1, kirim: tgl_(d[i][0]), no: no, nama: String(d[i][2] || ''), jenis: String(d[i][3] || ''),
      ket: String(d[i][4] || ''), selesai: String(d[i][5] || '').trim() !== '' });
  }
  return h;
}

function misiSemua_() {
  var d = tab_('Misi Kelas'), h = [];
  for (var i = 1; i < d.length; i++) {
    if (!d[i][0]) continue;
    h.push({ baris: i + 1, judul: String(d[i][0]).trim(), target: angka_(d[i][1]) || 0, progres: angka_(d[i][2]) || 0,
      hadiah: String(d[i][3] || '').trim(), aktif: /^ya/i.test(String(d[i][4]).trim()) });
  }
  return h;
}

function gRingkasan_() {
  var ds = dataSiswa_(), m = muat_(), hari = hariIni_(), h3 = hariSekolahTerakhir_(3), awal7 = geser_(hari, -6);
  var siswa = [], belumLogin = [], tigaHari = [], tanpaTarget = [];
  ds.forEach(function (s) {
    var pf = profil_(s.no).profil, lg = m.login[s.no] || {}, terakhir = Object.keys(lg).sort().pop() || '';
    var j7 = (m.jurnalSemua[s.no] || []).filter(function (x) { return x.tanggal >= awal7; }).length;
    var nm = s.panggilan || s.nama;
    siswa.push({ no: s.no, nama: s.nama, panggilan: nm, xp: pf.xp, level: pf.level, loginTerakhir: terakhir, jurnal7: j7,
      pembinaan: pf.pembinaan, perhatian: pf.perhatian, positif: pf.positif, rata: pf.rata,
      targetGuru: s.targetGuru, tercapaiGuru: s.tercapaiGuru, kata: s.kata, lahir: s.lahir });
    if (hariSekolah_(hari) && !lg[hari]) belumLogin.push(nm);
    if (!h3.some(function (t) { return lg[t]; })) tigaHari.push(nm);
    if (!s.targetGuru) tanpaTarget.push(nm);
  });
  var izin = izinSemua_().filter(function (x) { return !x.selesai; });
  var jr = [];
  Object.keys(m.jurnalSemua).forEach(function (k) { m.jurnalSemua[k].forEach(function (x) { if (x.dibaca !== 'Ya') jr.push(x); }); });
  return { ok: true, tanggal: hari, hariSekolah: hariSekolah_(hari), siswa: siswa, misi: misiSemua_(),
    pengingat: { belumLogin: belumLogin, tigaHari: tigaHari, tanpaTarget: tanpaTarget,
      izinBaru: izin.length, jurnalBaru: jr.length,
      saranBaru: jr.filter(function (x) { return x.saran.trim(); }).length } };
}

function gJurnal_() {
  var m = muat_(), sm = siswaMap_(), awal = geser_(hariIni_(), -6), h = [];
  Object.keys(m.jurnalSemua).forEach(function (k) {
    m.jurnalSemua[k].forEach(function (x) {
      if (x.tanggal >= awal) h.push({ baris: x.baris, no: +k, nama: sm[k] ? sm[k].nama : '', tanggal: x.tanggal, materi: x.materi,
        suka: x.suka, tidak: x.tidak, saran: x.saran, dibaca: x.dibaca === 'Ya' });
    });
  });
  h.sort(function (a, b) { return a.tanggal < b.tanggal ? 1 : (a.tanggal > b.tanggal ? -1 : a.no - b.no); });
  return { ok: true, jurnal: h };
}

function gJurnalBaca_(p) {
  var sh = sheetAda_('Jurnal Siswa', ['Tanggal', 'No Absen', 'Nama', 'Materi Diingat', 'Yang Disukai', 'Yang Kurang Disukai', 'Saran/Kritik', 'Sudah Dibaca']);
  var d = sh.getDataRange().getValues(), n = 0;
  for (var i = 1; i < d.length; i++) {
    if (String(d[i][7] || '').trim() === 'Ya') continue;
    if (p.semua || (i + 1) === parseInt(p.baris, 10)) { sh.getRange(i + 1, 8).setValue('Ya'); n++; }
  }
  logGuru_('Jurnal dibaca', n + ' jurnal ditandai dibaca');
  return { ok: true, pesan: n + ' jurnal ditandai dibaca.' };
}

function gIzin_() {
  var l = izinSemua_();
  l.sort(function (a, b) { return a.selesai === b.selesai ? (a.kirim < b.kirim ? 1 : -1) : (a.selesai ? 1 : -1); });
  return { ok: true, izin: l.slice(0, 40) };
}

function gIzinProses_(p) {
  var sh = sheetAda_('Izin', ['Tanggal', 'No Absen', 'Nama', 'Jenis', 'Keterangan', 'Diproses']);
  var b = parseInt(p.baris, 10);
  if (!b || b < 2 || b > sh.getLastRow()) return { ok: false, pesan: 'Baris tidak valid.' };
  sh.getRange(b, 6).setValue('Ya');
  logGuru_('Izin diproses', 'baris ' + b);
  return { ok: true, pesan: 'Izin ditandai selesai.' };
}

// ---- Poin keaktifan (menulis baris baru di tab 'Keaktifan siswa')
function gAktif_() {
  var ds = dataSiswa_(), m = muat_(), k = tab_('Keaktifan siswa'), mapel = [];
  function tambah(x) { x = String(x || '').trim(); if (x && mapel.indexOf(x) < 0) mapel.push(x); }
  tab_('Jadwal').slice(1).forEach(function (r) { var x = String(r[3] || '').trim(); if (x && !/istirahat|upacara|kokurikuler|ekstrakurikuler/i.test(x)) tambah(x); });
  for (var i = 1; i < k.length; i++) if (!/^kehadiran$/i.test(String(k[i][2]).trim())) tambah(k[i][2]);
  var siswa = ds.map(function (s) {
    var a = m.aktif[norm_(s.panggilan)];
    return { no: s.no, panggilan: s.panggilan || s.nama, total: a ? a.total : 0, kolom: !!a };
  });
  return { ok: true, mapel: mapel, siswa: siswa };
}

function gAktifSimpan_(p) {
  var mapel = bersih_(p.mapel, 60), materi = bersih_(p.materi, 120), hadir = /^kehadiran$/i.test(mapel);
  if (!mapel) return { ok: false, pesan: 'Pilih mata pelajaran.' };
  if (!materi) { if (hadir) materi = '-'; else return { ok: false, pesan: 'Isi materi pelajaran.' }; }
  var k = tab_('Keaktifan siswa');
  if (!k.length) return { ok: false, pesan: 'Tab Keaktifan siswa tidak ditemukan.' };
  var head = k[0], kolom = {}, ds = dataSiswa_(), nilai = p.nilai || {}, ada = false, hilang = [];
  for (var c = 4; c < head.length; c++) { var key = norm_(head[c]); if (key) kolom[key] = c; }
  var baris = []; for (var z = 0; z < head.length; z++) baris.push(z < 4 ? '' : 0);
  ds.forEach(function (s) {
    var v = parseInt(nilai[s.no], 10); v = isNaN(v) ? 0 : Math.max(0, Math.min(hadir ? 1 : 20, v));
    var col = kolom[norm_(s.panggilan)];
    if (col === undefined) { if (v > 0) hilang.push(s.panggilan || s.nama); return; }
    baris[col] = v; if (v > 0) ada = true;
  });
  if (hilang.length) return { ok: false, pesan: 'Kolom di tab Keaktifan belum ada untuk: ' + hilang.join(', ') + '. Tambah dulu judul kolomnya (sama dengan Panggilan).' };
  if (!ada && !hadir) return { ok: false, pesan: 'Belum ada poin yang diisi.' };
  var sekarang = new Date();
  baris[0] = Utilities.parseDate(hariIni_(), TZ, 'yyyy-MM-dd'); baris[1] = Utilities.formatDate(sekarang, TZ, 'HH:mm:ss'); baris[2] = mapel; baris[3] = materi;
  SpreadsheetApp.getActive().getSheetByName('Keaktifan siswa').appendRow(baris);
  var jml = 0; for (var q = 4; q < baris.length; q++) jml += baris[q];
  logGuru_(hadir ? 'Kehadiran' : 'Keaktifan', mapel + ' - ' + materi + ' (' + jml + (hadir ? ' hadir)' : ' poin)'));
  return { ok: true, pesan: hadir ? 'Kehadiran tersimpan.' : 'Rekap keaktifan tersimpan (' + jml + ' poin).' };
}

function gCatat_(p) {
  var cat = bersih_(p.catatan, 300), sm = siswaMap_(), seen = {}, entri = [];
  (p.entri || []).forEach(function (e) {
    var no = parseInt(e.no, 10);
    if (sm[no] && !seen[no] && PERAN.indexOf(e.peran) >= 0 && entri.length < 40) { seen[no] = true; entri.push({ no: no, peran: e.peran }); }
  });
  if (!entri.length) return { ok: false, pesan: 'Pilih peran untuk minimal satu siswa.' };
  if (cat.length < 3) return { ok: false, pesan: 'Tulis catatan singkat.' };
  var sh = sheetAda_('Catatan Perilaku', ['Tanggal', 'No Absen', 'Nama', 'Jenis', 'Catatan (internal)']), hari = hariIni_(), xp = 0;
  entri.forEach(function (e) {
    sh.appendRow([hari, e.no, sm[e.no].nama, e.peran, cat]);
    if (e.peran === 'Positif' || e.peran === 'Prestasi') xp++;
  });
  logGuru_('Catat perilaku', entri.map(function (e) { return e.no + ':' + e.peran; }).join(', ') + ' - ' + cat);
  return { ok: true, pesan: entri.length + ' catatan tersimpan' + (xp ? ' (+' + XP.positif + ' XP untuk ' + xp + ' anak).' : '.') };
}

// ---- Pengaturan & Pengingat
function pengaturan_() {
  var o = { kelas: 'Kelas 5B', tahun: '2026/2027', sekolah: 'SD Negeri 9 Padangsambian', ambang: 3 };
  var d = tab_('Pengaturan'), peta = { 'kelas': 'kelas', 'tahun ajaran': 'tahun', 'nama sekolah': 'sekolah', 'ambang pengumuman': 'ambang' };
  for (var i = 1; i < d.length; i++) {
    var k = peta[norm_(d[i][0])], v = String(d[i][1] == null ? '' : d[i][1]).trim();
    if (k && v) o[k] = (k === 'ambang') ? Math.max(2, parseInt(v, 10) || 3) : v.slice(0, 80);
  }
  return o;
}
function ensurePengaturan_() {
  try {
    if (SpreadsheetApp.getActive().getSheetByName('Pengaturan')) return;
    var sh = sheetAda_('Pengaturan', ['Pengaturan', 'Nilai', 'Keterangan']), o = pengaturan_();
    sh.appendRow(['Kelas', o.kelas, 'Tampil di judul halaman']);
    sh.appendRow(['Tahun Ajaran', o.tahun, 'Tampil di halaman login']);
    sh.appendRow(['Nama Sekolah', o.sekolah, 'Tampil di halaman login']);
    sh.appendRow(['Ambang Pengumuman', o.ambang, 'Pengingat yang sama dari sekian siswa otomatis jadi pengumuman; sekian pengirim pertama dapat +1 XP (minimal 2)']);
  } catch (e) {}
}

function pengingatSemua_() {
  var d = tab_('Pengingat'), h = [];
  for (var i = 1; i < d.length; i++) {
    var no = parseInt(d[i][1], 10); if (!no) continue;
    h.push({ baris: i + 1, tanggal: tgl_(d[i][0]), no: no, nama: String(d[i][2] || ''), kategori: String(d[i][3] || ''),
      isi: String(d[i][4] || ''), selesai: String(d[i][5] || '').trim() === 'Ya' });
  }
  return h;
}
var STOP_ = { yang: 1, dan: 1, dari: 1, untuk: 1, pada: 1, ada: 1, akan: 1, besok: 1, hari: 1, jangan: 1, lupa: 1, ingat: 1, teman: 1, kalian: 1, semua: 1, kita: 1, nanti: 1, ya: 1, itu: 1, ini: 1 };
function kata_(t) { var o = {}; norm_(t).split(' ').forEach(function (w) { if (w.length > 2 && !STOP_[w]) o[w] = 1; }); return Object.keys(o); }
function mirip_(a, b) {
  var A = kata_(a), B = kata_(b);
  if (!A.length || !B.length) return norm_(a) === norm_(b);
  var inter = 0; A.forEach(function (w) { if (B.indexOf(w) >= 0) inter++; });
  return inter / (A.length + B.length - inter) >= 0.5 || (inter >= 2 && inter / Math.min(A.length, B.length) >= 0.75);
}
function selisihHari_(a, b) { return Math.abs(new Date(a + 'T12:00:00Z') - new Date(b + 'T12:00:00Z')) / 86400000; }
function cocokKlaster_(cl, kat, isi, tgl) {
  for (var i = 0; i < cl.length; i++) if (cl[i].kat === kat && selisihHari_(cl[i].tanggal, tgl) <= 7 && mirip_(cl[i].isi, isi)) return cl[i];
  return null;
}
// kelompokkan pengingat siswa yang mirip (kategori sama, 7 hari); isi kelompok = tulisan pengirim pertama
function klasterIngat_() {
  var cl = [];
  pengingatSemua_().forEach(function (r) {
    var c = cocokKlaster_(cl, r.kategori, r.isi, r.tanggal);
    if (!c) { c = { kat: r.kategori, isi: r.isi, tanggal: r.tanggal, nos: [], nama: [] }; cl.push(c); }
    if (c.nos.indexOf(r.no) < 0) { c.nos.push(r.no); c.nama.push(r.nama); }
  });
  return cl;
}
function ingatKirim_(no, p) {
  var kat = KATEGORI_INGAT.indexOf(p.kategori) >= 0 ? p.kategori : '', isi = bersih_(p.isi, 160);
  if (!kat) return { ok: false, pesan: 'Pilih kategori.' };
  if (isi.length < 5) return { ok: false, pesan: 'Tulis pengingat minimal 5 huruf.' };
  var hari = hariIni_(), amb = pengaturan_().ambang;
  var sudah = pengingatSemua_().filter(function (x) { return x.no === no && x.tanggal === hari; });
  if (sudah.length >= 3) return { ok: false, pesan: 'Batas pengingat hari ini sudah tercapai (3).' };
  var cl = klasterIngat_(), c0 = cocokKlaster_(cl, kat, isi, hari);
  if (c0 && c0.nos.indexOf(no) >= 0) return { ok: false, pesan: 'Kamu sudah mengingatkan hal ini.' };
  var sh = sheetAda_('Pengingat', ['Tanggal', 'No Absen', 'Nama', 'Kategori', 'Isi', 'Selesai']);
  sh.appendRow([hari, no, namaDari_(no), kat, isi, '']);
  aktivitas_(no, 'Mengirim pengingat: ' + isi);
  delete _tab['Pengingat']; // cache dibaca ulang setelah menulis
  cl = klasterIngat_();
  var c = cocokKlaster_(cl, kat, isi, hari), n = c ? c.nos.length : 1, posisi = c ? c.nos.indexOf(no) : 0;
  var info = 'Terkirim! Kalau ' + amb + ' teman mengingatkan hal yang sama, jadi pengumuman kelas (+' + XP.ingat + ' XP untuk ' + amb + ' pengirim pertama).';
  var jadi = false;
  if (c && n >= amb) {
    var pg = sheetAda_('Pengumuman', ['Tanggal', 'Judul', 'Isi']), judul = 'Pengingat dari teman: ' + c.kat, ada = false, g = pg.getDataRange().getValues(), awal = geser_(hari, -7);
    for (var j = 1; j < g.length; j++) if (tgl_(g[j][0]) >= awal && String(g[j][1]) === judul && norm_(g[j][2]) === norm_(c.isi)) ada = true;
    if (!ada) { pg.appendRow([hari, judul, c.isi]); jadi = true; logGuru_('Pengingat siswa jadi pengumuman', c.kat + ': ' + c.isi + ' (' + n + ' anak)'); }
    info = jadi ? 'Pengingat kalian jadi pengumuman kelas! ' + (posisi < amb ? '+' + XP.ingat + ' XP untukmu.' : 'Kamu bukan ' + amb + ' pengirim pertama, jadi belum dapat XP, tapi terima kasih!')
      : 'Pengingat ini sudah jadi pengumuman. Terima kasih sudah ikut mengingatkan!';
  }
  return { ok: true, pesan: info, xpBaru: (jadi && posisi < amb) ? XP.ingat : 0 };
}
function gIngatList_() {
  var amb = pengaturan_().ambang;
  var sm = siswaMap_();
  var l = klasterIngat_().map(function (c) { return { kategori: c.kat, isi: c.isi, tanggal: c.tanggal, jumlah: c.nos.length, nama: c.nos.map(function (no) { return sm[no] ? (sm[no].panggilan || sm[no].nama) : no; }), jadi: c.nos.length >= amb }; });
  l.sort(function (a, b) { return a.tanggal < b.tanggal ? 1 : -1; });
  return { ok: true, daftar: l.slice(0, 40), ambang: amb };
}

function gInfo_(p) {
  var judul = bersih_(p.judul, 100), isi = bersih_(p.isi, 800);
  if (!judul && !isi) return { ok: false, pesan: 'Isi judul atau isi pengumuman.' };
  var sh = sheetAda_('Pengumuman', ['Tanggal', 'Judul', 'Isi']);
  sh.appendRow([hariIni_(), judul, isi]);
  logGuru_('Pengumuman', judul);
  return { ok: true, pesan: 'Pengumuman ditambahkan.' };
}

function gTarget_(p) {
  var no = parseInt(p.no, 10), s = siswaMap_()[no];
  if (!s) return { ok: false, pesan: 'Siswa tidak ditemukan.' };
  var tc = ['', 'Ya', 'Belum', 'Sebagian'].indexOf(p.tercapai) >= 0 ? p.tercapai : '';
  var sh = SpreadsheetApp.getActive().getSheetByName('Data Siswa');
  sh.getRange(s.baris, 5, 1, 3).setValues([[bersih_(p.target, 200), tc, bersih_(p.kata, 400)]]);
  logGuru_('Target & kata guru', 'No ' + no);
  return { ok: true, pesan: 'Tersimpan untuk ' + (s.panggilan || s.nama) + '.' };
}

function gMisi_(p) {
  var judul = bersih_(p.judul, 100);
  if (!judul) return { ok: false, pesan: 'Isi judul misi.' };
  var sh = sheetAda_('Misi Kelas', ['Judul', 'Target', 'Progres', 'Hadiah Kelas', 'Aktif']);
  var baris = [judul, angka_(p.target) || 0, angka_(p.progres) || 0, bersih_(p.hadiah, 100), p.aktif ? 'Ya' : 'Tidak'];
  var b = parseInt(p.baris, 10);
  if (b && b >= 2 && b <= sh.getLastRow()) sh.getRange(b, 1, 1, 5).setValues([baris]); else sh.appendRow(baris);
  logGuru_('Misi', judul + ' ' + baris[2] + '/' + baris[1]);
  return { ok: true, pesan: 'Misi tersimpan.' };
}

// ---- Analisis AI (salin -> AI -> tempel). Pakai nomor absen, bukan nama.
function gAi_(p) {
  var jenis = String(p.jenis || ''), m = muat_(), hari = hariIni_(), awal = geser_(hari, -6), t = '';
  var kop = 'Konteks: wali kelas 5B SD (Kurikulum Merdeka). Data memakai nomor absen. Tanggal: ' + hari + '.\n\n';
  var tugasAi = '\n\nTUGAS: Beri analisis singkat dan tindak lanjut yang konkret, realistis untuk wali kelas, dalam bahasa Indonesia. ' +
    'Format: (1) pola penting, (2) tindak lanjut per nomor absen atau kelompok, (3) satu langkah yang bisa dilakukan besok.';
  var ds = dataSiswa_();
  if (jenis === 'kelas') {
    t = 'RINGKASAN KELAS\nno | level/XP | pembinaan | positif | jurnal 7 hari | rata SAS\n';
    ds.forEach(function (s) {
      var pf = profil_(s.no).profil;
      var j7 = (m.jurnalSemua[s.no] || []).filter(function (x) { return x.tanggal >= awal; }).length;
      t += s.no + ' | L' + pf.level + '/' + pf.xp + ' | ' + pf.pembinaan + ' | ' + pf.positif + ' | ' + j7 + ' | ' + (pf.rata === null ? '-' : pf.rata) + '\n';
    });
  } else if (jenis === 'jurnal') {
    t = 'JURNAL SISWA 7 HARI TERAKHIR\n';
    var ada = false;
    ds.forEach(function (s) {
      (m.jurnalSemua[s.no] || []).filter(function (x) { return x.tanggal >= awal; }).forEach(function (x) {
        ada = true;
        t += 'No ' + s.no + ' (' + x.tanggal + '): belajar=' + x.materi + ' | suka=' + x.suka + ' | kurang suka=' + x.tidak + ' | saran=' + x.saran + '\n';
      });
    });
    if (!ada) t += '(belum ada jurnal)\n';
  } else if (jenis === 'perilaku') {
    t = 'CATATAN PERILAKU\n';
    var cp = tab_('Catatan Perilaku');
    for (var i = 1; i < cp.length; i++) if (cp[i][1]) t += 'No ' + cp[i][1] + ' (' + tgl_(cp[i][0]) + ') ' + cp[i][3] + ': ' + String(cp[i][4] || '') + '\n';
  } else if (jenis === 'anak') {
    var no = parseInt(p.no, 10), s = siswaMap_()[no];
    if (!s) return { ok: false, pesan: 'Pilih siswa.' };
    var pf = profil_(no).profil;
    t = 'SATU ANAK: No absen ' + no + '\nLevel ' + pf.level + ', XP ' + pf.xp + '. Hadir ' + pf.hadir.hadir + '/' + pf.hadir.total +
      '. Poin keaktifan ' + pf.aktif.total + '. Perilaku positif ' + pf.positif + ', pembinaan ' + pf.pembinaan + '.\nNILAI SAS: ' +
      pf.nilai.map(function (x) { return x.mapel + '=' + (x.nilai === null ? '-' : x.nilai); }).join(', ') + '\nULANGAN HARIAN: ' +
      pf.ulangan.map(function (u) { return u.mapel + ' [' + u.titik.map(function (q) { return q.label + '=' + (q.nilai === null ? '-' : q.nilai); }).join(', ') + ']'; }).join('; ') +
      '\nTarget guru: ' + (s.targetGuru || '-') + ' (' + (s.tercapaiGuru || '-') + ')\nCATATAN PERILAKU:\n';
    var cp2 = tab_('Catatan Perilaku');
    for (var k = 1; k < cp2.length; k++) if (parseInt(cp2[k][1], 10) === no) t += '- ' + tgl_(cp2[k][0]) + ' ' + cp2[k][3] + ': ' + String(cp2[k][4] || '') + '\n';
    t += 'JURNAL 7 HARI:\n';
    (m.jurnalSemua[no] || []).filter(function (x) { return x.tanggal >= awal; }).forEach(function (x) {
      t += '- ' + x.tanggal + ': belajar=' + x.materi + ' | suka=' + x.suka + ' | kurang suka=' + x.tidak + ' | saran=' + x.saran + '\n';
    });
  } else return { ok: false, pesan: 'Jenis analisis tidak dikenal.' };
  return { ok: true, teks: kop + t + tugasAi };
}

function gAiSimpan_(p) {
  var isi = bersih_(p.isi, 1500);
  if (isi.length < 5) return { ok: false, pesan: 'Tempel tindak lanjut dari AI dulu.' };
  var untuk = p.untuk === 'kelas' ? 'kelas' : String(parseInt(p.untuk, 10) || '');
  if (!untuk) return { ok: false, pesan: 'Pilih untuk siapa.' };
  var sh = sheetAda_('Tindak Lanjut', ['Tanggal', 'Untuk', 'Isi']);
  sh.appendRow([hariIni_(), untuk, isi]);
  var info = 'Tindak lanjut tersimpan.';
  if (p.keKata && untuk !== 'kelas') {
    var s = siswaMap_()[parseInt(untuk, 10)];
    if (s) { SpreadsheetApp.getActive().getSheetByName('Data Siswa').getRange(s.baris, 7).setValue(bersih_(isi, 400)); info += ' Juga ditampilkan sebagai Kata Guru.'; }
  }
  logGuru_('Tindak lanjut AI', 'untuk ' + untuk);
  return { ok: true, pesan: info };
}

function gLog_() {
  var l = tab_('Log Guru'), a = [], t = tab_('Tindak Lanjut'), b = [];
  for (var i = Math.max(1, l.length - 40); i < l.length; i++) a.push({ waktu: String(l[i][0]), aksi: String(l[i][1]), detail: String(l[i][2] || '') });
  for (var j = Math.max(1, t.length - 15); j < t.length; j++) b.push({ tanggal: tgl_(t[j][0]), untuk: String(t[j][1]), isi: String(t[j][2] || '') });
  return { ok: true, log: a.reverse(), tindak: b.reverse() };
}

// =====================================================================
// TUGAS MINGGUAN (Gemini). Soal dibuat sekali per tugas, sama untuk semua anak,
// diperiksa guru sebelum terbit. Nama siswa tidak pernah dikirim ke Gemini.
// =====================================================================
var T_KOLOM = ['id', 'mapel', 'topik', 'catatan', 'tingkat', 'xp', 'alasanTingkat', 'jumlah', 'soal', 'status', 'dibuat', 'terbit', 'batas'];
var T_SKEMA = {
  type: 'OBJECT',
  properties: {
    tingkat: { type: 'INTEGER' },
    alasanTingkat: { type: 'STRING' },
    soal: { type: 'ARRAY', items: { type: 'OBJECT', properties: {
      soal: { type: 'STRING' },
      pilihan: { type: 'ARRAY', items: { type: 'OBJECT', properties: { teks: { type: 'STRING' }, benar: { type: 'BOOLEAN' }, alasan: { type: 'STRING' } }, required: ['teks', 'benar', 'alasan'] } },
      penjelasan: { type: 'STRING' }
    }, required: ['soal', 'pilihan', 'penjelasan'] } }
  },
  required: ['tingkat', 'alasanTingkat', 'soal']
};

function tProp_(k, bawaan) {
  var v = PropertiesService.getScriptProperties().getProperty(k);
  return v === null || v === '' ? bawaan : v;
}
// Tab khusus aplikasi. Dulu bernama 'Tugas' dan bertabrakan dengan tab 'Tugas' (ceklis PR) milik guru.
var T_TAB = 'Tugas Mingguan';
function tBaris_(r) { // baris yang benar-benar dibuat aplikasi: status draf/terbit dan kolom soal berisi JSON
  if (!r[0] || ['draf', 'terbit'].indexOf(String(r[9])) < 0) return false;
  try { var q = JSON.parse(r[8]); return Array.isArray(q) && q.length > 0 && !!q[0].soal; } catch (e) { return false; }
}
function tSh_() {
  var ss = SpreadsheetApp.getActive(), sh = ss.getSheetByName(T_TAB);
  if (sh) return sh;
  sh = ss.insertSheet(T_TAB); sh.appendRow(T_KOLOM);
  var lama = ss.getSheetByName('Tugas'); // pindahkan tugas buatan aplikasi dari tab lama, sisanya tidak disentuh
  if (lama) {
    var v = lama.getDataRange().getValues();
    for (var i = v.length - 1; i >= 1; i--) if (tBaris_(v[i])) { sh.insertRowAfter(1); sh.getRange(2, 1, 1, T_KOLOM.length).setValues([v[i].slice(0, T_KOLOM.length)]); lama.deleteRow(i + 1); }
  }
  delete _tab[T_TAB];
  return sh;
}
function tShJawab_() { return sheetAda_('Tugas Jawaban', ['waktu', 'tanggal', 'no', 'nama', 'tugasId', 'nomorSoal', 'pilihan', 'benar']); }

function tSemua_() {
  tSh_();
  var v = tab_(T_TAB), out = [];
  for (var i = 1; i < v.length; i++) {
    if (!tBaris_(v[i])) continue;
    var soal = []; try { soal = JSON.parse(v[i][8] || '[]'); } catch (e) {}
    out.push({ baris: i + 1, id: String(v[i][0]), mapel: String(v[i][1]), topik: String(v[i][2]), catatan: String(v[i][3] || ''),
      tingkat: +v[i][4] || 1, xp: +v[i][5] || 0, alasanTingkat: String(v[i][6] || ''), jumlah: soal.length, soal: soal,
      status: String(v[i][9] || 'draf'), dibuat: tgl_(v[i][10]), terbit: tgl_(v[i][11]), batas: tgl_(v[i][12]) });
  }
  return out;
}
function tCari_(id) { return tSemua_().filter(function (t) { return t.id === String(id); })[0] || null; }
function tAktif_(t) { var h = hariIni_(); return t.status === 'terbit' && t.terbit <= h && h <= t.batas; }

// jawaban: { no: { tugasId: { nomorSoal: benar(0/1) } } }
function tJawabanSemua_() {
  var v = tab_('Tugas Jawaban'), o = {};
  for (var i = 1; i < v.length; i++) {
    var no = parseInt(v[i][2], 10), id = String(v[i][4] || ''), k = parseInt(v[i][5], 10);
    if (!no || !id || isNaN(k)) continue;
    var a = (o[no] || (o[no] = {})), b = (a[id] || (a[id] = {}));
    if (!(k in b)) b[k] = +v[i][7] === 1 ? 1 : 0; // jawaban pertama yang dihitung
  }
  return o;
}
function tSkor_(t, jw) {
  var j = jw || {}, dijawab = Object.keys(j).length, benar = 0;
  Object.keys(j).forEach(function (k) { benar += j[k]; });
  return { dijawab: dijawab, benar: benar, selesai: t.jumlah > 0 && dijawab >= t.jumlah,
    xp: t.jumlah ? Math.round(t.xp * benar / t.jumlah) : 0 };
}
function tugasXp_() {
  var hasil = {}, jw = tJawabanSemua_(), peta = {};
  tSemua_().forEach(function (t) { peta[t.id] = t; });
  Object.keys(jw).forEach(function (no) {
    Object.keys(jw[no]).forEach(function (id) { if (peta[id]) hasil[no] = (hasil[no] || 0) + tSkor_(peta[id], jw[no][id]).xp; });
  });
  return hasil;
}

// Urutan pilihan diacak per anak tetapi tetap sama setiap kali dibuka.
function tUrutan_(no, id, k) {
  var b = Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, no + '|' + id + '|' + k), u = [0, 1, 2, 3];
  for (var i = 3; i > 0; i--) { var j = ((b[i] + 256) % 256) % (i + 1), x = u[i]; u[i] = u[j]; u[j] = x; }
  return u;
}

// Model cadangan jika model utama sedang penuh (503), kena batas (429) atau error server (500).
// Bisa diganti lewat Script Properties GEMINI_CADANGAN, dipisah koma.
var T_CADANGAN = 'gemini-3.1-flash-lite,gemini-3.6-flash,gemini-2.5-flash-lite,gemini-2.5-flash';

// Kirim ke Gemini dengan coba ulang otomatis (jeda 2, 5, 10 detik) lalu pindah ke model cadangan.
function tPanggilGemini_(key, utama, body) {
  var daftar = [utama].concat(tProp_('GEMINI_CADANGAN', T_CADANGAN).split(',').map(function (x) { return x.trim(); }))
    .filter(function (m, i, a) { return m && a.indexOf(m) === i; });
  var jeda = [2000, 5000, 10000], mulai = Date.now(), terakhir = '';
  for (var i = 0; i < daftar.length; i++) {
    var url = 'https://generativelanguage.googleapis.com/v1beta/models/' + encodeURIComponent(daftar[i]) + ':generateContent';
    for (var k = 0; k <= jeda.length; k++) {
      var r = UrlFetchApp.fetch(url, { method: 'post', contentType: 'application/json', headers: { 'x-goog-api-key': key }, payload: JSON.stringify(body), muteHttpExceptions: true });
      var kode = r.getResponseCode();
      if (kode === 200) { if (i > 0) Logger.log('Memakai model cadangan: ' + daftar[i]); return r; }
      terakhir = daftar[i] + ' (' + kode + '): ' + r.getContentText().slice(0, 150);
      Logger.log('Gemini gagal ' + terakhir);
      if (kode === 400 || kode === 401 || kode === 403) throw new Error('Gemini menolak ' + terakhir + ' — cek GEMINI_KEY di Script Properties.');
      if (kode === 404) break; // model tidak ada, langsung ke cadangan
      var bisaUlang = kode === 429 || kode === 500 || kode === 503 || kode === 504;
      if (!bisaUlang || k === jeda.length || Date.now() - mulai > 150000) break;
      Utilities.sleep(jeda[k]);
    }
    if (Date.now() - mulai > 150000) break;
  }
  throw new Error('Semua model Gemini sedang penuh atau gagal. Coba lagi beberapa menit lagi. Terakhir: ' + terakhir);
}

function tGemini_(mapel, topik, catatan, jumlah) {
  var key = tProp_('GEMINI_KEY', '');
  if (!key) throw new Error('GEMINI_KEY belum diisi di Script Properties.');
  var model = tProp_('GEMINI_MODEL', 'gemini-3.5-flash-lite');
  var perintah =
    'Kamu guru SD kelas 5 di Indonesia (Kurikulum Merdeka). Buat paket tugas rumah berisi TEPAT ' + jumlah + ' soal pilihan ganda.\n' +
    'Mata pelajaran: ' + mapel + '\nTopik: ' + topik + '\n' + (catatan ? 'Catatan guru: ' + catatan + '\n' : '') +
    'Aturan soal:\n' +
    '- Bahasa Indonesia sederhana untuk anak 10-11 tahun. Tiap soal maksimal 3 kalimat. Konteks sehari-hari di Indonesia (Bali boleh).\n' +
    '- Tiap soal tepat 4 pilihan dan tepat SATU yang benar. Pilihan salah dibuat dari kesalahan yang sering dilakukan siswa.\n' +
    '- "alasan" tiap pilihan: 1-2 kalimat ramah. Untuk pilihan salah, jelaskan kenapa tidak tepat. Angka dan fakta di alasan harus benar.\n' +
    '- "penjelasan": cara mengerjakan langkah demi langkah, maksimal 4 kalimat.\n' +
    '- Soal tidak boleh mirip satu sama lain. Jangan memakai gambar atau tabel.\n' +
    '- Periksa ulang setiap hitungan dan kunci.\n' +
    'Lalu nilai tingkat kesulitan SELURUH paket untuk siswa kelas 5: 1 = mudah, 2 = sedang, 3 = sulit. ' +
    'Isi "alasanTingkat" dengan 1 kalimat yang menjelaskan alasannya kepada siswa.';
  var body = { contents: [{ role: 'user', parts: [{ text: perintah }] }],
    generationConfig: { temperature: 0.7, responseMimeType: 'application/json', responseSchema: T_SKEMA, maxOutputTokens: 8000 } };
  var r = tPanggilGemini_(key, model, body);
  var d = JSON.parse(r.getContentText()), c = d.candidates && d.candidates[0];
  var teks = c && c.content && c.content.parts && c.content.parts[0] && c.content.parts[0].text;
  if (!teks) throw new Error('Gemini tidak memberi jawaban.');
  var h = JSON.parse(teks);
  var soal = (h.soal || []).filter(function (q) {
    return q.soal && q.pilihan && q.pilihan.length === 4 && q.pilihan.filter(function (x) { return x.benar; }).length === 1;
  });
  if (!soal.length) throw new Error('Format soal dari AI tidak sesuai. Coba lagi.');
  return { tingkat: Math.max(1, Math.min(3, parseInt(h.tingkat, 10) || 1)), alasanTingkat: String(h.alasanTingkat || ''), soal: soal.slice(0, jumlah) };
}

// ---- guru
function gTList_() {
  var jw = tJawabanSemua_(), ds = dataSiswa_();
  var l = tSemua_().map(function (t) {
    var selesai = 0; ds.forEach(function (s) { if (tSkor_(t, (jw[s.no] || {})[t.id]).selesai) selesai++; });
    t.selesaiSiswa = selesai; t.totalSiswa = ds.length; t.aktif = tAktif_(t);
    return t;
  });
  l.reverse();
  return { ok: true, tugas: l.slice(0, 40), xpTingkat: TUGAS_XP, hari: TUGAS_HARI };
}

function gTBuat_(p) {
  var mapel = bersih_(p.mapel, 60), topik = bersih_(p.topik, 120), cat = bersih_(p.catatan, 300);
  var jumlah = Math.max(3, Math.min(10, parseInt(p.jumlah, 10) || 5));
  if (!mapel || !topik) return { ok: false, pesan: 'Isi mata pelajaran dan topik.' };
  var h;
  try { h = tGemini_(mapel, topik, cat, jumlah); } catch (e) { return { ok: false, pesan: e.message }; }
  return tulis_(function () {
    var sh = tSh_(), id = Utilities.getUuid().slice(0, 8);
    if (p.gantiId) { // buat ulang: ganti draf lama
      var lama = tCari_(p.gantiId);
      if (lama && lama.status === 'draf') sh.deleteRow(lama.baris);
    }
    sh.appendRow([id, mapel, topik, cat, h.tingkat, TUGAS_XP[h.tingkat], h.alasanTingkat, h.soal.length, JSON.stringify(h.soal), 'draf', new Date(), '', '']);
    logGuru_('Tugas', 'draf ' + topik + ' (' + h.soal.length + ' soal, tingkat ' + h.tingkat + ')');
    delete _tab[T_TAB];
    return { ok: true, pesan: 'Soal dibuat. Periksa dulu, lalu terbitkan.', tugas: tCari_(id) };
  });
}

function gTUbah_(p) {
  var t = tCari_(p.id);
  if (!t) return { ok: false, pesan: 'Tugas tidak ditemukan.' };
  var sh = tSh_(), kol = function (n) { return T_KOLOM.indexOf(n) + 1; };
  if (p.ubah === 'hapus') {
    sh.deleteRow(t.baris); logGuru_('Tugas', 'hapus ' + t.topik);
    return { ok: true, pesan: 'Tugas dihapus.' };
  }
  if (p.ubah === 'hapus_soal') {
    if (t.status !== 'draf') return { ok: false, pesan: 'Soal hanya bisa dihapus sebelum terbit.' };
    var k = parseInt(p.nomor, 10);
    if (isNaN(k) || !t.soal[k]) return { ok: false, pesan: 'Soal tidak ditemukan.' };
    if (t.soal.length <= 1) return { ok: false, pesan: 'Tugas harus punya minimal 1 soal.' };
    t.soal.splice(k, 1);
    sh.getRange(t.baris, kol('soal')).setValue(JSON.stringify(t.soal));
    sh.getRange(t.baris, kol('jumlah')).setValue(t.soal.length);
    delete _tab[T_TAB];
    return { ok: true, pesan: 'Soal dihapus.', tugas: tCari_(t.id) };
  }
  if (p.ubah === 'terbit') {
    if (t.status !== 'draf') return { ok: false, pesan: 'Tugas sudah terbit.' };
    var h = hariIni_(), batas = geser_(h, TUGAS_HARI - 1);
    sh.getRange(t.baris, kol('status'), 1, 4).setValues([['terbit', t.dibuat || h, h, batas]]);
    logGuru_('Tugas', 'terbit ' + t.topik + ' s.d. ' + batas);
    return { ok: true, pesan: 'Tugas terbit dan bisa dikerjakan sampai ' + batas + '.' };
  }
  if (p.ubah === 'tutup') {
    sh.getRange(t.baris, kol('batas')).setValue(geser_(hariIni_(), -1));
    logGuru_('Tugas', 'tutup ' + t.topik);
    return { ok: true, pesan: 'Tugas ditutup.' };
  }
  return { ok: false, pesan: 'Perubahan tidak dikenal.' };
}

function gTRekap_() {
  var awal = geser_(hariIni_(), -27), jw = tJawabanSemua_();
  var tugas = tSemua_().filter(function (t) { return t.status === 'terbit' && t.batas >= awal; });
  var siswa = dataSiswa_().map(function (s) {
    var tot = 0, sel = tugas.map(function (t) {
      var k = tSkor_(t, (jw[s.no] || {})[t.id]); tot += k.xp;
      return { dijawab: k.dijawab, benar: k.benar, selesai: k.selesai, xp: k.xp };
    });
    return { no: s.no, nama: s.panggilan || s.nama, sel: sel, xp: tot };
  });
  return { ok: true, tugas: tugas.map(function (t) { return { id: t.id, topik: t.topik, tingkat: t.tingkat, jumlah: t.jumlah, batas: t.batas, aktif: tAktif_(t) }; }), siswa: siswa };
}

// ---- siswa
// Jawaban siswa per tugas. Dalam mode guru (pv = token), jawaban coba-coba guru disimpan
// sementara di cache (bukan di Sheet) lalu digabung dengan jawaban asli siswa.
function tPvKunci_(pv) { return 'pv_' + pv; }
function tJwSiswa_(no, pv) {
  var asli = tJawabanSemua_()[no] || {}, o = {};
  Object.keys(asli).forEach(function (id) { o[id] = {}; for (var i in asli[id]) o[id][i] = asli[id][i]; });
  if (pv) {
    var c = JSON.parse(CacheService.getScriptCache().get(tPvKunci_(pv)) || '{}');
    Object.keys(c).forEach(function (id) { o[id] = o[id] || {}; for (var i in c[id]) if (!(i in o[id])) o[id][i] = c[id][i]; });
  }
  return o;
}

// Batas per anak: guru bisa membuka lagi tugas untuk satu anak (menu Admin).
function tBatasNo_(t, no) { var b = admin_().buka[t.id + '|' + no]; return b && b > t.batas ? b : t.batas; }
function tAktifNo_(t, no) { var h = hariIni_(); return t.status === 'terbit' && t.terbit <= h && h <= tBatasNo_(t, no); }

function tList_(no, pv) {
  var h = hariIni_(), awal = geser_(h, -14), jw = tJwSiswa_(no, pv);
  var l = tSemua_().filter(function (t) { return t.status === 'terbit' && t.terbit <= h && tBatasNo_(t, no) >= awal; }).map(function (t) {
    var k = tSkor_(t, jw[t.id]), batas = tBatasNo_(t, no), sisa = Math.round((new Date(batas + 'T12:00:00Z') - new Date(h + 'T12:00:00Z')) / 86400000);
    return { id: t.id, mapel: t.mapel, topik: t.topik, tingkat: t.tingkat, xp: t.xp, alasanTingkat: t.alasanTingkat, jumlah: t.jumlah,
      batas: batas, sisaHari: sisa, aktif: tAktifNo_(t, no), dijawab: k.dijawab, benar: k.benar, selesai: k.selesai, xpDapat: k.xp };
  });
  l.sort(function (a, b) { return (b.aktif - a.aktif) || (a.selesai - b.selesai) || (a.batas < b.batas ? -1 : 1); });
  return { ok: true, tugas: l, xpTingkat: TUGAS_XP };
}

function tSamar_(o) { return Utilities.base64Encode(JSON.stringify(o), Utilities.Charset.UTF_8).split('').reverse().join(''); }
function tBuka_(no, p, pv) {
  var t = tCari_(p.id);
  if (!t || t.status !== 'terbit') return { ok: false, pesan: 'Tugas tidak ditemukan.' };
  var jw = tJwSiswa_(no, pv)[t.id] || {}, k = tSkor_(t, jw), aktif = tAktifNo_(t, no);
  var bisa = aktif && !k.selesai;
  var soal = t.soal.map(function (q, i) {
    var u = tUrutan_(no, t.id, i), o = { soal: q.soal, pilihan: u.map(function (x) { return q.pilihan[x].teks; }) };
    if (i in jw || !aktif) { // sudah dijawab atau tugas tertutup: tampilkan pembahasan
      o.sudah = i in jw; o.benar = jw[i] === 1; o.kunci = u.indexOf(q.pilihan.map(function (x) { return x.benar; }).indexOf(true)); o.penjelasan = q.penjelasan;
    } else if (bisa) { // umpan balik dikirim tersamar supaya layar bisa langsung menjawab; nilai tetap dihitung server
      o.x = tSamar_({ k: u.indexOf(q.pilihan.map(function (x) { return x.benar; }).indexOf(true)), p: q.penjelasan,
        a: u.map(function (x) { return q.pilihan[x].alasan || ''; }) });
    }
    return o;
  });
  return { ok: true, tugas: { id: t.id, topik: t.topik, mapel: t.mapel, tingkat: t.tingkat, xp: t.xp, batas: tBatasNo_(t, no), aktif: aktif },
    soal: soal, skor: k, bisaKerja: bisa };
}

function tJawab_(no, p, pv) {
  var t = tCari_(p.id);
  if (!t || !tAktifNo_(t, no)) return { ok: false, pesan: 'Tugas ini sudah ditutup.' };
  var i = parseInt(p.nomor, 10), q = t.soal[i];
  if (!q) return { ok: false, pesan: 'Soal tidak ditemukan.' };
  var jw = tJwSiswa_(no, pv)[t.id] || {};
  if (i in jw) return { ok: false, pesan: 'Soal ini sudah kamu jawab.' };
  var u = tUrutan_(no, t.id, i), pilih = parseInt(p.pilih, 10);
  if (isNaN(pilih) || pilih < 0 || pilih > 3) return { ok: false, pesan: 'Pilih salah satu jawaban.' };
  var asli = q.pilihan[u[pilih]], benar = !!asli.benar, kunci = u.indexOf(q.pilihan.map(function (x) { return x.benar; }).indexOf(true));
  if (pv) { // mode guru: simpan sementara di cache saja
    var cache = CacheService.getScriptCache(), c = JSON.parse(cache.get(tPvKunci_(pv)) || '{}');
    c[t.id] = c[t.id] || {}; c[t.id][i] = benar ? 1 : 0;
    cache.put(tPvKunci_(pv), JSON.stringify(c), SESI_DETIK);
  } else {
    tShJawab_().appendRow([new Date(), hariIni_(), no, namaDari_(no), t.id, i, bersih_(asli.teks, 200), benar ? 1 : 0]);
    delete _tab['Tugas Jawaban'];
  }
  jw[i] = benar ? 1 : 0;
  var k = tSkor_(t, jw);
  if (!pv && k.selesai) aktivitas_(no, 'Selesai tugas: ' + t.topik + ' (' + k.benar + '/' + t.jumlah + ' benar, +' + k.xp + ' XP)');
  return { ok: true, benar: benar, kunci: kunci, alasanPilihan: asli.alasan, penjelasan: q.penjelasan, skor: k };
}

/** Jalankan sekali dari editor untuk mengecek kunci Gemini dan membuat tab Tugas. */
function cobaGemini() {
  tSh_(); tShJawab_();
  Logger.log(JSON.stringify(tGemini_('Matematika', 'Pecahan senilai', '', 3), null, 2));
}

// =====================================================================
// SUPER ADMIN GURU
// Kunci fitur, pengumuman paksa, dan perpanjangan tugas disimpan di Script Properties 'ADMIN'
// (JSON, diatur dari aplikasi). Tab baru dibuat otomatis: 'XP Manual' dan 'Aktivitas Siswa'.
// =====================================================================
var FITUR = { nilai_ulangan: 'Nilai ulangan harian', nilai_sas: 'Nilai SAS', tugas: 'Tugas mingguan', jurnal: 'Jurnal',
  ingat: 'Ingatkan teman', target: 'Target pribadi', izin: 'Izin/sakit' };
var AKSI_FITUR = { ingat_kirim: 'ingat', jurnal_simpan: 'jurnal', target_baru: 'target', target_nilai: 'target', izin_kirim: 'izin',
  t_list: 'tugas', t_buka: 'tugas', t_jawab: 'tugas' };
var AKT_KOLOM = ['Waktu', 'Tanggal', 'No Absen', 'Nama', 'Aktivitas'];

var _admin = null;
function admin_() {
  if (_admin) return _admin;
  var a = {};
  try { a = JSON.parse(PropertiesService.getScriptProperties().getProperty('ADMIN') || '{}') || {}; } catch (e) { a = {}; }
  a.mati = a.mati || []; a.anak = a.anak || {}; a.buka = a.buka || {}; a.paksa = a.paksa || null;
  _admin = a;
  return a;
}
function simpanAdmin_(a) {
  var lama = geser_(hariIni_(), -30);
  Object.keys(a.buka).forEach(function (k) { if (a.buka[k] < lama) delete a.buka[k]; });
  Object.keys(a.anak).forEach(function (k) { if (!a.anak[k].length) delete a.anak[k]; });
  PropertiesService.getScriptProperties().setProperty('ADMIN', JSON.stringify(a));
  _admin = a;
}
function kunciSiswa_(no) {
  var a = admin_(), o = {};
  a.mati.concat(a.anak[no] || []).forEach(function (f) { if (FITUR[f]) o[f] = true; });
  return Object.keys(o);
}
function profilSiswa_(no) {
  var r = profil_(no);
  if (!r.ok) return r;
  var p = r.profil, k = kunciSiswa_(no);
  delete p.pembinaan; // jumlah pembinaan tidak tampil ke siswa
  p.kunci = k;
  if (k.indexOf('nilai_sas') >= 0) { p.nilai = []; p.rata = null; }
  if (k.indexOf('nilai_ulangan') >= 0) p.ulangan = [];
  return r;
}

// ---- riwayat aktivitas siswa
function aktivitas_(no, teks) {
  try {
    var sh = sheetAda_('Aktivitas Siswa', AKT_KOLOM), d = new Date();
    sh.appendRow([Utilities.formatDate(d, TZ, 'yyyy-MM-dd HH:mm'), hariIni_(), no, namaDari_(no), bersih_(teks, 200)]);
  } catch (e) {}
}
function ekor_(nama, n) { // n baris terakhir sebuah tab (tanpa judul)
  var sh = SpreadsheetApp.getActive().getSheetByName(nama);
  if (!sh) return [];
  var akhir = sh.getLastRow(); if (akhir < 2) return [];
  var mulai = Math.max(2, akhir - n + 1);
  return sh.getRange(mulai, 1, akhir - mulai + 1, Math.max(5, sh.getLastColumn())).getValues();
}
function aktSemua_(n) {
  return ekor_('Aktivitas Siswa', n || 2000).map(function (r) {
    return { waktu: String(r[0]), no: parseInt(r[2], 10) || 0, nama: String(r[3] || ''), teks: String(r[4] || '') };
  }).filter(function (x) { return x.no; });
}

function gAktivitas_(p) {
  var ds = dataSiswa_(), m = muat_(), h = hariIni_(), awal7 = geser_(h, -6), akt = aktSemua_(2000), jw = tJawabanSemua_();
  var aktifT = tSemua_().filter(function (t) { return t.status === 'terbit' && t.terbit <= h && h <= t.batas; });
  var terakhir = {};
  akt.forEach(function (x) { terakhir[x.no] = x.waktu; });
  var siswa = ds.map(function (s) {
    var lg = m.login[s.no] || {};
    var belum = aktifT.filter(function (t) { return !tSkor_(t, (jw[s.no] || {})[t.id]).selesai; }).map(function (t) { return t.topik; });
    return { no: s.no, nama: s.panggilan || s.nama, terakhir: terakhir[s.no] || (Object.keys(lg).sort().pop() || ''),
      login7: Object.keys(lg).filter(function (t) { return t >= awal7; }).length, tugasBelum: belum, tugasAktif: aktifT.length };
  });
  var no = parseInt(p.no, 10), daftar = no ? akt.filter(function (x) { return x.no === no; }) : akt;
  return { ok: true, siswa: siswa, riwayat: daftar.slice(-60).reverse() };
}

// ---- kunci fitur & tampil nilai
function gAdmin_() {
  var a = admin_(), ps = a.paksa, baca = 0;
  if (ps) { var o = {}; aktSemua_(3000).forEach(function (x) { if (x.teks === 'Membaca pengumuman #' + ps.id) o[x.no] = 1; }); baca = Object.keys(o).length; }
  var tg = tSemua_().filter(function (t) { return t.status === 'terbit'; }).reverse().slice(0, 15)
    .map(function (t) { return { id: t.id, topik: t.topik, batas: t.batas, aktif: tAktif_(t) }; });
  return { ok: true, fitur: FITUR, mati: a.mati, anak: a.anak, paksa: ps, paksaBaca: baca, totalSiswa: dataSiswa_().length, tugas: tg };
}
function gFitur_(p) {
  var a = admin_(), bersihF = function (l) { return (l || []).filter(function (f, i, x) { return FITUR[f] && x.indexOf(f) === i; }); };
  if (p.no) {
    var no = parseInt(p.no, 10); if (!siswaMap_()[no]) return { ok: false, pesan: 'Siswa tidak ditemukan.' };
    a.anak[no] = bersihF(p.mati);
    logGuru_('Kunci fitur anak', 'No ' + no + ': ' + (a.anak[no].join(', ') || 'semua dibuka'));
  } else {
    a.mati = bersihF(p.mati);
    logGuru_('Kunci fitur kelas', a.mati.join(', ') || 'semua dibuka');
  }
  simpanAdmin_(a);
  return { ok: true, pesan: 'Tersimpan. Berlaku saat siswa membuka ulang aplikasi.' };
}

// ---- pengumuman paksa (muncul di layar siswa sampai ditekan "Saya sudah baca")
function gPaksa_(p) {
  var a = admin_();
  if (p.hentikan) { a.paksa = null; simpanAdmin_(a); logGuru_('Pengumuman paksa', 'dihentikan'); return { ok: true, pesan: 'Pengumuman paksa dihentikan.' }; }
  var judul = bersih_(p.judul, 100), isi = bersih_(p.isi, 800), sampai = tgl_(p.sampai) || geser_(hariIni_(), 2);
  if (!judul || isi.length < 3) return { ok: false, pesan: 'Isi judul dan isi pengumuman.' };
  a.paksa = { id: Utilities.getUuid().slice(0, 8), judul: judul, isi: isi, tanggal: hariIni_(), sampai: sampai };
  simpanAdmin_(a);
  logGuru_('Pengumuman paksa', judul + ' (s.d. ' + sampai + ')');
  return { ok: true, pesan: 'Pengumuman paksa aktif sampai ' + sampai + '.' };
}
function paksaUntuk_(no, pv) {
  var ps = admin_().paksa;
  if (!ps || hariIni_() > ps.sampai) return null;
  if (!pv && aktSemua_(3000).some(function (x) { return x.no === no && x.teks === 'Membaca pengumuman #' + ps.id; })) return null;
  return { id: ps.id, judul: ps.judul, isi: ps.isi, tanggal: ps.tanggal };
}
function paksaBaca_(no, id) {
  var ps = admin_().paksa;
  if (ps && ps.id === String(id)) aktivitas_(no, 'Membaca pengumuman #' + ps.id);
}

// ---- XP manual (bonus/potongan dengan alasan)
function xpSh_() { return sheetAda_('XP Manual', ['Tanggal', 'No Absen', 'Nama', 'XP', 'Alasan']); }
function gXp_(p) {
  var xp = parseInt(p.xp, 10), alasan = bersih_(p.alasan, 150), sm = siswaMap_();
  if (!xp || Math.abs(xp) > 200) return { ok: false, pesan: 'Isi XP antara -200 dan 200 (bukan 0).' };
  if (alasan.length < 3) return { ok: false, pesan: 'Tulis alasannya (akan dilihat siswa).' };
  var nos = p.no === 'kelas' ? Object.keys(sm).map(Number) : [parseInt(p.no, 10)];
  if (!nos.length || !sm[nos[0]]) return { ok: false, pesan: 'Pilih siswa.' };
  var sh = xpSh_(), h = hariIni_();
  var baris = nos.map(function (no) { return [h, no, sm[no].nama, xp, alasan]; });
  sh.getRange(sh.getLastRow() + 1, 1, baris.length, 5).setValues(baris);
  logGuru_('XP manual', (p.no === 'kelas' ? 'seluruh kelas' : 'No ' + nos[0]) + ' ' + (xp > 0 ? '+' : '') + xp + ' - ' + alasan);
  return { ok: true, pesan: (xp > 0 ? '+' : '') + xp + ' XP untuk ' + (p.no === 'kelas' ? nos.length + ' anak' : (sm[nos[0]].panggilan || sm[nos[0]].nama)) + '.' };
}
function gXpList_() {
  var d = tab_('XP Manual'), l = [];
  for (var i = Math.max(1, d.length - 40); i < d.length; i++)
    if (parseInt(d[i][1], 10)) l.push({ baris: i + 1, tanggal: tgl_(d[i][0]), no: parseInt(d[i][1], 10), nama: String(d[i][2] || ''), xp: parseInt(d[i][3], 10) || 0, alasan: String(d[i][4] || '') });
  return { ok: true, daftar: l.reverse() };
}
function gXpHapus_(p) {
  var sh = xpSh_(), b = parseInt(p.baris, 10);
  if (!b || b < 2 || b > sh.getLastRow()) return { ok: false, pesan: 'Baris tidak valid.' };
  var r = sh.getRange(b, 1, 1, 5).getValues()[0];
  if (parseInt(r[1], 10) !== parseInt(p.no, 10) || parseInt(r[3], 10) !== parseInt(p.xp, 10)) return { ok: false, pesan: 'Data sudah berubah. Muat ulang dulu.' };
  sh.deleteRow(b);
  logGuru_('XP manual dihapus', 'No ' + r[1] + ' ' + r[3] + ' - ' + r[4]);
  return { ok: true, pesan: 'Dihapus.' };
}

// ---- reset / buka ulang tugas untuk satu anak
function gTReset_(p) {
  var t = tCari_(p.id), no = parseInt(p.no, 10), s = siswaMap_()[no];
  if (!t || t.status !== 'terbit') return { ok: false, pesan: 'Tugas tidak ditemukan.' };
  if (!s) return { ok: false, pesan: 'Pilih siswa.' };
  var a = admin_(), h = hariIni_(), nm = s.panggilan || s.nama, n = 0;
  if (p.cara === 'ulang') {
    var sh = tShJawab_(), v = sh.getDataRange().getValues();
    for (var i = v.length - 1; i >= 1; i--) if (parseInt(v[i][2], 10) === no && String(v[i][4]) === t.id) { sh.deleteRow(i + 1); n++; }
    delete _tab['Tugas Jawaban'];
  }
  var dibuka = '';
  if (p.cara === 'buka' || !tAktifNo_(t, no)) { // tugas sudah tutup: beri waktu 3 hari untuk anak ini
    dibuka = geser_(h, 2); a.buka[t.id + '|' + no] = dibuka; simpanAdmin_(a);
  }
  logGuru_('Tugas per anak', t.topik + ' · No ' + no + (p.cara === 'ulang' ? ' · ulang (' + n + ' jawaban dihapus)' : '') + (dibuka ? ' · dibuka s.d. ' + dibuka : ''));
  return { ok: true, pesan: (p.cara === 'ulang' ? n + ' jawaban ' + nm + ' dihapus, tugas bisa dikerjakan dari awal' : 'Tugas dibuka lagi untuk ' + nm) +
    (dibuka ? ' sampai ' + dibuka + '.' : '.') };
}

// ---- akun siswa: ganti tanggal lahir (dipakai untuk masuk) & buka blokir login
function gAkun_(p) {
  var no = parseInt(p.no, 10), s = siswaMap_()[no];
  if (!s) return { ok: false, pesan: 'Siswa tidak ditemukan.' };
  CacheService.getScriptCache().remove('gagal_' + norm_(s.nama).replace(/ /g, '_').slice(0, 80));
  var lahir = tgl_(p.lahir), nm = s.panggilan || s.nama;
  if (!lahir) { logGuru_('Buka blokir login', 'No ' + no); return { ok: true, pesan: 'Blokir login ' + nm + ' dibuka. Bisa langsung mencoba lagi.' }; }
  var ss = SpreadsheetApp.getActive();
  ss.getSheetByName('Data Siswa').getRange(s.baris, 4).setValue(Utilities.parseDate(lahir, ss.getSpreadsheetTimeZone(), 'yyyy-MM-dd'));
  logGuru_('Ganti tanggal lahir', 'No ' + no);
  return { ok: true, pesan: 'Tanggal lahir ' + nm + ' diganti dan blokir login dibuka. Masuk dengan: ' + s.nama + ' + ' + lahir + '.' };
}
