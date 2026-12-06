/**
 * LATIHAN SOAL PINTAR — server AI untuk aplikasi Kelas 5B
 *
 * Dipasang sebagai proyek Apps Script TERPISAH yang menempel di Google Sheet baru
 * (Sheet itu menjadi tempat data topik dan hasil latihan).
 * Langkah pemasangan ada di latihan-ai/README.md.
 *
 * Script Properties (Project Settings > Script Properties):
 *   GEMINI_KEY      : kunci API Gemini dari aistudio.google.com (WAJIB, jangan ditaruh di kode)
 *   KELAS_API_URL   : URL /exec aplikasi Kelas 5B yang sudah ada (WAJIB)
 *   GEMINI_MODEL    : opsional, bawaan "gemini-3.5-flash-lite"
 *   MAKS_SOAL_HARIAN: opsional, bawaan 30 soal per siswa per hari
 *
 * Nama siswa TIDAK pernah dikirim ke Gemini. Gemini hanya menerima topik dan tingkat kesulitan.
 */

var SOAL_PER_SESI = 5;
var LEVEL_AWAL = 2;
var LEVEL_MAKS = 5;
var BATAS_GLOBAL_HARIAN = 1500; // pengaman saldo: total soal semua siswa per hari

function prop_(k, bawaan) {
  var v = PropertiesService.getScriptProperties().getProperty(k);
  return v === null || v === '' ? bawaan : v;
}

function keluaran_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function doGet() {
  return keluaran_({ ok: true, pesan: 'Server Latihan Soal Pintar aktif.' });
}

function doPost(e) {
  try {
    var b = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    switch (b.aksi) {
      case 'l_topik': return keluaran_(aksiTopik_(b));
      case 'l_soal': return keluaran_(aksiSoal_(b));
      case 'l_jawab': return keluaran_(aksiJawab_(b));
      case 'g_l_topik_simpan': return keluaran_(aksiTopikSimpan_(b));
      case 'g_l_rekap': return keluaran_(aksiRekap_(b));
      default: return keluaran_({ ok: false, pesan: 'Aksi tidak dikenal.' });
    }
  } catch (err) {
    return keluaran_({ ok: false, pesan: 'Terjadi kesalahan: ' + err.message });
  }
}

// ---------------------------------------------------------------- sheet
function sheet_(nama, kepala) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(nama);
  if (!sh) {
    sh = ss.insertSheet(nama);
    sh.appendRow(kepala);
    sh.setFrozenRows(1);
  }
  return sh;
}
function shTopik_() { return sheet_('Topik', ['id', 'mapel', 'topik', 'catatan', 'aktif', 'dibuat']); }
function shHasil_() { return sheet_('Hasil', ['waktu', 'tanggal', 'no', 'nama', 'topikId', 'topik', 'level', 'benar', 'soal', 'jawaban', 'kunci']); }

function hariIni_() { return Utilities.formatDate(new Date(), 'Asia/Makassar', 'yyyy-MM-dd'); }

function daftarTopik_(semua) {
  var v = shTopik_().getDataRange().getValues();
  var out = [];
  for (var i = 1; i < v.length; i++) {
    if (!v[i][0]) continue;
    var aktif = v[i][4] === true || String(v[i][4]).toUpperCase() === 'TRUE' || v[i][4] === 'Ya';
    if (!semua && !aktif) continue;
    out.push({ id: String(v[i][0]), mapel: v[i][1], topik: v[i][2], catatan: v[i][3], aktif: aktif });
  }
  return out;
}
function cariTopik_(id) {
  var t = daftarTopik_(false);
  for (var i = 0; i < t.length; i++) if (t[i].id === String(id)) return t[i];
  return null;
}

// ---------------------------------------------------------------- cek login lewat aplikasi Kelas 5B
function panggilKelas_(aksi, token) {
  var url = prop_('KELAS_API_URL', '');
  if (!url) throw new Error('KELAS_API_URL belum diisi di Script Properties.');
  var r = UrlFetchApp.fetch(url, { method: 'post', contentType: 'text/plain', payload: JSON.stringify({ aksi: aksi, token: token }), muteHttpExceptions: true });
  return JSON.parse(r.getContentText());
}

/** Mengembalikan {no, nama} siswa dari token, atau null. Hasil disimpan 30 menit. */
function siswa_(token) {
  if (!token) return null;
  var cache = CacheService.getScriptCache(), k = 'sw_' + Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, token));
  var c = cache.get(k);
  if (c) return JSON.parse(c);
  var d = panggilKelas_('profil', token);
  if (!d || !d.ok || !d.profil) return null;
  var p = d.profil;
  var s = { no: p.no || p.absen || '', nama: p.nama || p.panggilan || 'Siswa' };
  cache.put(k, JSON.stringify(s), 1800);
  return s;
}

/** true kalau token milik guru (dicek dengan aksi guru yang hanya membaca). */
function guru_(token) {
  if (!token) return false;
  var cache = CacheService.getScriptCache(), k = 'gr_' + Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, token));
  if (cache.get(k)) return true;
  var d = panggilKelas_('g_log', token);
  if (d && d.ok) { cache.put(k, '1', 1800); return true; }
  return false;
}

// ---------------------------------------------------------------- kuota
function kuota_(idSiswa) {
  var p = PropertiesService.getScriptProperties(), hari = hariIni_();
  var kS = 'q_' + hari + '_' + idSiswa, kG = 'q_' + hari + '_semua';
  var nS = +(p.getProperty(kS) || 0), nG = +(p.getProperty(kG) || 0);
  var maks = +prop_('MAKS_SOAL_HARIAN', 30);
  return {
    sisa: Math.max(0, maks - nS),
    penuh: nS >= maks || nG >= BATAS_GLOBAL_HARIAN,
    pakai: function () {
      if (nG === 0) { // soal pertama hari ini: bersihkan hitungan hari sebelumnya
        var semua = p.getKeys();
        for (var i = 0; i < semua.length; i++) if (semua[i].indexOf('q_') === 0 && semua[i].indexOf('q_' + hari + '_') !== 0) p.deleteProperty(semua[i]);
      }
      p.setProperty(kS, String(nS + 1)); p.setProperty(kG, String(nG + 1));
    }
  };
}

// ---------------------------------------------------------------- Gemini
var SKEMA_SOAL = {
  type: 'OBJECT',
  properties: {
    soal: { type: 'STRING' },
    pilihan: {
      type: 'ARRAY',
      items: {
        type: 'OBJECT',
        properties: { teks: { type: 'STRING' }, benar: { type: 'BOOLEAN' }, alasan: { type: 'STRING' } },
        required: ['teks', 'benar', 'alasan']
      }
    },
    penjelasan: { type: 'STRING' }
  },
  required: ['soal', 'pilihan', 'penjelasan']
};

var LEVEL_TEKS = {
  1: 'sangat mudah (pengenalan, satu langkah, angka kecil)',
  2: 'mudah (satu langkah)',
  3: 'sedang (dua langkah atau soal cerita pendek)',
  4: 'menantang (soal cerita dua sampai tiga langkah)',
  5: 'sulit (penalaran, soal cerita bertingkat, setara olimpiade SD tingkat dasar)'
};

function buatSoalAI_(topik, level, hindari) {
  var key = prop_('GEMINI_KEY', '');
  if (!key) throw new Error('GEMINI_KEY belum diisi di Script Properties.');
  var model = prop_('GEMINI_MODEL', 'gemini-3.5-flash-lite');
  var perintah =
    'Kamu guru SD kelas 5 di Indonesia (Kurikulum Merdeka). Buat SATU soal pilihan ganda.\n' +
    'Mata pelajaran: ' + topik.mapel + '\n' +
    'Topik: ' + topik.topik + '\n' +
    (topik.catatan ? 'Catatan guru: ' + topik.catatan + '\n' : '') +
    'Tingkat kesulitan: ' + level + ' dari 5, yaitu ' + LEVEL_TEKS[level] + '.\n' +
    'Aturan:\n' +
    '- Bahasa Indonesia sederhana untuk anak 10-11 tahun. Soal maksimal 3 kalimat. Konteks sehari-hari di Indonesia (Bali boleh).\n' +
    '- Tepat 4 pilihan, tepat SATU yang benar. Pilihan salah dibuat dari kesalahan yang sering dilakukan siswa.\n' +
    '- "alasan" tiap pilihan: 1-2 kalimat ramah. Untuk pilihan salah, jelaskan kesalahan berpikir yang membuat anak memilihnya, tanpa merendahkan.\n' +
    '- "penjelasan": cara mengerjakan langkah demi langkah, maksimal 4 kalimat.\n' +
    '- Pastikan hitungan benar. Periksa ulang kunci sebelum menjawab.\n' +
    '- Periksa juga setiap "alasan": angka dan fakta yang disebut harus benar. Kalau tidak yakin dari mana kesalahan anak berasal, cukup jelaskan kenapa jawaban itu tidak tepat.\n' +
    '- Jangan memakai gambar atau tabel.\n' +
    (hindari && hindari.length ? '- Jangan mengulang soal berikut:\n' + hindari.map(function (s) { return '  * ' + s; }).join('\n') + '\n' : '');

  var body = {
    contents: [{ role: 'user', parts: [{ text: perintah }] }],
    generationConfig: { temperature: 0.9, responseMimeType: 'application/json', responseSchema: SKEMA_SOAL, maxOutputTokens: 1200 }
  };
  if (/2\.5-flash($|-)/.test(model) && !/lite/.test(model)) body.generationConfig.thinkingConfig = { thinkingBudget: 0 };

  var url = 'https://generativelanguage.googleapis.com/v1beta/models/' + encodeURIComponent(model) + ':generateContent';
  var r = UrlFetchApp.fetch(url, { method: 'post', contentType: 'application/json', headers: { 'x-goog-api-key': key }, payload: JSON.stringify(body), muteHttpExceptions: true });
  if (r.getResponseCode() !== 200) throw new Error('Gemini menolak (' + r.getResponseCode() + '): ' + r.getContentText().slice(0, 200));
  var d = JSON.parse(r.getContentText());
  var teks = d.candidates && d.candidates[0] && d.candidates[0].content && d.candidates[0].content.parts && d.candidates[0].content.parts[0].text;
  if (!teks) throw new Error('Gemini tidak memberi jawaban.');
  var s = JSON.parse(teks);
  var jmlBenar = (s.pilihan || []).filter(function (x) { return x.benar; }).length;
  if (!s.soal || !s.pilihan || s.pilihan.length !== 4 || jmlBenar !== 1) throw new Error('Format soal tidak sesuai.');
  return s;
}

function acak_(arr) {
  for (var i = arr.length - 1; i > 0; i--) { var j = Math.floor(Math.random() * (i + 1)); var t = arr[i]; arr[i] = arr[j]; arr[j] = t; }
  return arr;
}

// ---------------------------------------------------------------- aksi siswa
function aksiTopik_(b) {
  var s = siswa_(b.token);
  if (!s) return { ok: false, kadaluarsa: true, pesan: 'Sesi habis. Silakan masuk lagi.' };
  var q = kuota_(s.no || s.nama);
  return { ok: true, topik: daftarTopik_(false), sisa: q.sisa, perSesi: SOAL_PER_SESI, levelAwal: LEVEL_AWAL };
}

function aksiSoal_(b) {
  var s = siswa_(b.token);
  if (!s) return { ok: false, kadaluarsa: true, pesan: 'Sesi habis. Silakan masuk lagi.' };
  var t = cariTopik_(b.topikId);
  if (!t) return { ok: false, pesan: 'Topik ini sudah tidak aktif.' };
  var id = s.no || s.nama, q = kuota_(id);
  if (q.penuh) return { ok: false, habis: true, pesan: 'Kuota latihan hari ini sudah habis. Lanjut besok ya! 💪' };
  var level = Math.max(1, Math.min(LEVEL_MAKS, +b.level || LEVEL_AWAL));

  var cache = CacheService.getScriptCache(), kRiw = 'riw_' + id + '_' + t.id;
  var riw = JSON.parse(cache.get(kRiw) || '[]');

  var soal = null, galat = null;
  for (var coba = 0; coba < 2 && !soal; coba++) {
    try { soal = buatSoalAI_(t, level, riw.slice(-8)); } catch (err) { galat = err; }
  }
  if (!soal) return { ok: false, pesan: 'AI sedang sibuk. Coba lagi sebentar. (' + (galat ? galat.message : '') + ')' };
  q.pakai();

  riw.push(soal.soal.slice(0, 160)); cache.put(kRiw, JSON.stringify(riw.slice(-12)), 21600);
  var pil = acak_(soal.pilihan.slice());
  var idSoal = Utilities.getUuid();
  cache.put('soal_' + idSoal, JSON.stringify({ id: id, nama: s.nama, topik: t, level: level, soal: soal.soal, pilihan: pil, penjelasan: soal.penjelasan }), 7200);
  return { ok: true, idSoal: idSoal, level: level, soal: soal.soal, pilihan: pil.map(function (x) { return x.teks; }) };
}

function aksiJawab_(b) {
  var s = siswa_(b.token);
  if (!s) return { ok: false, kadaluarsa: true, pesan: 'Sesi habis. Silakan masuk lagi.' };
  var cache = CacheService.getScriptCache(), raw = cache.get('soal_' + b.idSoal);
  if (!raw) return { ok: false, pesan: 'Soal sudah kedaluwarsa. Ambil soal baru ya.' };
  var d = JSON.parse(raw);
  if (d.id !== (s.no || s.nama)) return { ok: false, pesan: 'Soal ini bukan milikmu.' };
  cache.remove('soal_' + b.idSoal); // satu soal hanya bisa dijawab sekali
  var pilih = +b.pilih, kunci = -1;
  d.pilihan.forEach(function (x, i) { if (x.benar) kunci = i; });
  var benar = pilih === kunci;
  shHasil_().appendRow([new Date(), hariIni_(), d.id, d.nama, d.topik.id, d.topik.topik, d.level, benar ? 1 : 0, d.soal,
    d.pilihan[pilih] ? d.pilihan[pilih].teks : '', d.pilihan[kunci].teks]);
  return {
    ok: true, benar: benar, kunci: kunci,
    alasanPilihan: d.pilihan[pilih] ? d.pilihan[pilih].alasan : '',
    penjelasan: d.penjelasan,
    levelBerikut: Math.max(1, Math.min(LEVEL_MAKS, d.level + (benar ? 1 : -1)))
  };
}

// ---------------------------------------------------------------- aksi guru
function aksiTopikSimpan_(b) {
  if (!guru_(b.token)) return { ok: false, kadaluarsa: true, pesan: 'Sesi guru habis. Silakan masuk lagi.' };
  var sh = shTopik_();
  if (b.hapusId || b.ubahId) {
    var v = sh.getDataRange().getValues();
    for (var i = 1; i < v.length; i++) {
      if (String(v[i][0]) === String(b.hapusId)) { sh.deleteRow(i + 1); return { ok: true, pesan: 'Topik dihapus.', topik: daftarTopik_(true) }; }
      if (String(v[i][0]) === String(b.ubahId)) { sh.getRange(i + 1, 5).setValue(!!b.aktif); return { ok: true, pesan: b.aktif ? 'Topik diaktifkan.' : 'Topik dinonaktifkan.', topik: daftarTopik_(true) }; }
    }
    return { ok: false, pesan: 'Topik tidak ditemukan.' };
  }
  if (b.topikBaru === undefined) return { ok: true, topik: daftarTopik_(true) };
  var mapel = String(b.mapel || '').trim().slice(0, 60), topik = String(b.topikBaru || '').trim().slice(0, 120), cat = String(b.catatan || '').trim().slice(0, 300);
  if (!mapel || !topik) return { ok: false, pesan: 'Isi mata pelajaran dan topik.' };
  sh.appendRow([Utilities.getUuid().slice(0, 8), mapel, topik, cat, true, new Date()]);
  return { ok: true, pesan: 'Topik ditambahkan dan langsung muncul di aplikasi siswa.', topik: daftarTopik_(true) };
}

function aksiRekap_(b) {
  if (!guru_(b.token)) return { ok: false, kadaluarsa: true, pesan: 'Sesi guru habis. Silakan masuk lagi.' };
  var hari = +b.hari || 7, batas = new Date(Date.now() - hari * 86400000);
  var v = shHasil_().getDataRange().getValues();
  var per = {}; // kunci: nama|topik
  for (var i = 1; i < v.length; i++) {
    if (!(v[i][0] instanceof Date) || v[i][0] < batas) continue;
    var k = v[i][3] + '|' + v[i][5];
    if (!per[k]) per[k] = { no: v[i][2], nama: v[i][3], topik: v[i][5], soal: 0, benar: 0, levelTerakhir: 0, terakhir: '' };
    var r = per[k];
    r.soal++; r.benar += +v[i][7]; r.levelTerakhir = +v[i][6]; r.terakhir = Utilities.formatDate(v[i][0], 'Asia/Makassar', 'yyyy-MM-dd');
  }
  var baris = Object.keys(per).map(function (k) { var r = per[k]; r.persen = Math.round(r.benar / r.soal * 100); return r; });
  baris.sort(function (a, c) { return (+a.no || 999) - (+c.no || 999) || String(a.nama).localeCompare(String(c.nama)); });
  return { ok: true, hari: hari, baris: baris };
}

/** Jalankan sekali dari editor untuk mengecek kunci Gemini dan membuat sheet. */
function cobaGemini() {
  shTopik_(); shHasil_();
  var s = buatSoalAI_({ mapel: 'Matematika', topik: 'Pecahan senilai', catatan: '' }, 2, []);
  Logger.log(JSON.stringify(s, null, 2));
}
