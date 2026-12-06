# Latihan Soal Pintar (server AI)

Fitur **🧠 Latihan** di aplikasi Kelas 5B. Siswa memilih topik dari guru, lalu Gemini membuat soal pilihan ganda satu per satu. Kalau jawabannya benar, soal berikutnya naik satu tingkat (1 sampai 5). Kalau salah, tingkatnya turun dan siswa langsung mendapat penjelasan kenapa pilihannya keliru. Hasilnya tercatat di Google Sheet dan tampil di menu **AI** halaman guru.

Server ini adalah proyek Apps Script **terpisah**, jadi Apps Script Kelas 5B yang sudah ada tidak perlu diubah. Server ini hanya menanyakan ke Apps Script Kelas 5B apakah token siswa atau guru masih sah.

## Pemasangan (sekali saja, ±10 menit)

1. **Ambil kunci Gemini.** Buka https://aistudio.google.com, masuk dengan akun Google, pilih **Get API key**, lalu **Create API key**. Salin kuncinya. Jangan ditempel ke GitHub atau dikirim ke siapa pun.
2. **Buat Google Sheet baru**, misalnya bernama *Latihan Soal Pintar 5B*. Sheet ini akan menyimpan topik dan hasil latihan.
3. Di Sheet itu pilih **Ekstensi > Apps Script**. Hapus isi `Code.gs`, lalu tempel seluruh isi file [`Code.gs`](Code.gs) dari folder ini. Simpan.
4. Klik ikon roda gigi **Project Settings**, gulir ke **Script Properties**, lalu tambahkan:
   | Properti | Isi |
   |---|---|
   | `GEMINI_KEY` | kunci dari langkah 1 |
   | `KELAS_API_URL` | URL `/exec` Apps Script Kelas 5B (sama dengan `API_URL` di `index.html`) |
   | `GEMINI_MODEL` | opsional, bawaan `gemini-3.5-flash-lite`. Isi nama model lain kalau Google mengganti modelnya |
   | `MAKS_SOAL_HARIAN` | opsional, bawaan `30` soal per siswa per hari |
5. Kembali ke editor, pilih fungsi **`cobaGemini`** di atas, lalu **Run**. Izinkan akses yang diminta. Kalau berhasil, contoh soal muncul di *Execution log* dan Sheet otomatis mendapat tab **Topik** dan **Hasil**.
6. **Deploy > New deployment > Web app.** *Execute as*: **Me**. *Who has access*: **Anyone**. Klik Deploy, lalu salin URL yang berakhiran `/exec`.
7. Di `index.html` repo ini, isi baris `var LATIHAN_URL = '';` dengan URL dari langkah 6, lalu simpan (commit).
8. Masuk sebagai guru, buka menu **AI**, lalu tambah topik pertama. Topik langsung muncul di menu **Latihan** siswa.

### XP dari latihan (opsional)

Supaya jawaban benar menambah XP siswa (1 XP per jawaban benar, maksimal 10 XP sehari):
1. Salin ID Sheet Latihan, yaitu bagian URL di antara `/d/` dan `/edit`.
2. Di proyek Apps Script **kelas5b yang lama**, tempel isi [`apps-script/Code.gs`](../apps-script/Code.gs) yang terbaru, lalu tambahkan Script Property `LATIHAN_SHEET_ID` berisi ID tadi.
3. Jalankan fungsi apa saja sekali (misalnya `doGet`) dan izinkan akses Sheet baru, lalu **Deploy > Manage deployments > Edit > Version: New version**.

Kalau nanti `Code.gs` diperbarui, tempel ulang lalu pilih **Deploy > Manage deployments > Edit > Version: New version** supaya URL-nya tetap sama.

## Pengaman

- Nama siswa **tidak** dikirim ke Gemini, hanya topik dan tingkat kesulitan.
- Kunci jawaban disimpan di server. Siswa baru melihatnya setelah menjawab, dan satu soal hanya bisa dijawab sekali.
- Kuota per siswa per hari (`MAKS_SOAL_HARIAN`) dan batas total 1.500 soal per hari untuk seluruh kelas.
- Selama memakai jatah gratis Gemini, Google boleh memakai isi permintaan untuk melatih modelnya. Karena yang dikirim hanya topik dan soal (tanpa data siswa), risikonya kecil. Pindah ke versi berbayar kalau ingin lebih ketat.

## Biaya

Dengan jatah gratis Gemini, biayanya Rp0 selama masih dalam batas harian Google. Di versi berbayar, satu soal kira-kira 600 token masuk dan 400 token keluar, yaitu beberapa rupiah saja dengan model Flash-Lite.
