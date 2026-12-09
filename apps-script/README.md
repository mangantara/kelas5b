# Apps Script Kelas 5B

`Code.gs` adalah server aplikasi Kelas 5B: login siswa dan guru, jurnal, XP, misi, dan **Latihan Soal Pintar (AI Gemini)**. Hanya ada **satu** proyek Apps Script, yaitu yang menempel di Google Sheet data kelas.

## Memperbarui kode
1. Buka Sheet data kelas, lalu **Ekstensi > Apps Script**.
2. Hapus isi `Code.gs`, lalu tempel isi [`Code.gs`](Code.gs) dari folder ini. Simpan.
3. **Deploy > Manage deployments >** ikon pensil **> Version: New version > Deploy.** URL tetap sama, jadi `index.html` tidak perlu diubah.

## Script Properties (Project Settings > Script Properties)
| Properti | Isi |
|---|---|
| `GURU_PASSWORD` | kata sandi masuk guru (wajib) |
| `GEMINI_KEY` | kunci API dari https://aistudio.google.com (wajib untuk Tugas). Jangan ditaruh di kode atau GitHub |
| `GEMINI_MODEL` | opsional, bawaan `gemini-3.5-flash-lite` |

## Tugas Mingguan (soal dari AI)
- Setelah `GEMINI_KEY` diisi, jalankan fungsi **`cobaGemini`** sekali dari editor dan izinkan akses. Contoh paket soal akan muncul di *Execution log*, dan tab **Tugas Mingguan** serta **Tugas Jawaban** dibuat otomatis (tab **Tugas** milik guru, misalnya ceklis PR, tidak dipakai aplikasi).
- **Guru** (menu AI): isi mapel, topik, jumlah soal (3/5/8/10), dan catatan, lalu tekan **Buat soal dengan AI**. AI membuat soal dan menentukan tingkat: ⭐ 10 XP, ⭐⭐ 20 XP, ⭐⭐⭐ 30 XP. Periksa draf, hapus soal yang keliru, atau buat ulang. Setelah itu tekan **Terbitkan**. Tugas bisa dikerjakan 7 hari, lalu tertutup otomatis.
- **Siswa** (menu 📚 Tugas): melihat bintang, XP maksimal, dan sisa hari sejak awal. Setiap soal dijawab sekali, dan pembahasan langsung muncul. Siswa boleh berhenti lalu melanjutkan nanti.
- **XP = XP tugas × (benar ÷ jumlah soal)**, dibulatkan. Contoh: tugas 30 XP dengan 4 dari 5 benar mendapat 24 XP.
- **Rekap** siswa × tugas untuk 4 minggu terakhir ada di menu AI halaman guru.
- Soal sama untuk semua anak, tetapi urutan pilihan diacak per anak. Supaya respons instan, kunci dan pembahasan dikirim tersamar saat tugas dibuka; jawaban disimpan ke server di latar belakang dan XP tetap dihitung server dari jawaban pertama. Nama siswa tidak dikirim ke Gemini.
- Mengubah XP per bintang atau lama tugas: ubah `TUGAS_XP` dan `TUGAS_HARI` di bagian atas `Code.gs`.

## Masuk sebagai siswa (mode guru)
- Di halaman guru (tab Ringkasan), kartu **👀 Masuk sebagai siswa**: pilih anak lalu tekan **Masuk sebagai siswa ini**. Tidak perlu tanggal lahir.
- Selama mode guru ada pita oranye di atas layar. XP login tidak dihitung, dan jurnal, pengingat, target, serta izin tidak disimpan.
- Tugas mingguan boleh dicoba. Jawaban guru hanya disimpan sementara (2 jam, di cache), tidak masuk tab **Tugas Jawaban**, dan tidak menambah XP siswa.
- Tekan **Kembali ke guru** (atau Keluar) untuk kembali ke halaman guru tanpa memasukkan sandi lagi.

## 🛡️ Admin guru (super admin)
Menu **Admin** di halaman guru:
- **Fitur & nilai**: sakelar untuk seluruh kelas (nilai ulangan harian, nilai SAS, tugas mingguan, jurnal, ingatkan teman, target pribadi, izin). Bisa juga mengunci fitur untuk satu anak saja. Disimpan di Script Properties `ADMIN` (otomatis, tidak perlu diisi manual). Berlaku saat siswa membuka ulang aplikasi.
- **XP manual**: tambah/kurangi XP dengan alasan (satu anak atau seluruh kelas). Tersimpan di tab **XP Manual**; siswa melihat alasannya di Profil. Total XP tidak pernah di bawah 0.
- **Tugas per anak**: beri waktu 3 hari lagi, atau ulangi dari awal (jawaban anak itu dihapus dari tab Tugas Jawaban).
- **Pengumuman paksa**: muncul menutupi layar siswa sampai ditekan "Saya sudah baca"; guru melihat berapa anak sudah membaca.
- **Aktivitas**: login, jurnal, izin, pengingat, target, tugas selesai (tab **Aktivitas Siswa**), plus siapa yang belum menyelesaikan tugas aktif.
- **Akun siswa**: lihat nama + tanggal lahir untuk masuk, ganti tanggal lahir, dan buka blokir login setelah 5 kali salah.
