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
| `GEMINI_KEY` | kunci API dari https://aistudio.google.com (wajib untuk Latihan). Jangan ditaruh di kode atau GitHub |
| `GEMINI_MODEL` | opsional, bawaan `gemini-3.5-flash-lite` |
| `MAKS_SOAL_HARIAN` | opsional, bawaan `15` soal per siswa per hari |
| `BATAS_SOAL_KELAS` | opsional, bawaan `480` soal per hari untuk seluruh kelas (jatah gratis Gemini 500 per hari) |

## Latihan Soal Pintar
- Setelah `GEMINI_KEY` diisi, jalankan fungsi **`cobaGemini`** sekali dari editor. Izinkan akses yang diminta (untuk menghubungi Gemini). Contoh soal akan muncul di *Execution log*, dan tab **Latihan Topik** serta **Latihan Hasil** dibuat otomatis.
- Guru menambah topik di menu **AI** halaman guru. Siswa berlatih di menu **🧠 Latihan**.
- Tingkat soal naik kalau jawaban benar dan turun kalau salah (1 sampai 5). Setiap pilihan salah diberi penjelasan.
- XP: 1 per jawaban benar, maksimal 10 sehari.
- Pengaman: nama siswa tidak dikirim ke Gemini, kunci jawaban hanya ada di server, satu soal hanya bisa dijawab sekali, kuota per siswa, dan batas soal per hari untuk seluruh kelas.
