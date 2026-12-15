# Scraper Riwayat Pencairan SERUNI LLDIKTI Wilayah VI

Tujuan: mengambil riwayat **semua dosen, semua periode** dari
https://seruni.lldikti6.id dan menyimpannya sebagai file Excel (.xlsx).
Jenis riwayat yang diambil: **Riwayat Pencairan saja** (keputusan
pengguna 2026-12-15). Akun yang dipakai adalah Admin PT (Universitas
Muhammadiyah Purwokerto), 331 dosen pada saat pemeriksaan awal.

## Prinsip
- Kredensial tidak pernah ditulis di kode. Login dilakukan manual oleh
  pengguna di jendela browser; sesi disimpan lokal di `session.json`
  (jangan dibagikan ke siapa pun).
- Program hanya membaca data yang memang bisa diakses akun pengguna.
- Proses bisa dilanjutkan (resume): data yang sudah terambil disimpan
  bertahap, jadi kalau terputus tidak perlu mulai dari nol.
- Setiap kegagalan dicatat di `output/gagal.log` untuk diulang.

## Output
File `output/riwayat_pencairan.xlsx` dengan sheet:
1. **Data** — seluruh baris riwayat pencairan, filter aktif, baris judul beku.
2. **Ringkasan per Dosen** — total pencairan dan jumlah transaksi per dosen.
3. **Info** — waktu pengambilan, jumlah baris, dan catatan proses.

Profil dosen disertakan lengkap (termasuk rekening dan NPWP) sesuai
keputusan pengguna. Karena itu file Excel hasil dan folder `output/`
bersifat sensitif: simpan hanya di komputer yang berwenang, jangan
dikirim lewat kanal yang tidak aman, dan beri kata sandi pada file
bila perlu dibagikan secara internal.

## Cara yang disarankan: skrip di browser (`seruni-di-browser.js`)
1. Login SERUNI, buka halaman Data Dosen sampai tabel terlihat.
2. Tekan F12, buka tab Console. Bila Chrome meminta, ketik
   `allow pasting` lalu Enter (sekali saja).
3. Tempel seluruh isi `seruni-di-browser.js`, tekan Enter.
4. Ketik `UJI` untuk mencoba 2 dosen dulu, periksa Excel-nya,
   lalu jalankan lagi dengan `SEMUA` untuk seluruh dosen.
5. Jangan tutup tab selama proses; panel progres tampil di kanan atas
   dan ada tombol berhenti yang tetap mengunduh data terkumpul.

Skrip mengklik tautan riwayat berdasarkan teksnya, menunggu modal
selesai dimuat, membaca tabelnya, menutup modal, dan berpindah halaman
secara berurutan dengan jeda. Excel dibuat lokal di browser; tidak ada
data yang dikirim ke mana pun dan tidak ada pustaka luar yang dimuat.

## Cadangan: program Python (`scraper.py` + `run.bat`)
Menjalankan browser terpisah dengan login manual dan checkpoint/resume
di `output/checkpoint.jsonl`. Di Windows cukup klik dua kali `run.bat`
(syarat Python 3.10+).

## Struktur terverifikasi (2026-12-15)
- 331 dosen, tabel DataTables, tautan riwayat tanpa href membuka modal
  AJAX di halaman yang sama, tanpa filter/pagination/ekspor.
- Riwayat Pencairan 11 kolom, THR 10, Gaji 13 10, Tukin 12.
- Nominal Pencairan/THR/Gaji 13 berkoma ribuan, Tukin bertitik ribuan;
  keduanya dinormalisasi menjadi angka di Excel.
