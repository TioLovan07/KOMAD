# KOMAD 1.3.7

## Perbaikan

- **Pasal 3 ayat (1):** daftar sistematika yang berasal dari tabel di dalam sel matriks sekarang dipertahankan sebagai tiga kolom: BAB, titik dua, dan judul. Baris sumber yang memuat dua BAB dipisahkan berdasarkan pasangan paragrafnya. Judul panjang membungkus sejajar dengan awal judul.
- **Pembacaan DOC:** penanda batas sel, batas baris, dan kedalaman tabel bersarang diteruskan ke adapter DOCX. Batas tabel yang belum pasti menghasilkan pesan perbaikan sumber.
- **BAB pada lampiran:** nomor BAB dan judulnya menggunakan perataan tengah dengan indent kiri dan kanan 0. Kepala lampiran tetap di kanan atas; isi lampiran dari hasil penyempurnaan dipertahankan.
- Jarak 12 pt setelah judul Pasal dan pemetaan kolom matriks dari versi 1.3.6 tetap digunakan.
- Cache offline dibentuk ulang untuk seluruh modul versi ini.

## Memperbarui

Salin isi paket ke root repositori, mengganti berkas yang sama, lalu commit dan push sesuai PANDUAN_GITHUB.md. Setelah deployment selesai, tutup dokumen kerja, buka aplikasi saat online dan terapkan pembaruan. Pastikan label **Versi 1.3.7** sebelum mengunggah ulang matriks dan membuat draft baru.

Dokumen hasil unduhan versi lama perlu dibuat ulang. Perubahan aplikasi tidak mengubah DOCX yang sudah tersimpan.

Hasil dan batas pengujian tercatat di HASIL-PENGUJIAN-1.3.7.md.
