# KOMAD 1.3.6

- Penggunaan posisi kolom mengikuti struktur tabel Word setelah perannya ditetapkan. Sel gabungan NO dan MATERI tidak menggeser kolom rancangan, hasil, atau keterangan.
- Nama PENYEMPURNAAN dan KET dikenali. Untuk nama yang belum dikenal, pengguna dapat mencocokkan kolom dengan contoh isi tanpa mengubah matriks.
- Baris isi tidak dianggap sebagai header hanya karena memuat kata awal, hasil, penghasilan, atau penyempurnaan. Header berulang diperiksa terhadap pemetaan yang sudah ditetapkan.
- Pasal yang ditulis ulang secara lengkap dan lebih ringkas tidak otomatis dicampur dengan ayat lama. Perubahan cakupan ditandai agar perancang dapat memeriksanya; revisi parsial yang dinyatakan jelas tetap mempertahankan bagian lain.
- Pembacaan ayat otomatis dengan tingkat Word berbeda tetapi bentuk dan indent yang sama memakai penghitung yang sesuai. Penanda manual dan pengaturan awal eksplisit tidak dinomori ulang.
- Lampiran pada matriks utama mempertahankan isi yang tersedia, termasuk RANCANGAN, judul khusus, tabel atau gambar yang didukung, serta penandatanganan. Lampiran I dan II dimulai di halaman berbeda. Data kosong tetap kosong.
- Jarak setelah setiap judul Pasal adalah 12 pt, dengan jarak sebelum isi pertama 0 pt agar tidak menjadi dua kali lipat. Font, margin, dan format utama memakai profil sebelumnya.
- Nomor versi dan aset cache offline diperbarui bersama.

## Memperbarui aplikasi

Ekstrak paket ini ke folder baru. Untuk GitHub Pages, ganti isi folder `docs` proyek dengan folder `docs` dari paket ini dan ikuti `PANDUAN_GITHUB.md`. Tunggu deployment selesai dan periksa bahwa aplikasi menampilkan Versi 1.3.6. Selesaikan dokumen yang masih terbuka sebelum menerima pembaruan offline.

## Batas pemeriksaan

Konversi diuji terhadap dua matriks masalah dan contoh bawaan, termasuk ekspor DOCX serta pemeriksaan hasil render. Pengujian otomatis dasar dan cache offline disertakan dalam folder tests. Pengujian antarmuka browser dan Microsoft Word Windows tetap perlu dilakukan pada perangkat pengguna. Tidak ada dokumen kantor di dalam paket aplikasi.
