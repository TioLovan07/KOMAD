# Perbaikan tambahan KOMAD 1.3.8

Draft ke matriks kini membagi bagian awal dan akhir sesuai contoh matriks tanggapan, serta membolehkan pergantian fitur ketika dokumen sedang dibuka.

- Kop, Judul, Pembukaan, dan Jabatan Pembentuk menjadi baris terpisah. Nomor urut hanya pada bagian awal tersebut; mulai Menimbang seluruh kolom No dibiarkan kosong.
- Judul peraturan dari sumber dicantumkan di atas tabel, tanpa mengarang nomor atau tahun yang kosong.
- Kalimat “Agar setiap orang mengetahuinya…” tetap bersama Pasal terakhir. Penetapan, Pengundangan, serta Berita/Lembaran Daerah atau Negara menjadi baris tersendiri bila tersedia dalam sumber.
- Font matriks menjadi Bookman Old Style 12 pt sesuai permintaan. Lebar kolom No dan Materi disesuaikan agar judul kolom tetap terbaca. Ukuran lambang mengikuti contoh. Blok penetapan, pengundangan, serta lampiran ringkas dijaga agar tidak terpotong.
- Pilihan Matriks → Draft dan Draft → Matriks tersedia pada seluruh tahap. Pilihan fitur yang sama mempertahankan pekerjaan.
- Jika Word revisi terbaru belum diunduh, muncul “Hasil pekerjaan terbaru belum diunduh. Apakah yakin ingin ganti fitur?” Kembali atau Escape membatalkan; Ya, lanjutkan menutup pekerjaan dan membuka fitur tujuan.
- Unduhan catatan tidak dihitung sebagai unduhan Word. Perubahan setelah unduhan membuat hasil perlu diunduh kembali. Konfirmasi juga digunakan sebelum memulai dokumen baru atau membuka contoh yang menggantikan pekerjaan.
- Pembacaan file lama yang selesai setelah perpindahan fitur tidak dapat membuka kembali pekerjaan yang sudah ditutup.

Lima nama kolom tetap umum: No, Materi, Rancangan Awal, Hasil Penyempurnaan, Keterangan. Dua kolom rumusan tetap berupa salinan mandiri yang dapat diedit; Keterangan kosong. Lampiran yang tidak ada tidak dibuat.

Tidak menambahkan penyimpanan sesi otomatis. Setelah pengguna menyetujui penutupan, pekerjaan dalam aplikasi ditutup. Periksa hasil dan unduh terlebih dahulu jika masih diperlukan.

Panduan pembaruan melalui CMD tersedia dalam PANDUAN_GITHUB.md. Jalankan pull sebelum menyalin paket ke repositori.

## Perbaikan pemenggalan Pasal

Judul Pasal dan awal isi ditempatkan dalam bagian pendek yang tidak dipotong antarhalaman. Sisa isi tetap dapat mengalir ke halaman berikutnya. Kelompok Pasal memakai baris lanjutan tanpa garis horizontal di antara kedua bagian; Materi dan Keterangan tetap satu sel gabungan. Aplikasi membaca kembali kelompok tersebut sebagai satu Pasal dan menyambung kembali paragraf panjang yang dibagi untuk keperluan tampilan. Semua isi tetap berupa teks Word yang dapat diedit.

Versi produk tetap 1.3.8. Build 20261201.4 dan sidik aset membedakan pembaruan cache. Nomor versi pada panel kesiapan offline dan catatan unduhan disamakan dengan versi aplikasi. Deskripsi commit siap digunakan melalui DESKRIPSI_COMMIT.txt.


## Perbaikan pratinjau dan kolom Materi

Pratinjau memisahkan sel gabungan vertikal menjadi posisi kolom tetap sebelum tabel dibagi ke halaman. Paragraf bernomor yang berlanjut mendapat ruang nomor kosong agar teks lanjutan tetap berada pada kolom isi. Kepala tabel diulang pada halaman berikutnya. Sel gabungan pada file Word tetap dipertahankan.

Materi mengikuti contoh tanggapan: Kop, Judul, dan Pembukaan tetap berlabel; nama jabatan, MEMUTUSKAN, Pasal biasa, penetapan, pengundangan, serta Berita/Lembaran Daerah tidak diberi label tambahan. Menimbang, Mengingat, dan Menetapkan memakai titik dua. Ketentuan Penutup dicantumkan pada Pasal terakhir yang menyatakan mulai berlaku. Lampiran hanya dilabeli pada lampiran pertama. Bila sumber menggunakan BAB, Batang Tubuh ditandai sekali pada BAB pertama. Nomor tetap hanya 1–4 pada pembukaan.
