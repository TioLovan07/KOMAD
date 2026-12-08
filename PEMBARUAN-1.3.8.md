# Perbaikan KOMAD 1.3.8 tanggal 8 Desember 2026

Build 20261208.1, versi produk tetap 1.3.8.

- Draft dengan tabel tata letak dua kolom (label bagian dan isi) dibaca menjadi urutan naskah. Sel gabungan satu baris dapat menjadi lanjutan. Tabel substansi tetap diteruskan sebagai tabel yang dapat diedit. Struktur dua kolom yang belum dapat dipastikan diberi pesan yang menjelaskan masalah tabelnya.
- Rumusan dalam tabel mempertahankan nomor daftar asli, warna, dan paragraf; MEMUTUSKAN ditempatkan sebelum Menetapkan bila kedua bagian disusun berdampingan. Penjelasan dipisahkan dari isi utama.
- Daftar huruf dalam isi Pasal memakai indent masuk 480 twip dari ayat induk, dengan hanging 420 twip. Subangka lebih masuk lagi. Menimbang dan Mengingat mempertahankan tingkat daftar pembukaan.
- Nama kolom ditentukan dari judul naskah: Peraturan Daerah menjadi Ranperda Awal, Peraturan Gubernur menjadi Ranpergub Awal, dan jenis lain memakai Rancangan Awal. Kutipan peraturan dalam Mengingat atau isi tidak menjadi dasar deteksi. Ketiga nama dibaca kembali oleh fitur Matriks ke Draft dan dikenali pratinjau.
- Before judul Pasal pada hasil Draft menjadi 15 pt, After 0 pt, Single. Spasi hasil Matriks tetap sesuai pengaturan sebelumnya.
- Pasal panjang memakai baris pembuka yang dijaga bersama dan baris lanjutan yang boleh mengalir antarhalaman. Garis sambungan pembuka/lanjutan pada dua kolom rumusan kini tetap terlihat; meniadakan garis itu juga meniadakan tepi tabel pada beberapa batas halaman. Kolom No, Materi, dan Keterangan tetap digabung vertikal. Semua teks tetap dapat diedit, dan pembaca menyatukan kembali Pasal serta paragraf panjang.
- Penjelasan yang terbagi ke beberapa baris matriks tetap dikenali sebagai satu bagian; nomor Pasal dalam penjelasan tidak dilaporkan sebagai duplikasi Pasal utama.
- Pratinjau menjaga pembuka Pasal dan bingkai luar tabel saat pergantian halaman. Font tetap 12 pt, lima kolom, dua rumusan mandiri dan kolom Keterangan kosong.

Deskripsi commit singkat tersedia dalam DESKRIPSI_COMMIT.txt. Salin seluruh isi paket, kemudian periksa data-build pada docs/index.html sebelum commit. Dokumen pengujian milik pengguna tidak disertakan dalam paket aplikasi.
