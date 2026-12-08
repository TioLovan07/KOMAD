<p align="center">
  <img src="docs/assets/logo-komad.png" alt="Logo KOMAD" width="280">
</p>

# KOMAD

**Konversi Matriks Menjadi Draft**

Aplikasi web untuk membantu perancang peraturan mengolah matriks harmonisasi menjadi draft Word dengan format yang seragam. KOMAD membantu memindahkan rumusan, menelusuri bagian yang perlu diperiksa, dan mengurangi pekerjaan salin-tempel berulang.

**[Buka aplikasi](https://tiolovan07.github.io/KOMAD/)** · [Panduan pemasangan dan pembaruan](PANDUAN_GITHUB.md) · [Catatan rilis](PEMBARUAN-1.3.8-08-DESEMBER.md)

## Fitur utama

- **Draft menjadi matriks** — menerima naskah paragraf serta tabel tata letak label/isi dua kolom. Tabel landscape lima kolom; Nama kolom awal mengikuti judul (Ranperda Awal, Ranpergub Awal, atau Rancangan Awal). Kolom awal dan Hasil Penyempurnaan berisi salinan mandiri yang dapat diedit, Keterangan kosong. Setiap Pasal lengkap menempati satu baris tabel Word. Kelompok judul BAB/Bagian/Paragraf yang berurutan menempati satu baris judul sebelum Pasal. Lampiran hanya membawa judul/kepala dan tanda tangan yang tersedia.
- **Pembagian matriks** — Kop, Judul, Pembukaan, dan Jabatan Pembentuk terpisah serta bernomor. Mulai Menimbang, kolom No kosong. Penetapan, Pengundangan, dan Berita/Lembaran Daerah menjadi baris tersendiri. Judul dokumen juga dicantumkan di atas tabel berdasarkan naskah sumber.
- **Materi sesuai contoh** — label yang tidak diperlukan dibiarkan kosong; Menimbang, Mengingat, dan Menetapkan memakai titik dua. Lampiran diberi label sekali. Pratinjau menjaga posisi lima kolom, isi bernomor, dan kepala tabel saat berganti halaman.
- **Font dan pergantian halaman matriks** — Bookman Old Style 12 pt. Nomor Pasal beserta seluruh ayat dan rinciannya tetap dalam satu baris tabel. Word dapat melanjutkan baris panjang ke halaman berikutnya; aplikasi tidak menambahkan baris lanjutan atau garis pemisah di dalam Pasal. Kepala tabel berulang dan bingkai halaman tetap tersedia.
- **Ganti fitur saat bekerja** — pilihan fitur tersedia pada seluruh tahap. Jika hasil Word terbaru belum diunduh, aplikasi meminta konfirmasi sebelum menutup pekerjaan; Kembali dan Escape mempertahankan pekerjaan. Revisi setelah unduhan memunculkan peringatan lagi.
- **Istilah dari Pasal 1** — rekomendasi singkatan dan nama sebutan dibentuk dari definisi dokumen, ditampilkan per kemunculan pada isi Pasal berikutnya, tanpa kamus istilah permanen.
- **Pembacaan matriks Word** — menerima DOCX serta DOC 97–2003 pada struktur yang didukung.
- **Penyusunan rumusan** — mengolah hasil penyempurnaan, petunjuk “Tetap”, dan revisi sebagian yang sasarannya dapat dicocokkan dengan jelas.
- **Pemeriksaan ejaan** — menampilkan dugaan typo dan rekomendasi dari kamus offline untuk dipilih pengguna.
- **Catatan dengan lokasi** — menghubungkan bagian yang perlu diperiksa dengan sorotan pada pratinjau, disertai penjelasan dan tindakan.
- **Warna sumber dipertahankan** — warna teks, sorotan dan arsiran rumusan terpilih tetap terlihat pada Word dan pratinjau.
- **Jarak nomor Pasal utama pada hasil Draft** — Before 15 pt, After 0 pt, Single; isi pertama sesudahnya Before 0 pt. Spasi Matriks tetap.
- **Judul struktur dan Penjelasan** — pada hasil Draft, semua baris judul BAB, Bagian, dan Paragraf rata tengah dalam area teks yang sama dengan nomor Pasal. Pada Matriks, judul tetap rata tengah di dalam kolom rumusan. Penjelasan memakai format tersendiri sesuai hierarki referensi: sampul di tengah, UMUM dan PASAL DEMI PASAL rata kiri, paragraf umum berindent baris pertama, serta Pasal/Ayat/Huruf dan rinciannya bertingkat.
- **Draft dengan format seragam** — menata judul, Pasal, ayat, daftar, margin, serta halaman judul lampiran.
- **Ekspor Word** — menghasilkan `Draft.docx` untuk pemeriksaan dan penyelesaian akhir.
- **Penggunaan offline** — tersedia setelah seluruh aset aplikasi tersimpan dan status kesiapan offline terkonfirmasi.

## Cara menggunakan

1. Pilih arah konversi **Matriks → Draft** atau **Draft → Matriks**, lalu pilih file Word DOCX atau DOC 97–2003.
   Jika nama kolom belum dikenali, cocokkan kolom dengan contoh isinya. Baris dengan sel gabungan tetap mengikuti posisi pada tabel.
2. Periksa catatan, rekomendasi ejaan, dan bagian yang disorot pada pratinjau.
3. Cocokkan isi hasil dengan sumber dan selesaikan catatan. Rekomendasi istilah diterapkan hanya pada kemunculan yang dipilih.
4. Unduh `Draft.docx` atau `matriks.docx`, lalu periksa dan lengkapi di Microsoft Word. Pada matriks hasil, edit Hasil Penyempurnaan dan isi Keterangan secara manual.

Untuk mengganti arah konversi, tekan tombol fitur di atas area kerja. Konfirmasi diperlukan jika hasil terbaru belum diunduh. Memilih fitur yang sama mempertahankan dokumen. Unduhan catatan pemeriksaan bukan unduhan Word. Aplikasi mengetahui bahwa tombol unduh telah dijalankan; lokasi dan penyelesaian penyimpanan tetap mengikuti browser. Pekerjaan belum dipulihkan otomatis setelah ditutup.

## Pengolahan dokumen

Pembacaan matriks dan pembentukan draft dilakukan di browser pengguna. KOMAD menggunakan aturan pemilihan dan penggabungan rumusan untuk membantu penyusunan; keputusan substansi tetap berada pada perancang.

Kata yang belum dikenali kamus belum tentu salah. Rekomendasi ejaan perlu diperiksa berdasarkan konteks sebelum diterapkan.

## Batas dukungan

- Draft → Matriks memerlukan judul Pasal yang dapat dikenali sebagai paragraf atau baris judul. Struktur yang belum jelas perlu dibandingkan dengan sumber. Tabel isi tetap berupa tabel Word di dalam sel; variasi tabel kompleks perlu diperiksa.
- Definisi istilah harus memuat pasangan yang eksplisit menggunakan disingkat/disebut, diikuti adalah/merupakan pada Pasal 1. Pasangan yang bertentangan tidak dijadikan penggantian. Rekomendasi bukan keputusan substansi.

- Variasi susunan tabel dan pengisian matriks dapat memengaruhi pembacaan. Struktur atau sasaran revisi yang belum jelas memerlukan perbaikan pada sumber.
- DOC 97–2003 memiliki keterbatasan pada beberapa jenis gambar, bentuk, dan tabel kompleks. Gunakan DOCX bila tersedia.
- Arah Matriks → Draft mempertahankan bagian lampiran yang memang tersedia pada matriks utama. Tanpa bagian lampiran, halaman lampiran tidak dibuat. Jika rumusan hanya menyebut lampiran yang belum tersedia, catatan dapat dipilih Diisi Nanti. Arah Draft → Matriks hanya membawa judul/kepala dan tanda tangan lampiran; isi rinci sengaja tidak dimasukkan. Data yang kosong tidak diisi otomatis. Tabel lampiran terpisah di luar matriks utama masih perlu digabungkan di Word; orientasi campuran belum dijamin.
- Ketersediaan font dan aplikasi pembuka dokumen dapat memengaruhi pemenggalan halaman. Periksa isi dan tata letak akhir sebelum digunakan.

## Teknologi

| Komponen | Teknologi |
| --- | --- |
| Antarmuka dan pemrosesan | HTML, CSS, JavaScript |
| Pengolahan paket DOCX | JSZip |
| Pratinjau Word | docx-preview |
| Pemeriksaan ejaan | nspell dan kamus offline |
| Kesiapan offline dan pembaruan | Progressive Web App dan Service Worker |

Informasi komponen pihak ketiga tersedia pada [THIRD_PARTY.md](THIRD_PARTY.md).

## Menjalankan secara lokal

Dengan Python 3, jalankan dari folder proyek:

```bash
python3 buka_komad.py
```

Pada Windows, gunakan `BUKA-KOMAD.cmd` bila Python sudah tersedia.

Untuk pengembangan, jalankan tes dengan Node.js dan bentuk ulang cache setelah mengubah aset aplikasi:

```bash
npm test
python3 scripts/build-pwa.py
```

Petunjuk publikasi melalui GitHub Pages tersedia dalam [PANDUAN_GITHUB.md](PANDUAN_GITHUB.md).
