# Olah Data Nilai Ijazah — Penggabung Nilai Semester

Aplikasi web inovatif yang dirancang untuk memudahkan tenaga pendidik (guru/staf tata usaha) dalam menggabungkan dan memproses nilai rapor siswa dari Semester 1 hingga Semester 6 secara otomatis. Hasil penggabungan ini siap digunakan untuk keperluan penulisan Ijazah atau Leger nilai akhir.

**Dikembangkan oleh:** Tirtandro Meda

## ✨ Fitur Utama

- **Smart Excel Parsing**: Mampu mendeteksi dan membaca berbagai format file Excel (*Standar* maupun *Leger/Rapor* yang melebar ke samping). Mendukung *multi-row headers* dan deteksi metadata kelas otomatis.
- **Dua Mode Upload**:
  - **Mode 1 File/Semester**: Menggabungkan 6 file Excel (1 file untuk tiap semester) yang berisi semua kelas.
  - **Mode Multi-File**: Mengunggah file secara terpisah berdasarkan kelas dan semester (mendukung hingga banyak kelas).
- **Format Output Pivot Table**: Output dirender dalam format pivot modern; satu baris untuk tiap siswa, dan kolom mata pelajaran memanjang ke samping, lengkap dengan rincian nilai S1-S6 serta Rata-rata (RRT).
- **Penggabungan Nilai Otomatis (Merge)**: Siswa yang pindah kelas antar semester akan dilacak otomatis. Pengguna juga dapat mengganti nama mata pelajaran yang berbeda (misal: "Seni 1", "Seni 2") menjadi satu nama yang sama ("Seni Budaya"), dan sistem akan menghitung ulang nilai rata-ratanya secara instan.
- **Numeric Sorting**: Pengurutan mata pelajaran mendukung penomoran (misal: `1. Agama`, `2. PPKN`, `10. Seni`), sehingga urutan kolom di tabel dan Excel akan selalu rapi sesuai keinginan.
- **Export ke Excel**: Hasil akhir dapat diekspor langsung ke format `.xlsx` dengan tampilan header *multi-row* yang presisi.
- **100% Client-Side**: Aplikasi ini murni berjalan di browser Anda. Semua data nilai diproses secara lokal di komputer, menjaga kerahasiaan dan privasi data siswa (tidak ada data yang dikirim ke server).

## 🚀 Cara Penggunaan

1. Buka file `index.html` menggunakan web browser modern (Google Chrome, Firefox, Microsoft Edge, dll).
2. Pilih mode unggah: **Mode 1 File/Semester** atau **Mode File per Kelas**.
3. Unggah (Upload) file Excel nilai rapor (.xlsx, .xls, atau .csv) ke slot semester yang sesuai.
4. Periksa **Pengaturan Kolom** yang terdeteksi otomatis oleh sistem. Sesuaikan kolom Nama, Mata Pelajaran, dan Kelas jika diperlukan.
5. Klik **Gabungkan Nilai**.
6. (Opsional) Gunakan fitur pencarian atau klik icon **"✎ Rename Mapel"** untuk merapikan/menggabungkan nama mata pelajaran.
7. Klik **Export** untuk mengunduh hasil gabungan ke format Excel.

## 🛠️ Teknologi yang Digunakan

- HTML5, CSS3 (Vanilla / Custom Design System)
- JavaScript (ES6+)
- [SheetJS (xlsx.full.min.js)](https://sheetjs.com/) - Untuk membaca dan menulis file Excel.

## 📝 Lisensi

Hak Cipta © Tirtandro Meda. All rights reserved.
