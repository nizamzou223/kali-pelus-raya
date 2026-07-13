# Update: Export Excel Gaji Mingguan & Bulanan (gaya laporan proyek)

File yang diubah/ditambahkan (timpa file yang sama di project aslimu):

1. src/services/exportService.js
   - Ditambahkan fungsi baru:
     - exportGajiMingguanProyekExcel(rekapRows, periode)
     - exportGajiBulananProyekExcel(rekapRows, bulan, tahun)
   - Fungsi lama TIDAK dihapus, hanya tidak lagi dipanggil dari tombol Excel.

2. src/components/penggajian/GajiMingguan.jsx
   - Tombol "Excel" sekarang memanggil exportGajiMingguanProyekExcel.

3. src/components/penggajian/GajiBulanan.jsx
   - Tombol "Excel" sekarang memanggil exportGajiBulananProyekExcel.

## Format hasil export
Mengikuti gaya file "4 - 11 Juli '26 UIN Purbalingga.xlsx" yang kamu kirim:

- Sheet "Rekap" di paling depan → REKAPITULASI BAYARAN PROYEK, berisi daftar
  total bayaran per kelompok kerja (= Project di aplikasi), ditambah bagian
  "Mingguan" untuk karyawan yang presensinya tidak terhubung ke project mana pun,
  lalu baris "Total Jumlah Bayaran".
- 1 sheet detail per kelompok kerja/Project, berisi:
  - Header PROYEK / KELOMPOK KERJA / PERIODE
  - Tabel: No, Nama, Ket (jabatan), grid Absensi Harian (Minggu Mingguan) atau
    kolom Minggu ke-1..ke-N (Bulanan), Jml Hari, Upah Harian, Jumlah Upah Pokok,
    Jml Jam Lembur, Upah Lembur/Jam, Jumlah Upah Lembur, Bon (potongan kasbon),
    Jml Total
  - Baris "Bayaran" (total) di akhir tabel

## Catatan penting
- Grid absensi harian diambil langsung dari tabel `presensi` (status hadir)
  pada rentang tanggal periode yang dipilih di halaman Gaji Mingguan.
- Nama "kelompok kerja" memakai nama Project yang sudah ada di aplikasi
  (bukan nama subkon manual seperti "Reling"/"Hidran" dari contoh file kamu) —
  karena di sistem, pengelompokan pekerja memang berbasis Project.
  Kalau kamu mau nama kelompok persis seperti di file lama (per subkon),
  pastikan setiap subkon dibuat sebagai Project tersendiri di menu Project.
- Kolom "Bon" memakai potongan kasbon mingguan/bulanan karyawan (dari
  rekap_gaji_mingguan / rekap_gaji_bulanan). Jika satu karyawan bekerja di
  lebih dari satu Project dalam periode yang sama, potongan bon dibagi
  proporsional menurut jumlah hari kerja di masing-masing Project.
- Baris "Jml Total" = Jumlah Upah Pokok + Jumlah Upah Lembur − Bon.
