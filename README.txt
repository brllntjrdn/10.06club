10.06 CLUB — LOCAL WEBSITE + GOOGLE SHEETS
==========================================

ISI FOLDER
- index.html  : website katalog, form order, dan tracking (file HTML asli disempurnakan)
- server.js   : server localhost + penghubung aman dari browser ke Apps Script
- Code.gs     : backend Google Apps Script untuk menyimpan dan membaca pesanan
- batch1.jpeg : gambar produk T-Shirt Vol II
- batch2.jpeg : gambar produk X.06CLUB
- batch3.jpeg : gambar produk Ladsclub
- 10.06clubxsgd11.png : poster/pre-order referensi

PERSIAPAN
1. Install Node.js versi 18 atau lebih baru.
2. Buat Google Spreadsheet baru.
3. Dari Spreadsheet, buka Extensions > Apps Script.
4. Ganti isi Code.gs dengan kode dari file Code.gs pada folder ini.
5. Save, pilih fungsi setupSheets, lalu klik Run. Berikan izin akses.
   Fungsi ini membuat tab Orders dan menyimpan ID spreadsheet secara otomatis.
   Jika tab Orders sudah berisi pesanan lama, jalankan fungsi migrateHeaders()
   satu kali untuk menambahkan kolom catatan_seller dan maps_url. Aman dijalankan
   berulang kali dan tidak menghapus data.
6. Di Apps Script klik Deploy > New deployment > Web app.
   - Execute as: Me
   - Who has access: Anyone (dibutuhkan agar server localhost dapat mengirim pesanan).
   Jika akun/organisasi tidak mengizinkan akses Anyone, gunakan kebijakan akses organisasi yang sesuai.
7. Klik Deploy, salin URL Web app yang berakhiran /exec.
8. Buka server.js, ganti nilai GAS_URL dengan URL tersebut.
   Jika Code.gs sudah pernah di-deploy, buka Deploy > Manage deployments,
   edit deployment, pilih New version, lalu klik Deploy agar perubahan aktif.
9. Simpan seluruh file dan gambar dalam satu folder.
10. Buka Terminal pada folder tersebut, jalankan:
      node server.js
11. Buka browser:
      http://localhost:3000

ALUR DATA
Pelanggan mengisi Form Order -> localhost -> server.js -> Apps Script -> Google Sheets (tab Orders).
Kode order dikembalikan ke website. Untuk Tracking Pesanan, pelanggan dapat
mencari menggunakan nama lengkap, nomor HP/WhatsApp, atau kode order. Jika
ditemukan beberapa pesanan, pelanggan dapat memilih kode yang ingin dilihat.
Struk menampilkan jumlah, harga, total, keterangan desain, dan progres pesanan.
Form order juga menyimpan catatan seller dan link Google Maps; keduanya tidak
ditampilkan melalui endpoint tracking publik. Link peta disimpan di kolom
maps_url; pratinjau mengirim query lokasi ke Google Maps. Metode pembayaran
pilihan disimpan di kolom metode_pembayaran. QRIS yang ditampilkan masih demo,
bukan kode yang dapat dipakai untuk menerima pembayaran; gunakan transfer BCA
sampai QRIS resmi tersedia.

DASHBOARD ADMIN
Tab Orders tetap menjadi sumber data utama agar penyimpanan dan tracking tidak
berubah. Header dibekukan, kolom penting dirapikan, dan filter tersedia untuk
mencari pesanan. Tab Dashboard menampilkan jumlah pesanan, ringkasan status,
total nilai pesanan, 10 pesanan terbaru beserta metode pembayaran, serta grafik
status.

Pada spreadsheet baru, jalankan setupSheets() dari Apps Script. Untuk
spreadsheet yang sudah memiliki data, simpan Code.gs terbaru lalu jalankan
setupAdminDashboard() satu kali dari editor Apps Script. Fungsi ini menambahkan
header baru yang diperlukan, membuat atau memperbarui tampilan Dashboard, dan
tidak menghapus data di Orders.
Jalankan kembali fungsi yang sama jika ingin membangun ulang tab Dashboard;
isi dan grafik yang dibuat manual pada tab Dashboard akan diganti.
Untuk menyimpan pilihan metode pembayaran dari website, setelah menyimpan
Code.gs buka Deploy > Manage deployments, edit deployment, pilih New version,
lalu Deploy. Pembaruan tampilan saja tidak memerlukan deploy ulang. Batasi
akses spreadsheet hanya untuk admin karena tab Orders memuat nomor WhatsApp,
alamat, catatan seller, dan link Maps.

PEMBAYARAN
Form order menyediakan Transfer Bank BCA (rekening 6395493195, a.n.
BRILLIANT JORDAN) dan QRIS Demo. QRIS Demo sengaja bukan QR pembayaran dan
ditandai tidak aktif; pelanggan tidak boleh memindai atau menggunakannya.
Pelanggan tetap perlu mengirim bukti transfer melalui WhatsApp untuk metode
transfer. Ganti QRIS Demo dengan QR resmi sebelum menawarkan pembayaran QRIS
sungguhan.

DETAIL PRODUK
Tombol "Lihat Detail" menampilkan spesifikasi produk dan tabel panduan ukuran.
Tombol mode gelap/terang tersedia di bar atas, di sebelah kiri tombol pencarian.
Spesifikasi produk dapat diperbarui pada properti detail di array P dalam
index.html. Periksa kembali satuan panduan ukuran sebelum memublikasikan.

MENGELOLA PESANAN
Buka tab Orders di Google Sheets. Satu baris = satu pesanan.
Kolom status_index mengendalikan tracking:
  0 = Menunggu status / pembayaran
  1 = Antrean Desain
  2 = Proses Sablon
  3 = QC & Finishing
  4 = Dikirim
  5 = Selesai

Saat status berubah, isi timestamp tahap terkait:
  desain_at, sablon_at, qc_at, dikirim_at, diterima_at.
Untuk pengiriman, isi ekspedisi, nomor_resi, estimasi_tiba.
Untuk menampilkan tanda foto tersedia, isi URL pada foto_desain_url,
foto_sablon_url, atau foto_qc_url. Versi HTML saat ini menampilkan indikator
ketersediaan foto, belum menampilkan file foto secara langsung.

CATATAN PENTING
- Harga server diset sesuai data produk di HTML: Vol II Rp110.000,
  Ladsclub Rp125.000, X.06CLUB harga 0 (dikonfirmasi admin).
  Jika harga berubah, sesuaikan juga daftar prices di Code.gs.
- Website hanya berjalan di laptop melalui localhost. Google Apps Script
  tetap merupakan endpoint internet yang menerima data dari website.
  Spreadsheet sebaiknya hanya dibagikan kepada admin yang berwenang.
- Endpoint tracking hanya mengirim nama tersamarkan, item, status, waktu,
  estimasi, dan informasi resi. Nomor WhatsApp dan alamat lengkap tidak
  ditampilkan di halaman tracking. Pencarian nama dan nomor HP dicocokkan
  persis dengan data di pesanan; pencarian nomor menormalkan awalan 0/+62.
- Ini adalah fondasi mockup operasional. Sebelum dipakai menerima pembayaran
  sungguhan, tambahkan verifikasi pembayaran, validasi admin, dan kebijakan
  privasi. Jangan masukkan data pelanggan nyata saat uji coba awal.
