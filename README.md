# Penyesuaian Stok

Aplikasi Streamlit untuk menghitung penyesuaian stok semua barang
sekaligus dan membuat file template impor Accurate (Minus, Plus, dan
gabungan).

Rumus: `Selisih = Stok Opname - (Stok Awal + Mutasi Masuk - Mutasi Keluar)`.
Selisih minus menjadi Pengurangan, plus menjadi Penambahan, nol tidak
masuk template. Baris keterangan saldo awal/akhir/barang di file mutasi
dikeluarkan seperti query manual, supaya tidak dobel dengan stok awal
dari file kuantitas barang per gudang (mis. per 30 Jun).

## Alur aplikasi

1. **Mentahan Yang Di Upload** — kuantitas barang per gudang (stok
   awal), mutasi per gudang, hasil stok opname.
2. **Master Data dan Harga** — daftar barang dan jasa (pemetaan kode
   client ke kode Accurate dan satuan), harga faktur pembelian
   (biaya satuan dari kolom `Sum of Rata Rata`), kuantitas per gudang
   sebagai referensi pengecekan, dan template periode sebelumnya
   (Minus dan Plus boleh di-upload sekaligus) sebagai cadangan biaya
   satuan untuk barang yang tidak ada di faktur pembelian.
3. **Hasil** — ringkasan, tabel Minus/Plus yang bisa diedit, unduhan
   template dan laporan pengecekan.

Format stok opname baru (Desember 2026) juga didukung: kolom
`STOK OPNAME KARAMAT` dan `STOK OPNAME SDIT` dipilih salah satu,
sekali hitung satu gudang, stok awal mengikuti kolom gudang yang sama,
dan mutasi disaring ke gudang yang sama bila file mutasi memuat kolom
nama gudang (file mutasi satu gudang tanpa kolom itu dipakai apa
adanya). Filter kategori barang adalah multi-select dari kolom
`Kategori Barang` file kuantitas per gudang setelah file itu
di-upload. Khusus memilih **Makanan + Minuman** mengikuti query
manual sheet Makanan dan Minuman: stok awal dan opname ikut
memasukkan kategori Bumbu Dapur, mutasi hanya Makanan + Minuman,
baris stok opname kosong (null) dihilangkan, lalu selisihnya dipisah
menjadi Minus dan Plus (selisih 0 tidak masuk keduanya). Memilih
kategori kelompok **Umum** (Aksesoris, Alat Kebersihan, Hampers,
Miscellaneous, dan Umum; Kesehatan hanya ada di file mutasi/opname
dan tidak bisa dipilih dari daftar stok awal) mengikuti query manual
sheet Umum terbaru: stok awal semua kategori dari kolom Total Nama
Gudang, mutasi semua gudang dan semua kategori kecuali ATK, Buku,
Makanan, Minuman, Pustaka Ekraf, Pustaka Ustadz, dan Seragam (jadi
HNI, Alat Kesehatan, dan Bumbu Dapur ikut mutasi), patokan opname
hanya kolom `STOK OPNAME KARAMAT` tanpa filter kategori, baris stok
opname kosong (null) dihilangkan, lalu selisihnya dipisah menjadi
Minus dan Plus. Hasil penyesuaian masuk Gudang Utama Karamat. Pada
sumber powerQuery, sheet Umum dan Makanan dan Minuman juga
menghilangkan baris stok opname null. Nilai opname tidak
wajar seperti barcode dikeluarkan dari hitungan dan dapat diunduh
sebagai Excel data tidak valid terpisah. Menu **Validasi Stok
Opname** membandingkan hasil opname dengan kuantitas barang per
gudang Accurate terbaru. Target total kelompok Umum menyamakan
Total Nama Gudang Accurate dengan opname Karamat dan membuatkan
template koreksi Plus/Minus (koreksi = opname - total Accurate)
supaya hasil akhir di Accurate sama dengan stok opname. Patokannya
hanya barang yang opname-nya ada nilai atau 0; opname null dilewat; barang
opname yang tidak ketemu di kuantitas Accurate dilaporkan terpisah,
tidak dimasukkan diam-diam ke template. Pencocokan cadangan memakai
kode barang bila nama opname beda penulisan dari nama Accurate.

Pengaturan awal mengikuti hasil 27 Nov 2026: pencocokan antar file
memakai nama persis (varian penulisan tidak digabung), stok opname
kosong dikeluarkan dari penyesuaian, dan kolom Unit dikosongkan.
Biaya satuan secara default diambil dari Harga di Faktur pembelian
(kolom `Sum of Rata Rata`), dengan template sebelumnya sebagai
cadangan bila barang tidak ada di faktur. Aturan gudang tetap:
kode SDIT ke Gudang Kantin SD-EKRAF, selain itu ke Gudang Utama
Karamat-EKRAF, untuk Minus maupun Plus. Barang nama bermasalah masuk
daftar konfirmasi, ditaruh di bawah pada output, aman selama stok
opname-nya kosong atau 0, warning bila terisi lebih dari 0. Semua
pengaturan ini bisa diubah di sidebar.

## Menjalankan lokal (Windows)

Klik dua kali `jalankan.bat`, atau:

```bat
py -m pip install -r requirements.txt
py -m streamlit run app.py
```

## Deploy ke Streamlit Community Cloud

1. Buat repository GitHub **private**, lalu upload isi folder ini
   (file `app.py` harus berada di root repository).
2. Buka share.streamlit.io, masuk, hubungkan akun GitHub.
3. Pilih **Create app**, pilih repository, branch `main`, dan file
   `app.py`, lalu **Deploy**.
4. Repository private menghasilkan aplikasi private. Undang viewer
   lewat tombol **Share** dengan email mereka.

## Keamanan data

- `.gitignore` memblokir file Excel/CSV/ZIP agar data kerja tidak ikut
  ter-upload ke GitHub. Hanya `data-contoh/` (data sintetis untuk
  demo) yang dikecualikan.
- File yang di-upload ke aplikasi versi cloud diproses di server
  Streamlit. Untuk data client asli, jalankan aplikasi secara lokal.
- Demo ke orang lain cukup memakai file di `data-contoh/`.
