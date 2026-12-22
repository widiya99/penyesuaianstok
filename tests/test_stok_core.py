"""Tes logika inti dengan data SINTETIS (bukan data asli).

Jalankan dari folder app-v1:
    python -m pytest tests/ -q      (bila pytest terpasang)
    python tests/test_stok_core.py  (tanpa pytest)
"""
import io
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from stok_core import (MODE_HISTORIS, MODE_JENJANG, MODE_KODE_SDIT,
                       MODE_SATU, TEMPLATE_HEADERS,
                       Baris, Pengaturan, baris_template,
                       gabung_sumber_biaya, gabung_tiga_sumber, laporan_cek,
                       lengkapkan_baris_template, normalisasi_nama,
                       daftar_kategori, gudang_dari_opsi_opname,
                       hilangkan_opname_kosong, kategori_makanan_minuman,
                       KATEGORI_MUTASI_UMUM_KECUALI, KATEGORI_UMUM,
                       kategori_umum,
                       kategori_per_sumber,
                       opsi_kolom_opname, parse_biaya_kuantitas, parse_master,
                       parse_mutasi,
                       parse_opname, parse_opname_detail, parse_sheet_query,
                       parse_stok_awal, parse_sumber_biaya, proses,
                       read_sheets_xml, sheet_kandidat, terapkan_master,
                       tulis_data_tidak_valid_xlsx, tulis_template_xlsx,
                       template_koreksi_dari_validasi,
                       tulis_validasi_xlsx, validasi_opname)


def contoh():
    return [
        # selisih = 8 - (10+2-1) = -3  (minus, SDIT)
        Baris("Seragam SDIT Contoh A", "KODE-A", 10, 2, 1, 8),
        # selisih = 5 - (1+0-0) = +4   (plus, TKIT)
        Baris("Seragam TKIT Contoh B", "KODE-B", 1, 0, 0, 5),
        # selisih 0
        Baris("Seragam SDIT Contoh C", "KODE-C", 3, 1, 1, 3),
        # opname kosong, stok sistem 2 -> minus 2 bila kosong=0
        Baris("Seragam Taud Contoh D", "", 2, 0, 0, None),
        # kode panjang >30, plus 1
        Baris("Barang Contoh E", "X" * 35, 0, 0, 0, 1),
    ]


def test_rumus_dan_hitung():
    h = proses(contoh(), Pengaturan(so_kosong_sebagai_nol=True))
    assert h["total"] == 5
    assert len(h["nol"]) == 1
    assert len(h["minus"]) == 2 and h["qty_minus"] == 5
    assert len(h["plus"]) == 2 and h["qty_plus"] == 5


def test_mode_gudang():
    # Aturan utama: kode SDIT -> Kantin SD, selain itu -> Karamat.
    p = Pengaturan(gudang_sd="G-SD", gudang_tk="G-KARAMAT",
                   so_kosong_sebagai_nol=True)
    assert p.mode_gudang == MODE_KODE_SDIT
    h = proses(contoh(), p)
    gudang = {b.nama: b.gudang for b in h["minus"] + h["plus"]}
    assert gudang["Seragam SDIT Contoh A"] == "G-SD"       # minus SDIT
    assert gudang["Seragam TKIT Contoh B"] == "G-KARAMAT"  # plus non-SDIT
    assert gudang["Seragam Taud Contoh D"] == "G-KARAMAT"  # minus non-SDIT
    assert gudang["Barang Contoh E"] == "G-KARAMAT"        # selain SDIT

    p = Pengaturan(mode_gudang=MODE_HISTORIS, gudang_sd="G-SD",
                   gudang_tk="G-TK", so_kosong_sebagai_nol=True)
    h = proses(contoh(), p)
    gudang = {b.nama: b.gudang for b in h["minus"] + h["plus"]}
    assert gudang["Seragam SDIT Contoh A"] == "G-SD"    # minus SDIT
    assert gudang["Seragam Taud Contoh D"] == "G-TK"    # minus Taud
    assert gudang["Seragam TKIT Contoh B"] == "G-SD"    # plus: historis semua SD

    p.mode_gudang = MODE_JENJANG
    h = proses(contoh(), p)
    gudang = {b.nama: b.gudang for b in h["minus"] + h["plus"]}
    assert gudang["Seragam TKIT Contoh B"] == "G-TK"    # plus ikut jenjang

    p.mode_gudang = MODE_SATU
    p.gudang_satu = "G-SATU"
    h = proses(contoh(), p)
    assert all(b.gudang == "G-SATU" for b in h["minus"] + h["plus"])


def test_opname_kosong_toggle():
    h = proses(contoh(), Pengaturan(so_kosong_sebagai_nol=False))
    assert len(h["dilewati"]) == 1
    assert len(h["minus"]) == 1 and h["qty_minus"] == 3


def test_peringatan_kode_dan_biaya():
    h = proses(contoh(), Pengaturan(so_kosong_sebagai_nol=True))
    semua = {b.nama: " ".join(b.peringatan) for b in h["minus"] + h["plus"]}
    assert "Kode kosong" in semua["Seragam Taud Contoh D"]
    assert ">30" in semua["Barang Contoh E"]
    assert "Biaya satuan kosong" in semua["Seragam SDIT Contoh A"]
    # kode kosong diisi nama, kode panjang tidak dipotong
    d = next(b for b in h["minus"] if b.nama.endswith("Contoh D"))
    assert baris_template(d, -2, Pengaturan())["Kode"] == d.nama
    e = next(b for b in h["plus"] if b.nama.endswith("Contoh E"))
    assert len(baris_template(e, 1, Pengaturan())["Kode"]) == 35


def test_prioritas_biaya():
    sumber = {"harga": {"seragam sdit contoh a": 1000},
              "template_sebelumnya": {"seragam sdit contoh a": 2000}}
    # Default: Harga di Faktur pembelian dulu, template jadi cadangan.
    h = proses(contoh(), Pengaturan(), sumber)
    a = next(b for b in h["minus"] if b.nama.endswith("Contoh A"))
    assert a.biaya == 1000 and a.sumber_biaya == "harga"
    p = Pengaturan(prioritas_biaya=("template_sebelumnya", "harga"))
    h = proses(contoh(), p, sumber)
    a = next(b for b in h["minus"] if b.nama.endswith("Contoh A"))
    assert a.biaya == 2000


def test_nama_mirip_tidak_digabung():
    baris = [Baris("Kerudung - M", "", 0, 0, 0, 1),
             Baris("Kerudung-M", "", 0, 0, 0, 2),
             Baris("KERUDUNG  -  M", "", 0, 0, 0, 3)]
    h = proses(baris, Pengaturan())
    assert len(h["plus"]) == 3                    # tetap 3 baris terpisah
    assert len(h["nama_mirip"]) == 1 and len(h["nama_mirip"][0]) == 3


def _xlsx_sintetis():
    from openpyxl import Workbook
    wb = Workbook()
    ws = wb.active
    ws.title = "Sheet3"
    ws.append(["Nama Barang2", "Kode Barang2", "31 Jan 26", "Mutasi Masuk",
               "Mutasi Keluar", "Stok Opname 27 nov", "Selisih Mutasi",
               "STOK 31 Okt", "Selisih"])
    ws.append(["Seragam SDIT Contoh A", "KODE-A", 10, 2, 1, 8, 1, 11, -3])
    ws.append(["Seragam TKIT Contoh B", "KODE-B", 1, 0, 0, 5, 0, 1, 4])
    ws2 = wb.create_sheet("Lain")
    ws2.append(["acak", "saja"])
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def test_baca_query_xml_dan_parse():
    sheets = read_sheets_xml(_xlsx_sintetis())
    assert sheet_kandidat(sheets) == ["Sheet3"]
    baris = parse_sheet_query(sheets["Sheet3"])
    assert [b.nama for b in baris] == ["Seragam SDIT Contoh A",
                                       "Seragam TKIT Contoh B"]
    assert baris[0].stok_awal == 10 and baris[0].stok_opname == 8
    h = proses(baris, Pengaturan())
    assert h["qty_minus"] == 3 and h["qty_plus"] == 4


def test_sumber_biaya_dan_template_output():
    from openpyxl import Workbook, load_workbook
    wb = Workbook()
    ws = wb.active
    ws.title = "Template"
    ws.append(TEMPLATE_HEADERS)
    ws.append(["Seragam SDIT Contoh A", "KODE-A", None, 3, 1500, "G-SD",
               "Pengurangan"] + [None] * 8)
    buf = io.BytesIO()
    wb.save(buf)
    peta = parse_sumber_biaya(read_sheets_xml(buf.getvalue()))
    assert peta["seragam sdit contoh a"][0] == 1500

    h = proses(contoh(), Pengaturan())
    rows = [baris_template(b, b.selisih(), Pengaturan()) for b in h["minus"]]
    wb2 = load_workbook(io.BytesIO(tulis_template_xlsx(rows)))
    ws2 = wb2["Template"]
    assert [c.value for c in ws2[1]] == TEMPLATE_HEADERS
    assert ws2.max_row == 1 + len(rows)
    assert "Laporan Pengecekan" in laporan_cek(h, Pengaturan())


def test_normalisasi_dan_tiga_file():
    # Varian penulisan menjadi kunci yang sama.
    assert normalisasi_nama("Kerudung - M") == normalisasi_nama("Kerudung M")
    assert normalisasi_nama("Set-Akhwat-CUSTOM") == \
        normalisasi_nama("Set-Akhwat-Custom")
    assert normalisasi_nama("Akhwat  L") == normalisasi_nama("Akhwat L")

    stok = {"S": [(1, ["Nama Barang", "Kode Barang", "Kategori Barang",
                        "Total Nama Gudang"]),
                  (2, ["", "", "", "Kuantitas"]),
                  (3, ["Seragam SDIT Contoh A", "KODE-A", "Seragam", "10"]),
                  (4, ["Seragam TKIT Kerudung M", "100014", "Seragam", "0"]),
                  (5, ["Barang Lain", "KODE-X", "Makanan", "99"])]}
    mutasi = {"M": [(1, ["Kode Barang", "Nama Barang", "Deskripsi",
                          "Masuk", "Keluar", "Kategori Barang"]),
                    (2, ["KODE-A", "Seragam SDIT Contoh A",
                         "Saldo Barang per 30 Oct 2026", "10", "0",
                         "Seragam"]),
                    (3, ["KODE-A", "Seragam SDIT Contoh A",
                         "Saldo Awal per 30 Jun 2026", "10", "0",
                         "Seragam"]),
                    (4, ["KODE-A", "Seragam SDIT Contoh A",
                         "Saldo Akhir per 30 Jun 2026", "10", "0",
                         "Seragam"]),
                    (5, ["KODE-A", "Seragam SDIT Contoh A", "Penjualan",
                         "2", "1", "Seragam"])]}
    so = {"SO": [(1, ["Nama Barang", "Kategori Barang", "Kode Barang",
                       "Hasil Stok Opname OKT", "Hasil Stok Opname NOV"]),
                 (2, ["Seragam SDIT Contoh A", "Seragam", "KODE-A", "9", "8"]),
                 (3, ["Seragam TKIT Kerudung - M", "Seragam", "", "0", "5"]),
                 (4, ["Seragam SDIT Hanya Opname", "Seragam", "", "0", "2"])]}
    a = parse_stok_awal(stok)
    assert len(a) == 2  # kategori Makanan terfilter
    m = parse_mutasi(mutasi)
    assert m["Seragam SDIT Contoh A"]["masuk"] == 2
    opsi = opsi_kolom_opname(so)
    assert len(opsi) == 2
    o = parse_opname(so, opsi[-1][0], opsi[-1][1])
    baris, laporan = gabung_tiga_sumber(a, m, o)
    h = proses(baris, Pengaturan())
    # A: 8-(10+2-1)=-3 minus; nama persis: Kerudung M (stok awal, opname
    # kosong) dikeluarkan, Kerudung - M (opname) +5; Hanya Opname +2.
    assert h["qty_minus"] == 3 and h["qty_plus"] == 7
    assert len(h["dilewati"]) == 1
    masalah = {x["nama"]: " ".join(x["masalah"]) for x in laporan}
    assert "tidak digabung" in masalah["Seragam TKIT Kerudung - M"]
    assert "tidak ada di stok awal" in masalah["Seragam SDIT Hanya Opname"]
    # Stok opname terisi -> Warning, barisnya di bawah pada output,
    # dan Keterangan template berisi warning.
    status = {x["nama"]: x["status"] for x in laporan}
    assert status["Seragam TKIT Kerudung - M"] == "Warning"
    assert status["Seragam TKIT Kerudung M"] == "Aman"
    assert h["plus"][-1].nama_perlu_perhatian
    kerudung = next(b for b in h["plus"]
                    if b.nama == "Seragam TKIT Kerudung - M")
    assert "WARNING" in baris_template(kerudung, 5, Pengaturan())["Keterangan"]
    # Nama bermasalah tetapi stok opname kosong -> Aman, tanpa warning.
    aman = Baris("Seragam SDIT Contoh Aman", "KODE-AMAN", 2, 0, 0, None)
    aman.nama_perlu_perhatian = True
    aman.keterangan_nama = "Ada di stok awal, tidak ada di opname"
    h2 = proses([aman], Pengaturan())
    assert baris_template(aman, -2, Pengaturan())["Keterangan"] is None
    assert not any("WARNING" in x for x in aman.peringatan)


def test_master_pemetaan_kode():
    master_sheets = {"Daftar": [
        (1, ["Kategori Barang", "Kode Barang", "Nama Barang",
             "Nama Satuan", "Harga Beli", "Harga Jual"]),
        (2, ["Seragam", "KODE-ACC-A", "Seragam SDIT Contoh A", "pcs",
             "1000", "2000"]),
        (3, ["Seragam", "100014", "Seragam TKIT Kerudung M", "pcs",
             "0", "0"])]}
    master = parse_master(master_sheets)
    baris = [Baris("Seragam SDIT Contoh A", "kode-client-a", 0, 0, 0, 1),
             Baris("Seragam TKIT Kerudung - M", "", 0, 0, 0, 1),
             Baris("Barang Tidak Ada", "X", 0, 0, 0, 1)]
    laporan = terapkan_master(baris, master)
    assert baris[0].kode == "KODE-ACC-A" and baris[0].unit == ""
    assert baris[1].kode == "100014"  # cocok setelah normalisasi nama
    status = {x["nama"]: x["status"] for x in laporan}
    assert status["Barang Tidak Ada"] == "Tidak ketemu di master"


def test_biaya_pivot_rata_rata():
    sheets = {
        "Sheet1": [(1, ["Row Labels", "Sum of Kuantitas",
                        "Sum of Total Harga", "Sum of Rata Rata"]),
                   (2, ["Seragam SDIT Contoh A", "10", "500000", "50000"])],
        "Rincian": [(1, ["Nama Barang", "@Harga", "Total Harga"]),
                    (2, ["Seragam SDIT Contoh A", "51000", "510000"])],
    }
    peta = parse_sumber_biaya(sheets)
    assert peta["seragam sdit contoh a"][0] == 50000  # Sum of Rata Rata


def test_gabung_template_minus_plus():
    minus = {"Template": [(1, ["Nama Barang", "Biaya Satuan"]),
                          (2, ["Barang A", "1000"])]}
    plus = {"Template": [(1, ["Nama Barang", "Biaya Satuan"]),
                         (2, ["Barang B", "2000"]),
                         (3, ["Barang A", "9999"])]}
    peta = gabung_sumber_biaya([minus, plus])
    assert peta["barang a"][0] == 1000  # file pertama menang
    assert peta["barang b"][0] == 2000


def test_lengkapkan_baris_template_pertahankan_keterangan():
    # Regresi: Keterangan WARNING per baris tidak boleh hilang/tertukar
    # saat baris tabel hasil edit dilengkapi menjadi 15 kolom template.
    edited = [
        {"Nama Barang": "Barang A", "Kode": "A", "Unit": "",
         "Kuantitas": 1, "Biaya Satuan": 1000, "Gudang": "G1",
         "Tipe Penyesuaian": "Pengurangan", "Keterangan": ""},
        {"Nama Barang": "Barang B", "Kode": "B", "Unit": "",
         "Kuantitas": 2, "Biaya Satuan": 0, "Gudang": "G2",
         "Tipe Penyesuaian": "Penambahan",
         "Keterangan": "WARNING: nama berbeda"},
    ]
    lengkap = lengkapkan_baris_template(edited)
    assert [list(r) for r in lengkap] == [TEMPLATE_HEADERS] * 2
    assert lengkap[0]["Keterangan"] is None
    assert lengkap[1]["Keterangan"] == "WARNING: nama berbeda"
    assert lengkap[1]["Biaya Satuan"] == 0  # nol bukan kosong
    assert lengkap[0]["No. Seri/Produksi Aktif"] is None


def test_format_baru_multi_kategori_dan_validasi():
    # Data sintetis format baru: SO dipisah Karamat/SDIT, sekali hitung
    # satu gudang; barcode dikeluarkan ke Excel terpisah.
    kuantitas = {"K": [
        (5, ["Nama Barang", "", "", "Kode Barang", "Kategori Barang",
             "Gudang Kantin SD-EKRAF", "", "Gudang Utama Karamat-EKRAF",
             "", "Total Nama Gudang"]),
        (6, ["", "", "", "", "", "Kuantitas", "Total Biaya", "Kuantitas",
             "Total Biaya", "Kuantitas"]),
        (7, ["Buku Contoh A", "", "", "BUKU-A", "Pustaka Ekraf",
             "9", "0", "50", "0", "59"]),
        (8, ["Buku Contoh B", "", "", "BUKU-B", "Pustaka Ustadz",
             "0", "0", "20", "0", "20"]),
        (9, ["Makanan Contoh", "", "", "1001", "Makanan",
             "0", "0", "3", "0", "3"]),
    ]}
    assert daftar_kategori(kuantitas) == [
        "Makanan", "Pustaka Ekraf", "Pustaka Ustadz"]
    karamat = parse_stok_awal(
        kuantitas, ["Pustaka Ekraf", "Pustaka Ustadz"], gudang="karamat")
    assert karamat["Buku Contoh A"]["qty"] == 50
    assert "Makanan Contoh" not in karamat  # multi-select kategori
    sdit = parse_stok_awal(kuantitas, [], gudang="sdit")
    assert sdit["Buku Contoh A"]["qty"] == 9

    so = {"SO": [
        (5, ["", "Kategori Barang", "Kode Barang", "Nama Barang",
             "Nama Satuan", "STOK OPNAME KARAMAT", "STOK OPNAME SDIT"]),
        (6, ["", "Pustaka Ekraf", "BUKU-A", "Buku Contoh A", "pcs",
             "50", "9"]),
        (7, ["", "Pustaka Ustadz", "BUKU-B", "Buku Contoh B", "pcs",
             "18", ""]),
        (8, ["", "Makanan", "1001", "Makanan Contoh", "pcs",
             "8996001313633", ""]),
    ]}
    opsi = opsi_kolom_opname(so)
    assert [gudang_dari_opsi_opname(o[2]) for o in opsi] == [
        "karamat", "sdit"]
    opname, tidak_valid, duplikat = parse_opname_detail(
        so, opsi[0][0], opsi[0][1], ["Pustaka Ekraf", "Pustaka Ustadz"])
    assert opname["Buku Contoh A"]["so"] == 50
    assert len(tidak_valid) == 1
    assert duplikat == []
    assert tidak_valid[0]["nama"] == "Makanan Contoh"
    # Barcode tidak masuk hitungan walau kategorinya dipilih.
    opname_all, _, _ = parse_opname_detail(so, opsi[0][0], opsi[0][1], [])
    assert opname_all["Makanan Contoh"]["so"] is None
    from openpyxl import load_workbook
    wb = load_workbook(io.BytesIO(tulis_data_tidak_valid_xlsx(tidak_valid)))
    assert wb["Data Tidak Valid"].max_row == 2

    hasil = validasi_opname(opname, karamat)
    status = {x["nama"]: x["status"] for x in hasil}
    assert status == {"Buku Contoh A": "Cocok", "Buku Contoh B": "Beda"}
    assert hasil[-1]["status"] == "Beda"  # bermasalah di bawah
    wb2 = load_workbook(io.BytesIO(tulis_validasi_xlsx(hasil)))
    assert wb2["Validasi Stok Opname"].max_row == 3


def test_alias_ukuran_opsional():
    stok = {"Kerudung - M": dict(nama="Kerudung - M",
                                 varian={"Kerudung - M"}, kode="K-M", qty=10)}
    opname = {"Kerudung M": dict(nama="Kerudung M", varian={"Kerudung M"},
                                 kode="K-M", so=10)}
    baris, _ = gabung_tiga_sumber(stok, {}, opname)
    assert len(baris) == 2  # default nama persis, tidak digabung
    baris, _ = gabung_tiga_sumber(stok, {}, opname, alias_ukuran=True)
    assert len(baris) == 1 and baris[0].selisih(False) == 0


def test_biaya_dari_kuantitas_stok_awal():
    sheets = {"K": [
        (1, ["Nama Barang", "Kode Barang", "Kategori Barang",
             "Total Nama Gudang", ""]),
        (2, ["", "", "", "Kuantitas", "Total Biaya"]),
        (3, ["Barang Contoh", "K1", "Seragam", "4", "120000"]),
        (4, ["Barang Nol", "K2", "Seragam", "0", "0"]),
    ]}
    peta = parse_biaya_kuantitas(sheets)
    assert peta["barang contoh"][0] == 30000
    assert "barang nol" not in peta


def test_opname_nama_dobel_warning():
    so = {"SO": [
        (1, ["Kategori Barang", "Kode Barang", "Nama Barang",
             "Nama Satuan", "STOK OPNAME KARAMAT", "STOK OPNAME SDIT"]),
        (2, ["Seragam", "K-XL", "Kerudung XL", "pcs", "2", "2"]),
        (3, ["Seragam", "K-XL", "Kerudung XL", "pcs", "0", "0"]),
    ]}
    opname, _tidak_valid, duplikat = parse_opname_detail(so, "SO", 4, [])
    assert opname["Kerudung XL"]["so"] == 2  # tetap dijumlahkan
    assert len(duplikat) == 1
    assert duplikat[0]["nama"] == "Kerudung XL"
    assert [b["baris_excel"] for b in duplikat[0]["baris"]] == [2, 3]
    # Warning dobel juga harus masuk laporan pengecekan unduhan.
    hasil = {"total": 1, "nol": [], "minus": [], "plus": [],
             "dilewati": [], "qty_minus": 0, "qty_plus": 0,
             "nama_mirip": []}
    laporan = laporan_cek(hasil, Pengaturan(), duplikat)
    assert "WARNING nama barang dobel" in laporan
    assert "Kerudung XL (2 baris)" in laporan
    assert "baris 2" in laporan and "baris 3" in laporan


def test_makanan_minuman_ikut_query_manual():
    # Patokan sheet Makanan dan Minuman: stok awal + Bumbu Dapur,
    # mutasi tanpa Bumbu Dapur, opname null dihilangkan, lalu
    # selisih dipisah Minus/Plus (0 tidak masuk keduanya).
    assert kategori_makanan_minuman(["Makanan", "Minuman"])
    sumber = kategori_per_sumber(["Makanan", "Minuman"])
    assert sumber["stok_awal"] == ["Makanan", "Minuman", "Bumbu Dapur"]
    assert sumber["opname"] == ["Makanan", "Minuman", "Bumbu Dapur"]
    assert sumber["mutasi"] == ["Makanan", "Minuman"]
    # Bumbu Dapur dipilih manual pun mutasinya tetap dikeluarkan.
    sumber = kategori_per_sumber(["Makanan", "Minuman", "Bumbu Dapur"])
    assert sumber["mutasi"] == ["Makanan", "Minuman"]
    # Kategori lain tidak berubah.
    assert kategori_per_sumber(["Seragam"]) == dict(
        stok_awal=["Seragam"], mutasi=["Seragam"], opname=["Seragam"])

    kuantitas = {"K": [
        (1, ["Nama Barang", "Kode Barang", "Kategori Barang",
             "Gudang Kantin SD-EKRAF", "Gudang Utama Karamat-EKRAF",
             "Total Nama Gudang"]),
        (2, ["", "", "", "Kuantitas", "Kuantitas", "Kuantitas"]),
        (3, ["Makanan Contoh", "M1", "Makanan", "0", "10", "10"]),
        (4, ["Minuman Contoh", "M2", "Minuman", "0", "5", "5"]),
        (5, ["Bumbu Contoh", "B1", "Bumbu Dapur", "0", "7", "7"]),
        (6, ["Seragam Contoh", "S1", "Seragam", "0", "99", "99"]),
        (7, ["Makanan Null Contoh", "M3", "Makanan", "0", "4", "4"]),
    ]}
    mutasi_sheets = {"M": [
        (1, ["Kode Barang", "Nama Barang", "Deskripsi", "Masuk",
             "Keluar", "Nama Kategori Barang Barang & Jasa",
             "Nama Gudang"]),
        (2, ["M1", "Makanan Contoh", "Penjualan", "0", "3",
             "Makanan", "Gudang Utama Karamat-EKRAF"]),
        (3, ["M1", "Makanan Contoh", "Penjualan", "0", "100",
             "Makanan", "Gudang Kantin SD-EKRAF"]),
        (4, ["B1", "Bumbu Contoh", "Pembelian", "50", "0",
             "Bumbu Dapur", "Gudang Utama Karamat-EKRAF"]),
        (5, ["M2", "Minuman Contoh", "Saldo Barang per 30 Oct 2026",
             "5", "0", "Minuman", "Gudang Utama Karamat-EKRAF"]),
    ]}
    so = {"SO": [
        (1, ["Kategori Barang", "Kode Barang", "Nama Barang",
             "Nama Satuan", "STOK OPNAME KARAMAT", "STOK OPNAME SDIT"]),
        (2, ["Makanan", "M1", "Makanan Contoh", "pcs", "6", ""]),
        (3, ["Minuman", "M2", "Minuman Contoh", "pcs", "8", ""]),
        (4, ["Bumbu Dapur", "B1", "Bumbu Contoh", "pcs", "7", ""]),
        (5, ["Makanan", "M3", "Makanan Null Contoh", "pcs", "", ""]),
        (6, ["Seragam", "S1", "Seragam Contoh", "pcs", "0", ""]),
    ]}
    stok_awal = parse_stok_awal(
        kuantitas, sumber["stok_awal"], gudang="karamat")
    assert set(stok_awal) == {"Makanan Contoh", "Minuman Contoh",
                              "Bumbu Contoh", "Makanan Null Contoh"}
    mutasi = parse_mutasi(mutasi_sheets, sumber["mutasi"],
                          gudang="karamat")
    # Mutasi Kantin SD dan Bumbu Dapur tidak ikut; saldo dikeluarkan.
    assert mutasi["Makanan Contoh"]["keluar"] == 3
    assert "Bumbu Contoh" not in mutasi
    opsi = opsi_kolom_opname(so)
    opname, _tidak_valid, _duplikat = parse_opname_detail(
        so, opsi[0][0], opsi[0][1], sumber["opname"])
    baris, laporan = gabung_tiga_sumber(stok_awal, mutasi, opname)
    baris, laporan = hilangkan_opname_kosong(baris, laporan)
    # Opname null hilang; opname terisi 0 kategori lain tidak ikut.
    assert {b.nama for b in baris} == {
        "Makanan Contoh", "Minuman Contoh", "Bumbu Contoh"}
    hasil = proses(baris, Pengaturan())
    # Makanan: 6-(10-3)=-1 minus. Minuman: 8-5=+3 plus.
    # Bumbu: 7-7=0, mutasi Bumbu tidak dihitung.
    assert [b.nama for b in hasil["minus"]] == ["Makanan Contoh"]
    assert hasil["qty_minus"] == 1
    assert [b.nama for b in hasil["plus"]] == ["Minuman Contoh"]
    assert hasil["qty_plus"] == 3
    assert [b.nama for b in hasil["nol"]] == ["Bumbu Contoh"]
    assert hasil["dilewati"] == []


def test_umum_ikut_query_manual():
    # Patokan sheet Umum terbaru: stok awal semua kategori total
    # gudang, mutasi semua kategori kecuali ATK/Buku/Makanan/
    # Minuman/Pustaka Ekraf/Pustaka Ustadz/Seragam, patokan opname
    # hanya kolom Karamat tanpa filter kategori, null dihilangkan.
    assert kategori_umum(KATEGORI_UMUM)
    assert not kategori_umum(["Umum"])
    # Kesehatan tidak ada di daftar kategori file kuantitas, jadi
    # pilihan seperti di aplikasi (tanpa Kesehatan, dengan kategori
    # lain) tetap memicu kelompok Umum dan mutasinya mengikuti
    # daftar pengecualian query terbaru.
    pilihan_app = ["Aksesoris", "Alat Kebersihan", "Alat Kesehatan",
                   "APE dalam", "Bumbu Dapur", "Hampers", "HNI",
                   "Miscellaneous", "Umum"]
    assert kategori_umum(pilihan_app)
    assert kategori_per_sumber(pilihan_app)["mutasi"] == {
        "kecuali": KATEGORI_MUTASI_UMUM_KECUALI}
    sumber = kategori_per_sumber(KATEGORI_UMUM)
    assert sumber["stok_awal"] == []  # kosong = semua kategori
    assert sumber["mutasi"] == {"kecuali": KATEGORI_MUTASI_UMUM_KECUALI}
    assert sumber["opname"] == []

    kuantitas = {"K": [
        (1, ["Nama Barang", "Kode Barang", "Kategori Barang",
             "Gudang Kantin SD-EKRAF", "Gudang Utama Karamat-EKRAF",
             "Total Nama Gudang"]),
        (2, ["", "", "", "Kuantitas", "Kuantitas", "Kuantitas"]),
        (3, ["Umum Contoh", "U1", "Umum", "1", "9", "10"]),
        (4, ["Seragam Contoh", "S1", "Seragam", "0", "99", "99"]),
        (5, ["Umum Null Contoh", "U2", "Miscellaneous", "0", "4", "4"]),
    ]}
    mutasi_sheets = {"M": [
        (1, ["Kode Barang", "Nama Barang", "Deskripsi", "Masuk",
             "Keluar", "Nama Kategori Barang Barang & Jasa",
             "Nama Gudang"]),
        (2, ["U1", "Umum Contoh", "Penjualan", "0", "3",
             "Umum", "Gudang Kantin SD-EKRAF"]),
        (3, ["S1", "Seragam Contoh", "Penjualan", "0", "50",
             "Seragam", "Gudang Utama Karamat-EKRAF"]),
        (4, ["U1", "Umum Contoh", "Saldo Barang per 30 Jun 2026",
             "10", "0", "Umum", "Gudang Utama Karamat-EKRAF"]),
        (5, ["H1", "HNI Contoh", "Penyesuaian", "5", "1",
             "HNI", "Gudang Utama Karamat-EKRAF"]),
        (6, ["A1", "ATK Contoh", "Penjualan", "0", "7",
             "ATK", "Gudang Utama Karamat-EKRAF"]),
    ]}
    so = {"SO": [
        (1, ["Kategori Barang", "Kode Barang", "Nama Barang",
             "Nama Satuan", "STOK OPNAME"]),
        (2, ["Umum", "U1", "Umum Contoh", "pcs", "6"]),
        # Kategori di luar enam kelompok Umum tetap ikut opname.
        (3, ["HNI", "S1", "Seragam Contoh", "pcs", "99"]),
        (4, ["Miscellaneous", "U2", "Umum Null Contoh", "pcs", ""]),
        (5, ["Aksesoris", "U3", "Opname Saja Contoh", "pcs", "2"]),
    ]}
    stok_awal = parse_stok_awal(kuantitas, sumber["stok_awal"])
    # Stok awal total semua gudang, semua kategori.
    assert stok_awal["Umum Contoh"]["qty"] == 10
    assert stok_awal["Seragam Contoh"]["qty"] == 99
    mutasi = parse_mutasi(mutasi_sheets, sumber["mutasi"])
    # Mutasi semua gudang; HNI ikut, Seragam/ATK dan saldo tidak ikut.
    assert mutasi["Umum Contoh"]["keluar"] == 3
    assert mutasi["HNI Contoh"]["masuk"] == 5
    assert "Seragam Contoh" not in mutasi
    assert "ATK Contoh" not in mutasi
    opsi = opsi_kolom_opname(so)
    assert opsi == [("SO", 4, "SO — STOK OPNAME")]
    opname, _tidak_valid, _duplikat = parse_opname_detail(
        so, opsi[0][0], opsi[0][1], sumber["opname"])
    baris, laporan = gabung_tiga_sumber(stok_awal, mutasi, opname)
    baris, laporan = hilangkan_opname_kosong(baris, laporan)
    assert {b.nama for b in baris} == {
        "Umum Contoh", "Seragam Contoh", "Opname Saja Contoh"}
    hasil = proses(baris, Pengaturan())
    # Umum: 6-(10-3)=-1 minus. Seragam: 99-99=0 (mutasi tidak ikut).
    # Opname saja: 2-0=+2 plus.
    assert [b.nama for b in hasil["minus"]] == ["Umum Contoh"]
    assert hasil["qty_minus"] == 1
    assert [b.nama for b in hasil["plus"]] == ["Opname Saja Contoh"]
    assert hasil["qty_plus"] == 2
    assert [b.nama for b in hasil["nol"]] == ["Seragam Contoh"]
    # Sheet Umum didahulukan sebagai kandidat hasil query.
    kandidat = sheet_kandidat({
        "Batik": [(1, ["Nama Barang", "Kode Barang", "30 Jun 26",
                       "Mutasi Masuk", "Mutasi Keluar",
                       "Stok Opname 31 Agst"])],
        "Umum": [(1, ["Nama Barang2", "Kode Barang2", "30 Jun 26",
                      "Mutasi Masuk", "Mutasi Keluar",
                      "Stok Opname 21 Des"])],
    })
    assert kandidat[0] == "Umum"
    # Patokan opname kelompok Umum hanya kolom Karamat, tidak
    # dijumlah dengan SDIT, seperti query terbaru.
    so_baru = {"SO": [
        (1, ["Kategori Barang", "Kode Barang", "Nama Barang",
             "Nama Satuan", "STOK OPNAME KARAMAT", "STOK OPNAME SDIT"]),
        (2, ["HNI", "H1", "HNI Contoh", "pcs", "3", "4"]),
        (3, ["HNI", "H2", "HNI Kosong Contoh", "pcs", "", ""]),
    ]}
    opname_baru, _tv, _dup = parse_opname_detail(
        so_baru, "SO", 4, [])
    assert opname_baru["HNI Contoh"]["so"] == 3
    assert opname_baru["HNI Kosong Contoh"]["so"] is None


def test_template_koreksi_total_sama_opname():
    # Setelah template utama diimpor, koreksi = opname - total
    # Accurate terbaru supaya hasil akhir sama dengan opname.
    opname = {
        "Keresek Contoh": dict(nama="Keresek Contoh", kode="K1", so=2.0),
        "Plus Contoh": dict(nama="Plus Contoh", kode="P1", so=10.0),
        "Cocok Contoh": dict(nama="Cocok Contoh", kode="C1", so=5.0),
        "Belum Contoh": dict(nama="Belum Contoh", kode="B1", so=3.0),
        "Null Contoh": dict(nama="Null Contoh", kode="N1", so=None),
        "Nol Contoh": dict(nama="Nol Contoh", kode="Z1", so=0.0),
    }
    kuantitas = {
        "Kresek Contoh": dict(nama="Kresek Contoh", kode="K1", qty=7.0),
        "Plus Contoh": dict(nama="Plus Contoh", kode="P1", qty=4.0),
        "Cocok Contoh": dict(nama="Cocok Contoh", kode="C1", qty=5.0),
        "Null Contoh": dict(nama="Null Contoh", kode="N1", qty=9.0),
        "Nol Contoh": dict(nama="Nol Contoh", kode="Z1", qty=2.0),
    }
    baris = [x for x in validasi_opname(opname, kuantitas)
             if x["status"] != "Tidak ada di stok opname"]
    koreksi = template_koreksi_dari_validasi(
        baris, "Gudang Utama Karamat-EKRAF",
        {"template_sebelumnya": {"plus contoh": (1000.0, "Plus Contoh")}})
    # Nama beda penulisan ketemu lewat kode, nama Accurate dipakai.
    # Opname null dilewat; opname 0 tetap jadi patokan.
    assert [(r["Nama Barang"], r["Kuantitas"], r["Tipe Penyesuaian"])
            for r in koreksi["minus"]] == [
                ("Kresek Contoh", 5, "Pengurangan"),
                ("Nol Contoh", 2, "Pengurangan")]
    assert [(r["Nama Barang"], r["Kuantitas"], r["Biaya Satuan"])
            for r in koreksi["plus"]] == [("Plus Contoh", 6, 1000)]
    assert [x["nama"] for x in koreksi["belum_ketemu"]] == ["Belum Contoh"]


if __name__ == "__main__":
    gagal = 0
    for nama, fn in sorted(globals().items()):
        if nama.startswith("test_") and callable(fn):
            try:
                fn()
                print(f"LULUS {nama}")
            except AssertionError as e:
                gagal += 1
                print(f"GAGAL {nama}: {e}")
    sys.exit(1 if gagal else 0)
