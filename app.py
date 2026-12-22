"""Aplikasi Streamlit v1: Penyesuaian Stok dari file Query.

Jalankan lokal:  streamlit run app.py
Semua file diproses di komputer sendiri, tidak dikirim ke mana pun.
"""
import streamlit as st

from stok_core import (MODE_HISTORIS, MODE_JENJANG, MODE_KODE_SDIT,
                       MODE_SATU, Pengaturan, baris_template,
                       daftar_kategori, gabung_tiga_sumber,
                       gabung_sumber_biaya, gudang_dari_opsi_opname,
                       hilangkan_opname_kosong, kategori_makanan_minuman,
                       kategori_umum,
                       kategori_per_sumber, laporan_cek,
                       lengkapkan_baris_template,
                       opsi_kolom_opname, parse_biaya_kuantitas, parse_master, parse_mutasi,
                       parse_opname_detail, parse_sheet_query,
                       parse_stok_awal, parse_sumber_biaya, proses,
                       read_sheets_xml, sheet_kandidat, terapkan_master,
                       tulis_data_tidak_valid_xlsx, tulis_template_xlsx,
                       template_koreksi_dari_validasi,
                       tulis_validasi_xlsx, validasi_opname)

XLSX_MIME = ("application/vnd.openxmlformats-officedocument."
             "spreadsheetml.sheet")

st.set_page_config(page_title="Penyesuaian Stok", layout="wide")
st.title("Penyesuaian Stok")
st.caption(
    "Aplikasi menghitung Selisih = Stok Opname − (Stok Awal + Mutasi Masuk "
    "− Mutasi Keluar) untuk semua barang sekaligus, lalu membuat file "
    "template Minus, Plus, dan gabungannya. Bisa dari file Query hasil "
    "Power Query, atau langsung dari 3 file mentah tanpa Power Query. "
    "Baris keterangan saldo awal/akhir di mutasi barang dikeluarkan seperti "
    "query manual, supaya tidak dobel dengan stok awal dari kuantitas "
    "barang per gudang (mis. per 30 Jun). "
    "File diproses di tempat aplikasi ini berjalan: lokal di komputermu, "
    "atau di server Streamlit bila dibuka dari Streamlit Cloud. "
    "Untuk data client asli, pakai versi lokal."
)

# ------------------------------------------------------------ pengaturan
with st.sidebar:
    menu = st.radio("Menu", ["Penyesuaian Stok", "Validasi Stok Opname"])
    st.header("Pengaturan (cek dulu!)")
    st.caption("Nilai awal mengikuti keputusan pemilik proses. "
               "Tetap periksa sebelum mengunduh hasil.")
    mode_label = st.radio(
        "Alokasi gudang",
        ["Kode SDIT ke Kantin SD, selain itu ke Karamat",
         "Ikuti pola hasil 27 Nov (Minus ikut jenjang, Plus semua ke SD)",
         "Berdasarkan jenjang nama", "Satu gudang pilihan"],
        help="Aturan gudang tetap: kode barang mengandung SDIT masuk "
             "Gudang Kantin SD-EKRAF, selain itu masuk Gudang Utama "
             "Karamat-EKRAF, untuk Minus maupun Plus. Per baris masih "
             "bisa diedit di tabel hasil.")
    mode = {"Ikuti pola hasil 27 Nov (Minus ikut jenjang, Plus semua ke SD)": MODE_HISTORIS,
            "Kode SDIT ke Kantin SD, selain itu ke Karamat": MODE_KODE_SDIT,
            "Berdasarkan jenjang nama": MODE_JENJANG,
            "Satu gudang pilihan": MODE_SATU}[mode_label]
    gudang_sd = st.text_input("Gudang untuk kode SDIT",
                              "Gudang Kantin SD-EKRAF")
    gudang_tk = st.text_input("Gudang untuk selain SDIT",
                              "Gudang Utama Karamat-EKRAF")
    # Hanya relevan untuk mode satu gudang; format SO baru menentukan
    # gudangnya dari pilihan Karamat/SDIT, jadi field ini disembunyikan
    # pada mode lain supaya tidak membingungkan.
    gudang_satu = (st.text_input("Nama satu gudang pilihan", gudang_sd)
                   if mode == MODE_SATU else gudang_sd)
    so_nol = st.toggle(
        "Stok opname kosong diperlakukan sebagai 0", value=False,
        help="Persis hasil 27 Nov: opname kosong dikeluarkan dari "
             "penyesuaian. Nyalakan bila kosong berarti stok fisik 0.")
    kode_isi_nama = st.toggle(
        "Kode kosong diisi nama barang", value=True,
        help="Kode dari client bisa berbeda dengan kode di Accurate, "
             "jadi periksa kolom Kode di tabel hasil dan edit bila perlu. "
             "Kode >30 karakter hanya diberi peringatan, tidak dipotong.")
    prioritas_label = st.radio(
        "Prioritas biaya satuan",
        ["Harga faktur, lalu biaya kuantitas stok awal, lalu template sebelumnya",
         "Template sebelumnya dulu, lalu harga faktur dan kuantitas",
         "Template sebelumnya saja (persis hasil 27 Nov)"])
    prioritas = {
        "Template sebelumnya saja (persis hasil 27 Nov)":
            ("template_sebelumnya",),
        "Template sebelumnya dulu, lalu harga faktur dan kuantitas":
            ("template_sebelumnya", "harga", "kuantitas"),
        "Harga faktur, lalu biaya kuantitas stok awal, lalu template sebelumnya":
            ("harga", "kuantitas", "template_sebelumnya"),
    }[prioritas_label]
    gabungan = st.toggle("Juga buat file gabungan Minus+Plus", value=True)
    alias_ukuran = st.toggle(
        "Samakan nama pola ' - ukuran' (mis. Kerudung - M = Kerudung M)",
        value=False,
        help="Hanya pola tanda hubung sebelum ukuran S/M/L/XL/XXL/XXXL "
             "di akhir nama. Matikan untuk pencocokan nama persis "
             "seperti hasil 27 Nov.")

pengaturan = Pengaturan(mode_gudang=mode, gudang_sd=gudang_sd,
                        gudang_tk=gudang_tk, gudang_satu=gudang_satu,
                        so_kosong_sebagai_nol=so_nol,
                        kode_kosong_isi_nama=kode_isi_nama,
                        prioritas_biaya=prioritas)

# ------------------------------------------------------- menu validasi SO
if menu == "Validasi Stok Opname":
    st.subheader("Validasi Stok Opname")
    st.caption(
        "Membandingkan hasil stok opname dengan Kuantitas barang per "
        "gudang Accurate terbaru. Target per gudang: Karamat melawan "
        "Karamat, SDIT melawan SDIT. Target total: Total Nama Gudang "
        "Accurate disamakan dengan opname Karamat, khusus kelompok "
        "kategori Umum, dan aplikasi membuatkan template koreksi "
        "Plus/Minus supaya hasil akhir di Accurate sama dengan "
        "stok opname. Patokannya hanya barang yang opname-nya ada "
        "nilai atau 0; opname null dilewat.")
    cv1, cv2 = st.columns(2)
    file_kuantitas_v = cv1.file_uploader(
        "Kuantitas barang per gudang (hasil gudang)", type=["xlsx"],
        key="validasi_kuantitas")
    file_so_v = cv2.file_uploader(
        "Hasil stok opname (format baru atau lama)", type=["xlsx"],
        key="validasi_so")
    target_v = st.radio(
        "Target validasi",
        ["Total Accurate sama dengan opname Karamat (kelompok Umum)",
         "Per gudang (Karamat/SDIT)"],
        key="validasi_target")
    file_template_v = st.file_uploader(
        "(Opsional) Template penyesuaian yang sudah diimpor, untuk "
        "biaya satuan template koreksi",
        type=["xlsx"], accept_multiple_files=True,
        key="validasi_template_lama")
    if not (file_kuantitas_v and file_so_v):
        st.info("Upload file kuantitas per gudang dan file stok opname "
                "untuk mulai validasi.")
        st.stop()
    try:
        sheets_kuantitas_v = read_sheets_xml(file_kuantitas_v.getvalue())
        sheets_so_v = read_sheets_xml(file_so_v.getvalue())
        pilihan_v = daftar_kategori(sheets_kuantitas_v)
        kelompok_umum_v = ["Aksesoris", "Alat Kebersihan",
                           "Alat Kesehatan", "APE dalam", "Bumbu Dapur",
                           "Hampers", "HNI", "Miscellaneous", "Umum"]
        default_v = ([k for k in kelompok_umum_v if k in pilihan_v]
                     if target_v.startswith("Total")
                     else (["Seragam"] if "Seragam" in pilihan_v else []))
        kategori_v = st.multiselect(
            "Filter kategori barang (dari kolom Kategori Barang file "
            "kuantitas; kosong = semua kategori)",
            pilihan_v, default=default_v, key="validasi_kategori")
        opsi_v = opsi_kolom_opname(sheets_so_v)
        if not opsi_v:
            raise ValueError("Tidak ada kolom stok opname di file SO.")
        label_v = st.selectbox(
            "Stok opname di gudang mana yang divalidasi",
            [o[2] for o in opsi_v], index=len(opsi_v) - 1,
            key="validasi_gudang")
        sheet_v, kolom_v, _ = opsi_v[[o[2] for o in opsi_v].index(label_v)]
        gudang_v = gudang_dari_opsi_opname(label_v)
        if target_v.startswith("Total"):
            # Opname kelompok Umum tanpa filter kategori (kategori
            # Kesehatan hanya ada di opname/mutasi); kuantitas
            # Accurate diambil Total Nama Gudang semua kategori,
            # lalu hanya barang opname kelompok terpilih yang
            # divalidasi.
            opname_v, tidak_valid_v, duplikat_v = parse_opname_detail(
                sheets_so_v, sheet_v, kolom_v, [])
            kuantitas_v = parse_stok_awal(sheets_kuantitas_v, [])
        else:
            opname_v, tidak_valid_v, duplikat_v = parse_opname_detail(
                sheets_so_v, sheet_v, kolom_v, kategori_v)
            kuantitas_v = parse_stok_awal(
                sheets_kuantitas_v, kategori_v, gudang=gudang_v)
    except Exception as e:
        st.error(f"File validasi tidak bisa diproses: {e}")
        st.stop()
    baris_v = validasi_opname(opname_v, kuantitas_v)
    if target_v.startswith("Total"):
        # Patokan hanya barang yang opname-nya ada nilai atau 0.
        # Opname null (kosong) dilewat, dan barang Accurate lain di
        # luar opname kelompok ini tidak ikut divalidasi.
        baris_v = [x for x in baris_v
                   if x["stok_opname"] is not None]
    ringkas_v = {}
    for x in baris_v:
        ringkas_v[x["status"]] = ringkas_v.get(x["status"], 0) + 1
    c = st.columns(5)
    c[0].metric("Cocok", ringkas_v.get("Cocok", 0))
    c[1].metric("Beda", ringkas_v.get("Beda", 0))
    c[2].metric("Opname kosong", ringkas_v.get("Opname kosong", 0))
    c[3].metric("Tidak ketemu pasangan",
                ringkas_v.get("Tidak ada di kuantitas gudang", 0)
                + ringkas_v.get("Tidak ada di stok opname", 0))
    c[4].metric("Data tidak valid", len(tidak_valid_v))
    st.dataframe(
        [{"Status": x["status"], "Nama Barang": x["nama"],
          "Kode Barang": x["kode"], "Stok Opname": x["stok_opname"],
          "Kuantitas Gudang": x["kuantitas_gudang"],
          "Selisih (Kuantitas - Opname)": x["selisih"]}
         for x in baris_v],
        use_container_width=True)
    if duplikat_v:
        st.warning(
            f"WARNING: {len(duplikat_v)} nama barang dobel di file "
            "stok opname. Nilainya dijumlahkan, periksa apakah salah "
            "satu baris sebenarnya barang/ukuran lain.")
        st.dataframe(
            [{"Nama Barang": x["nama"], "Jumlah Baris": x["jumlah"],
              "Baris Excel": ", ".join(str(b["baris_excel"])
                                       for b in x["baris"]),
              "Nilai Opname": " | ".join(
                  f"baris {b['baris_excel']}: " + ", ".join(
                      f"{k}={v}" for k, v in b["nilai"].items())
                  for b in x["baris"])}
             for x in duplikat_v],
            use_container_width=True)
    if target_v.startswith("Total"):
        sumber_biaya_v = {
            "kuantitas": parse_biaya_kuantitas(sheets_kuantitas_v)}
        if file_template_v:
            sumber_biaya_v["template_sebelumnya"] = gabung_sumber_biaya(
                [read_sheets_xml(f.getvalue()) for f in file_template_v])
        koreksi_v = template_koreksi_dari_validasi(
            baris_v, gudang_tk, sumber_biaya_v)
        st.subheader("Template koreksi (total Accurate = opname)")
        st.caption(
            "Koreksi = Stok Opname - Total Accurate terbaru. Impor "
            "template ini setelah template penyesuaian utama, lalu "
            "validasi lagi dengan file kuantitas terbaru sampai "
            "selisihnya 0. Biaya satuan bisa diedit di tabel; baris "
            "berbiaya kosong perlu diisi dulu bila Accurate menolaknya.")
        rows_koreksi = {}
        for judul_v, daftar_v in (("Koreksi Plus (Penambahan)",
                                   koreksi_v["plus"]),
                                  ("Koreksi Minus (Pengurangan)",
                                   koreksi_v["minus"])):
            st.write(f"**{judul_v}**: {len(daftar_v)} barang, "
                     f"{sum(r['Kuantitas'] for r in daftar_v):g} pcs")
            edited_v = st.data_editor(
                [{"Nama Barang": r["Nama Barang"], "Kode": r["Kode"],
                  "Unit": r["Unit"] or "", "Kuantitas": r["Kuantitas"],
                  "Biaya Satuan": r["Biaya Satuan"],
                  "Gudang": r["Gudang"],
                  "Tipe Penyesuaian": r["Tipe Penyesuaian"],
                  "Keterangan": r["Keterangan"] or ""}
                 for r in daftar_v],
                use_container_width=True, num_rows="dynamic",
                disabled=["Nama Barang", "Tipe Penyesuaian"],
                key=judul_v)
            rows_koreksi[judul_v] = lengkapkan_baris_template(edited_v)
            kosong_v = [r["Nama Barang"] for r in edited_v
                        if not r.get("Biaya Satuan")]
            if kosong_v:
                st.warning("Biaya satuan masih kosong: "
                           + ", ".join(kosong_v))
        if koreksi_v["belum_ketemu"]:
            st.warning(
                f"{len(koreksi_v['belum_ketemu'])} barang opname "
                "terisi tidak ketemu di kuantitas Accurate, jadi "
                "belum masuk template koreksi. Cek kode/nama/status "
                "master-nya dulu: "
                + ", ".join(x["nama"]
                            for x in koreksi_v["belum_ketemu"]))
        dk = st.columns(2)
        dk[0].download_button(
            "Template Koreksi Plus (.xlsx)",
            tulis_template_xlsx(rows_koreksi["Koreksi Plus (Penambahan)"]),
            "Template-Koreksi-Plus.xlsx", XLSX_MIME)
        dk[1].download_button(
            "Template Koreksi Minus (.xlsx)",
            tulis_template_xlsx(
                rows_koreksi["Koreksi Minus (Pengurangan)"]),
            "Template-Koreksi-Minus.xlsx", XLSX_MIME)
    dv = st.columns(2)
    dv[0].download_button(
        "Hasil Validasi (.xlsx)", tulis_validasi_xlsx(baris_v),
        "Validasi-Stok-Opname.xlsx", XLSX_MIME)
    if tidak_valid_v:
        st.warning(f"{len(tidak_valid_v)} baris data opname tidak valid "
                   "(diduga barcode) dikeluarkan dari validasi.")
        dv[1].download_button(
            "Data Tidak Valid (.xlsx)",
            tulis_data_tidak_valid_xlsx(tidak_valid_v),
            "Stok-Opname-Data-Tidak-Valid.xlsx", XLSX_MIME)
    st.stop()

# ---------------------------------------------------------------- upload
sumber_data = st.radio(
    "Sumber data",
    ["Mentahan Yang Di Upload (3 file)", "powerQuery (cara lama)"],
    horizontal=True)
kategori = ["Seragam"]
kategori_sumber = kategori_per_sumber(kategori)
tidak_valid = []
duplikat_opname = []
laporan_pencocokan = []
perlu_konfirmasi = False

if sumber_data.startswith("Mentahan"):
    st.subheader("1. Mentahan Yang Di Upload")
    st.caption(
        "Pencocokan antar file memakai nama persis, persis hasil 27 Nov. "
        "Barang yang penulisannya berbeda atau tidak ketemu pasangannya "
        "tidak digabung; ditampilkan di daftar konfirmasi, ditaruh di "
        "bawah pada output, aman selama stok opname-nya kosong atau 0 "
        "dan warning bila terisi lebih dari 0.")
    c1, c2, c3 = st.columns(3)
    file_stok = c1.file_uploader("1. Kuantitas barang per gudang (stok awal)",
                                 type=["xlsx"])
    file_mutasi = c2.file_uploader("2. Mutasi per gudang", type=["xlsx"])
    file_so = c3.file_uploader(
        "3. Hasil stok opname (format baru atau lama)", type=["xlsx"])
    if file_stok:
        try:
            sheets_stok = read_sheets_xml(file_stok.getvalue())
            pilihan_kategori = daftar_kategori(sheets_stok)
        except Exception as e:
            st.error(f"File stok awal tidak bisa dibaca: {e}")
            st.stop()
        kategori = st.multiselect(
            "Filter kategori barang (dari kolom Kategori Barang file "
            "kuantitas; bisa multi select, kosong = semua kategori)",
            pilihan_kategori,
            default=(["Seragam"] if "Seragam" in pilihan_kategori else []))
        kategori_sumber = kategori_per_sumber(kategori)
        if kategori_makanan_minuman(kategori):
            st.info(
                "Kategori Makanan + Minuman mengikuti query manual: "
                "stok awal dan opname ikut memasukkan Bumbu Dapur, "
                "mutasi hanya Makanan + Minuman, baris stok opname "
                "kosong (null) dihilangkan, lalu selisihnya dipisah "
                "menjadi Minus dan Plus.")
        if kategori_umum(kategori):
            st.info(
                "Kategori kelompok Umum mengikuti query manual sheet "
                "Umum terbaru: stok awal semua kategori total semua "
                "gudang, mutasi semua kategori kecuali ATK, Buku, "
                "Makanan, Minuman, Pustaka Ekraf, Pustaka Ustadz, "
                "dan Seragam (jadi HNI, Alat Kesehatan, dan Bumbu "
                "Dapur ikut mutasi), opname kolom STOK OPNAME "
                "KARAMAT tanpa filter kategori, baris stok opname "
                "kosong (null) dihilangkan, lalu selisihnya dipisah "
                "menjadi Minus dan Plus.")
    if not (file_stok and file_mutasi and file_so):
        st.info("Upload ketiga file mentah untuk mulai. Filter kategori "
                "muncul setelah file kuantitas per gudang di-upload.")
        st.stop()
    try:
        sheets_so = read_sheets_xml(file_so.getvalue())
        opsi = opsi_kolom_opname(sheets_so)
        if not opsi:
            raise ValueError("Tidak ada kolom stok opname di file SO.")
        label_so = st.selectbox(
            "Kolom hasil opname yang dipakai (format baru: pilih "
            "stok opname di gudang mana, sekali hitung satu gudang)",
            [o[2] for o in opsi], index=len(opsi) - 1)
        sheet_so, kolom_so, _ = opsi[[o[2] for o in opsi].index(label_so)]
        gudang_so = gudang_dari_opsi_opname(label_so)
        cara_hitung = "Per gudang"
        if kategori_umum(kategori):
            # Query Umum terbaru menghitung total semua gudang untuk
            # stok awal dan mutasi, tetapi patokan opname-nya hanya
            # kolom STOK OPNAME KARAMAT (tidak dijumlah SDIT).
            cara_hitung = "Total semua gudang"
            kolom_karamat = [i for sheet, i, label in opsi
                             if sheet == sheet_so
                             and "KARAMAT" in label.upper()]
            if kolom_karamat:
                kolom_so = kolom_karamat[0]
            pengaturan.mode_gudang = MODE_SATU
            pengaturan.gudang_satu = gudang_tk
            st.info(
                "Kelompok Umum dihitung seperti query manual sheet "
                "Umum terbaru: stok awal Total Nama Gudang, mutasi "
                "semua gudang dan semua kategori kecuali ATK, Buku, "
                "Makanan, Minuman, Pustaka Ekraf, Pustaka Ustadz, "
                "dan Seragam, patokan opname hanya kolom Karamat, "
                f"hasil masuk {gudang_tk}.")
        elif gudang_so:
            cara_hitung = st.radio(
                "Cara hitung format baru",
                ["Per gudang", "Total semua gudang"],
                horizontal=True,
                help="Per gudang: stok awal hanya dari gudang yang "
                     "dipilih. Total semua gudang: stok awal total "
                     "semua gudang dibandingkan kolom opname terpilih, "
                     "seperti file Konversi/Query Desember. Pilih Total "
                     "bila kolom opname itu sebenarnya total stok, "
                     "bukan stok satu gudang saja.")
        stok_awal = parse_stok_awal(
            sheets_stok, kategori_sumber["stok_awal"],
            gudang=gudang_so if cara_hitung == "Per gudang" else None)
        # Mutasi satu gudang seperti query manual: bila file memuat
        # kolom nama gudang dan hitung per gudang, saring ke gudang
        # terpilih. File mutasi satu gudang tanpa kolom itu dipakai
        # apa adanya.
        mutasi = parse_mutasi(
            read_sheets_xml(file_mutasi.getvalue()),
            kategori_sumber["mutasi"],
            gudang=gudang_so if cara_hitung == "Per gudang" else None)
        opname, tidak_valid, duplikat_opname = parse_opname_detail(
            sheets_so, sheet_so, kolom_so, kategori_sumber["opname"])
        if kategori_makanan_minuman(kategori) or kategori_umum(kategori):
            # Query manual membuang baris opname null sebelum gabung,
            # jadi nama dobel hanya diperingatkan bila kolom opname
            # terpilih terisi lebih dari satu baris.
            kolom_label = label_so.split(" — ")[-1]
            duplikat_opname = [
                x for x in duplikat_opname
                if sum(1 for b in x["baris"]
                       if (any(v not in ("", None)
                               for v in b["nilai"].values())
                           if kategori_umum(kategori) else
                           b["nilai"].get(kolom_label) not in ("", None))) > 1]
        if kategori_umum(kategori):
            pass  # sudah dijelaskan di atas
        elif gudang_so and cara_hitung == "Total semua gudang":
            st.info("Menghitung total semua gudang: stok awal total "
                    "dibandingkan kolom opname terpilih, mutasi dipakai "
                    "total, dan gudang hasil mengikuti aturan kode SDIT.")
        elif gudang_so == "karamat":
            pengaturan.mode_gudang = MODE_SATU
            pengaturan.gudang_satu = gudang_tk
            st.info("Menghitung gudang Karamat saja: stok awal dari kolom "
                    "Gudang Utama Karamat, hasil penyesuaian masuk "
                    f"{gudang_tk}. Mutasi disaring ke gudang Karamat "
                    "bila file-nya memuat kolom nama gudang.")
        elif gudang_so == "sdit":
            pengaturan.mode_gudang = MODE_SATU
            pengaturan.gudang_satu = gudang_sd
            st.info("Menghitung gudang SDIT saja: stok awal dari kolom "
                    "Gudang Kantin SD, hasil penyesuaian masuk "
                    f"{gudang_sd}. Mutasi disaring ke gudang Kantin SD "
                    "bila file-nya memuat kolom nama gudang.")
    except Exception as e:
        st.error(f"File mentah tidak bisa diproses: {e}")
        st.stop()
    if tidak_valid:
        st.warning(
            f"{len(tidak_valid)} baris data opname tidak valid (nilai "
            "tidak wajar, diduga barcode hasil scan) dikeluarkan dari "
            "hitungan. Unduh Excel terpisahnya di bagian Unduh hasil.")
    if duplikat_opname:
        perlu_konfirmasi = True
        st.warning(
            f"WARNING: {len(duplikat_opname)} nama barang dobel di file stok "
            "opname. Nilainya dijumlahkan dalam hitungan, periksa "
            "apakah salah satu baris sebenarnya barang/ukuran lain "
            "sebelum mengunduh template.")
        st.dataframe(
            [{"Nama Barang": x["nama"], "Jumlah Baris": x["jumlah"],
              "Baris Excel": ", ".join(str(b["baris_excel"])
                                       for b in x["baris"]),
              "Nilai Opname": " | ".join(
                  f"baris {b['baris_excel']}: " + ", ".join(
                      f"{k}={v}" for k, v in b["nilai"].items())
                  for b in x["baris"])}
             for x in duplikat_opname],
            use_container_width=True)
    baris_list, laporan_pencocokan = gabung_tiga_sumber(
        stok_awal, mutasi, opname, alias_ukuran=alias_ukuran)
    if kategori_makanan_minuman(kategori) or kategori_umum(kategori):
        # Patokan sheet Makanan dan Minuman / Umum: kolom stok opname
        # yang null dihilangkan dulu, sisanya dipisah Minus/Plus dari
        # selisihnya (selisih 0 tidak masuk keduanya).
        baris_list, laporan_pencocokan = hilangkan_opname_kosong(
            baris_list, laporan_pencocokan)
    if laporan_pencocokan:
        perlu_konfirmasi = True
        st.warning(
            f"{len(laporan_pencocokan)} barang perlu konfirmasi "
            "pencocokan nama (yang Aman di atas, yang Warning di bawah; "
            "aman selama stok opname-nya kosong atau 0, warning bila "
            "terisi lebih dari 0). "
            "Periksa daftarnya, hapus baris yang tidak "
            "seharusnya ikut di tabel Minus/Plus bila perlu, lalu centang "
            "konfirmasi di bawah sebelum mengunduh.")
        st.dataframe(
            [{"Status": x["status"],
              "Barang": x["nama"],
              "Stok Opname": x["stok_opname"],
              "Masalah": "; ".join(x["masalah"]),
              "Penulisan di tiap sumber": " | ".join(
                  f"{sumber}: {', '.join(nama)}"
                  for sumber, nama in x["varian"].items())}
             for x in laporan_pencocokan],
            use_container_width=True)
else:
    st.subheader("powerQuery (cara lama)")
    file_query = st.file_uploader("File Query Stok Opname (.xlsx)",
                                  type=["xlsx"])
    if not file_query:
        st.info("Upload file Query untuk mulai.")
        st.stop()
    try:
        sheets = read_sheets_xml(file_query.getvalue())
    except Exception as e:  # file rusak / bukan xlsx
        st.error(f"File Query tidak bisa dibaca: {e}")
        st.stop()
    kandidat = sheet_kandidat(sheets)
    if not kandidat:
        st.error("Tidak ada sheet yang headernya cocok pola hasil query "
                 "(Nama Barang, Mutasi Masuk, Mutasi Keluar, Stok Opname). "
                 f"Sheet di file ini: {', '.join(sheets)}")
        st.stop()
    nama_sheet = st.selectbox(
        "Sheet hasil query yang dipakai", kandidat,
        help="Sheet3 adalah sheet hasil yang tervalidasi pada file "
             "historis. Sheet lain biasanya sisa periode lama.")
    baris_list = parse_sheet_query(sheets[nama_sheet])
    if nama_sheet.strip().lower() in ("umum", "makanan dan minuman"):
        # Patokan sheet Umum / Makanan dan Minuman: baris kolom stok
        # opname yang null dihilangkan, sisanya dipisah Minus/Plus.
        baris_list, _laporan = hilangkan_opname_kosong(baris_list, [])
        st.info(
            f"Sheet {nama_sheet} mengikuti patokan query manual: "
            "baris stok opname kosong (null) dihilangkan, tersisa "
            f"{len(baris_list)} barang untuk dipisah Minus dan Plus.")

st.subheader("2. Master Data dan Harga")
st.caption(
    "Master dipakai memetakan kode client ke kode Accurate dan mengisi "
    "satuan. Harga faktur mengisi Biaya Satuan dari kolom "
    "Sum of Rata Rata. Kuantitas per gudang dipakai sebagai referensi "
    "pengecekan akhir.")
col1, col2 = st.columns(2)
file_master = col1.file_uploader(
    "Daftar barang dan jasa (master Accurate)", type=["xlsx"])
file_harga = col2.file_uploader(
    "Harga di Faktur pembelian", type=["xlsx"])
col3, col4 = st.columns(2)
file_referensi = col3.file_uploader(
    "(Opsional) Kuantitas barang per gudang — referensi pengecekan",
    type=["xlsx"])
file_template_lama = col4.file_uploader(
    "(Opsional) Template penyesuaian periode sebelumnya "
    "(boleh Minus + Plus sekaligus)",
    type=["xlsx"], accept_multiple_files=True)

if file_master:
    try:
        master = parse_master(read_sheets_xml(file_master.getvalue()))
        laporan_master = terapkan_master(baris_list, master)
    except Exception as e:
        st.error(f"File master tidak bisa diproses: {e}")
        st.stop()
    if laporan_master:
        with st.expander(
                f"Pemetaan kode ke master Accurate "
                f"({len(laporan_master)} barang perlu dilihat)"):
            st.dataframe(
                [{"Barang": x["nama"], "Kode client": x["kode_client"],
                  "Kode Accurate": x["kode_accurate"],
                  "Status": x["status"]} for x in laporan_master],
                use_container_width=True)
    else:
        st.success("Semua kode barang cocok dengan master Accurate.")

if file_referensi:
    try:
        referensi = parse_stok_awal(
            read_sheets_xml(file_referensi.getvalue()),
            kategori_sumber["stok_awal"])
    except Exception as e:
        st.error(f"File referensi tidak bisa diproses: {e}")
        st.stop()
    beda = []
    for b in baris_list:
        ref = referensi.get(b.nama)  # nama persis, sama seperti hitungan
        if ref is None or b.stok_opname is None:
            continue
        if ref["qty"] != b.stok_opname:
            beda.append({"Barang": b.nama,
                         "Stok referensi": ref["qty"],
                         "Hasil opname": b.stok_opname})
    if beda:
        with st.expander(
                f"Pengecekan referensi: {len(beda)} barang stoknya "
                "berbeda dengan hasil opname"):
            st.dataframe(beda, use_container_width=True)
    else:
        st.success("Stok referensi cocok dengan hasil opname untuk "
                   "semua barang yang ketemu pasangannya.")

sumber_biaya = {}
if sumber_data.startswith("Mentahan"):
    # Biaya satuan cadangan otomatis dari Total Biaya/Kuantitas file
    # stok awal yang sudah di-upload, tanpa file Query harga terpisah.
    sumber_biaya["kuantitas"] = parse_biaya_kuantitas(sheets_stok)
if file_harga:
    sumber_biaya["harga"] = parse_sumber_biaya(
        read_sheets_xml(file_harga.getvalue()))
if file_template_lama:
    sumber_biaya["template_sebelumnya"] = gabung_sumber_biaya(
        [read_sheets_xml(f.getvalue()) for f in file_template_lama])

hasil = proses(baris_list, pengaturan, sumber_biaya)

# --------------------------------------------------------------- ringkasan
st.subheader("3. Hasil")
c = st.columns(5)
c[0].metric("Total barang", hasil["total"])
c[1].metric("Selisih 0", len(hasil["nol"]))
c[2].metric("Minus", f"{len(hasil['minus'])} barang",
            f"{hasil['qty_minus']:g} pcs")
c[3].metric("Plus", f"{len(hasil['plus'])} barang",
            f"{hasil['qty_plus']:g} pcs")
c[4].metric("Dilewati", len(hasil["dilewati"]))

if hasil["nama_mirip"]:
    st.warning("Nama mirip terdeteksi (beda spasi/huruf besar). "
               "Tidak digabung otomatis — periksa sendiri:")
    for grup in hasil["nama_mirip"]:
        st.write("- " + "  vs  ".join(f"`{x}`" for x in grup))

peringatan = [(b.nama, "; ".join(b.peringatan))
              for b in hasil["minus"] + hasil["plus"] + hasil["dilewati"]
              if b.peringatan]
if peringatan:
    with st.expander(f"Peringatan ({len(peringatan)} baris)"):
        st.dataframe([{"Barang": n, "Peringatan": p} for n, p in peringatan],
                     use_container_width=True)


def tabel_edit(daftar, judul):
    """Tabel yang bisa diedit (gudang, biaya, kode, kuantitas)."""
    st.subheader(judul)
    rows = []
    for b in daftar:
        sel = b.selisih(pengaturan.so_kosong_sebagai_nol)
        r = baris_template(b, sel, pengaturan)
        rows.append({"Nama Barang": r["Nama Barang"], "Kode": r["Kode"],
                     "Unit": r["Unit"] or "", "Kuantitas": r["Kuantitas"],
                     "Biaya Satuan": r["Biaya Satuan"], "Gudang": r["Gudang"],
                     "Tipe Penyesuaian": r["Tipe Penyesuaian"],
                     "Keterangan": r["Keterangan"] or "",
                     "Sumber Biaya": b.sumber_biaya or "kosong",
                     "Peringatan": "; ".join(b.peringatan)})
    edited = st.data_editor(rows, use_container_width=True,
                            num_rows="dynamic",
                            disabled=["Nama Barang", "Tipe Penyesuaian",
                                      "Keterangan", "Sumber Biaya",
                                      "Peringatan"],
                            key=judul)
    # Kembalikan ke dict template lengkap, nilai per baris (termasuk
    # Keterangan WARNING) dipertahankan.
    return lengkapkan_baris_template(edited)


rows_minus = tabel_edit(hasil["minus"], "Minus (Pengurangan)")
rows_plus = tabel_edit(hasil["plus"], "Plus (Penambahan)")

# ---------------------------------------------------------------- unduhan
st.subheader("Unduh hasil")
konfirmasi = True
if perlu_konfirmasi:
    alasan = []
    if laporan_pencocokan:
        alasan.append("daftar pencocokan nama")
    if duplikat_opname:
        alasan.append("WARNING nama barang dobel di file stok opname "
                      "(nilainya dijumlahkan)")
    konfirmasi = st.checkbox(
        "Saya sudah memeriksa " + " dan ".join(alasan) + " di atas dan "
        "menyetujui hasil hitungannya tetap dipakai "
        "(baris yang tidak seharusnya ikut sudah saya hapus dari tabel).")
    if not konfirmasi:
        st.info("Centang konfirmasi di atas untuk mengaktifkan unduhan.")
d = st.columns(5)
d[0].download_button("Template Minus (.xlsx)",
                     tulis_template_xlsx(rows_minus),
                     "Penyesuaian-Stok-Minus.xlsx",
                     "application/vnd.openxmlformats-officedocument."
                     "spreadsheetml.sheet", disabled=not konfirmasi)
d[1].download_button("Template Plus (.xlsx)",
                     tulis_template_xlsx(rows_plus),
                     "Penyesuaian-Stok-Plus.xlsx",
                     "application/vnd.openxmlformats-officedocument."
                     "spreadsheetml.sheet", disabled=not konfirmasi)
if gabungan:
    d[2].download_button("Template Gabungan (.xlsx)",
                         tulis_template_xlsx(rows_minus + rows_plus),
                         "Penyesuaian-Stok-Gabungan.xlsx",
                         "application/vnd.openxmlformats-officedocument."
                         "spreadsheetml.sheet", disabled=not konfirmasi)
d[3].download_button("Laporan pengecekan (.md)",
                     laporan_cek(hasil, pengaturan, duplikat_opname).encode("utf-8"),
                     "laporan-pengecekan.md", "text/markdown")
if tidak_valid:
    d[4].download_button(
        "Data Tidak Valid (.xlsx)",
        tulis_data_tidak_valid_xlsx(tidak_valid),
        "Stok-Opname-Data-Tidak-Valid.xlsx", XLSX_MIME)
st.caption("Sebelum impor ke Accurate: cek nama gudang, biaya satuan yang "
           "kosong, dan peringatan di atas. Tanggal penyesuaian diisi saat "
           "impor (tidak ada di template).")
