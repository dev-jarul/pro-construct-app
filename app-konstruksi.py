import streamlit as st
import pandas as pd
from datetime import datetime
import datetime as dt_modul  # Untuk validasi tipe data tanggal yang aman
import urllib.parse
import io
import os
from openpyxl import load_workbook, Workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

# Setup halaman utama web app
st.set_page_config(page_title="Sistem Pro-Construct Pro", layout="wide")

st.title("🏗️ Pro-Construct: Aplikasi Utama RAB & Absensi Proyek")
st.markdown("---")

# Menu Navigasi Utama di Sidebar
menu = st.sidebar.radio("🧭 MENU NAVIGASI UTAMA", ["📊 Kalkulator RAB Kustom Dimensi", "📋 Absensi & Gaji Mingguan"])
st.sidebar.markdown("---")

# Base data Harga Satuan Pekerjaan (HSP) Terintegrasi SHSPK Surabaya
HSP_SURABAYA = {
    "pembersihan_lahan": 7500, "pengukuran_bowplank": 18000, "galian_tanah": 65000,
    "pondasi_batu_kali": 920000, "urugan_pasir_pondasi": 210000, "sloof_beton": 2400000,
    "kolom_beton": 2600000, "balok_ring": 2400000, "pasangan_bata": 135000,
    "plesteran": 55000, "acian": 42000, "rangka_atap": 145000, "penutup_atap": 115000,
    "urugan_pasir_lantai": 210000, "rabat_beton": 95000, "pasang_keramik": 155000, "cat_tembok": 40000
}

MENU_PENERJEMAH = {
    "1": ("pembersihan_lahan", "Pembersihan Lahan"), "2": ("pengukuran_bowplank", "Pengukuran & Bowplank"),
    "3": ("galian_tanah", "Galian Tanah Pondasi"), "4": ("pondasi_batu_kali", "Pondasi Batu Kali 1:4"),
    "5": ("urugan_pasir_pondasi", "Urugan Pasir Bawah Pondasi"), "6": ("sloof_beton", "Sloof Beton"),
    "7": ("kolom_beton", "Kolom Beton"), "8": ("balok_ring", "Balok Ring Beton"),
    "9": ("pasangan_bata", "Pasangan Bata Merah 1:4"), "10": ("plesteran", "Plesteran 1:4"),
    "11": ("acian", "Acian Tembok Semen"), "12": ("rangka_atap", "Rangka Atap Baja Ringan"),
    "13": ("penutup_atap", "Penutup Atap Genteng"), "14": ("urugan_pasir_lantai", "Urugan Pasir Bawah Lantai"),
    "15": ("rabat_beton", "Rabat Beton K-175"), "16": ("pasang_keramik", "Pasang Keramik"), "17": ("cat_tembok", "Cat Tembok Dalam & Luar")
}

def get_satuan(item):
    if item in ["pembersihan_lahan", "pengukuran_bowplank", "pasangan_bata", "plesteran", "acian", 
                "rangka_atap", "penutup_atap", "rabat_beton", "pasang_keramik", "cat_tembok"]:
        return "m²", "LUAS (Panjang x Lebar/Tinggi)"
    return "m³", "VOLUME (Panjang x Lebar x Tinggi/Tebal)"

def jalankan_rerun():
    """Fungsi adaptif otomatis versi Streamlit"""
    if hasattr(st, "rerun"):
        st.rerun()
    else:
        st.experimental_rerun()

def poles_sheet_profesional(ws, is_rab=True):
    """Fungsi dekorasi tabel Excel otomatis yang kompatibel 100% dengan HP Android & iOS"""
    ws.views.sheetView[0].showGridLines = True  # Paksa garis tabel muncul di HP
    
    # Definisi Gaya Desain - Ditambahkan f_body_hitam pekat agar tidak blank di HP
    f_header = Font(name="Arial", size=11, bold=True, color="FFFFFF")
    f_body_hitam = Font(name="Arial", size=10, color="000000") # Paksa hitam pekat
    f_total = Font(name="Arial", size=11, bold=True, color="1F4E78")
    
    fill_header = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid") # Biru Navy Pro
    fill_zebra = PatternFill(start_color="F2F6FA", end_color="F2F6FA", fill_type="solid") # Zebra Light Blue
    
    garis_tipis = Side(border_style="thin", color="D9D9D9")
    border_standar = Border(left=garis_tipis, right=garis_tipis, top=garis_tipis, bottom=garis_tipis)
    
    max_row = ws.max_row
    
    # 1. Dekorasi Header & Baris Data
    for row_idx in range(1, max_row + 1):
        for col_idx in range(1, ws.max_column + 1):
            cell = ws.cell(row=row_idx, column=col_idx)
            
            if row_idx == 1:
                cell.font = f_header
                cell.fill = fill_header
                cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            else:
                # Perbaikan Utama: Paksa warna tulisan data menjadi hitam agar tidak invisible/blank di HP
                cell.font = f_body_hitam 
                cell.border = border_standar
                
                # Berikan warna zebra hanya pada baris genap, baris ganjil biarkan putih bersih tanpa fill
                if row_idx % 2 == 0:
                    cell.fill = fill_zebra
                else:
                    cell.fill = PatternFill(fill_type=None) # Reset fill untuk menghindari bug render di HP
                
                # Atur perataan posisi teks
                if isinstance(cell.value, (int, float)):
                    cell.alignment = Alignment(horizontal="right")
                else:
                    cell.alignment = Alignment(horizontal="left")
                    
    # 2. Tambahkan Format Angka Mata Uang & Total Rumus Excel Resmi
    if is_rab:
        for r in range(2, max_row + 1):
            ws[f"D{r}"].number_format = '#,##0.00'
            ws[f"E{r}"].number_format = '"Rp" #,##0'
            ws[f"F{r}"].number_format = '"Rp" #,##0'
            
        r_sub = max_row + 2
        r_ppn = max_row + 3
        r_total = max_row + 4
        
        ws.cell(row=r_sub, column=5, value="Subtotal Pekerjaan:").font = f_total
        ws.cell(row=r_sub, column=6, value=f"=SUM(F2:F{max_row})").font = f_total
        
        ws.cell(row=r_ppn, column=5, value="PPN (11%):").font = f_total
        ws.cell(row=r_ppn, column=6, value=f"=F{r_sub}*0.11").font = f_total
        
        ws.cell(row=r_total, column=5, value="GRAND TOTAL RAB:").font = Font(name="Arial", size=11, bold=True, color="FF0000")
        ws.cell(row=r_total, column=6, value=f"=F{r_sub}+F{r_ppn}").font = Font(name="Arial", size=11, bold=True, color="FF0000")
        
        ws[f"F{r_sub}"].number_format = '"Rp" #,##0'
        ws[f"F{r_ppn}"].number_format = '"Rp" #,##0'
        ws[f"F{r_total}"].number_format = '"Rp" #,##0'
    else:
        for r in range(2, max_row + 1):
            ws[f"E{r}"].number_format = '"Rp" #,##0'
            
        r_total = max_row + 2
        ws.cell(row=r_total, column=4, value="Total Opnam Gaji:").font = f_total
        ws.cell(row=r_total, column=5, value=f"=SUM(E2:E{max_row})").font = f_total
        ws[f"E{r_total}"].number_format = '"Rp" #,##0'

    # 3. Hitung Otomatis Lebar Kolom secara Longgar (Anti Tanda Pagar '###' di HP)
    for col in ws.columns:
        max_len = 0
        col_letter = get_column_letter(col[0].column)
        for cell in col:
            val_str = str(cell.value or '')
            if cell.number_format and 'Rp' in cell.number_format:
                val_str = "Rp 99,999,999"
            max_len = max(max_len, len(val_str))
        ws.column_dimensions[col_letter].width = max(max_len + 5, 16)


# =====================================================================
# MODUL 1: KALKULATOR RAB KUSTOM DIMENSI
# =====================================================================
if menu == "📊 Kalkulator RAB Kustom Dimensi":
    st.header("🧮 Perhitungan RAB Multi-Sheet Berbasis Kustom Dimensi")
    
    DB_RAB = "database_rab.xlsx"
    
    if not os.path.exists(DB_RAB):
        df_kosong_rab = pd.DataFrame(columns=["Kode Item", "Uraian Pekerjaan", "Satuan", "Volume Total", "Harga Satuan", "Total Harga"])
        with pd.ExcelWriter(DB_RAB, engine='openpyxl') as writer:
            df_kosong_rab.to_excel(writer, sheet_name='Proyek Awal', index=False)

    def ambil_sheets_rab():
        wb = load_workbook(DB_RAB, read_only=True)
        sheets = wb.sheetnames
        wb.close()
        return sheets

    sheets_rab = ambil_sheets_rab()
    
    st.sidebar.markdown("### ⚙️ Manajemen Sheet RAB")
    sheet_rab_baru = st.sidebar.text_input("Nama Lembar RAB Baru (Misal: Rumah Tipe 45)")
    if st.sidebar.button("➕ Tambah Lembar RAB"):
        if sheet_rab_baru and sheet_rab_baru not in sheets_rab:
            wb = load_workbook(DB_RAB)
            ws = wb.create_sheet(title=sheet_rab_baru)
            ws.append(["Kode Item", "Uraian Pekerjaan", "Satuan", "Volume Total", "Harga Satuan", "Total Harga"])
            wb.save(DB_RAB)
            wb.close()
            st.success(f"Lembar RAB '{sheet_rab_baru}' berhasil dibuat!")
            jalankan_rerun()

    sheet_rab_hapus = st.sidebar.selectbox("Hapus Lembar RAB Selected", ["-- Pilih --"] + sheets_rab)
    if st.sidebar.button("🗑️ Hapus Lembar RAB") and sheet_rab_hapus != "-- Pilih --":
        if len(sheets_rab) > 1:
            wb = load_workbook(DB_RAB)
            wb.remove(wb[sheet_rab_hapus])
            wb.save(DB_RAB)
            wb.close()
            st.warning(f"Lembar RAB '{sheet_rab_hapus}' berhasil dihapus!")
            jalankan_rerun()

    sheet_rab_aktif = st.selectbox("🎯 Pilih Lembar Kerja Proyek / Rencana Bangunan:", sheets_rab)
    
    st.markdown("---")
    pilihan_labels = [f"{k}. {v[1]}" for k, v in MENU_PENERJEMAH.items()]
    pilihan_user = st.multiselect("Pilih Komponen Pekerjaan Konstruksi yang akan Dihitung:", pilihan_labels)
    
    volumes_inputted = {k: 0.0 for k in HSP_SURABAYA.keys()}
    
    if pilihan_user:
        st.markdown("### 📐 Input Ukuran Dimensi Lapangan")
        nomor_pilihan = [label.split(".")[0] for label in pilihan_user]
        
        for no in nomor_pilihan:
            kode_item, nama_tampil = MENU_PENERJEMAH[no]
            satuan, jenis_rumus = get_satuan(kode_item)
            
            with st.expander(f"📦 {nama_tampil} ({satuan}) — {jenis_rumus}", expanded=True):
                if kode_item in ["plesteran", "acian"]:
                    st.info("💡 CATATAN: Volume otomatis dikalikan 2 di akhir untuk sisi luar & dalam.")
                
                jumlah_bidang = st.number_input(f"Jumlah Bagian Bidang terpisah untuk {nama_tampil}:", min_value=1, value=1, step=1, key=f"rab_num_{kode_item}")
                total_volume_item = 0.0
                
                for b in range(int(jumlah_bidang)):
                    col1, col2, col3 = st.columns(3)
                    p = col1.number_input(f"Panjang (m)", min_value=0.0, value=0.0, step=0.5, key=f"rab_p_{kode_item}_{b}")
                    l = col2.number_input(f"Lebar / Tinggi (m)", min_value=0.0, value=0.0, step=0.5, key=f"rab_l_{kode_item}_{b}")
                    
                    if satuan == "m²":
                        vol_bidang = p * l
                        col3.markdown(f"<br>Sub-Luas: <b>{vol_bidang:.2f} m²</b>", unsafe_allow_html=True)
                    else:
                        t = col3.number_input(f"Tinggi / Tebal (m)", min_value=0.0, value=0.0, step=0.1, key=f"rab_t_{kode_item}_{b}")
                        vol_bidang = p * l * t
                        
                    total_volume_item += vol_bidang
                
                if kode_item in ["plesteran", "acian"]:
                    total_volume_item *= 2
                    
                volumes_inputted[kode_item] = total_volume_item
                st.write(f"**Total Volume Komponen [{nama_tampil}]: {total_volume_item:.2f} {satuan}**")
        
        if st.button("💾 Simpan Kompilasi Data Hasil Ukuran ke Sheet Aktif"):
            rows_to_save = []
            for k, v in volumes_inputted.items():
                if v > 0:
                    nama_item = k.replace("_", " ").title()
                    satuan, _ = get_satuan(k)
                    hsp = HSP_SURABAYA[k]
                    rows_to_save.append({
                        "Kode Item": k, "Uraian Pekerjaan": nama_item, "Satuan": satuan,
                        "Volume Total": round(v, 2), "Harga Satuan": hsp, "Total Harga": round(v * hsp, 0)
                    })
            df_save = pd.DataFrame(rows_to_save)
            with pd.ExcelWriter(DB_RAB, engine='openpyxl', mode='a', if_sheet_exists='replace') as writer:
                df_save.to_excel(writer, sheet_name=sheet_rab_aktif, index=False)
            st.success(f"Data Berhasil Disimpan Permanen ke Sheet '{sheet_rab_aktif}'!")
            jalankan_rerun()

    df_load_rab = pd.read_excel(DB_RAB, sheet_name=sheet_rab_aktif)
    
    st.markdown("---")
    st.subheader(f"📊 Resume Lembar RAB Aktif: {sheet_rab_aktif}")
    
    if not df_load_rab.empty:
        df_display_rab = df_load_rab.copy()
        df_display_rab["Harga Satuan"] = df_display_rab["Harga Satuan"].apply(lambda x: f"Rp {x:,.0f}")
        df_display_rab["Total Harga"] = df_display_rab["Total Harga"].apply(lambda x: f"Rp {x:,.0f}")
        st.dataframe(df_display_rab, use_container_width=True)
        
        st.markdown("---")
        st.write("### 📥 Cetak Dokumen Excel Super Rapi (Format Khusus HP)")
        c1, c2 = st.columns(2)
        
        with c1:
            buffer_tunggal = io.BytesIO()
            wb_t = Workbook()
            ws_t = wb_t.active
            ws_t.title = sheet_rab_aktif[:25]
            ws_t.append(list(df_load_rab.columns))
            for row in df_load_rab.values.tolist():
                ws_t.append(row)
            poles_sheet_profesional(ws_t, is_rab=True)
            wb_t.save(buffer_tunggal)
            buffer_tunggal.seek(0)
            
            st.download_button(
                label=f"📄 Download Lembar '{sheet_rab_aktif}' Terformat (.xlsx)", 
                data=buffer_tunggal, 
                file_name=f"RAB_Rapi_{sheet_rab_aktif.replace(' ', '_')}.xlsx", 
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            )
            
        with c2:
            buffer_gabungan = io.BytesIO()
            wb_all = load_workbook(DB_RAB)
            for ws in wb_all.worksheets:
                poles_sheet_profesional(ws, is_rab=True)
            wb_all.save(buffer_gabungan)
            buffer_gabungan.seek(0)
            wb_all.close()
            
            st.download_button(
                label="📚 Download Seluruh Bundel RAB Gabungan Rapi (.xlsx)", 
                data=buffer_gabungan, 
                file_name=f"Rekap_Total_RAB_Rapi_{datetime.now().strftime('%Y-%m-%d')}.xlsx", 
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            )
    else:
        st.warning(f"Lembar RAB '{sheet_rab_aktif}' saat ini masih kosong.")

# =====================================================================
# MODUL 2: ABSENSI & GAJI MINGGUAN
# =====================================================================
elif menu == "📋 Absensi & Gaji Mingguan":
    st.header("📋 Presensi & Penggajian Multi-Sheet (Akumulasi Berjalan Per 7 Hari)")
    
    DB_FILE = "database_absensi.xlsx"
    
    if not os.path.exists(DB_FILE):
        df_kosong = pd.DataFrame(columns=["Tanggal", "Nama Pekerja", "Posisi", "Status", "Upah Harian"])
        with pd.ExcelWriter(DB_FILE, engine='openpyxl') as writer:
            df_kosong.to_excel(writer, sheet_name='Minggu 1', index=False)

    def ambil_daftar_sheet():
        wb = load_workbook(DB_FILE, read_only=True)
        sheets = wb.sheetnames
        wb.close()
        return sheets

    daftar_sheet = ambil_daftar_sheet()
    
    st.sidebar.markdown("### ⚙️ Pengaturan Lembar Kerja (Sheet)")
    sheet_baru = st.sidebar.text_input("Nama Sheet Baru (Misal: Minggu 2)")
    if st.sidebar.button("➕ Tambah Sheet Baru"):
        if sheet_baru and sheet_baru not in daftar_sheet:
            wb = load_workbook(DB_FILE)
            ws = wb.create_sheet(title=sheet_baru)
            ws.append(["Tanggal", "Nama Pekerja", "Posisi", "Status", "Upah Harian"])
            wb.save(DB_FILE)
            wb.close()
            st.success(f"Sheet '{sheet_baru}' berhasil dibuat!")
            jalankan_rerun()
            
    sheet_hapus = st.sidebar.selectbox("Pilih Sheet yang Akan Dihapus", ["-- Pilih --"] + daftar_sheet)
    if st.sidebar.button("🗑️ Hapus Sheet Selected") and sheet_hapus != "-- Pilih --":
        if len(daftar_sheet) > 1:
            wb = load_workbook(DB_FILE)
            wb.remove(wb[sheet_hapus])
            wb.save(DB_FILE)
            wb.close()
            st.warning(f"Sheet '{sheet_hapus}' berhasil dihapus!")
            jalankan_rerun()

    # Form Utama Input Pilihan Target Penempatan Sheet
    sheet_aktif = st.selectbox("🎯 Tentukan Tujuan Penempatan Berkas Sheet:", daftar_sheet)
    df_aktif = pd.read_excel(DB_FILE, sheet_name=sheet_aktif)
    
    with st.form("Form Absen Proyek"):
        col_tgl, col_a, col_b = st.columns([1, 2, 2])
        with col_tgl:
            tanggal_pilih = st.date_input("Pilih Tanggal Kerja", datetime.now())
        with col_a:
            nama = st.text_input("Nama Pekerja Lapangan")
            posisi = st.selectbox("Klasifikasi Pekerja", ["Mandor", "Tukang Utama", "Kenek / Pembantu Tukang"])
        with col_b:
            status = st.radio("Status Kehadiran Hari Ini", ["Hadir Penuh", "Setengah Hari", "Lembur", "Absen / Alpa"])
            upah_dasar = st.number_input("Standar Upah Harian Asli (Rp)", min_value=0, value=120000, step=10000)
            
        submit_absen = st.form_submit_button("Rekam & Akumulasikan Absen Hari Ini 💾")
        
    if submit_absen and nama:
        tgl_str = tanggal_pilih.strftime("%Y-%m-%d")
        upah_akhir = upah_dasar if status == "Hadir Penuh" else (upah_dasar * 0.5 if status == "Setengah Hari" else (upah_dasar * 1.5 if status == "Lembur" else 0))
        data_baru = pd.DataFrame([[tgl_str, nama, posisi, status, upah_akhir]], columns=["Tanggal", "Nama Pekerja", "Posisi", "Status", "Upah Harian"])
        
        df_update = pd.concat([df_aktif, data_baru], ignore_index=True)
        
        with pd.ExcelWriter(DB_FILE, engine='openpyxl', mode='a', if_sheet_exists='replace') as writer:
            df_update.to_excel(writer, sheet_name=sheet_aktif, index=False)
            
            # --- TAMBAHAN: Paksa file database utama langsung dirapikan di tempat agar selaras ---
            ws_target = writer.sheets[sheet_aktif]
            for row_idx in range(2, ws_target.max_row + 1):
                cell_tgl = ws_target.cell(row=row_idx, column=1)
                if cell_tgl.value is not None:
                    cell_tgl.value = str(cell_tgl.value)[:10]
            poles_sheet_profesional(ws_target, is_rab=False)
            
        st.success(f"Absen Berhasil Ditambahkan dan Diakumulasikan ke {sheet_aktif}!")
        jalankan_rerun()

    st.markdown("---")
    st.subheader(f"🗂️ Laporan Tabel Data Berjalan: {sheet_aktif}")
    
    if not df_aktif.empty:
        st.dataframe(df_aktif, use_container_width=True)
        c1, c2 = st.columns(2)
        with c1:
            st.write("### 📥 Cetak Dokumen Excel Super Rapi (Format Khusus HP)")
            
            # Mengambil data terupdate fisik untuk memastikan sinkronisasi data unduhan di HP
            df_terbaru_cetak = pd.read_excel(DB_FILE, sheet_name=sheet_aktif)
            
            buffer_tunggal = io.BytesIO()
            wb_tunggal = Workbook()
            ws_tunggal = wb_tunggal.active
            ws_tunggal.title = sheet_aktif[:25]
            
            ws_tunggal.append(list(df_terbaru_cetak.columns))
            
            for row in df_terbaru_cetak.values.tolist():
                row[0] = str(row[0])[:10]  # Memotong paksa teks Timestamp menjadi "YYYY-MM-DD" murni agar aman di HP
                ws_tunggal.append(row)
                
            poles_sheet_profesional(ws_tunggal, is_rab=False)
            wb_tunggal.save(buffer_tunggal)
            buffer_tunggal.seek(0)
            
            st.download_button(label=f"📄 Download Lembar '{sheet_aktif}' Terformat (.xlsx)", data=buffer_tunggal, file_name=f"Absen_Rapi_{sheet_aktif.replace(' ', '_')}.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
            
            buffer_gabungan = io.BytesIO()
            wb_all = load_workbook(DB_FILE)
            for ws in wb_all.worksheets:
                for row_idx in range(2, ws.max_row + 1):
                    cell_tgl = ws.cell(row=row_idx, column=1)
                    # Validasi tipe data tanggal yang aman menggunakan modul dt_modul lokal
                    if isinstance(cell_tgl.value, (datetime, dt_modul.date)):
                        cell_tgl.value = cell_tgl.value.strftime("%Y-%m-%d")
                    elif cell_tgl.value is not None:
                        cell_tgl.value = str(cell_tgl.value)[:10]
                poles_sheet_profesional(ws, is_rab=False)
                
            wb_all.save(buffer_gabungan)
            buffer_gabungan.seek(0)
            wb_all.close()
            st.download_button(label="📚 Download Seluruh Lembar Absensi Gabungan Rapi (.xlsx)", data=buffer_gabungan, file_name=f"Rekap_Total_Absensi_Rapi_{datetime.now().strftime('%Y-%m-%d')}.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
            
        with c2:
            st.write(f"### 🟢 Bagikan Gaji Terpilih ({sheet_aktif}) via WA")
            rekap_gaji = df_aktif.groupby("Nama Pekerja")["Upah Harian"].sum().reset_index()
            total_opnam = rekap_gaji["Upah Harian"].sum()
            text_wa = f"*LAPORAN TOTAL REKAP GAJI 7 HARI — {sheet_aktif.upper()}*\n=========================\n"
            for idx, row in rekap_gaji.iterrows(): text_wa += f"• {row['Nama Pekerja']}: Rp {row['Upah Harian']:,.0f}\n"
            text_wa += f"=========================\n*Total Pengeluaran Upah:* Rp {total_opnam:,.0f}\n\n_Sistem Otomatis Pro-Construct Jatim._"
            wa_link = f"https://api.whatsapp.com/send?text={urllib.parse.quote(text_wa)}"
            st.markdown(f'<a href="{wa_link}" target="_blank"><button style="background-color:#25D366; color:white; border:none; padding:10px 20px; border-radius:5px; font-weight:bold; cursor:pointer;">💬 Kirim Laporan Total {sheet_aktif} ke WhatsApp</button></a>', unsafe_allow_html=True)
    else:
        st.warning(f"Lembar kerja '{sheet_aktif}' kosong.")
