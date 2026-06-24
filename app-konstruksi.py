import streamlit as st
import pandas as pd
from datetime import datetime
import urllib.parse
import io
import os
from openpyxl import load_workbook, Workbook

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

# =====================================================================
# MODUL 1: KALKULATOR RAB KUSTOM DIMENSI (MULTI-SHEET PERMANEN)
# =====================================================================
if menu == "📊 Kalkulator RAB Kustom Dimensi":
    st.header("🧮 Perhitungan RAB Multi-Sheet Berbasis Kustom Dimensi")
    
    DB_RAB = "database_rab.xlsx"
    
    if not os.path.exists(DB_RAB):
        df_kosong_rab = pd.DataFrame(columns=["Kode Item", "Uraian Pekerjaan", "Satuan", "Volume Total", "Harga Satuan (Rp)", "Total Harga (Rp)"])
        with pd.ExcelWriter(DB_RAB, engine='openpyxl') as writer:
            df_kosong_rab.to_excel(writer, sheet_name='Proyek Awal', index=False)

    def ambil_sheets_rab():
        wb = load_workbook(DB_RAB, read_only=True)
        sheets = wb.sheetnames
        wb.close()
        return sheets

    sheets_rab = ambil_sheets_rab()
    
    # Pengaturan Lembar Kerja RAB di Sidebar
    st.sidebar.markdown("### ⚙️ Manajemen Sheet RAB")
    sheet_rab_baru = st.sidebar.text_input("Nama Lembar RAB Baru (Misal: Rumah Tipe 45)")
    if st.sidebar.button("➕ Tambah Lembar RAB"):
        if sheet_rab_baru and sheet_rab_baru not in sheets_rab:
            with pd.ExcelWriter(DB_RAB, engine='openpyxl', mode='a', if_sheet_exists='overlay') as writer:
                df_kosong_rab = pd.DataFrame(columns=["Kode Item", "Uraian Pekerjaan", "Satuan", "Volume Total", "Harga Satuan (Rp)", "Total Harga (Rp)"])
                df_kosong_rab.to_excel(writer, sheet_name=sheet_rab_baru, index=False)
            st.toast(f"Lembar RAB '{sheet_rab_baru}' berhasil dibuat!", icon="✅")
            st.rerun()

    sheet_rab_hapus = st.sidebar.selectbox("Hapus Lembar RAB Selected", ["-- Pilih --"] + sheets_rab)
    if st.sidebar.button("🗑️ Hapus Lembar RAB") and sheet_rab_hapus != "-- Pilih --":
        if len(sheets_rab) > 1:
            wb = load_workbook(DB_RAB)
            wb.remove(wb[sheet_rab_hapus])
            wb.save(DB_RAB)
            wb.close()
            st.toast(f"Lembar RAB '{sheet_rab_hapus}' berhasil dihapus!", icon="🗑️")
            st.rerun()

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
                        "Volume Total": round(v, 2), "Harga Satuan (Rp)": hsp, "Total Harga (Rp)": round(v * hsp, 0)
                    })
            df_save = pd.DataFrame(rows_to_save)
            with pd.ExcelWriter(DB_RAB, engine='openpyxl', mode='a', if_sheet_exists='replace') as writer:
                df_save.to_excel(writer, sheet_name=sheet_rab_aktif, index=False)
            st.success(f"Data Berhasil Disimpan Permanen ke Sheet '{sheet_rab_aktif}'!")
            st.rerun()

    # --- MEMBACA DAN MENAMPILKAN TABEL DATABASE UTAMA ---
    df_load_rab = pd.read_excel(DB_RAB, sheet_name=sheet_rab_aktif)
    
    st.markdown("---")
    st.subheader(f"📊 Resume Lembar RAB Aktif: {sheet_rab_aktif}")
    
    if not df_load_rab.empty:
        df_display_rab = df_load_rab.copy()
        df_display_rab["Harga Satuan (Rp)"] = df_display_rab["Harga Satuan (Rp)"].apply(lambda x: f"Rp {x:,.0f}")
        df_display_rab["Total Harga (Rp)"] = df_display_rab["Total Harga (Rp)"].apply(lambda x: f"Rp {x:,.0f}")
        st.dataframe(df_display_rab, use_container_width=True)
        
        subtotal_rab = df_load_rab["Total Harga (Rp)"].sum()
        ppn_rab = subtotal_rab * 0.11
        grand_total_rab = subtotal_rab + ppn_rab
        
        c_l, c_r = st.columns([2, 1])
        with c_r:
            st.write(f"**Subtotal Pekerjaan:** Rp {subtotal_rab:,.0f}")
            st.write(f"**PPN 11%:** Rp {ppn_rab:,.0f}")
            st.success(f"### **TOTAL RAB AMAN: Rp {grand_total_rab:,.0f}**")
            
        # OPSI CETAK DAN UNDUH (SAMA PERSIS DENGAN ALUR MODUL ABSENSI)
        st.markdown("---")
        st.write("### 📥 Cetak Dokumen Excel")
        c1, c2 = st.columns(2)
        
        with c1:
            buffer_tunggal = io.BytesIO()
            with pd.ExcelWriter(buffer_tunggal, engine='openpyxl') as writer:
                df_load_rab.to_excel(writer, sheet_name=sheet_rab_aktif, index=False)
                ws = writer.sheets[sheet_rab_aktif]
                for col in ws.columns:
                    max_len = max(len(str(cell.value or '')) for cell in col)
                    ws.column_dimensions[col[0].column_letter].width = max(max_len + 3, 12)
            buffer_tunggal.seek(0)
            
            st.download_button(
                label=f"📄 Download HANYA Lembar '{sheet_rab_aktif}' (.xlsx)", 
                data=buffer_tunggal, 
                file_name=f"RAB_{sheet_rab_aktif.replace(' ', '_')}.xlsx", 
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            )
            
        with c2:
            buffer_gabungan = io.BytesIO()
            wb_all = load_workbook(DB_RAB)
            for ws in wb_all.worksheets:
                for col in ws.columns:
                    max_len = max(len(str(cell.value or '')) for cell in col)
                    ws.column_dimensions[col[0].column_letter].width = max(max_len + 3, 12)
            wb_all.save(buffer_gabungan)
            buffer_gabungan.seek(0)
            wb_all.close()
            
            st.download_button(
                label="📚 Download Seluruh Lembar RAB Gabungan (.xlsx)", 
                data=buffer_gabungan, 
                file_name=f"Rekap_Total_RAB_{datetime.now().strftime('%Y-%m-%d')}.xlsx", 
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            )
    else:
        st.warning(f"Lembar RAB '{sheet_rab_aktif}' saat ini masih kosong.")

# =====================================================================
# MODUL 2: ABSENSI & GAJI MULTI-SHEET MINGGUAN
# =====================================================================
elif menu == "📋 Absensi & Gaji Mingguan":
    st.header("📋 Presensi & Penggajian Multi-Sheet (Per Minggu)")
    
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
            with pd.ExcelWriter(DB_FILE, engine='openpyxl', mode='a', if_sheet_exists='overlay') as writer:
                df_kosong = pd.DataFrame(columns=["Tanggal", "Nama Pekerja", "Posisi", "Status", "Upah Harian"])
                df_kosong.to_excel(writer, sheet_name=sheet_baru, index=False)
            st.toast(f"Sheet '{sheet_baru}' berhasil dibuat!", icon="✅")
            st.rerun()
            
    sheet_hapus = st.sidebar.selectbox("Pilih Sheet yang Akan Dihapus", ["-- Pilih --"] + daftar_sheet)
    if st.sidebar.button("🗑️ Hapus Sheet Selected") and sheet_hapus != "-- Pilih --":
        if len(daftar_sheet) > 1:
            wb = load_workbook(DB_FILE)
            wb.remove(wb[sheet_hapus])
            wb.save(DB_FILE)
            wb.close()
            st.toast(f"Sheet '{sheet_hapus}' berhasil dihapus!", icon="🗑️")
            st.rerun()

    sheet_aktif = st.selectbox("🎯 Pilih Lembar Kerja Minggu ke- Berapa:", daftar_sheet)
    df_aktif = pd.read_excel(DB_FILE, sheet_name=sheet_aktif)
    
    with st.form("Form Absen Proyek"):
        col_a, col_b = st.columns(2)
        with col_a:
            nama = st.text_input("Nama Pekerja Lapangan")
            posisi = st.selectbox("Klasifikasi Pekerja", ["Mandor", "Tukang Utama", "Kenek / Pembantu Tukang"])
        with col_b:
            status = st.radio("Status Kehadiran Hari Ini", ["Hadir Penuh", "Setengah Hari", "Lembur", "Absen / Alpa"])
            upah_dasar = st.number_input("Standar Upah Harian Asli (Rp)", min_value=0, value=120000, step=10000)
            
        submit_absen = st.form_submit_button("Rekam Absen Hari Ini 💾")
        
    if submit_absen and nama:
        tgl_hari_ini = datetime.now().strftime("%Y-%m-%d")
        upah_akhir = upah_dasar if status == "Hadir Penuh" else (upah_dasar * 0.5 if status == "Setengah Hari" else (upah_dasar * 1.5 if status == "Lembur" else 0))
        data_baru = pd.DataFrame([[tgl_hari_ini, nama, posisi, status, upah_akhir]], columns=["Tanggal", "Nama Pekerja", "Posisi", "Status", "Upah Harian"])
        df_update = pd.concat([df_aktif, data_baru], ignore_index=True)
        
        with pd.ExcelWriter(DB_FILE, engine='openpyxl', mode='a', if_sheet_exists='replace') as writer:
            df_update.to_excel(writer, sheet_name=sheet_aktif, index=False)
        st.success(f"Absen Berhasil Ditambahkan ke {sheet_aktif}!")
        st.rerun()

    st.markdown("---")
    st.subheader(f"🗂️ Laporan Tabel Data Aktif: {sheet_aktif}")
    
    if not df_aktif.empty:
        st.dataframe(df_aktif, use_container_width=True)
        c1, c2 = st.columns(2)
        with c1:
            st.write("### 📥 Cetak Dokumen Excel")
            buffer_tunggal = io.BytesIO()
            wb_tunggal = Workbook()
            ws_tunggal = wb_tunggal.active
            ws_tunggal.title = sheet_aktif
            ws_tunggal.append(list(df_aktif.columns))
            for row in df_aktif.values.tolist(): ws_tunggal.append(row)
            for col in ws_tunggal.columns:
                max_len = max(len(str(cell.value or '')) for cell in col)
                ws_tunggal.column_dimensions[col[0].column_letter].width = max(max_len + 3, 12)
            wb_tunggal.save(buffer_tunggal)
            buffer_tunggal.seek(0)
            
            st.download_button(label=f"📄 Download HANYA Lembar '{sheet_aktif}' (.xlsx)", data=buffer_tunggal, file_name=f"Absen_{sheet_aktif.replace(' ', '_')}.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
            
            buffer_gabungan = io.BytesIO()
            wb_all = load_workbook(DB_FILE)
            for ws in wb_all.worksheets:
                for col in ws.columns:
                    max_len = max(len(str(cell.value or '')) for cell in col)
                    ws.column_dimensions[col[0].column_letter].width = max(max_len + 3, 12)
            wb_all.save(buffer_gabungan)
            buffer_gabungan.seek(0)
            wb_all.close()
            st.download_button(label="📚 Download Seluruh Lembar Absensi Gabungan (.xlsx)", data=buffer_gabungan, file_name=f"Rekap_Total_Absensi_{datetime.now().strftime('%Y-%m-%d')}.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
            
        with c2:
            st.write(f"### 🟢 Bagikan Gaji Terpilih ({sheet_aktif}) via WA")
            rekap_gaji = df_aktif.groupby("Nama Pekerja")["Upah Harian"].sum().reset_index()
            total_opnam = rekap_gaji["Upah Harian"].sum()
            text_wa = f"*LAPORAN REKAP ABSENSI & GAJI — {sheet_aktif.upper()}*\nTanggal Cetak: {datetime.now().strftime('%d-%m-%Y')}\n=========================\n"
            for idx, row in rekap_gaji.iterrows(): text_wa += f"• {row['Nama Pekerja']}: Rp {row['Upah Harian']:,.0f}\n"
            text_wa += f"=========================\n*Total Pengeluaran Upah:* Rp {total_opnam:,.0f}\n\n_Aplikasi Pro-Construct Jatim._"
            wa_link = f"https://api.whatsapp.com/send?text={urllib.parse.quote(text_wa)}"
            st.markdown(f'<a href="{wa_link}" target="_blank"><button style="background-color:#25D366; color:white; border:none; padding:10px 20px; border-radius:5px; font-weight:bold; cursor:pointer;">💬 Kirim Laporan {sheet_aktif} ke WhatsApp</button></a>', unsafe_allow_html=True)
    else:
        st.warning(f"Lembar kerja '{sheet_aktif}' kosong.")