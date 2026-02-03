import streamlit as st
import pandas as pd
import pdfplumber
import io

st.set_page_config(page_title="GKP PDF to Excel Converter", layout="wide")

st.title("📄 PDF to Excel Converter - Wilayah 4")
st.write("Unggah file PDF jemaat dan konversi menjadi file Excel secara instan.")

uploaded_file = st.file_uploader("Pilih file PDF", type="pdf")

if uploaded_file is not None:
    with st.spinner('Sedang memproses PDF...'):
        all_data = []
        
        # Membaca PDF menggunakan pdfplumber
        with pdfplumber.open(uploaded_file) as pdf:
            for page in pdf.pages:
                # Mengekstrak tabel dari setiap halaman
                table = page.extract_table()
                if table:
                    # Lewati baris header jika perlu, atau sesuaikan indexing
                    for row in table[1:]:
                        # Filter baris kosong
                        if any(row):
                            all_data.append(row)

        # Definisi Header sesuai dokumen GKP Kampung Sawah [cite: 3, 13, 27]
        columns = [
            "No", "Wilayah", "No Anggota", "Nama Anggota", "L/P", 
            "Hub. Kel", "Alamat", "Gol. Darah", "Tgl Lahir/Umur", 
            "Telepon", "Status Baptis", "Tgl Baptis", "Tempat Baptis", 
            "Status Sidi", "Tgl Sidi", "Tempat Sidi", "Pendidikan Akhir", 
            "Tgl Masuk", "Tgl Keluar", "Status/Catatan"
        ]

        # Membuat DataFrame
        # Catatan: Penyesuaian jumlah kolom mungkin diperlukan tergantung hasil ekstraksi tabel
        df = pd.DataFrame(all_data)
        
        # Menampilkan pratinjau data
        st.subheader("Pratinjau Data")
        st.dataframe(df.head(10))

        # Fungsi konversi ke Excel
        def to_excel(df):
            output = io.BytesIO()
            with pd.ExcelWriter(output, engine='openpyxl') as writer:
                df.to_excel(writer, index=False, sheet_name='Data Jemaat')
            return output.getvalue()

        excel_data = to_excel(df)

        st.download_button(
            label="📥 Unduh File Excel",
            data=excel_data,
            file_name="Data_Jemaat_Wilayah_4.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )
        st.success("Konversi Berhasil!")