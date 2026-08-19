import pandas as pd
import os
from openpyxl.utils import get_column_letter

nama_file_input = 'ExAcc new.xls' if os.path.exists('ExAcc new.xls') else 'ExAcc.xls'
nama_file_output = 'ExAcc_clean_a_temp.xlsx'

ciri_bulan = ['Jan', 'Peb', 'Feb', 'Mar', 'Apr', 'Mei', 'May', 'Jun', 'Jul', 'Agu', 'Ags', 'Aug', 'Sep', 'Okt', 'Oct', 'Nov', 'Nop', 'Des', 'Dec']

def perbaiki_tanggal(date_str):
    if pd.isna(date_str): return None
    date_str = str(date_str).strip()
    ganti_bulan = {
        'Peb': 'Feb', 'Mei': 'May', 'Agu': 'Aug', 'Ags': 'Aug',
        'Okt': 'Oct', 'Nop': 'Nov', 'Des': 'Dec'
    }
    for indo, eng in ganti_bulan.items():
        if indo in date_str:
            date_str = date_str.replace(indo, eng)
    return date_str

def deteksi_kolom_header(df):
    header_row_idx = -1
    for idx in range(min(20, len(df))):
        row_vals = [str(val).upper().strip() for val in df.iloc[idx].values]
        if any('NO FAKTUR' in v or 'TGL FAKTUR' in v for v in row_vals):
            header_row_idx = idx
            break
    
    if header_row_idx == -1:
        raise ValueError("Header judul tidak ditemukan!")

    headers = [str(val).strip().upper() for val in df.iloc[header_row_idx].values]
    
    mapping = {}
    for col_idx, header in enumerate(headers):
        if 'NO FAKTUR' in header:
            mapping['No Nota'] = col_idx
        elif 'TGL FAKTUR' in header:
            mapping['Tanggal'] = col_idx
        elif 'NAMA PELANGGAN' in header:
            mapping['Nama Pelanggan'] = col_idx
        elif 'NILAI FAKTUR' in header:
            mapping['Nilai Faktur'] = col_idx
        elif 'DISC INV' in header:
            mapping['DISC INV'] = col_idx
        elif 'SUB TOTAL' in header:
            mapping['SUB TOTAL'] = col_idx
        elif 'PPN' in header:
            mapping['Jumlah Pajak'] = col_idx
        elif 'TAX DATE' in header:
            mapping['Tax Date'] = col_idx

    print(f"--> Header ditemukan pada baris ke-{header_row_idx + 1}")
    return header_row_idx, mapping

if os.path.exists(nama_file_input):
    try:
        try:
            df = pd.read_excel(nama_file_input, header=None)
        except ValueError:
            df = pd.read_csv(nama_file_input, header=None, encoding='latin1')
            
        df = df.dropna(how='all')
        
        header_row_idx, peta_kolom = deteksi_kolom_header(df)
        
        df_data = df.iloc[header_row_idx + 1:].copy()
        
        target_cols = [
            peta_kolom['No Nota'],
            peta_kolom['Tanggal'],
            peta_kolom['Nama Pelanggan'],
            peta_kolom['Nilai Faktur'],
            peta_kolom['DISC INV'],
            peta_kolom['SUB TOTAL'],
            peta_kolom['Jumlah Pajak'],
            peta_kolom['Tax Date']
        ]
        
        df_bersih = df_data.iloc[:, target_cols].copy()
        df_bersih.columns = [
            "No Nota", "Tanggal", "Nama Pelanggan", 
            "Nilai Faktur", "DISC INV", "SUB TOTAL", 
            "Jumlah Pajak", "Tax Date"
        ]

        df_bersih = df_bersih.dropna(subset=["No Nota"])

        print("--> Sedang memproses data...")
        
        for col in ["Tanggal", "Tax Date"]:
            df_bersih[col] = df_bersih[col].apply(perbaiki_tanggal)
            df_bersih[col] = pd.to_datetime(df_bersih[col], dayfirst=True, errors='coerce')
            df_bersih[col] = df_bersih[col].dt.strftime('%Y-%m-%d')

        kolom_angka = ["Nilai Faktur", "SUB TOTAL", "Jumlah Pajak"]
        for col in kolom_angka:
            df_bersih[col] = df_bersih[col].astype(str).str.replace(r'\.0$', '', regex=True)
            df_bersih[col] = df_bersih[col].str.replace('.', '', regex=False)
            df_bersih[col] = df_bersih[col].str.replace(',', '.', regex=False)
            df_bersih[col] = pd.to_numeric(df_bersih[col], errors='coerce')

        df_bersih["No Nota"] = df_bersih["No Nota"].astype(str).str.strip()
        df_bersih = df_bersih[~df_bersih["No Nota"].isin(['', 'nan', 'None'])]

        writer = pd.ExcelWriter(nama_file_output, engine='openpyxl')
        df_bersih.to_excel(writer, index=False, sheet_name='Sheet1')
        
        worksheet = writer.sheets['Sheet1']
        for i, column in enumerate(worksheet.columns):
            max_length = 0
            column_letter = get_column_letter(i + 1)
            for cell in column:
                try:
                    if len(str(cell.value)) > max_length: max_length = len(str(cell.value))
                except: pass
            worksheet.column_dimensions[column_letter].width = max_length + 2

        writer.close()
        print(f"--> Sukses! File '{nama_file_output}' berhasil dibuat dengan deteksi header otomatis.")

    except Exception as e:
        print(f"--> Terjadi Error: {e}")