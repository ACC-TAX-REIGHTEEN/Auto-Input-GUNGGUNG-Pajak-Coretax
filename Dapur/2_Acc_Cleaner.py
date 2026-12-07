import os
import warnings
import pandas as pd
from openpyxl.utils import get_column_letter


GANTI_BULAN = {
    "Peb": "Feb",
    "Mei": "May",
    "Agu": "Aug",
    "Ags": "Aug",
    "Okt": "Oct",
    "Nop": "Nov",
    "Des": "Dec",
}

TARGET_HEADERS = [
    "No Nota",
    "Tanggal",
    "Nama Pelanggan",
    "Nilai Faktur",
    "DISC INV",
    "SUB TOTAL",
    "Jumlah Pajak",
    "Tax Date",
]


def get_input_file():
    if os.path.exists("ExAcc new.xls"):
        return "ExAcc new.xls"
    if os.path.exists("ExAcc.xls"):
        return "ExAcc.xls"
    return None


def read_raw_dataframe(file_path):
    for engine in ("calamine", "openpyxl"):
        try:
            return pd.read_excel(file_path, header=None, engine=engine)
        except Exception:
            pass

    try:
        with warnings.catch_warnings():
            warnings.simplefilter("ignore")
            return pd.read_excel(file_path, header=None, engine="xlrd")
    except Exception:
        return pd.read_csv(file_path, header=None, encoding="latin1")


def perbaiki_tanggal(date_val):
    if pd.isna(date_val):
        return None
    date_str = str(date_val).strip()
    for indo, eng in GANTI_BULAN.items():
        if indo in date_str:
            date_str = date_str.replace(indo, eng)
    return date_str


def deteksi_kolom_header(df):
    header_row_idx = -1
    for idx in range(min(20, len(df))):
        row_vals = [str(val).upper().strip() for val in df.iloc[idx].values]
        if any("NO FAKTUR" in v or "TGL FAKTUR" in v for v in row_vals):
            header_row_idx = idx
            break

    if header_row_idx == -1:
        raise ValueError("Header judul tidak ditemukan!")

    headers = [str(val).strip().upper() for val in df.iloc[header_row_idx].values]
    mapping = {}

    for col_idx, header in enumerate(headers):
        if "NO FAKTUR" in header:
            mapping["No Nota"] = col_idx
        elif "TGL FAKTUR" in header:
            mapping["Tanggal"] = col_idx
        elif "NAMA PELANGGAN" in header:
            mapping["Nama Pelanggan"] = col_idx
        elif "NILAI FAKTUR" in header:
            mapping["Nilai Faktur"] = col_idx
        elif "DISC INV" in header:
            mapping["DISC INV"] = col_idx
        elif "SUB TOTAL" in header:
            mapping["SUB TOTAL"] = col_idx
        elif "PPN" in header:
            mapping["Jumlah Pajak"] = col_idx
        elif "TAX DATE" in header:
            mapping["Tax Date"] = col_idx

    missing_cols = [col for col in TARGET_HEADERS if col not in mapping]
    if missing_cols:
        raise KeyError(f"Kolom tidak ditemukan: {', '.join(missing_cols)}")

    print(f"--> Header ditemukan pada baris ke-{header_row_idx + 1}")
    return header_row_idx, mapping


def bersihkan_data(df_data, peta_kolom):
    target_cols = [peta_kolom[col] for col in TARGET_HEADERS]
    df_bersih = df_data.iloc[:, target_cols].copy()
    df_bersih.columns = TARGET_HEADERS
    df_bersih = df_bersih.dropna(subset=["No Nota"])

    for col in ("Tanggal", "Tax Date"):
        df_bersih[col] = df_bersih[col].apply(perbaiki_tanggal)
        df_bersih[col] = pd.to_datetime(
            df_bersih[col], dayfirst=True, errors="coerce"
        ).dt.strftime("%Y-%m-%d")

    for col in ("Nilai Faktur", "SUB TOTAL", "Jumlah Pajak"):
        cleaned = (
            df_bersih[col]
            .astype(str)
            .str.replace(r"\.0$", "", regex=True)
            .str.replace(".", "", regex=False)
            .str.replace(",", ".", regex=False)
        )
        df_bersih[col] = pd.to_numeric(cleaned, errors="coerce")

    df_bersih["No Nota"] = df_bersih["No Nota"].astype(str).str.strip()
    df_bersih = df_bersih[~df_bersih["No Nota"].isin(["", "nan", "None"])]
    return df_bersih


def simpan_ke_excel(df, output_path):
    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="Sheet1")
        worksheet = writer.sheets["Sheet1"]
        for i, column in enumerate(worksheet.columns):
            max_length = max(
                (len(str(cell.value)) for cell in column if cell.value is not None),
                default=0,
            )
            worksheet.column_dimensions[get_column_letter(i + 1)].width = max_length + 2


def main():
    nama_file_input = get_input_file()
    nama_file_output = "ExAcc_clean_a_temp.xlsx"

    if not nama_file_input:
        print("--> Error: File 'ExAcc new.xls' atau 'ExAcc.xls' tidak ditemukan.")
        return

    try:
        df = read_raw_dataframe(nama_file_input).dropna(how="all")
        header_row_idx, peta_kolom = deteksi_kolom_header(df)
        df_data = df.iloc[header_row_idx + 1 :].copy()

        print("--> Sedang memproses data...")
        df_bersih = bersihkan_data(df_data, peta_kolom)
        simpan_ke_excel(df_bersih, nama_file_output)
        print(
            f"--> Sukses! File '{nama_file_output}' berhasil dibuat dengan deteksi header otomatis."
        )
    except Exception as e:
        print(f"--> Terjadi Error: {e}")


if __name__ == "__main__":
    main()