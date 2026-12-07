import configparser
import os
import pandas as pd


def get_config(config_path="config.conf"):
    config = configparser.ConfigParser()

    if not os.path.exists(config_path):
        print(f"--> File '{config_path}' tidak ditemukan. Membuat file default...")
        config["FILTER"] = {"mode": "lengkap"}
        with open(config_path, "w") as configfile:
            config.write(configfile)
        print(f"--> File '{config_path}' berhasil dibuat. Default mode: LENGKAP.")
        return "lengkap"

    try:
        config.read(config_path)
        return config.get("FILTER", "mode", fallback="lengkap").lower().strip()
    except Exception as e:
        print(f"--> Gagal membaca config: {e}. Menggunakan mode default.")
        return "lengkap"


def read_excel_data(input_path):
    try:
        df = pd.read_excel(input_path, dtype=str, engine="calamine")
    except (ImportError, ValueError):
        df = pd.read_excel(input_path, dtype=str, engine="openpyxl")

    return df.fillna("").replace({"nan": "", "NaN": ""})


def filter_by_majority_month(df, target_col="Tax Date"):
    dates = pd.to_datetime(df[target_col], errors="coerce")
    periode = dates.dt.to_period("M")

    if periode.mode().empty:
        print("--> Tidak ada data tanggal valid. Tidak ada yang dihapus.")
        return df.copy()

    periode_mayoritas = periode.mode()[0]
    df_hasil = df[periode == periode_mayoritas].copy()
    dibuang = len(df) - len(df_hasil)

    if dibuang > 0:
        print(f"--> Mayoritas data berada di bulan: {periode_mayoritas}")
        print(f"--> Menghapus {dibuang} baris data yang berbeda bulan (Nyasar).")
    else:
        print("--> Data sudah bersih (semua tanggal seragam).")

    return df_hasil


def save_excel_data(df, output_path):
    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="Sheet1")


def main():
    input_path = "ExAcc_clean_a_temp.xlsx"
    output_path = "ExAcc_clean_temp.xlsx"
    target_col = "Tax Date"

    mode_operasi = get_config()
    print(f"--> STATUS: Mode Operasi '{mode_operasi.upper()}' ---")

    if not os.path.exists(input_path):
        print(f"--> File input '{input_path}' tidak ditemukan.")
        return

    print(f"--> Membaca data dari: {input_path} ...")
    try:
        df = read_excel_data(input_path)
    except Exception as e:
        print(f"--> Tidak bisa membuka file Excel: {e}")
        return

    if target_col not in df.columns:
        print(f"--> Kolom '{target_col}' tidak ditemukan dalam data.")
        return

    if mode_operasi == "hapus":
        df_hasil = filter_by_majority_month(df, target_col)
    else:
        print("--> Tidak ada penghapusan data (Mode Lengkap).")
        df_hasil = df.copy()

    try:
        save_excel_data(df_hasil, output_path)
        print(f"--> SUKSES! File disimpan ke: '{output_path}'")
    except Exception as e:
        print(f"--> Gagal menyimpan file: {e}")


if __name__ == "__main__":
    main()