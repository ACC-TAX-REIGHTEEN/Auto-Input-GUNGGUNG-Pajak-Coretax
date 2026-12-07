import configparser
import os
import sys
import numpy as np
import pandas as pd


DECIMAL_COLUMNS = ("Tax Base", "OTB", "VAT", "Jml Pajak - VAT")


def get_config(config_path="config.conf"):
    config = configparser.ConfigParser()

    if not os.path.exists(config_path):
        config["SETTINGS"] = {"mode": "Match"}
        with open(config_path, "w") as configfile:
            config.write(configfile)
        print(f"--> File {config_path} tidak ditemukan. Membuat default: Match")
        return "Match"

    try:
        config.read(config_path)
        return config.get("SETTINGS", "mode", fallback="Match")
    except Exception as e:
        print(f"--> Gagal membaca config: {e}. Default ke Match.")
        return "Match"


def read_merged_sheets(file_path):
    try:
        df_exacc = pd.read_excel(
            file_path, sheet_name="ExAcc_clean_temp", engine="calamine"
        )
        df_nota = pd.read_excel(
            file_path, sheet_name="Nota_terbaru_up_temp", engine="calamine"
        )
    except (ImportError, ValueError):
        df_exacc = pd.read_excel(
            file_path, sheet_name="ExAcc_clean_temp", engine="openpyxl"
        )
        df_nota = pd.read_excel(
            file_path, sheet_name="Nota_terbaru_up_temp", engine="openpyxl"
        )
    return df_exacc, df_nota


def evaluate_match(row, mode_helper):
    val_match = row["Matching"]
    val_asal = row["Jumlah Pajak"]

    if pd.isna(val_match):
        return "Tidak Ada Data"

    if mode_helper == "Losdol":
        return "Sesuai"

    selisih = abs(val_match - val_asal)
    if mode_helper == "Toleransi":
        return "Sesuai" if selisih <= 1 else "Tidak Sesuai"

    return "Sesuai" if selisih == 0 else "Tidak Sesuai"


def log_losdol_differences(df_exacc):
    mask_valid = df_exacc["Matching"].notna()
    mask_diff = (
        abs(
            df_exacc.loc[mask_valid, "Matching"]
            - df_exacc.loc[mask_valid, "Jumlah Pajak"]
        )
        > 0
    )
    df_beda = df_exacc.loc[mask_valid][mask_diff]

    if df_beda.empty:
        print("--> Mode Losdol: Semua data sama persis.")
        return

    separator = "=" * 50
    print(f"--> {separator}")
    print("--> PERINGATAN MODE LOSDOL: Data berikut tidak sama persis")
    print("--> Namun proses tetap dilanjutkan (dianggap Sesuai).")
    print(f"--> {separator}")
    table_str = df_beda[["No Nota", "Jumlah Pajak", "Matching"]].to_string(
        index=False
    )
    for line in table_str.splitlines():
        print(f"--> {line}")
    print(f"--> {separator}")


def calculate_taxes(df):
    df["Tax Base"] = np.ceil(df["Nilai Faktur"] / 1.11)
    df["OTB"] = np.ceil(df["Tax Base"] * (11 / 12))
    df["VAT"] = np.ceil(df["OTB"] * 0.12)
    df["Jml Pajak - VAT"] = df["Jumlah Pajak"] - df["VAT"]
    return df


def save_formatted_excel(df, output_path, sheet_name="ExAcc_clean_temp"):
    with pd.ExcelWriter(output_path, engine="xlsxwriter") as writer:
        df.to_excel(writer, sheet_name=sheet_name, index=False)
        workbook = writer.book
        worksheet = writer.sheets[sheet_name]
        fmt_desimal = workbook.add_format({"num_format": "#,##0.00"})

        decimal_indices = {
            df.columns.get_loc(col) for col in DECIMAL_COLUMNS if col in df.columns
        }

        for i, col in enumerate(df.columns):
            max_data_len = df[col].astype(str).str.len().max()
            data_len = int(max_data_len) if pd.notna(max_data_len) else 0
            max_len = max(data_len, len(str(col))) + 2

            if i in decimal_indices:
                worksheet.set_column(i, i, max_len, fmt_desimal)
            else:
                worksheet.set_column(i, i, max_len)


def proses_pajak_bulat(nama_file="Merged_all_temp.xlsx"):
    mode_helper = get_config()
    print(f"--> Mode Helper terdeteksi: '{mode_helper}'")
    print(f"--> Membaca file Excel: {nama_file}...")

    try:
        df_exacc, df_nota = read_merged_sheets(nama_file)
    except Exception as e:
        print(f"--> Error membaca file excel: {e}")
        return

    df_exacc["No Nota"] = df_exacc["No Nota"].astype(int)
    df_nota_clean = df_nota.dropna(subset=["No Nota"]).copy()
    df_nota_clean["No Nota"] = df_nota_clean["No Nota"].astype(int)

    lookup_dict = dict(
        zip(df_nota_clean["No Nota"], df_nota_clean["Jumlah Pajak"])
    )
    df_exacc["Matching"] = df_exacc["No Nota"].map(lookup_dict)
    df_exacc["Ket Matching"] = df_exacc.apply(
        evaluate_match, axis=1, mode_helper=mode_helper
    )

    if mode_helper == "Losdol":
        log_losdol_differences(df_exacc)

    df_error = df_exacc[df_exacc["Ket Matching"] != "Sesuai"]
    if not df_error.empty:
        print(
            f"--> Ditemukan {len(df_error)} data tidak cocok (Mode: {mode_helper}). Proses dihentikan."
        )
        df_exacc.to_excel("Hasil_Matching_Tidak_Cocok_temp.xlsx", index=False)
        sys.exit(1)

    print(
        f"--> Verifikasi Data Berhasil (Mode: {mode_helper}). Melakukan perhitungan..."
    )
    df_exacc = calculate_taxes(df_exacc)

    nama_output = "Pre-moving_temp.xlsx"
    save_formatted_excel(df_exacc, nama_output)
    print(f"--> Selesai. File disimpan sebagai: {nama_output}")


if __name__ == "__main__":
    proses_pajak_bulat("Merged_all_temp.xlsx")