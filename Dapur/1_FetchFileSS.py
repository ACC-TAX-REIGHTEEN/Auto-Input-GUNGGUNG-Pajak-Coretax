import configparser
import sys
import pandas as pd


def load_config(config_path="config.conf"):
    config = configparser.ConfigParser()
    if not config.read(config_path):
        print(f"--> Error: File '{config_path}' tidak ditemukan di folder ini!")
        sys.exit(1)
    try:
        return config["SS"]["ss_url_disc"]
    except KeyError:
        print("--> Error: Bagian [SS] atau kunci 'ss_url_disc' tidak ditemukan di config.conf!")
        sys.exit(1)


def read_all_sheets(url):
    try:
        return pd.read_excel(url, sheet_name=None, engine="calamine")
    except (ImportError, ValueError):
        return pd.read_excel(url, sheet_name=None, engine="openpyxl")


def save_to_excel(df, sheet_name, output_filename="Nota_terbaru_temp.xlsx"):
    safe_sheet_name = sheet_name[:31]
    with pd.ExcelWriter(output_filename, engine="xlsxwriter") as writer:
        df.to_excel(writer, sheet_name=safe_sheet_name, index=False)
        worksheet = writer.sheets[safe_sheet_name]
        for i, col in enumerate(df.columns):
            max_data_len = df[col].astype(str).str.len().max()
            column_len = int(max_data_len) if pd.notna(max_data_len) else 0
            header_len = len(str(col))
            worksheet.set_column(i, i, max(column_len, header_len) + 2)


def main():
    url = load_config()
    print("--> Sedang menghubungi Google Sheets dan membaca data...")

    try:
        all_sheets = read_all_sheets(url)
    except Exception as e:
        print(f"--> Terjadi kesalahan saat membaca file Excel: {e}")
        return

    daftar_nama_sheet = list(all_sheets.keys())
    print(f"--> Ditemukan {len(daftar_nama_sheet)} sheet dalam file ini:")
    for i, nama in enumerate(daftar_nama_sheet, start=1):
        print(f"--> {i}. {nama}")

    try:
        pilihan = int(input("--> Masukkan NOMOR sheet yang ingin diunduh: "))
    except ValueError:
        print("--> Error: Harap masukkan angka yang valid.")
        return

    if not 1 <= pilihan <= len(daftar_nama_sheet):
        print(f"--> Error: Nomor harus antara 1 sampai {len(daftar_nama_sheet)}.")
        return

    nama_sheet_terpilih = daftar_nama_sheet[pilihan - 1]
    df_terpilih = all_sheets[nama_sheet_terpilih]
    output_filename = "Nota_terbaru_temp.xlsx"

    print(f"--> Memproses sheet: '{nama_sheet_terpilih}'...")
    try:
        save_to_excel(df_terpilih, nama_sheet_terpilih, output_filename)
        print(f"--> Selesai! Data berhasil disimpan di file: '{output_filename}'")
    except Exception as e:
        print(f"--> Terjadi kesalahan saat menyimpan file Excel: {e}")


if __name__ == "__main__":
    main()