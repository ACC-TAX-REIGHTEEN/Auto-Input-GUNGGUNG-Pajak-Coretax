import configparser
import pandas as pd

config = configparser.ConfigParser()

try:
    config.read("config.conf")
    url = config["SS"]["ss_url_disc"]
except KeyError:
    print("--> Error: Bagian [SS] atau kunci 'ss_url_disc' tidak ditemukan di config.conf!")
    exit()
except FileNotFoundError:
    print("--> Error: File 'config.conf' tidak ditemukan di folder ini!")
    exit()

print("--> Sedang menghubungi Google Sheets dan membaca data...")

try:
    all_sheets = pd.read_excel(url, sheet_name=None)
    daftar_nama_sheet = list(all_sheets.keys())

    print(f"--> Ditemukan {len(daftar_nama_sheet)} sheet dalam file ini:")
    for i, nama in enumerate(daftar_nama_sheet):
        print(f"--> {i + 1}. {nama}")

    pilihan = int(input("--> Masukkan NOMOR sheet yang ingin diunduh: "))

    if 1 <= pilihan <= len(daftar_nama_sheet):
        nama_sheet_terpilih = daftar_nama_sheet[pilihan - 1]
        df_terpilih = all_sheets[nama_sheet_terpilih]

        print(f"--> Memproses sheet: '{nama_sheet_terpilih}'...")

        output_filename = "Nota_terbaru_temp.xlsx"

        with pd.ExcelWriter(output_filename, engine="xlsxwriter") as writer:
            df_terpilih.to_excel(
                writer, sheet_name=nama_sheet_terpilih, index=False
            )
            worksheet = writer.sheets[nama_sheet_terpilih]

            for i, col in enumerate(df_terpilih.columns):
                max_data_len = df_terpilih[col].astype(str).str.len().max()
                column_len = (
                    int(max_data_len) if pd.notna(max_data_len) else 0
                )
                header_len = len(str(col))
                max_len = max(column_len, header_len) + 2
                worksheet.set_column(i, i, max_len)

        print(f"--> Selesai! Data berhasil disimpan di file: '{output_filename}'")

    else:
        print(f"--> Error: Nomor harus antara 1 sampai {len(daftar_nama_sheet)}.")

except ValueError:
    print("--> Error: Harap masukkan angka yang valid.")
except Exception as e:
    print(f"--> Terjadi kesalahan saat membaca file Excel: {e}")