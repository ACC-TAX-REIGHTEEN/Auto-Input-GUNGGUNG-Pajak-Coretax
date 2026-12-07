import os
import pandas as pd


def read_excel_sheet(file_path):
    try:
        return pd.read_excel(file_path, sheet_name=0, engine="calamine")
    except (ImportError, ValueError):
        return pd.read_excel(file_path, sheet_name=0, engine="openpyxl")


def write_and_autofit_sheet(writer, df, sheet_name):
    safe_sheet_name = sheet_name[:31]
    df.to_excel(writer, sheet_name=safe_sheet_name, index=False)
    worksheet = writer.sheets[safe_sheet_name]

    for i, col in enumerate(df.columns):
        max_len_series = df[col].astype(str).str.len().max()
        max_len_data = int(max_len_series) if pd.notna(max_len_series) else 0
        len_header = len(str(col))
        worksheet.set_column(i, i, max(max_len_data, len_header) + 2)


def merge_excel_files(files_to_merge, output_filename):
    print(f"--> Sedang memproses penggabungan ke '{output_filename}'...")

    with pd.ExcelWriter(output_filename, engine="xlsxwriter") as writer:
        for file_name in files_to_merge:
            try:
                df = read_excel_sheet(file_name)
                sheet_name_baru = os.path.splitext(file_name)[0]
                write_and_autofit_sheet(writer, df, sheet_name_baru)
                print(
                    f"--> '{file_name}' --> Sheet: '{sheet_name_baru}' (Auto-fit selesai)"
                )
            except FileNotFoundError:
                print(f"--> File '{file_name}' tidak ditemukan. Lewati.")
            except Exception as e:
                print(f"--> Gagal memproses '{file_name}': {e}")

    print("--> Selesai! File berhasil digabungkan dan dirapikan.")


def main():
    files_to_merge = ["ExAcc_clean_temp.xlsx", "Nota_terbaru_up_temp.xlsx"]
    output_filename = "Merged_all_temp.xlsx"
    merge_excel_files(files_to_merge, output_filename)


if __name__ == "__main__":
    main()