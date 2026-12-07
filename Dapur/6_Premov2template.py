import os
import pandas as pd


FINAL_COLUMNS = [
    "TrxCode",
    "BuyerName",
    "BuyerIdOpt",
    "BuyerIdNumber",
    "GoodServiceOpt",
    "SerialNo",
    "TransactionDate",
    "TaxBaseSellingPrice",
    "OtherTaxBaseSellingPrice",
    "VAT",
    "STLG",
    "Info",
]

COLUMN_MAPPING = {
    "SerialNo": "No Nota",
    "TransactionDate": "Tanggal",
    "TaxBaseSellingPrice": "Tax Base",
    "OtherTaxBaseSellingPrice": "OTB",
    "VAT": "VAT",
}

DEFAULT_VALUES = {
    "TrxCode": "Normal",
    "BuyerName": "-",
    "BuyerIdOpt": "NIK",
    "BuyerIdNumber": "0000000000000000",
    "GoodServiceOpt": "A",
    "STLG": "0",
    "Info": "ok",
}


def read_source_excel(file_path, sheet_name):
    try:
        return pd.read_excel(file_path, sheet_name=sheet_name, engine="calamine")
    except (ImportError, ValueError):
        return pd.read_excel(file_path, sheet_name=sheet_name, engine="openpyxl")


def transform_to_template(df_source):
    df_output = pd.DataFrame()

    for target_col, source_col in COLUMN_MAPPING.items():
        df_output[target_col] = df_source[source_col]

    for col_name, default_val in DEFAULT_VALUES.items():
        df_output[col_name] = default_val

    return df_output[FINAL_COLUMNS]


def create_pre_template():
    input_file = "Pre-moving_temp.xlsx"
    input_sheet = "ExAcc_clean_temp"
    output_file = "Pre_template_temp.xlsx"

    if not os.path.exists(input_file):
        print(f"--> Error: File '{input_file}' tidak ditemukan.")
        return

    print("--> Membaca file source...")
    try:
        df_source = read_source_excel(input_file, input_sheet)
    except Exception as e:
        print(f"--> Error saat membaca file: {e}")
        return

    try:
        df_output = transform_to_template(df_source)
    except KeyError as e:
        print(
            f"--> Error: Kolom {e} tidak ditemukan di file sumber. Pastikan nama header sesuai."
        )
        return

    print("--> Menyimpan file output...")
    try:
        df_output.to_excel(output_file, index=False)
        print(f"--> Berhasil! File '{output_file}' telah dibuat.")
    except Exception as e:
        print(f"--> Error saat menyimpan file: {e}")


if __name__ == "__main__":
    create_pre_template()