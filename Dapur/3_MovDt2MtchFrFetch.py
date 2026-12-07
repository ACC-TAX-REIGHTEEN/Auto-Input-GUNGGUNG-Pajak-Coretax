import pandas as pd
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter


KAMUS_BULAN = {
    " Nop ": " Nov ",
    " Mei ": " May ",
    " Agu ": " Aug ",
    " Okt ": " Oct ",
    " Des ": " Dec ",
}


def read_excel_data(input_path):
    try:
        return pd.read_excel(input_path, engine="calamine")
    except (ImportError, ValueError):
        return pd.read_excel(input_path, engine="openpyxl")


def perbaiki_bulan(tanggal_str):
    if not isinstance(tanggal_str, str):
        return tanggal_str

    for indo, inggris in KAMUS_BULAN.items():
        if indo in tanggal_str:
            return tanggal_str.replace(indo, inggris)
    return tanggal_str


def format_tanggal_column(df, col_name="Tanggal"):
    df[col_name] = df[col_name].apply(perbaiki_bulan)
    df[col_name] = pd.to_datetime(
        df[col_name], format="%d %b %Y", errors="coerce"
    ).dt.strftime("%Y-%m-%d")
    return df


def save_and_autofit(df, output_path):
    df.to_excel(output_path, index=False)
    wb = load_workbook(output_path)
    ws = wb.active

    for column in ws.columns:
        column_letter = get_column_letter(column[0].column)
        max_length = max(
            (len(str(cell.value)) for cell in column if cell.value is not None),
            default=0,
        )
        ws.column_dimensions[column_letter].width = max_length + 2

    wb.save(output_path)


def main():
    input_filename = "Nota_terbaru_temp.xlsx"
    output_filename = "Nota_terbaru_up_temp.xlsx"

    try:
        df = read_excel_data(input_filename)
        df = format_tanggal_column(df, "Tanggal")
        save_and_autofit(df, output_filename)
        print(f"--> Selesai! File tersimpan sebagai: {output_filename}")
    except Exception as e:
        print(f"--> Terjadi kesalahan: {e}")


if __name__ == "__main__":
    main()