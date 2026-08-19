import os
import sys
import numpy as np
import openpyxl
import pandas as pd
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter


def validasi_data_pajak(
    file_input="Pre-moving_temp.xlsx",
    sheet_name="ExAcc_clean_temp",
    toleransi=1.0,
):
    print(
        "-->       PROGRAM VALIDASI KESALAHAN INPUT PAJAK (ADMIN VS RUMUS)   "
    )

    if not os.path.exists(file_input):
        print(
            f"--> [ERROR] File '{file_input}' tidak ditemukan di folder aktif."
        )
        print("--> Pastikan file hasil '5_Processing.py' sudah dibuat.")
        return

    print(f"--> Membaca file: {file_input} (Sheet: {sheet_name})...")

    try:
        df = pd.read_excel(file_input, sheet_name=sheet_name)
    except Exception:
        print(
            f"--> Sheet '{sheet_name}' tidak ditemukan, mencoba membaca sheet pertama..."
        )
        try:
            df = pd.read_excel(file_input, sheet_name=0)
        except Exception as ex:
            print(f"--> [ERROR] Gagal membaca file Excel: {ex}")
            return

    required_cols = [
        "No Nota",
        "Tanggal",
        "Nama Pelanggan",
        "Nilai Faktur",
        "DISC INV",
        "SUB TOTAL",
        "Jumlah Pajak",
        "Tax Date",
        "Matching",
        "Ket Matching",
        "Tax Base",
        "OTB",
        "VAT",
        "Jml Pajak - VAT",
    ]

    missing_cols = [col for col in required_cols if col not in df.columns]
    if missing_cols:
        print(
            f"--> [ERROR] Kolom berikut tidak ditemukan dalam file: {missing_cols}"
        )
        print(
            "--> Mohon pastikan file input sesuai dengan struktur Pre-moving_temp.xlsx"
        )
        return

    print(
        f"--> Berhasil membaca {len(df)} baris data. Melakukan analisis validasi..."
    )

    numeric_cols = [
        "Nilai Faktur",
        "Jumlah Pajak",
        "Tax Base",
        "OTB",
        "VAT",
        "Jml Pajak - VAT",
    ]
    for col in numeric_cols:
        df[col] = pd.to_numeric(df[col], errors="coerce").fillna(0)

    df["Selisih_Pajak_Nominal"] = df["Jumlah Pajak"] - df["VAT"]
    df["Abs_Selisih"] = df["Selisih_Pajak_Nominal"].abs()

    status_list = []
    ket_analisa_list = []
    rekomendasi_list = []

    for idx, row in df.iterrows():
        is_pajak_beda = row["Abs_Selisih"] > toleransi
        is_matching_beda = (
            str(row["Ket Matching"]).strip().lower() != "sesuai"
        )

        reasons = []
        rekom = []

        if is_pajak_beda:
            pajak_sys = row["Jumlah Pajak"]
            vat_calc = row["VAT"]
            selisih = row["Selisih_Pajak_Nominal"]
            reasons.append(
                f"Pajak Sistem (Rp {pajak_sys:,.2f}) != VAT Rumus (Rp {vat_calc:,.2f}). Selisih: Rp {selisih:,.2f}"
            )
            rekom.append(
                "Cek Nota Asli / Koreksi 'Jumlah Pajak' admin di sistem agar sesuai rumus PPN OTB."
            )

        if is_matching_beda:
            ket_m = row["Ket Matching"]
            reasons.append(f"Matching Nota Gagal: Keterangan '{ket_m}'")
            rekom.append(
                "Periksa keberadaan No Nota di file data Nota Pembanding."
            )

        if reasons:
            status_list.append("ANOMALI / SALAH INPUT")
            ket_analisa_list.append(" | ".join(reasons))
            rekomendasi_list.append(" | ".join(rekom))
        else:
            status_list.append("VALID / OK")
            ket_analisa_list.append("Sesuai")
            rekomendasi_list.append("Tidak ada tindakan")

    df["Status Validasi"] = status_list
    df["Keterangan Analisa"] = ket_analisa_list
    df["Rekomendasi Tindakan"] = rekomendasi_list

    df_anomali = df[df["Status Validasi"] != "VALID / OK"].copy()
    df_valid = df[df["Status Validasi"] == "VALID / OK"].copy()

    df_anomali.drop(columns=["Abs_Selisih"], inplace=True, errors="ignore")
    df_valid.drop(columns=["Abs_Selisih"], inplace=True, errors="ignore")

    total_data = len(df)
    total_anomali = len(df_anomali)
    total_valid = len(df_valid)
    total_selisih_nominal = (
        df_anomali["Selisih_Pajak_Nominal"].sum() if total_anomali > 0 else 0
    )

    print(
        "-->                     HASIL RINGKASAN VALIDASI                    "
    )
    print(f"-->  Total Baris Data Analyzed : {total_data:,} baris")
    print(f"-->  Data Valid (Sesuai)       : {total_valid:,} baris")
    print(f"-->  Data Anomali (Bermasalah) : {total_anomali:,} baris")
    print(f"-->  Total Nominal Selisih     : Rp {total_selisih_nominal:,.2f}")

    if total_anomali == 0:
        print(
            "--> Semua data valid dan tidak ditemukan kesalahan input admin."
        )
        return

    output_anomali = "Laporan_Anomali_Pajak.xlsx"
    output_valid = "Pre-moving_Valid_Only.xlsx"

    print(f"--> Memproses ekspor file anomali ke '{output_anomali}'...")

    export_cols = [
        "Status Validasi",
        "Keterangan Analisa",
        "Rekomendasi Tindakan",
        "No Nota",
        "Tanggal",
        "Nama Pelanggan",
        "Nilai Faktur",
        "Jumlah Pajak",
        "VAT",
        "Selisih_Pajak_Nominal",
        "Tax Base",
        "OTB",
        "DISC INV",
        "SUB TOTAL",
        "Tax Date",
        "Matching",
        "Ket Matching",
    ]

    df_anomali_export = df_anomali[export_cols].copy()

    with pd.ExcelWriter(output_anomali, engine="openpyxl") as writer:
        df_anomali_export.to_excel(
            writer, sheet_name="Anomali_Admin", index=False
        )

    wb = openpyxl.load_workbook(output_anomali)
    ws = wb["Anomali_Admin"]

    header_fill = PatternFill(
        start_color="1F4E79", end_color="1F4E79", fill_type="solid"
    )
    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")

    anomali_fill = PatternFill(
        start_color="FCE4D6", end_color="FCE4D6", fill_type="solid"
    )
    alert_font = Font(name="Calibri", size=10, bold=True, color="C00000")

    regular_font = Font(name="Calibri", size=10)
    border_thin = Border(
        left=Side(style="thin", color="D9D9D9"),
        right=Side(style="thin", color="D9D9D9"),
        top=Side(style="thin", color="D9D9D9"),
        bottom=Side(style="thin", color="D9D9D9"),
    )

    for col_num, col_name in enumerate(export_cols, 1):
        cell = ws.cell(row=1, column=col_num)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(
            horizontal="center", vertical="center", wrap_text=True
        )

    ws.row_dimensions[1].height = 28

    currency_cols_idx = [7, 8, 9, 10, 11, 12, 13, 14]

    for row_idx in range(2, len(df_anomali_export) + 2):
        ws.row_dimensions[row_idx].height = 22
        for col_idx in range(1, len(export_cols) + 1):
            cell = ws.cell(row=row_idx, column=col_idx)
            cell.font = regular_font
            cell.border = border_thin
            cell.alignment = Alignment(vertical="center")

            if col_idx in [1, 10]:
                cell.fill = anomali_fill
                cell.font = alert_font

            if col_idx in currency_cols_idx:
                cell.number_format = "#,##0.00"
                cell.alignment = Alignment(
                    horizontal="right", vertical="center"
                )

    for col in ws.columns:
        max_len = 0
        col_letter = get_column_letter(col[0].column)
        for cell in col:
            val_str = str(cell.value or "")
            if len(val_str) > max_len:
                max_len = len(val_str)
        ws.column_dimensions[col_letter].width = min(
            max(max_len + 3, 12), 45
        )

    wb.save(output_anomali)

    with pd.ExcelWriter(output_valid, engine="openpyxl") as writer:
        df_valid.to_excel(
            writer, sheet_name="ExAcc_clean_temp", index=False
        )

    print(
        f"--> File laporan anomali berhasil dibuat: '{output_anomali}'"
    )
    print(
        f"--> File data valid juga disimpan secara terpisah: '{output_valid}'"
    )

if __name__ == "__main__":
    validasi_data_pajak()