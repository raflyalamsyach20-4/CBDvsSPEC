import re
from pathlib import Path
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment


# ============================================================
# 1. KONFIGURASI
# ============================================================

BASE_DIR = Path(__file__).resolve().parent

INPUT_FILE = BASE_DIR / "input" / "thread_test.xlsx"
OUTPUT_FILE = BASE_DIR / "output" / "thread_parsed.xlsx"


# ============================================================
# 2. NORMALISASI DESCRIPTION
# ============================================================

def normalize_description(text):

    if text is None:
        return ""

    # Ubah menjadi uppercase
    text = str(text).upper()

    # Hapus spasi di awal dan akhir
    text = text.strip()

    # Gabungkan spasi berlebih
    text = re.sub(r'\s+', ' ', text)

    return text


# ============================================================
# 3. REGEX PATTERN
# ============================================================

# Mendeteksi angka yang diikuti M atau ME.
# Contoh:
# 1000M
# 1000 M
# 21ME
# 21 ME
# 23,5M
# 17.5ME

THREAD_LENGTH_PATTERN = re.compile(
    r'(?<![A-Z0-9])'
    r'(\d+(?:[.,]\d+)?)'
    r'\s*'
    r'(ME|M)'
    r'(?![A-Z])'
)


# ============================================================
# 4. BUSINESS RULE KONVERSI LENGTH
# ============================================================

def convert_thread_length(value):

    # Aturan perkalian khusus
    conversion_rules = {
        21.0: 80,
        23.5: 80,
        17.5: 80,
        44.0: 48
    }

    multiplier = conversion_rules.get(value, 1)

    return value * multiplier


# ============================================================
# 5. TEMPLATE HASIL PARSING
# ============================================================

def empty_result():

    return {
        "length": None,
        "status": "NOT_IDENTIFIED",
        "pattern": "NOT_FOUND",
        "note": "Tidak ditemukan angka dengan satuan M atau ME."
    }


# ============================================================
# 6. MAIN PARSER
# ============================================================

def parse_description(description):

    result = empty_result()

    # Normalisasi Description
    text = normalize_description(description)

    if not text:
        result["note"] = "Description kosong."
        return result

    # Cari kandidat angka dengan satuan M atau ME
    match = THREAD_LENGTH_PATTERN.search(text)

    if not match:
        return result

    # Ambil angka
    number_text = match.group(1)

    # Ubah decimal comma menjadi decimal point
    number_text = number_text.replace(",", ".")

    value = float(number_text)

    # Konversi berdasarkan business rules
    final_length = convert_thread_length(value)

    result.update({
        "length": final_length,
        "status": "PARSED",
        "pattern": "THREAD_LENGTH_M_ME",
        "note": (
            f"Angka {value} terdeteksi dengan satuan "
            f"{match.group(2)}. Hasil konversi: {final_length}."
        )
    })

    return result


# ============================================================
# 7. PROSES EXCEL
# ============================================================

def process_excel():

    try:

        # Membaca file input
        wb = load_workbook(INPUT_FILE)
        sheet = wb.active

        # Memastikan header sesuai
        if str(sheet["A1"].value).strip().upper() != "DESCRIPTION":
            raise ValueError("Kolom A harus bernama Description.")

        if str(sheet["B1"].value).strip().upper() != "LENGTH":
            raise ValueError("Kolom B harus bernama Length.")

        # Statistik
        total_data = 0
        parsed = 0
        not_identified = 0

        # Memproses setiap baris
        for row in range(2, sheet.max_row + 1):

            description = sheet.cell(
                row=row,
                column=1
            ).value

            # Lewati jika Description kosong
            if description is None or str(description).strip() == "":
                sheet.cell(row=row, column=2).value = None
                continue

            # Parsing Description
            result = parse_description(description)

            # Menuliskan hasil langsung ke kolom B
            sheet.cell(
                row=row,
                column=2
            ).value = result["length"]

            total_data += 1

            if result["status"] == "PARSED":
                parsed += 1
            else:
                not_identified += 1

        # Format header
        header_fill = PatternFill(
            fill_type="solid",
            fgColor="1F4E78"
        )

        for cell in sheet[1]:

            cell.font = Font(
                bold=True,
                color="FFFFFF"
            )

            cell.fill = header_fill

            cell.alignment = Alignment(
                horizontal="center",
                vertical="center"
            )

        # Lebar kolom
        sheet.column_dimensions["A"].width = 85
        sheet.column_dimensions["B"].width = 20

        sheet.freeze_panes = "A2"
        sheet.auto_filter.ref = "A1:B" + str(sheet.max_row)

        # Membuat folder output
        OUTPUT_FILE.parent.mkdir(
            parents=True,
            exist_ok=True
        )

        # Menyimpan hasil
        wb.save(OUTPUT_FILE)

        print("\n========================================")
        print("THREAD LENGTH PARSER BERHASIL")
        print("========================================")

        print(f"Total Data     : {total_data}")
        print(f"Parsed         : {parsed}")
        print(f"Not Identified : {not_identified}")

        print("----------------------------------------")
        print(f"Output: {OUTPUT_FILE}")

    except PermissionError:

        print("TERJADI ERROR:")
        print("File Excel sedang dibuka. Tutup terlebih dahulu.")

    except Exception as error:

        print("TERJADI ERROR:")
        print(error)


        # ====================================================
        #  FORMAT EXCEL
        # ====================================================

        header_fill = PatternFill(
            fill_type="solid",
            fgColor="1F4E78"
        )

        for cell in sheet[1]:

            cell.font = Font(
                bold=True,
                color="FFFFFF"
            )

            cell.fill = header_fill

            cell.alignment = Alignment(
                horizontal="center",
                vertical="center"
            )

        # Warna status
        for row in range(2, sheet.max_row + 1):

            status_cell = sheet.cell(
                row=row,
                column=start_col + 1
            )

            if status_cell.value == "PARSED":

                status_cell.fill = PatternFill(
                    fill_type="solid",
                    fgColor="C6EFCE"
                )

            elif status_cell.value == "NOT_IDENTIFIED":

                status_cell.fill = PatternFill(
                    fill_type="solid",
                    fgColor="FFC7CE"
                )

        # Lebar kolom
        for column in range(1, sheet.max_column + 1):

            sheet.column_dimensions[
                sheet.cell(1, column).column_letter
            ].width = 25

        sheet.column_dimensions[
            sheet.cell(1, description_col).column_letter
        ].width = 85

        sheet.column_dimensions[
            sheet.cell(1, start_col + 3).column_letter
        ].width = 65

        sheet.freeze_panes = "A2"
        sheet.auto_filter.ref = sheet.dimensions

        # Membuat folder output jika belum ada
        OUTPUT_FILE.parent.mkdir(
            parents=True,
            exist_ok=True
        )

        # Menyimpan hasil
        wb.save(OUTPUT_FILE)

        print("\n========================================")
        print("THREAD LENGTH PARSER BERHASIL")
        print("========================================")

        print(f"Total Data     : {total_data}")
        print(f"Parsed         : {parsed}")
        print(f"Not Identified : {not_identified}")

        print("----------------------------------------")
        print(f"Output: {OUTPUT_FILE}")

    except PermissionError:

        print("TERJADI ERROR:")
        print("File Excel sedang dibuka. Tutup terlebih dahulu.")

    except Exception as error:

        print("TERJADI ERROR:")
        print(error)


# ============================================================
# 8. EXECUTION
# ============================================================

if __name__ == "__main__":

    process_excel()
