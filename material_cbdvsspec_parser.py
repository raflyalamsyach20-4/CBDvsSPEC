from pydoc import text
import re
from pathlib import Path
from unittest import result
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter


# ============================================================
# 1. KONFIGURASI
# ============================================================

BASE_DIR = Path(__file__).resolve().parent

INPUT_FILE = BASE_DIR / "input" / "material_test_2.xlsx"
OUTPUT_FILE = BASE_DIR / "output" / "material_parsed_2.xlsx"


# ============================================================
# 2. NORMALISASI DESCRIPTION
# ============================================================

def normalize_description(description):

    if description is None:
        return ""

    text = str(description).upper()

    # Menyamakan karakter perkalian
    text = text.replace("×", "X")
    text = text.replace("Ｘ", "X")

    # Menyamakan tanda inch
    text = text.replace("″", '"')
    text = text.replace("”", '"')
    text = text.replace("“", '"')

    # Menghilangkan spasi berlebih
    text = re.sub(r"\s+", " ", text)

    # Merapikan spasi di sekitar X
    text = re.sub(r"\s*X\s*", "X", text)

    return text.strip()


# ============================================================
# 3. NORMALISASI SATUAN
# ============================================================

def normalize_unit(unit):

    if not unit:
        return None

    unit = unit.upper().strip()

    aliases = {
        '"': "IN",
        "IN": "IN",
        "INCH": "IN",
        "INCHES": "IN",

        "CM": "CM",
        "MM": "MM",

        "M": "M",
        "MTR": "M",
        "METER": "M",

        "YD": "YD",
        "YRD": "YD",
        "YARD": "YD",
    }

    return aliases.get(unit)

# ============================================================
# FORMAT FINAL DIMENSION
# ============================================================

def format_final_dimension(parsed):

    width = parsed["width"]
    width_unit = parsed["width_unit"]

    length = parsed["length"]
    length_unit = parsed["length_unit"]

    # Jika Width atau Length tidak tersedia, hasil final dikosongkan.
    if width is None or length is None:
        return None

    unit_labels = {
        "IN": "inch",
        "CM": "cm",
        "MM": "mm",
        "M": "meter",
        "YD": "yard",
    }

    width_label = unit_labels.get(width_unit)
    length_label = unit_labels.get(length_unit)

    # Pastikan kedua satuan dikenali.
    if not width_label or not length_label:
        return None

    return (
        f"{float(width):.1f} {width_label} x "
        f"{float(length):.1f} {length_label}"
    )

# ============================================================
# 4. DEFAULT LENGTH BERDASARKAN UOM
# ============================================================

def get_default_length(uom):

    uom = str(uom or "").upper().strip()

    rules = {
        "MTR": ("M", 1.0),
        "YRD": ("YD", 1.0),
    }

    return rules.get(uom)


# ============================================================
# 5. REGEX PATTERN
# ============================================================

NUMBER = r"\d+(?:[.,]\d+)?"

UNIT = r'(?:INCHES|INCH|IN|CM|MM|MTR|M|YRD|YD|")'
WIDTH_UNIT = r'(?:INCHES|INCH|IN|CM|")'

# WIDTH X LENGTH X THICKNESS
# Contoh: 90CMX150CMX2MM
PATTERN_THREE = re.compile(
    rf"(?<![A-Z0-9])"
    rf"({NUMBER})\s*({UNIT})"
    rf"X({NUMBER})\s*({UNIT})"
    rf"X({NUMBER})\s*MM\b"
)

# WIDTH X THICKNESS
# Contoh: 20X1.0MM atau 44"X10MM
PATTERN_WIDTH_THICKNESS = re.compile(
    rf"(?<![A-Z0-9])"
    rf"({NUMBER})\s*({WIDTH_UNIT})?\s*X\s*"
    rf"({NUMBER})\s*MM\b"
)

# WIDTH X LENGTH
# Contoh: 54"X1.2 atau 90CMX150CM
PATTERN_TWO = re.compile(
    rf"(?<![A-Z0-9])"
    rf"({NUMBER})\s*({WIDTH_UNIT})"
    rf"X({NUMBER})\s*({UNIT})?"
)

# WIDTH ONLY
# Contoh: 44" atau 54CM
PATTERN_ONE = re.compile(
    rf"(?<![A-Z0-9])"
    rf"({NUMBER})\s*({WIDTH_UNIT})(?![A-Z])"
)

# DIMENSION TANPA SATUAN
# Contoh: 100X145
PATTERN_UNITLESS = re.compile(
    rf"(?<![A-Z0-9])"
    rf"({NUMBER})\s*X\s*({NUMBER})"
    rf"(?:\s*X\s*({NUMBER}))?"
    rf"(?![A-Z0-9])"
)

# NO SIZE
PATTERN_NO_SIZE = re.compile(
     r'\bNO\s*SIZE\b',
    re.IGNORECASE
)

LACE_LENGTH_PATTERN = re.compile(
    r'(\d+(?:\.\d+)?)\s*(CM|MM|YRD|YD|IN|MTR|M|")(?=\s|$|-)',
    re.IGNORECASE
)


# # THICKNESS ONLY
# THICKNESS_ONLY_PATTERN = re.compile(
#     r'\b(\d+(?:\.\d+)?)\s*MM\b',
#     re.IGNORECASE
# )

# ============================================================
# 6. TEMPLATE HASIL PARSING
# ============================================================

def empty_result():

    return {
        "width": None,
        "width_unit": None,

        "length": None,
        "length_unit": None,

        "thickness": None,
        "thickness_unit": None,

        "final_dimension": None,

        "status": "NOT_IDENTIFIED",
        "pattern": None,
        "note": None
    }


# ============================================================
# 7. MAIN PARSER
# ============================================================

def parse_description(description, uom):

    text = normalize_description(description)
    result = empty_result()

    if not text:
        result["note"] = "Description kosong."
        return result

    uom = str(uom or "").upper().strip()

    def to_float(value):
        return float(value.replace(",", "."))

    def set_default_length():
        default_length = get_default_length(uom)

        if default_length:
            result["length"] = default_length[1]
            result["length_unit"] = default_length[0]
            return True

        return False

    #--------------------------------------------------------
    # PRIORITAS 0: NO SIZE
    #--------------------------------------------------------

    if PATTERN_NO_SIZE.search(description):
        return {
        "width": None,
        "width_unit": None,
        "length": None,
        "length_unit": None,
        "thickness": None,
        "thickness_unit": None,
        "status": "NOT_IDENTIFIED",
        "pattern": "NO_SIZE",
        "note": "Tidak dapat menemukan informasi dimensi."
    }

    # --------------------------------------------------------
    # PRIORITAS: LACE LENGTH
    # --------------------------------------------------------
    lace_match = None
    lace_segments = []

    if re.search(r'\bLACE\b', text, re.IGNORECASE):

        lace_segments = re.split(r'\s+-\s+', text)

    # Cari Length dari segment setelah nama material
    for segment in lace_segments[1:]:

        if re.fullmatch(r'N/?A', segment.strip(), re.IGNORECASE):
            continue

        lace_match = LACE_LENGTH_PATTERN.search(segment)

        if lace_match:
            break

    if lace_match:
        value = float(lace_match.group(1))
        unit = lace_match.group(2).upper()

        unit_mapping = {
            "CM": "CM",
            "M": "M",
            "MTR": "M",
            "YRD": "YD",
            "YD": "YD",
            "IN": "IN",
            '"': "IN"
        }

        result.update({
            "width": None,
            "width_unit": None,
            "length": value,
            "length_unit": unit_mapping[unit],
            "status": "NEEDS_REVIEW",
            "pattern": "LACE_LENGTH_PRIORITY",
            "note": "LACE detected. Length extracted from material dimension segment. Requires review."
        })

        return result
    
    # #--------------------------------------------------------
    # # PRIORITAS 0.5: THICKNESS ONLY
    # #--------------------------------------------------------

    # thickness_only_match = THICKNESS_ONLY_PATTERN.search(text)

    # if thickness_only_match:

    #     # Pastikan tidak ada pola dimensi width x length
    #     # atau width x thickness yang lebih lengkap.
    #     has_dimension_separator = re.search(
    #         r'\d+(?:\.\d+)?\s*(?:INCHES|INCH|IN|CM|MM|MTR|M|YRD|YD|")?'
    #         r'\s*[X×]\s*\d+',
    #         text,
    #         re.IGNORECASE
    #     )

    #     if not has_dimension_separator:

    #         result.update({
    #             "width": None,
    #             "width_unit": None,

    #             "length": None,
    #             "length_unit": None,

    #             "thickness": float(thickness_only_match.group(1)),
    #             "thickness_unit": "MM",
                
    #             "status": "NOT_IDENTIFIED",
    #             "pattern": "THICKNESS_ONLY",

    #             "note": (
    #                 "Hanya memiliki informasi thickness. Width dan length tidak dapat diidentifikasi."
    #             )
    #         })

    #         return result

    
    # --------------------------------------------------------
    # PRIORITAS 1: WIDTH X LENGTH X THICKNESS
    # Contoh: 90CMX150CMX2MM
    # --------------------------------------------------------

    match = PATTERN_THREE.search(text)

    if match:

        result.update({
            "width": to_float(match.group(1)),
            "width_unit": normalize_unit(match.group(2)),

            "length": to_float(match.group(3)),
            "length_unit": normalize_unit(match.group(4)),

            "thickness": to_float(match.group(5)),
            "thickness_unit": "MM",

            "status": "PARSED",
            "pattern": "WIDTH_X_LENGTH_X_THICKNESS",
            "note": "Width, length, dan thickness terdeteksi dengan satuan eksplisit."
        })

        return result

    # --------------------------------------------------------
    # PRIORITAS 2: WIDTH X THICKNESS
    # Contoh: 20X1.0MM atau 44"X10MM
    # --------------------------------------------------------

    match = PATTERN_WIDTH_THICKNESS.search(text)

    if match:

        width = to_float(match.group(1))
        width_unit = normalize_unit(match.group(2))

        thickness = to_float(match.group(3))

        # Jika width tidak memiliki satuan, gunakan CM.
        if not width_unit:
            width_unit = "CM"

        result.update({
            "width": width,
            "width_unit": width_unit,

            "thickness": thickness,
            "thickness_unit": "MM",

            "pattern": "WIDTH_X_THICKNESS"
        })

        if set_default_length():

            result["status"] = "PARSED"
            result["note"] = (
                "Width dan thickness terdeteksi. "
                "Length menggunakan default berdasarkan UOM."
            )

        else:

            result["status"] = "NEEDS_REVIEW"
            result["note"] = (
                "Width dan thickness terdeteksi, "
                "tetapi default length belum tersedia untuk UOM ini."
            )

        return result

    # --------------------------------------------------------
    # PRIORITAS 3: WIDTH X LENGTH
    # Contoh: 54"X1.2 atau 90CMX150CM
    # --------------------------------------------------------

    match = PATTERN_TWO.search(text)

    if match:

        width = to_float(match.group(1))
        width_unit = normalize_unit(match.group(2))

        length = to_float(match.group(3))
        length_unit = normalize_unit(match.group(4))

        result.update({
            "width": width,
            "width_unit": width_unit,
            "pattern": "WIDTH_X_LENGTH"
        })

        # Periksa apakah angka kedua juga tercantum
        # sebagai thickness dalam bagian lain Description.
        if not length_unit:

            mm_values = re.findall(
                rf"(?<![A-Z0-9])({NUMBER})\s*MM\b",
                text
            )

            same_mm_value = any(
                abs(to_float(value) - length) < 0.000001
                for value in mm_values
            )

            if same_mm_value:

                result.update({
                    "thickness": length,
                    "thickness_unit": "MM",
                    "pattern": "WIDTH_X_THICKNESS_CONTEXT"
                })

                if set_default_length():

                    result["status"] = "PARSED"
                    result["note"] = (
                        "Angka kedua diasumsikan sebagai thickness "
                        "karena angka yang sama memiliki satuan MM "
                        "di segment lain Description."
                    )

                else:

                    result["status"] = "NEEDS_REVIEW"
                    result["note"] = (
                        "Thickness terindikasi dari konteks Description, "
                        "tetapi default length belum tersedia."
                    )

                return result

        # Jika satuan length eksplisit.
        if length_unit:

            result.update({
                "length": length,
                "length_unit": length_unit,
                "status": "PARSED",
                "note": "Width dan length memiliki satuan eksplisit."
            })

            return result

        # Jika satuan length tidak ditulis,
        # gunakan UOM sebagai dasar penentuan satuan.
        default_length = get_default_length(uom)

        if default_length:

            result.update({
                "length": length,
                "length_unit": default_length[0],
                "status": "PARSED",
                "note": "Satuan length diambil berdasarkan UOM."
            })

        else:

            result["status"] = "NEEDS_REVIEW"
            result["note"] = (
                "Nilai length ditemukan, tetapi satuannya "
                "belum dapat ditentukan."
            )

        return result

    # --------------------------------------------------------
    # PRIORITAS 4: DIMENSION TANPA SATUAN
    # Contoh: 100X145
    # --------------------------------------------------------

    match = PATTERN_UNITLESS.search(text)

    if match:

        width = to_float(match.group(1))
        length = to_float(match.group(2))

        # UOM SHT menggunakan CM untuk kedua dimensi.
        if uom == "SHT":

            result.update({
                "width": width,
                "width_unit": "CM",

                "length": length,
                "length_unit": "CM",

                "status": "PARSED",
                "pattern": "UNITLESS_DIMENSION_UOM",
                "note": (
                    "Dimensi tanpa satuan. "
                    "Satuan CM ditentukan berdasarkan UOM SHT."
                )
            })

        else:

            result.update({
                "width": width,
                "length": length,

                "status": "NEEDS_REVIEW",
                "pattern": "UNITLESS_DIMENSION",
                "note": (
                    "Dua angka dimensi ditemukan, "
                    "tetapi satuannya belum dapat ditentukan berdasarkan UOM."
                )
            })

        return result

    # --------------------------------------------------------
    # PRIORITAS 5: WIDTH ONLY
    # Contoh: 44"
    # --------------------------------------------------------

    match = PATTERN_ONE.search(text)

    if match:

        width = to_float(match.group(1))
        width_unit = normalize_unit(match.group(2))

        result.update({
            "width": width,
            "width_unit": width_unit,
            "pattern": "WIDTH_ONLY"
        })

        if set_default_length():

            result["status"] = "PARSED"
            result["note"] = (
                "Width terdeteksi. Length menggunakan default berdasarkan UOM."
            )

        else:

            result["status"] = "NEEDS_REVIEW"
            result["note"] = (
                "Width ditemukan, tetapi default length "
                "belum tersedia untuk UOM ini."
            )

        return result

    # --------------------------------------------------------
    # PRIORITAS 6: TIDAK TERIDENTIFIKASI
    # --------------------------------------------------------

    result["status"] = "NOT_IDENTIFIED"
    result["note"] = (
        "Tidak ditemukan pola dimensi yang didukung parser."
    )

    return result


    # ============================================================
    # 8. PROSES EXCEL
    # ============================================================

def process_excel():

    if not INPUT_FILE.exists():

        raise FileNotFoundError(
            f"File input tidak ditemukan: {INPUT_FILE}"
        )

    workbook = load_workbook(INPUT_FILE)

    sheet = workbook.active

    # --------------------------------------------------------
    # Cari kolom input
    # --------------------------------------------------------

    headers = {}

    for cell in sheet[1]:

        if cell.value:

            headers[str(cell.value).strip().upper()] = cell.column

    if "ACTUAL DIMENSION CBD" not in headers:
        raise ValueError("Kolom Actual Dimension CBD tidak ditemukan.")

    if "DESCRIPTION" not in headers:
        raise ValueError("Kolom Description tidak ditemukan.")

    if "UOM" not in headers:
        raise ValueError("Kolom UOM tidak ditemukan.")

    actual_dimension_col = headers["ACTUAL DIMENSION CBD"]
    description_col = headers["DESCRIPTION"]
    uom_col = headers["UOM"]

    # --------------------------------------------------------
    # Header hasil parsing
    # --------------------------------------------------------

    output_headers = [
        "Parser Width",
        "Parser Width UOM",
        "Parser Length",
        "Parser Length UOM",
        "Parser Thickness",
        "Parser Thickness UOM",
        "Parser Final Dimension",
        "Parser Status",
        "Detected Pattern",
        "Parser Note"
    ]

    # Input sekarang terdiri dari 3 kolom (A-C).
    # Hasil parsing dimulai dari kolom D.

    start_col = sheet.max_column + 1

    # Membuat header baru
    for index, header in enumerate(output_headers):

        cell = sheet.cell(
            row=1,
            column=start_col + index,
            value=header
        )

        cell.font = Font(
            bold=True,
            color="FFFFFF"
        )

        cell.fill = PatternFill(
            "solid",
            fgColor="17365D"
        )

        cell.alignment = Alignment(
            horizontal="center",
            vertical="center"
        )

    # --------------------------------------------------------
    # Satuan langsung dari Actual Dimension CBD
    # --------------------------------------------------------

    direct_units = {
        "CM",
        "KG",
        "M",
        "YD",
        "PR",
        "EA",
        "INCH"
    }

    # --------------------------------------------------------
    # Proses setiap baris
    # --------------------------------------------------------

    for row in range(2, sheet.max_row + 1):

        actual_dimension_cbd = sheet.cell(
            row=row,
            column=actual_dimension_col
        ).value

        description = sheet.cell(
            row=row,
            column=description_col
        ).value

        uom = sheet.cell(
            row=row,
            column=uom_col
        ).value

        # ----------------------------------------------------
        # PRIORITAS 1:
        # Periksa Actual Dimension CBD terlebih dahulu.
        # ----------------------------------------------------

        cbd_value = str(actual_dimension_cbd or "").strip()

        if cbd_value.upper() in direct_units:

            parsed = empty_result()

            parsed.update({
                "status": "PARSED",
                "pattern": "CBD_DIRECT_UNIT",
                "note": (
                    "Actual Dimension CBD berisi satuan langsung. "
                    "Nilai digunakan tanpa parsing Description."
                )
            })

            final_dimension = cbd_value

        else:

            # ------------------------------------------------
            # PRIORITAS 2:
            # Jika bukan satuan langsung, jalankan parser lama.
            # ------------------------------------------------

            parsed = parse_description(description, uom)

            final_dimension = format_final_dimension(parsed)

        # ----------------------------------------------------
        # Susun hasil parsing
        # ----------------------------------------------------

        values = [
            parsed["width"],
            parsed["width_unit"],

            parsed["length"],
            parsed["length_unit"],

            parsed["thickness"],
            parsed["thickness_unit"],

            final_dimension,

            parsed["status"],
            parsed["pattern"],
            parsed["note"]
        ]

        for index, value in enumerate(values):

            cell = sheet.cell(
                row=row,
                column=start_col + index,
                value=value
            )

            cell.alignment = Alignment(
                vertical="center",
                wrap_text=True
            )

        # ----------------------------------------------------
        # Warna status
        # ----------------------------------------------------

        status_cell = sheet.cell(
            row=row,
            column=start_col + 7
        )

        if parsed["status"] == "PARSED":

            status_cell.fill = PatternFill(
                "solid",
                fgColor="C6EFCE"
            )

        elif parsed["status"] == "NEEDS_REVIEW":

            status_cell.fill = PatternFill(
                "solid",
                fgColor="FFEB9C"
            )

        else:

            status_cell.fill = PatternFill(
                "solid",
                fgColor="FFC7CE"
            )

    # --------------------------------------------------------
    # Tampilan Excel
    # --------------------------------------------------------

    sheet.sheet_view.topLeftCell = "A1"

    for selection in sheet.sheet_view.selection:
        selection.activeCell = "A1"
        selection.sqref = "A1"

    sheet.auto_filter.ref = sheet.dimensions

    sheet.row_dimensions[1].height = 30

    widths = [
        15, 18, 15, 18, 18,
        20, 20, 35, 60, 35
    ]

    for index, width in enumerate(widths):

        column_letter = get_column_letter(start_col + index)

        sheet.column_dimensions[column_letter].width = width

    # --------------------------------------------------------
    # Simpan output
    # --------------------------------------------------------

    OUTPUT_FILE.parent.mkdir(
        parents=True,
        exist_ok=True
    )

    workbook.save(OUTPUT_FILE)

    print("=" * 50)
    print("PARSING SELESAI")
    print("=" * 50)

    print(f"Input  : {INPUT_FILE}")
    print(f"Output : {OUTPUT_FILE}")

    print("=" * 50)

# ============================================================
# 9. EXECUTION
# ============================================================

if __name__ == "__main__":

    try:

        process_excel()

    except PermissionError:

        print("TERJADI ERROR:")
        print("File Excel sedang dibuka. Tutup terlebih dahulu.")

    except Exception as error:

        print("TERJADI ERROR:")
        print(error)
