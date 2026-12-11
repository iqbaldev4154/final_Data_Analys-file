import os
import openpyxl
from openpyxl.utils import column_index_from_string, get_column_letter

# =====================================================
# 1. PATHS & SETTINGS
# =====================================================

MASTER_FILE = (
    r"C:\Users\MohammediShaikh\Europe_MIS Automation"
    r"\Estimate Revenue 26.xlsx"
)

OUTPUT_FILE = (
    r"C:\Users\MohammediShaikh\Europe_MIS Automation"
    r"\Report\Estimate Revenue - 2026.xlsx"
)

HEADER_ROW = 4
SOURCE_START_ROW = 5
OUTPUT_START_ROW = 5

# Agar BA/BB blank rows skip karni hain toh True, warna False
FILTER_BA_BB_NOT_BLANK = False


def clean_value(val):
    """Numeric string ko int/float mein badalta hai, baaki value jaisi hai waisi rakhta hai."""
    if isinstance(val, str):
        s = val.strip().replace(",", "")
        if s == "":
            return None
        try:
            if "." in s:
                return float(s)
            if s.lstrip("-").isdigit():
                return int(s)
        except ValueError:
            pass
        return val.strip()
    return val


def sort_key_abc(row_vals):
    """Output ke Column A, B, C (index 0, 1, 2) ke basis par A-Z sort key banata hai."""
    keys = []
    for idx in range(3):
        val = row_vals[idx] if idx < len(row_vals) else None
        if val is None or str(val).strip() == "":
            # Empty values ko aakhir mein rakhne ke liye (1, "")
            keys.append((1, ""))
        elif isinstance(val, (int, float)):
            keys.append((0, str(val).lower()))
        else:
            keys.append((0, str(val).strip().lower()))
    return tuple(keys)


def is_total_or_empty_row(row_vals, master_ws, row_num):
    """Blank rows ya 'Total' / 'Grand Total' summary rows ko pehchanta hai."""
    if all(v is None or str(v).strip() == "" for v in row_vals):
        return True

    check_text = " ".join(
        str(master_ws.cell(row=row_num, column=c).value or "").strip().lower()
        for c in range(1, min(10, master_ws.max_column + 1))
    )
    tokens = check_text.split()
    if "grand" in tokens and "total" in tokens:
        return True
    if tokens and tokens[0] in ("total", "sub-total", "subtotal"):
        return True

    return False


# =====================================================
# 2. CHECK PATHS
# =====================================================

if not os.path.isfile(MASTER_FILE):
    raise FileNotFoundError(f"Master file not found: {MASTER_FILE}")

if not os.path.isfile(OUTPUT_FILE):
    raise FileNotFoundError(f"Output file not found: {OUTPUT_FILE}")

# =====================================================
# 3. LOAD WORKBOOKS
# =====================================================

master_wb = openpyxl.load_workbook(MASTER_FILE, data_only=True)
report_wb = openpyxl.load_workbook(
    OUTPUT_FILE,
    keep_vba=OUTPUT_FILE.lower().endswith(".xlsm")
)

master_ws = master_wb.active
report_ws = report_wb.active

# =====================================================
# 4. COLUMN SEQUENCE: G-T sequence + U4:BD4
# =====================================================

COLUMN_SEQUENCE = [
    "G", "H", "I", "K", "L", "M",
    "E", "F", "J", "B", "P", "O", "N",
    "Q", "R", "S", "C", "T"
]

u_to_bd_cols = [
    get_column_letter(col)
    for col in range(
        column_index_from_string("U"),
        column_index_from_string("BD") + 1
    )
]

COLUMN_SEQUENCE.extend(u_to_bd_cols)
SOURCE_COLUMNS = [column_index_from_string(c) for c in COLUMN_SEQUENCE]

# Row 4 se U4:BD4 headers target row 4 mein sync karein (bina format badle)
for idx, col_letter in enumerate(
    u_to_bd_cols,
    start=len(COLUMN_SEQUENCE) - len(u_to_bd_cols) + 1
):
    src_col_idx = column_index_from_string(col_letter)
    hdr_val = master_ws.cell(row=HEADER_ROW, column=src_col_idx).value
    if hdr_val is not None:
        report_ws.cell(row=HEADER_ROW, column=idx).value = hdr_val

# =====================================================
# 5. READ, FILTER & SORT SOURCE ROWS (A -> B -> C)
# =====================================================

output_data = []
skipped_total_or_blank = 0
skipped_ba_bb = 0

for row_num in range(SOURCE_START_ROW, master_ws.max_row + 1):
    raw_vals = [
        master_ws.cell(row=row_num, column=col_idx).value
        for col_idx in SOURCE_COLUMNS
    ]

    if is_total_or_empty_row(raw_vals, master_ws, row_num):
        skipped_total_or_blank += 1
        continue

    if FILTER_BA_BB_NOT_BLANK:
        ba_val = master_ws[f"BA{row_num}"].value
        bb_val = master_ws[f"BB{row_num}"].value
        if (
            ba_val is None or str(ba_val).strip() == ""
            or bb_val is None or str(bb_val).strip() == ""
        ):
            skipped_ba_bb += 1
            continue

    cleaned_vals = [clean_value(v) for v in raw_vals]
    output_data.append(cleaned_vals)

output_data.sort(key=sort_key_abc)

# =====================================================
# 6. CLEAR OLD VALUES ONLY (KEEP FORMATTING INTACT)
# =====================================================

num_cols = len(SOURCE_COLUMNS)
last_row_to_clear = max(
    report_ws.max_row,
    OUTPUT_START_ROW + len(output_data) + 5
)

for r in range(OUTPUT_START_ROW, last_row_to_clear + 1):
    for c in range(1, num_cols + 1):
        report_ws.cell(row=r, column=c).value = None

# =====================================================
# 7. PASTE DATA IN EXACT SEQUENCE
# =====================================================

for offset, row_vals in enumerate(output_data):
    target_row = OUTPUT_START_ROW + offset
    for c_idx, val in enumerate(row_vals, start=1):
        report_ws.cell(row=target_row, column=c_idx).value = val

# =====================================================
# 8. SAVE & PRINT VERIFICATION SUMMARY
# =====================================================

report_wb.save(OUTPUT_FILE)

print(f"Saved to                 : {OUTPUT_FILE}")
print(f"Total rows written       : {len(output_data)}")
print(f"Skipped blank/total rows : {skipped_total_or_blank}")
print(f"Skipped BA/BB blank rows : {skipped_ba_bb}")

for c_idx, src_col_letter in enumerate(COLUMN_SEQUENCE, start=1):
    col_sum = 0.0
    non_empty = 0
    for offset in range(len(output_data)):
        v = report_ws.cell(row=OUTPUT_START_ROW + offset, column=c_idx).value
        if v is not None and str(v).strip() != "":
            non_empty += 1
        if isinstance(v, (int, float)):
            col_sum += float(v)
    if col_sum != 0 or non_empty > 0:
        tgt_col_letter = get_column_letter(c_idx)
        print(
            f"Target {tgt_col_letter} (Source {src_col_letter}) -> "
            f"Count: {non_empty} | Sum: {col_sum:.2f}"
        )

master_wb.close()
report_wb.close()