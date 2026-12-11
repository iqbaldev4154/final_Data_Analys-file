import re
import warnings
from pathlib import Path
from typing import NamedTuple
import pandas as pd
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill

warnings.filterwarnings("ignore", category=UserWarning, module="openpyxl")

# ----------------------------------------------------------------------------
# SETTINGS
# ----------------------------------------------------------------------------
BASE_DIR = Path(r"C:\Users\MohammediShaikh\Europe_MIS Automation")
CONFIG_PATH = BASE_DIR / "Link" / "Reporting File Formate.xlsx"
DATABASE_PATH = BASE_DIR / "Link" / "Database.xlsx"
DEST_PATH = BASE_DIR / "Estimate Revenue 26.xlsx"

FIRST_DATA_ROW = 5          # rows 1-4 destination me safe rehti hain
DAYS = 31
DAY_COLS = [f"Day_{i}" for i in range(1, DAYS + 1)]

# Destination columns (1-based)
COL_NAME, COL_GL, COL_RATE = 1, 2, 3          # A, B, C
COL_E, COL_G, COL_H, COL_I = 5, 7, 8, 9
COL_F = 6                                     # F2 ke liye
COL_Q, COL_R, COL_S, COL_T = 17, 18, 19, 20
COL_DAY1 = 21                                 # U
COL_DATE_END = 50                             # AX (U4:AX4 range ka end column)
COL_TOTAL = COL_DAY1 + DAYS + 1               # 53 (BA)
COL_BB, COL_BC, COL_BD, COL_BE, COL_BF, COL_BG = 54, 55, 56, 57, 58, 59
LAST_STYLED_COL = 63

NET_SALES_EXCLUDED = {"Canada-IOM", "Saudi Arabia"}

HEADER_FILL = PatternFill(start_color="DCE6F1", end_color="DCE6F1", fill_type="solid")
HEADER_FONT = Font(bold=True, name="Calibri", size=11)


class SkipRow(Exception):
    """Config row ko skip karne ki expected wajah."""


# ----------------------------------------------------------------------------
# SMALL HELPERS
# ----------------------------------------------------------------------------
def text(val):
    return "" if val is None or pd.isna(val) else str(val).strip()


def clean_val(val):
    """Value ko comparable text banata hai ('10.0' -> '10', NaN -> '')."""
    s = text(val)
    return s[:-2] if s.endswith(".0") else s


def norm(name):
    """Sheet name compare karne ke liye: spaces, dashes aur case ignore."""
    s = str(name).replace("\u00a0", " ").replace("–", "-").replace("—", "-")
    s = re.sub(r"\s*-\s*", "-", s)
    return re.sub(r"\s+", " ", s).strip().lower()


def to_float(val):
    try:
        f = float(val)
    except (TypeError, ValueError):
        return 0.0
    return 0.0 if f != f else f          # NaN -> 0


def tidy_number(x):
    """0/NaN -> None, whole number -> int, warna float (decimals ab truncate nahi hote)."""
    if pd.isna(x) or x == 0:
        return None
    return int(x) if float(x).is_integer() else float(x)


def put(ws, row, col, value, align="left", fmt=None, indent=0):
    cell = ws.cell(row=row, column=col, value=value)
    cell.alignment = Alignment(horizontal=align, indent=indent)
    if fmt:
        cell.number_format = fmt
    return cell


def cell_text(ws, row, col):
    return clean_val(ws.cell(row=row, column=col).value)


def write_cell_safe(ws, row, col, value):
    """Merged cell ho toh top-left cell me value likhta hai taaki MergedCell error na aaye."""
    for rng in ws.merged_cells.ranges:
        if rng.min_row <= row <= rng.max_row and rng.min_col <= col <= rng.max_col:
            top_left = ws.cell(row=rng.min_row, column=rng.min_col, value=value)
            return top_left, ws.cell(row=row, column=col)
    cell = ws.cell(row=row, column=col, value=value)
    return cell, cell


# ----------------------------------------------------------------------------
# STEP 1: SOURCE DATA READ KARNA
# ----------------------------------------------------------------------------
def build_block(sheet, cfg_idx, df_sheet, c_start, c_end, r_code, r_rate, r_count):
    """Ek source sheet se (GL code, rate, 31 days) ka table banata hai."""
    cols = slice(c_start, c_end + 1)
    gl_codes = [clean_val(v) for v in df_sheet.iloc[r_code, cols]]
    if not gl_codes:
        raise SkipRow("column range me koi GL code nahi mila")

    if r_rate is None:
        rates = pd.Series([float("nan")] * len(gl_codes))
    else:
        rates = pd.to_numeric(pd.Series(df_sheet.iloc[r_rate, cols].values), errors="coerce")
    rates = rates.where(rates != 0)                       # 0 rate = blank

    counts = (
        df_sheet.iloc[r_count:r_count + DAYS, cols]
        .apply(pd.to_numeric, errors="coerce")
        .fillna(0)
        .reset_index(drop=True)
        .reindex(range(DAYS), fill_value=0)               # hamesha 31 rows
    )

    df = pd.DataFrame(counts.to_numpy().T, columns=DAY_COLS)
    df.insert(0, "gl", gl_codes)
    df.insert(1, "rate", rates.to_numpy())

    # Same GL code + rate ke duplicate columns ko add kar do
    df = df.groupby(["gl", "rate"], dropna=False, as_index=False)[DAY_COLS].sum()

    # GL code numeric order me sort (non-numeric last)
    df["_key"] = pd.to_numeric(df["gl"], errors="coerce")
    df = df.sort_values(["_key", "gl"], na_position="last").drop(columns="_key").reset_index(drop=True)

    df["name"] = sheet
    df["cfg_idx"] = cfg_idx
    df["block_start"] = df.index == 0                     # is row ko highlight karenge
    return df


def read_block(row, cfg_idx, cache):
    source = text(row.iloc[0]).strip('"')
    sheet = text(row.iloc[1])

    if not source or not Path(source).exists():
        raise SkipRow(f"source path not found -> {source}")
    if not sheet:
        raise SkipRow("sheet name blank")

    try:
        c_start, c_end, r_code, r_count = (int(row.iloc[i]) for i in (2, 3, 5, 7))
        r_rate = int(row.iloc[6]) if text(row.iloc[6]) else None
    except (TypeError, ValueError) as e:
        raise SkipRow(f"invalid/blank numbers in config columns C, D, F, G, H ({e})")

    if source not in cache:                               # ek file sirf ek baar padho
        cache[source] = pd.read_excel(source, sheet_name=None, header=None)
    sheets = cache[source]

    actual = {norm(k): k for k in sheets}.get(norm(sheet))
    if actual is None:
        raise SkipRow(f"sheet not found. Available: {list(sheets)}")

    return build_block(sheet, cfg_idx, sheets[actual], c_start, c_end, r_code, r_rate, r_count)


def collect_blocks(config):
    blocks, skipped, cache = [], [], {}
    for idx, row in config.iterrows():
        if not text(row.iloc[0]) and not text(row.iloc[1]):
            continue                                       # blank row
        tag = f"Config row {idx + 1} [{text(row.iloc[1])}]"   # idx + 1 = Excel row number
        try:
            blocks.append(read_block(row, idx, cache))
        except SkipRow as e:
            skipped.append(f"SKIP {tag}: {e}")
        except Exception as e:
            skipped.append(f"SKIP {tag}: {type(e).__name__}: {e}")
        if skipped and skipped[-1].startswith(f"SKIP {tag}"):
            print(skipped[-1])
    return blocks, skipped, list(cache)


# ----------------------------------------------------------------------------
# STEP 2: DATABASE LOOKUPS (ek baar dictionary banao, phir fast lookup)
# ----------------------------------------------------------------------------
class Lookups(NamedTuple):
    by_gl: dict         # GL code            -> DB columns B..F  (dest N..R)
    fixed: dict         # (G, H, R)          -> DB col N         (dest BC)
    est_pair: dict      # (E, R)             -> DB cols T, U     (dest BE, BF)
    st_override: dict   # (E, GL, Q, R)      -> DB cols AA, AB   (dest S, T)


def build_lookups(df_db):
    by_gl, fixed, est_pair, st_override = {}, {}, {}, {}
    if df_db is not None:
        for r in df_db.itertuples(index=False, name=None):
            n = len(r)
            gl = clean_val(r[0])
            if gl:
                by_gl.setdefault(gl, r[1:6])
            if n > 13 and pd.notna(r[13]):
                fixed.setdefault((clean_val(r[9]), clean_val(r[10]), clean_val(r[12])), r[13])
            if n > 19:
                est_pair.setdefault((clean_val(r[16]), clean_val(r[17])), (r[18], r[19]))
            if n > 27:
                key = tuple(clean_val(r[i]) for i in (22, 23, 24, 25))
                st_override.setdefault(key, (r[26], r[27]))
    return Lookups(by_gl, fixed, est_pair, st_override)


# ----------------------------------------------------------------------------
# STEP 3: DESTINATION ME LIKHNA
# ----------------------------------------------------------------------------
def write_rows(ws, df_final, config_full, lk):
    for offset, rec in enumerate(df_final.to_dict("records")):
        r = FIRST_DATA_ROW + offset

        put(ws, r, COL_NAME, rec["name"], indent=1)
        put(ws, r, COL_GL, rec["gl"], indent=1)

        if pd.notna(rec["rate"]):
            put(ws, r, COL_RATE, float(rec["rate"]), "right", "0.00")

        # Config columns J..S  ->  dest D..M
        cfg_row = config_full.loc[rec["cfg_idx"]]
        for i in range(9, min(19, len(cfg_row))):
            if pd.notna(cfg_row.iloc[i]):
                put(ws, r, 4 + i - 9, cfg_row.iloc[i], "center").alignment = Alignment(
                    horizontal="center", vertical="center")

        # Database columns B..F  ->  dest N..R
        for i, val in enumerate(lk.by_gl.get(rec["gl"], ())):
            if pd.notna(val):
                put(ws, r, 14 + i, val)

        # Day-wise values + total
        total = 0
        for d, day_col in enumerate(DAY_COLS):
            val = tidy_number(rec[day_col])
            total += val or 0
            put(ws, r, COL_DAY1 + d, val, "right")
        put(ws, r, COL_TOTAL, total or None, "right")

        if rec["block_start"]:
            for col in range(1, LAST_STYLED_COL + 1):
                cell = ws.cell(row=r, column=col)
                cell.fill, cell.font = HEADER_FILL, HEADER_FONT


def calc_row(country, product, currency, total, rate, multiplier, fixed):
    """BB, BD (round figure) aur BG ka calculation."""
    base = total * rate * multiplier
    if country == "UK" and product == "VAS1":
        bb_raw, bd_raw = (base + fixed) * 0.7, base * 0.3
    elif country == "Saudi Arabia" and product == "Net Sales":
        bb_raw, bd_raw = (base + fixed) * 0.65, base * 0.25
    else:
        bb_raw, bd_raw = base + fixed, 0.0

    bb = int(round(bb_raw)) if round(bb_raw) != 0 else None
    bd = int(round(bd_raw)) if round(bd_raw) != 0 else None

    bg = ""
    if product == "Net Sales" and country not in NET_SALES_EXCLUDED:
        bg = "LOG016" if currency.upper() == "CAD" else "LOG001"

    return bb, bd, bg or None


def apply_lookups_and_calculate(ws, n_rows, lk):
    seen_fixed = set()
    last_data_col = None

    for r in range(FIRST_DATA_ROW, FIRST_DATA_ROW + n_rows):
        # U4:AX4 range mein jis last column me data hai uska index track karo
        for col in range(COL_DAY1, COL_DATE_END + 1):
            if to_float(ws.cell(row=r, column=col).value) != 0.0:
                if last_data_col is None or col > last_data_col:
                    last_data_col = col

        e, gl = cell_text(ws, r, COL_E), cell_text(ws, r, COL_GL)
        g, h, q = cell_text(ws, r, COL_G), cell_text(ws, r, COL_H), cell_text(ws, r, COL_Q)
        prod = cell_text(ws, r, COL_R)

        # BC: fixed amount - har (G, H, R) combination ke liye sirf ek baar add hota hai (round figure)
        fixed = 0.0
        fixed_rounded = None
        key = (g, h, prod)
        if all(key) and key in lk.fixed and key not in seen_fixed:
            seen_fixed.add(key)
            fixed = to_float(lk.fixed[key])
            if round(fixed) != 0:
                fixed_rounded = int(round(fixed))
        if fixed_rounded is not None:
            put(ws, r, COL_BC, fixed_rounded, "left", "0")

        # BE, BF
        if e and prod and (e, prod) in lk.est_pair:
            for col, val in zip((COL_BE, COL_BF), lk.est_pair[(e, prod)]):
                if pd.notna(val):
                    put(ws, r, col, val)

        # S, T (currency / forex multiplier - dot ke baad 3 digits)
        key = (e, gl, q, prod)
        if all(key) and key in lk.st_override:
            cur_val, fx_val = lk.st_override[key]
            if pd.notna(cur_val):
                put(ws, r, COL_S, cur_val, "right")
            if pd.notna(fx_val):
                fx_rounded = round(to_float(fx_val), 3)
                put(ws, r, COL_T, fx_rounded, "right", "0.000")

        # Agar column T me pehle se koi value hai to usko bhi 3 decimal me round karo
        existing_t = ws.cell(row=r, column=COL_T).value
        if existing_t is not None and text(existing_t) != "":
            fx_val = round(to_float(existing_t), 3)
            put(ws, r, COL_T, fx_val, "right", "0.000")
        else:
            fx_val = 0.0

        # BB, BD, BG - S/T update hone ke baad sirf ek baar calculate
        bb, bd, bg = calc_row(
            country=cell_text(ws, r, COL_I),
            product=prod,
            currency=cell_text(ws, r, COL_S),
            total=to_float(ws.cell(row=r, column=COL_TOTAL).value),
            rate=to_float(ws.cell(row=r, column=COL_RATE).value),
            multiplier=fx_val,
            fixed=fixed,
        )
        put(ws, r, COL_BB, bb, "right", "0")
        put(ws, r, COL_BD, bd, "right", "0")
        put(ws, r, COL_BG, bg, "center")

    # Last data date (U4:AX4) ko F2 mein likho
    if last_data_col is not None:
        header_cell = ws.cell(row=4, column=last_data_col)
        target_cell, styled_cell = write_cell_safe(ws, 2, COL_F, header_cell.value)
        styled_cell.alignment = Alignment(horizontal="center", vertical="center")
        if header_cell.number_format and header_cell.number_format != "General":
            target_cell.number_format = header_cell.number_format
    else:
        write_cell_safe(ws, 2, COL_F, None)


# ----------------------------------------------------------------------------
# MAIN
# ----------------------------------------------------------------------------
def ensure_destination():
    if not DEST_PATH.exists() or DEST_PATH.stat().st_size == 0:
        print(f"Warning: destination missing/empty. Creating new file -> {DEST_PATH}")
        wb = Workbook()
        wb.save(DEST_PATH)
        wb.close()


def read_database():
    if not DATABASE_PATH.exists():
        return None
    try:
        return pd.read_excel(DATABASE_PATH, sheet_name=0, header=None)
    except Exception as e:
        print(f"Warning: Could not read Database.xlsx: {e}")
        return None


def run_multi_source_consolidation():
    if not CONFIG_PATH.exists():
        print(f"Error: Config file not found at -> {CONFIG_PATH}")
        return

    ensure_destination()

    try:
        # header=None: row 0 = header. Config ka index = 0-based row number.
        config_full = pd.read_excel(CONFIG_PATH, sheet_name=0, header=None)
    except Exception as e:
        print(f"Error reading config file: {e}")
        return

    blocks, skipped, sources = collect_blocks(config_full.iloc[1:])
    if not blocks:
        print("No valid data found to consolidate.")
        return

    df_final = pd.concat(blocks, ignore_index=True)
    lookups = build_lookups(read_database())

    try:
        wb = load_workbook(DEST_PATH)
    except Exception as e:
        print(f"[Error]: Could not load destination workbook (corrupted or locked): {e}")
        return

    try:
        ws = wb.active
        if ws.max_row >= FIRST_DATA_ROW:                   # purana data clear, rows 1-4 safe
            ws.delete_rows(FIRST_DATA_ROW, ws.max_row - FIRST_DATA_ROW + 1)

        write_rows(ws, df_final, config_full, lookups)
        apply_lookups_and_calculate(ws, len(df_final), lookups)

        try:
            wb.save(DEST_PATH)
        except PermissionError:
            print(f"\n[Error]: Permission denied! Close '{DEST_PATH.name}' in Excel and run again.")
            return
    finally:
        wb.close()

    print(f"\n-> Done. {len(df_final)} rows written to '{DEST_PATH.name}'.")
    for src in sources:
        print(f"    [Source processed]: {Path(src).name}")
    if skipped:
        print(f"\n{len(skipped)} config row(s) skipped (details upar printed hain).")


if __name__ == "__main__":
    run_multi_source_consolidation()