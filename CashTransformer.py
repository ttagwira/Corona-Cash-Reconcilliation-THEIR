
import os
import pandas as pd
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP

# --------------------
# Configuration & Inputs
# --------------------
file_path = r"C:\Users\Admin\Documents\CASH\TheirFile.csv"  # Change to .xlsx if needed

# Constants 
SOT_COD = "CABSZWHA"

print("Enter the recon Date (e.g., 20260106):")
ReconDate = input().strip()

print("Enter the currency ID (e.g., ZWG):")
CUR_ID = input().strip()

print("Enter the Sort code (will be left-justified to 50 chars):")
SOT_COD2 = input().strip()
SOT_COD2 = SOT_COD2.ljust(50)  # pad right with spaces to 50 chars

# --------------------
# Helpers
# --------------------
def to_decimal(value):
    """
    Safely convert raw Excel/CSV cell values to Decimal:
    - Treat None, NaN, empty, whitespace as 0
    - Remove commas
    - Fallback to 0 on invalid numeric strings
    """
    if value is None:
        return Decimal("0")
    s = str(value).strip()
    if s == "" or s.lower() == "nan":
        return Decimal("0")
    s = s.replace(",", "")
    try:
        return Decimal(s)
    except InvalidOperation:
        return Decimal("0")

def scale_and_pad_18(amount_dec):
    """
    Multiply by 10,000, round to integer, then return zero-padded 18-char string.
    (Change .zfill(18) to .zfill(17) if you need 17 chars exactly.)
    """
    scaled = (amount_dec * Decimal("10000")).quantize(Decimal("1"), rounding=ROUND_HALF_UP)
    return f"{scaled:.0f}".zfill(18)

def safe_str(cell):
    """Convert a cell to a stripped string; return empty if NaN/None."""
    if cell is None:
        return ""
    s = str(cell).strip()
    if s.lower() == "nan":
        return ""
    return s

def ask_index(prompt, n_cols, default=None):
    """
    Ask the user for a 1-based column index. Validates range.
    If default is provided, user can press Enter to accept it.
    Returns 0-based index.
    """
    while True:
        if default is not None:
            raw = input(f"{prompt} [1-{n_cols}] (Enter for {default}): ").strip()
            if raw == "":
                idx_1b = default
            else:
                if not raw.isdigit():
                    print("Please enter a number.")
                    continue
                idx_1b = int(raw)
        else:
            raw = input(f"{prompt} [1-{n_cols}]: ").strip()
            if not raw.isdigit():
                print("Please enter a number.")
                continue
            idx_1b = int(raw)

        if 1 <= idx_1b <= n_cols:
            return idx_1b - 1  # convert to 0-based
        print(f"Out of range. Enter a number between 1 and {n_cols}.")

# --------------------
# Read the file
# --------------------
if file_path.lower().endswith(".csv"):
    df = pd.read_csv(file_path, dtype=str)
elif file_path.lower().endswith(".xlsx"):
    df = pd.read_excel(file_path, dtype=str)
else:
    raise ValueError("Unsupported file format. Use CSV or XLSX.")

# Normalize column names (we'll still show them, but we won't rely on names)
df.columns = [str(col).strip() for col in df.columns]

# Show preview to help user pick positions
print("\nDetected columns (index: header -> sample_value_from_row_1):")
if len(df) > 0:
    sample_row = df.iloc[0]
else:
    sample_row = pd.Series([""] * len(df.columns), index=df.columns)

for i, col in enumerate(df.columns, start=1):
    sample_val = safe_str(sample_row[col])
    print(f"{i:2d}: {col} -> {sample_val}")

n_cols = len(df.columns)
if n_cols == 0:
    raise ValueError("No columns found in the input file.")

print("\nPlease enter the column positions (1-based) for the following fields:")

# Ask user to map fields by position
idx_posting_date = ask_index("POSTING DATE", n_cols)
idx_terminal     = ask_index("TERMINAL", n_cols)
idx_rrn          = ask_index("RRN", n_cols)
idx_stan         = ask_index("STAN", n_cols)
idx_narration    = ask_index("NARRATION", n_cols)
idx_card_number  = ask_index("CARD NUMBER", n_cols)
idx_value_date   = ask_index("VALUE DATE", n_cols)
idx_debit_amt    = ask_index("DEBIT AMOUNT", n_cols)
idx_credit_amt   = ask_index("CREDIT AMOUNT", n_cols)

# --------------------
# Output file & preface lines
# --------------------
output_file = r"C:\Users\Admin\Documents\TakeonFile\cash_output.txt"

preface_line_1 = (
    "COAO                                                                           "
    "00000000000000000000000CORONA    CS        0700 "
    f"{ReconDate}"
)

preface_line_2 = (
    "COBOCABSZWHA   "
    f"{SOT_COD}   "
    f"{SOT_COD2}"
    f"{CUR_ID}"
    f"{ReconDate}"
    "000010000000001"
    f"{ReconDate}"
    "000000000000000000D"
)

with open(output_file, "w", encoding="utf-8") as f:
    # Write the two lines first
    f.write(preface_line_1 + "\n")
    f.write(preface_line_2 + "\n")

    # Process each data row using positions (0-based)
    for r in range(len(df)):
        posting_date = safe_str(df.iat[r, idx_posting_date]) or ""
        rrn          = safe_str(df.iat[r, idx_rrn]) or ""
        stan         = safe_str(df.iat[r, idx_stan]) or ""
        card         = safe_str(df.iat[r, idx_card_number]) or ""
        value_date   = safe_str(df.iat[r, idx_value_date]) or ""
        debit_raw    = df.iat[r, idx_debit_amt]
        credit_raw   = df.iat[r, idx_credit_amt]

        # Amounts
        credit_amount_dec = to_decimal(credit_raw)
        debit_amount_dec  = to_decimal(debit_raw)

        # Prefer non-zero credit; else debit
        if credit_amount_dec != Decimal("0"):
            chosen_amount = credit_amount_dec
            c_sign = "C "
        elif debit_amount_dec != Decimal("0"):
            chosen_amount = debit_amount_dec
            c_sign = "D "
        else:
            chosen_amount = Decimal("0")
            c_sign = "D "  # default

        total_amount = scale_and_pad_18(chosen_amount)

        # Formatting & fallbacks
        rrn_fmt  = rrn.ljust(32)
        stan_fmt = stan.ljust(35)
        card_fmt = card.ljust(20).removeprefix("'")

        # Fallback to ReconDate if posting_date is empty
        if posting_date == "":
            posting_date = ReconDate

        # Build the line (kept close to your original format)
        line = (
            "COCOCABSZWHA   "
            f"{SOT_COD}   "
            f"{SOT_COD2}"
            f"{CUR_ID}"
            f"{posting_date}000010000000005"
            f"{total_amount}"
            f"{c_sign}"
            f"{posting_date*2}                "
            f"{rrn_fmt}"
            f"{stan_fmt}"
            f"{card_fmt}"
        )

        # Special closing line if posting_date equals literal "Totals"
        if posting_date == "Totals":
            ClosingLine = (
                "CODOCABSZWHA   "
                f"{SOT_COD}   "
                f"{SOT_COD2}"
                f"{CUR_ID}"
                f"{ReconDate}"
                "000010000000003"
                f"{ReconDate}"
                f"{total_amount}"
                f"{c_sign}"
            )
            f.write(ClosingLine + "\n")
        else:
            f.write(line + "\n")

print(f"✅ Lines generated and saved to {output_file}")
