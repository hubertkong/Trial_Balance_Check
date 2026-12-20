from pathlib import Path
import pandas as pd

input_path = Path("input/trial_balance.xlsx")
output_path = Path("output/review_flags.xlsx")
output_path.parent.mkdir(parents=True, exist_ok=True)

# 1. Read raw sheet without headers to locate the real header row
raw = pd.read_excel(input_path, header=None)

header_row = None
header_tokens = {"debit", "debits", "dr", "credit", "credits", "cr"}
for idx, row in raw.iterrows():
    values = {str(v).strip().lower() for v in row.dropna()}
    if values & header_tokens:
        header_row = idx
        break

if header_row is None:
    raise ValueError(
        "Could not find a header row containing Debit/Credit. "
        f"First 10 rows:\n{raw.head(10).to_string()}"
    )

# 2. Load from the detected header row and normalize column names
df = pd.read_excel(input_path, skiprows=header_row)
df = df.dropna(how="all").copy()
df.columns = [str(c).strip().lower() for c in df.columns]

rename_map = {
    "debits": "debit",
    "dr": "debit",
    "debit (cad)": "debit",
    "debit (usd)": "debit",
    "credits": "credit",
    "cr": "credit",
    "credit (cad)": "credit",
    "credit (usd)": "credit",
}
df = df.rename(columns=rename_map)

missing = [col for col in ("debit", "credit") if col not in df.columns]
if missing:
    raise ValueError(
        f"Missing required columns: {missing}. Found columns: {list(df.columns)}"
    )

# 3. Clean numeric columns and run basic checks
df["debit"] = pd.to_numeric(df["debit"], errors="coerce").fillna(0.0)
df["credit"] = pd.to_numeric(df["credit"], errors="coerce").fillna(0.0)

total_debits = df["debit"].sum()
total_credits = df["credit"].sum()
diff = round(total_debits - total_credits, 2)

flags = df[(df["debit"] < 0) | (df["credit"] < 0)].copy()
flags["issue"] = "Negative balance line"

summary = pd.DataFrame(
    [
        {"metric": "Total Debits", "value": total_debits},
        {"metric": "Total Credits", "value": total_credits},
        {"metric": "Difference (Dr - Cr)", "value": diff},
    ]
)

# 4. Write review workbook
with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
    summary.to_excel(writer, sheet_name="Summary", index=False)
    flags.to_excel(writer, sheet_name="Flags", index=False)

print(f"Header row: {header_row} | Done. Difference: {diff}. Flags found: {len(flags)}")