import pandas as pd
from pathlib import Path

# === CONFIGURATION ===
BASE_DIR = Path(__file__).resolve().parent.parent
INPUT_FILE = BASE_DIR / "Data_Zenith_FCF.xlsx"
OUTPUT_FILE = BASE_DIR / "Data_Zenith_FCF_Expanded.xlsx"
ITEMS_SHEET = "Items"
ENTITIES_SHEET = "Entities"

# Columns (0-indexed)
ITEM_NAME_COL = 4   # Column E
ENTITY_NAME_COL = 7 # Column H

# Skip rows (Excel indices)
SKIP_ROWS = list(range(0, 5)) + [70, 128] + list(range(188, 192)]

# === LOAD ===
items_df = pd.read_excel(INPUT_FILE, sheet_name=ITEMS_SHEET)
entities_df = pd.read_excel(INPUT_FILE, sheet_name=ENTITIES_SHEET)

# Create entity list (Main + entities)
entities = ["Main"] + entities_df.iloc[:, 0].dropna().tolist()

# === DUPLICATE LOGIC ===
expanded_rows = []
for i, row in items_df.iterrows():
    if i in SKIP_ROWS:
        expanded_rows.append(row)
    else:
        for ent in entities:
            new_row = row.copy()
            new_row.iloc[ENTITY_NAME_COL] = ent  # Entity name in column H
            expanded_rows.append(new_row)

expanded_df = pd.DataFrame(expanded_rows)

# === SAVE ===
with pd.ExcelWriter(OUTPUT_FILE, engine="openpyxl") as writer:
    expanded_df.to_excel(writer, sheet_name="Items", index=False)
    entities_df.to_excel(writer, sheet_name="Entities", index=False)

print(f"✅ Done! Expanded file created: {OUTPUT_FILE.resolve()}")
