import pandas as pd
from docx import Document

CSV_PATH = r"80_Thickness.csv"
DOCX_TEMPLATE_PATH = r"80_Thickness.docx"
DOCX_OUTPUT_PATH = r"3-Thickness_LogSheet_filled_opposite.docx"

THICKNESS_COL = "Thickness"

def main():
    df = pd.read_csv(CSV_PATH)
    thickness_values = df[THICKNESS_COL].dropna().tolist()
    print(f"Loaded {len(thickness_values)} thickness values from CSV.")

    doc = Document(DOCX_TEMPLATE_PATH)

    if not doc.tables:
        raise ValueError("No tables found in the document.")

    table = doc.tables[0]
    num_rows = len(table.rows)
    num_cols = len(table.columns)
    capacity = num_rows * num_cols

    print(f"Table: {num_rows} rows x {num_cols} cols = {capacity} cells")

    idx = 0

    # === FILL COLUMN BY COLUMN ===
    for c in range(num_cols):
        for r in range(num_rows):
            if idx < len(thickness_values):
                table.rows[r].cells[c].text = str(thickness_values[idx])
                idx += 1
            else:
                table.rows[r].cells[c].text = ""

    if len(thickness_values) > capacity:
        print(f"Warning: {len(thickness_values) - capacity} values did not fit.")
    else:
        print(f"All {len(thickness_values)} values filled column-wise.")

    doc.save(DOCX_OUTPUT_PATH)
    print(f"Saved to: {DOCX_OUTPUT_PATH}")


if __name__ == "__main__":
    main()