
import tkinter as tk
from tkinter import filedialog, messagebox
from pathlib import Path
import pandas as pd

# =====================================
# TARGET HEADERS (SECOND HEADER)
# =====================================

TARGET_HEADERS = [
    "PartCrossId",
    "PartSimilarID",
    "PLc",
    "Sample type",
    "ParIDC",
    "PartNumberC",
    "LetestCompanyName",
    "CompanyNameC",
    "Lifecycle",
    "GroupDescription",
    "FamilyName",
    "TempGradeCode",
    "TempGrade",
    "OrgPartRisk",
    "RiskScore",
    "PLx",
    "ParIDX",
    "PartNumberX",
    "CompanyNamex",
    "LatestCompanyX",
    "CrossLifecycle",
    "CrossGroupDescription",
    "CrossFamilyName",
    "CrossTempGradeCode",
    "CrossTempGrade",
    "CrossRohsStatus",
    "CrossRiskScore",
    "CrossGradeId",
    "CrossGrade",
    "DisplayOrder",
    "FroecedCrossGrade",
    "ManualRank",
    "SourceName",
    "Type",
    "GroupId",
    "IsApproved",
    "ApproveStatus",
    "",
    "Accept Reject Inprogress"
]

# =====================================
# SOURCE -> TARGET HEADER MAPPING
# =====================================

HEADER_MAPPING = {
    "ProductName": "PLc",
    "PartId": "ParIDC",
    "PartNumber": "PartNumberC",
    "CompanyName": "LetestCompanyName",

    "CrossPartID": "ParIDX",
    "CrossPartNumber": "PartNumberX",
    "CrossCompanyName": "CompanyNamex",
    
    # Add more mappings here if needed
}

def convert_excel():

    input_file = filedialog.askopenfilename(
        title="Select Excel File",
        filetypes=[("Excel Files", "*.xlsx *.xls")]
    )

    if not input_file:
        return

    try:
        df = pd.read_excel(input_file, dtype=object)

        # Create output with target headers
        output = pd.DataFrame(index=df.index)

        # Map existing columns
        for source_col in df.columns:

            target_col = HEADER_MAPPING.get(
                str(source_col).strip(),
                str(source_col).strip()
            )

            if target_col in TARGET_HEADERS and target_col != "":
                if target_col not in output.columns:
                    output[target_col] = df[source_col]

        # Ensure every target header exists
        for col in TARGET_HEADERS:
            if col not in output.columns:
                output[col] = ""

        # Special rule:
        # PLx must contain the same values as PLc
        if "PLc" in output.columns:
            output["PLx"] = output["PLc"].copy()

        # Apply exact target header order
        output = output[TARGET_HEADERS]

        # Save output
        save_file = filedialog.asksaveasfilename(
            title="Save Converted Excel",
            defaultextension=".xlsx",
            initialfile=Path(input_file).stem + "_Converted.xlsx",
            filetypes=[("Excel Files", "*.xlsx")]
        )

        if not save_file:
            return

        output.to_excel(save_file, index=False)

        messagebox.showinfo(
            "Success",
            f"Conversion completed!\n\nSaved:\n{save_file}"
        )

    except Exception as e:
        messagebox.showerror("Error", str(e))


# =====================================
# GUI
# =====================================

root = tk.Tk()
root.title("Excel Header Converter")
root.geometry("430x220")
root.resizable(False, False)

title = tk.Label(
    root,
    text="Excel Header Converter",
    font=("Arial", 17, "bold")
)
title.pack(pady=25)

description = tk.Label(
    root,
    text="Select your Excel file and convert its headers.",
    font=("Arial", 10)
)
description.pack(pady=5)

convert_button = tk.Button(
    root,
    text="SELECT EXCEL & CONVERT",
    font=("Arial", 12, "bold"),
    bg="#1976D2",
    fg="white",
    width=27,
    height=2,
    command=convert_excel
)
convert_button.pack(pady=25)

root.mainloop()
