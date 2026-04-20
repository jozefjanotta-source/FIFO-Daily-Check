import os
import pandas as pd
import numpy as np
from datetime import datetime
from pathlib import Path

# -----------------------------
# FILE PATHS
# -----------------------------
lx02_path = r"Z:\_SAP_\Marcela\PowerBI\Data\FIFO\BinStock.xlsx"
lt24_path = r"Z:\_SAP_\Marcela\PowerBI\Data\FIFO\LT24.xlsx"
params_path = r"Z:\_SAP_\Marcela\PowerBI\Data\Parameters\Parameters.xlsx"

# -----------------------------
# REPORT DATE = LT24 FILE DATE
# -----------------------------
lt24_ts = os.path.getmtime(lt24_path)               # ✅ reliable on network drives
report_dt = datetime.fromtimestamp(lt24_ts)

# -----------------------------
# READ FILES
# -----------------------------
LX02 = pd.read_excel(lx02_path)
LT22 = pd.read_excel(lt24_path)
Projects = pd.read_excel(params_path, sheet_name="data")
MRP_Controller = pd.read_excel(params_path, sheet_name="Sheet1")

# -----------------------------
# LX02 CLEANUP
# -----------------------------
LX02["GR Date"] = pd.to_datetime(LX02["GR Date"], errors="coerce", dayfirst=True)

LX02["Material"] = LX02["Material"].astype(str).str.strip().str.upper()
LX02 = LX02[LX02["Material"].str.startswith(("FG", "SF"), na=False)]

LX02["Storage Type"] = LX02["Storage Type"].astype(str).str.strip()
LX02 = LX02[~LX02["Storage Type"].isin(["100", "ZIS"])]

LX02 = (
    LX02
    .groupby("Material", as_index=False)["GR Date"]
    .min()
    .rename(columns={"GR Date": "Min GR Date Stock"})
)

# -----------------------------
# LT24 CLEANUP
# -----------------------------
LT22["Dest.Storage Bin"] = LT22["Dest.Storage Bin"].astype(str).str.strip().str.upper()
LT22 = LT22[LT22["Dest.Storage Bin"] == "VYROBA"]

LT22["Material"] = LT22["Material"].astype(str).str.strip().str.upper()

for c in ["User", "Source Storage Type", "Source Storage Bin"]:
    LT22[c] = LT22[c].astype(str).str.strip()

LT22["GR Date"] = pd.to_datetime(LT22["GR Date"], errors="coerce", dayfirst=True)

LT22 = (
    LT22
    .groupby(
        ["Material", "User", "Source Storage Type", "Source Storage Bin"],
        as_index=False
    )["GR Date"]
    .max()
    .rename(columns={"GR Date": "Max GR Date LT24"})
)

# -----------------------------
# PARAMETERS CLEANUP
# -----------------------------
Projects["Material"] = Projects["Material"].astype(str).str.strip().str.upper()
Projects = Projects[["Material", "Project"]].drop_duplicates()

MRP_Controller["Material"] = MRP_Controller["Material"].astype(str).str.strip().str.upper()

# -----------------------------
# AREA MAPPING
# -----------------------------
Area = pd.DataFrame([
    {"MRP Code": 1,   "MRP Area": "Injection",       "Dept": "Production"},
    {"MRP Code": 2,   "MRP Area": "Painting",        "Dept": "Production"},
    {"MRP Code": 3,   "MRP Area": "Assembly DK",     "Dept": "Production"},
    {"MRP Code": 4,   "MRP Area": "Resins",          "Dept": "Procurement"},
    {"MRP Code": 5,   "MRP Area": "Paints",          "Dept": "Procurement"},
    {"MRP Code": 6,   "MRP Area": "Components",      "Dept": "Procurement"},
    {"MRP Code": 7,   "MRP Area": "Packaging",       "Dept": "Procurement"},
    {"MRP Code": 8,   "MRP Area": "Subcontract",     "Dept": "Procurement"},
    {"MRP Code": 9,   "MRP Area": "Subsidiary",      "Dept": "Procurement"},
    {"MRP Code": 10,  "MRP Area": "Control",         "Dept": "Production"},
    {"MRP Code": 12,  "MRP Area": "Assembly NO",     "Dept": "Production"},
    {"MRP Code": 13,  "MRP Area": "Ink",             "Dept": "Procurement"},
    {"MRP Code": 14,  "MRP Area": "Hot Stamp Film",  "Dept": "Procurement"},
    {"MRP Code": 15,  "MRP Area": "Projects",        "Dept": "Projects"},
    {"MRP Code": 16,  "MRP Area": "Resins",          "Dept": "Procurement"},
    {"MRP Code": 99,  "MRP Area": "Projects",        "Dept": "Projects"},
    {"MRP Code": 111, "MRP Area": "EXL",             "Dept": "Production"},
])

# -----------------------------
# MERGE
# -----------------------------
Merged = pd.merge(LT22, LX02, on="Material", how="left")

Merged["User"] = Merged["User"].astype(str).str.strip()
Merged = Merged[~Merged["User"].isin(["None", "NULL", "", "nan", "NaN"])]

Merged = pd.merge(Merged, Projects, on="Material", how="left")
Merged = pd.merge(Merged, MRP_Controller, on="Material", how="left")

Merged["MRP Controller"] = pd.to_numeric(Merged["MRP Controller"], errors="coerce")
Area["MRP Code"] = pd.to_numeric(Area["MRP Code"], errors="coerce")

Merged = pd.merge(
    Merged,
    Area,
    left_on="MRP Controller",
    right_on="MRP Code",
    how="left"
)


# ✅ FINAL MATERIAL FILTER (BUSINESS RULE)
Merged = Merged[Merged["Material"].str.startswith(("FG", "SF"), na=False)]

# -----------------------------
# FIFO STATUS
# -----------------------------
Merged["FIFO Status"] = np.where(
    Merged["Min GR Date Stock"].notna() & Merged["Max GR Date LT24"].notna(),
    np.where(
        Merged["Min GR Date Stock"] < Merged["Max GR Date LT24"],
        "FIFO Not Respected",
        "FIFO Respected"
    ),
    "Missing Date"
)

# Apply Report Date to all rows for consistency
Merged["Report Date"] = report_dt

# -----------------------------
# FINAL FORMATTING
# -----------------------------
Merged = Merged[
    [
        "Material",
        "Min GR Date Stock",
        "Max GR Date LT24",
        "FIFO Status",
        "User",
        "Source Storage Type",
        "Source Storage Bin",
        "Project",
        "MRP Code",
        "MRP Area",
        "Report Date",
    ]
]

Merged["Min GR Date Stock"] = pd.to_datetime(Merged["Min GR Date Stock"]).dt.date
Merged["Max GR Date LT24"] = pd.to_datetime(Merged["Max GR Date LT24"]).dt.date
Merged["Report Date"] = pd.to_datetime(Merged["Report Date"]).dt.date


# -----------------------------
# SAVE OUTPUT
# -----------------------------
output_folder = Path(r"Z:\_SAP_\Marcela\PowerBI\Data\FIFO\FIFO_Report")
output_folder.mkdir(parents=True, exist_ok=True)

date_str = report_dt.strftime("%d%m%y")
output_file = output_folder / f"FIFO_{date_str}.xlsx"

Merged.to_excel(output_file, index=False)

print("✅ File saved to:", output_file)
print("Report Date:", report_dt.date())
print("Exists:", output_file.exists())
print("Size:", output_file.stat().st_size)
print("Non-FG/SF rows:",
      (~Merged["Material"].str.startswith(("FG", "SF"), na=False)).sum())
