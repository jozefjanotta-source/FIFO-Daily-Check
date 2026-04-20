
import os
import pandas as pd
import numpy as np
from datetime import datetime
from pathlib import Path


# Read files
LX02 = pd.read_excel(r"Z:\_SAP_\Marcela\PowerBI\Data\FIFO\BinStock.xlsx")
LT22 = pd.read_excel(r"Z:\_SAP_\Marcela\PowerBI\Data\FIFO\LT24.xlsx")
Projects = pd.read_excel(r"Z:\_SAP_\Marcela\PowerBI\Data\Parameters\Parameters.xlsx", sheet_name="data")
MRP_Controller = pd.read_excel(r"Z:\_SAP_\Marcela\PowerBI\Data\Parameters\Parameters.xlsx", sheet_name="Sheet1")

created_ts=os.path.getctime(r"Z:\_SAP_\Marcela\PowerBI\Data\FIFO\BinStock.xlsx")
created_dt=datetime.fromtimestamp(created_ts)

# ---- LX02 cleanup ----
LX02["GR Date"] = pd.to_datetime(LX02["GR Date"], errors="coerce", dayfirst=True)

LX02["Material"] = LX02["Material"].astype(str).str.strip().str.upper()
LX02 = LX02[LX02["Material"].str.startswith(("FG", "SF"), na=False)]

LX02["Storage Type"] = LX02["Storage Type"].astype(str).str.strip()
LX02 = LX02[~LX02["Storage Type"].isin(["100", "ZIS"])]

LX02 = LX02.groupby("Material", as_index=False)["GR Date"].min()
LX02 = LX02.rename(columns={"GR Date": "Min GR Date Stock"})
LX02["Report Date"] = created_dt

# ---- LT22 cleanup ----
LT22["Dest.Storage Bin"] = LT22["Dest.Storage Bin"].astype(str).str.strip().str.upper()
LT22 = LT22[LT22["Dest.Storage Bin"] == "VYROBA"]

LT22["Material"] = LT22["Material"].astype(str).str.strip().str.upper()

# Strip grouping keys to avoid hidden-space duplicates
for c in ["User", "Source Storage Type", "Source Storage Bin"]:
    LT22[c] = LT22[c].astype(str).str.strip()

LT22["GR Date"] = pd.to_datetime(LT22["GR Date"], errors="coerce", dayfirst=True)

LT22 = (
    LT22
    .groupby(["Material", "User", "Source Storage Type", "Source Storage Bin"], as_index=False)["GR Date"]
    .max()
)
LT22 = LT22.rename(columns={"GR Date": "Max GR Date LT24"})

# ---- Parameters cleanup ----
Projects["Material"] = Projects["Material"].astype(str).str.strip().str.upper()
Projects = Projects[["Material", "Project"]].drop_duplicates()

MRP_Controller["Material"] = MRP_Controller["Material"].astype(str).str.strip().str.upper()

# ---- Area mapping ----
Area = pd.DataFrame([
    {"MRP Code": 1,   "Area": "Injection",       "Dept": "Production"},
    {"MRP Code": 2,   "Area": "Painting",        "Dept": "Production"},
    {"MRP Code": 3,   "Area": "Assembly DK",     "Dept": "Production"},
    {"MRP Code": 4,   "Area": "Resins",          "Dept": "Procurement"},
    {"MRP Code": 5,   "Area": "Paints",          "Dept": "Procurement"},
    {"MRP Code": 6,   "Area": "Components",      "Dept": "Procurement"},
    {"MRP Code": 7,   "Area": "Packaging",       "Dept": "Procurement"},
    {"MRP Code": 10,  "Area": "Control",         "Dept": "Production"},
    {"MRP Code": 12,  "Area": "Assembly NO",     "Dept": "Production"},
    {"MRP Code": 8,   "Area": "Subcontract",     "Dept": "Procurement"},
    {"MRP Code": 9,   "Area": "Subsidiary",      "Dept": "Procurement"},
    {"MRP Code": 13,  "Area": "Ink",             "Dept": "Procurement"},
    {"MRP Code": 14,  "Area": "Hot Stamp Film",  "Dept": "Procurement"},
    {"MRP Code": 15,  "Area": "Projects",        "Dept": "Projects"},
    {"MRP Code": 16,  "Area": "Resins",          "Dept": "Procurement"},
    {"MRP Code": 99,  "Area": "Projects",        "Dept": "Projects"},
    {"MRP Code": 111, "Area": "EXL",             "Dept": "Production"},
])

# ---- Merge ----
Merged = pd.merge(LT22, LX02, on="Material", how="left")
Merged = Merged[Merged["Material"].str.startswith(("FG", "SF"), na=False)]

Merged["User"] = Merged["User"].astype(str).str.strip()
Merged = Merged[~Merged["User"].isin(["None", "NULL", "", "nan", "NaN"])]

Merged = pd.merge(Merged, Projects, on="Material", how="left")

# NOTE: this assumes MRP_Controller has a column called "Material" too
Merged = pd.merge(Merged, MRP_Controller, on="Material", how="left")

# Map MRP Controller -> Area/Dept
Merged["MRP Controller"] = pd.to_numeric(Merged["MRP Controller"], errors="coerce")
Area["MRP Code"] = pd.to_numeric(Area["MRP Code"], errors="coerce")
Merged = pd.merge(Merged, Area, left_on="MRP Controller", right_on="MRP Code", how="left")

# ---- FIFO Status ----
Merged["Min GR Date Stock"] = pd.to_datetime(Merged["Min GR Date Stock"], errors="coerce")
Merged["Max GR Date LT24"] = pd.to_datetime(Merged["Max GR Date LT24"], errors="coerce")

Merged["FIFO Status"] = np.where(
    Merged["Min GR Date Stock"].notna() & Merged["Max GR Date LT24"].notna(),
    np.where(
        Merged["Min GR Date Stock"] < Merged["Max GR Date LT24"],
        "FIFO Not Respected",
        "FIFO Respected"
    ),
    "Missing Date"
)

# Final cleanup and formatting
Merged=Merged.rename(columns={"Area": "MRP Area"})
Merged=Merged[["Material", "Min GR Date Stock", "Max GR Date LT24", "FIFO Status", "User", "Source Storage Type", "Source Storage Bin", "Project", "MRP Code", "MRP Area","Report Date"]]

# Convert dates to date-only format (this part is already correct)
Merged["Min GR Date Stock"] = Merged["Min GR Date Stock"].dt.date
Merged["Max GR Date LT24"] = Merged["Max GR Date LT24"].dt.date
Merged["Report Date"] = Merged["Report Date"].dt.date

# Target folder
output_folder = Path(r"Z:\_SAP_\Marcela\PowerBI\Data\FIFO\FIFO_Report")
output_folder.mkdir(parents=True, exist_ok=True)

# ✅ DATE ONLY for filename (ddmmyy)
date_str = datetime.today().strftime("%d%m%y")
output_file = output_folder / f"FIFO_{date_str}.xlsx"

# Save
Merged.to_excel(output_file, index=False)

print("✅ File saved to:", output_file)
print("Exists:", output_file.exists())
print("Size:", output_file.stat().st_size)
print("Size:", output_file.stat().st_size)