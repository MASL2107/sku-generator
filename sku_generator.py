"""
SKU Generator for Odoo v18
==========================
Generates unique 7-digit SKU codes for product catalogs and integrates
them into an Odoo ERP system via structured Excel files.

Project: Product Traceability System — CEDIS
Author : Mariano Antonio Sánchez López
Stack  : Python 3.x · Pandas · openpyxl · Google Colab / Local

SKU Structure
-------------
  [FAM(2)] + [SUB(2)] + [NUM_PROD(2)] + [NUM_CTRL(1)] = 7 digits
  Example: 11 + 01 + 04 + 7 = 1101047

Folder layout expected
----------------------
  project_root/
  ├── data/
  │   ├── RECURSOS/
  │   │   ├── FAM.xlsx
  │   │   ├── SUB.xlsx
  │   │   ├── BASE.xlsx
  │   │   └── RELACION.xlsx
  │   └── ENTRADA/
  │       └── <new_products>.xlsx
  └── sku_generator.py
"""

# ──────────────────────────────────────────────────────────────────────────────
# ENVIRONMENT SETUP
# ──────────────────────────────────────────────────────────────────────────────

import os
import sys
import shutil
import logging
import pandas as pd
from datetime import datetime
from collections import defaultdict

logging.basicConfig(level=logging.INFO, format="%(levelname)s: %(message)s")
log = logging.getLogger(__name__)

# ── Detect environment: Google Colab or local ────────────────────────────────
IN_COLAB = "google.colab" in sys.modules

if IN_COLAB:
    from google.colab import drive
    drive.mount("/content/drive", force_remount=True)
    BASE_DIR = "/content/drive/MyDrive/CODIGO/SKU"
else:
    # Local: paths relative to this script's location
    BASE_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), "data")

RECURSOS  = os.path.join(BASE_DIR, "RECURSOS")
ENTRADA   = os.path.join(BASE_DIR, "ENTRADA")
SALIDA    = os.path.join(BASE_DIR, "SALIDA")
VERSIONES = os.path.join(BASE_DIR, "VERSIONES")

for path in [RECURSOS, ENTRADA, SALIDA, VERSIONES]:
    os.makedirs(path, exist_ok=True)

log.info("BLOCK 1 ✅ — Environment ready | Mode: %s", "Colab" if IN_COLAB else "Local")

# ──────────────────────────────────────────────────────────────────────────────
# BLOCK 2 — LOAD DATA
# ──────────────────────────────────────────────────────────────────────────────

R_FAM  = os.path.join(RECURSOS, "FAM.xlsx")
R_SUB  = os.path.join(RECURSOS, "SUB.xlsx")
R_REL  = os.path.join(RECURSOS, "RELACION.xlsx")
R_BASE = os.path.join(RECURSOS, "BASE.xlsx")

# Find input file (first .xlsx in ENTRADA/)
files = [f for f in os.listdir(ENTRADA) if f.lower().endswith(".xlsx")]
assert files, "No .xlsx file found in ENTRADA/ folder."
R_IN = os.path.join(ENTRADA, files[0])
log.info("Input file: %s", files[0])

df_in   = pd.read_excel(R_IN)
fam_df  = pd.read_excel(R_FAM)
sub_df  = pd.read_excel(R_SUB)
rel_df  = pd.read_excel(R_REL)
base_df = pd.read_excel(R_BASE)

log.info("BLOCK 2 ✅ — DataFrames loaded | "
         "input=%s  fam=%s  sub=%s  rel=%s  base=%s",
         df_in.shape, fam_df.shape, sub_df.shape, rel_df.shape, base_df.shape)

# ──────────────────────────────────────────────────────────────────────────────
# BLOCK 3 — VALIDATION
# ──────────────────────────────────────────────────────────────────────────────

required_cols = ["ID", "Etiquetas", "Nombre", "Categoría de UNSPSC"]
missing = [c for c in required_cols if c not in df_in.columns]
assert not missing, f"Missing columns in input file: {missing}"
assert not df_in["ID"].duplicated().any(), "Duplicate IDs found in ENTRADA."
assert not df_in["ID"].isin(base_df["ID"]).any(), "Some IDs already exist in BASE."

log.info("BLOCK 3 ✅ — Validations passed")

# ──────────────────────────────────────────────────────────────────────────────
# BLOCK 4 — IDENTIFY RELATED PRODUCTS
# ──────────────────────────────────────────────────────────────────────────────

# Build name → (SKU, base index) map from all N* columns in base_df
sku_map     = {}
sku_map_idx = {}
for idx, row in base_df.iterrows():
    for col in base_df.filter(regex="^N").columns:
        nombre = row[col]
        if pd.notna(nombre):
            sku_map[nombre]     = row["SKU_FINAL"]
            sku_map_idx[nombre] = idx

df_in["SKU_REL"]  = df_in["Nombre"].map(sku_map)
df_in["BASE_IDX"] = df_in["Nombre"].map(sku_map_idx)

related_df = df_in[df_in["BASE_IDX"].notna()].copy()
new_df     = df_in[df_in["BASE_IDX"].isna()].copy()

log.info("BLOCK 4 ✅ — Related: %d | New: %d", len(related_df), len(new_df))

# ──────────────────────────────────────────────────────────────────────────────
# BLOCK 5 — INSERT RELATED PRODUCTS INTO BASE
# ──────────────────────────────────────────────────────────────────────────────

insert_rows = []
for _, row in related_df.iterrows():
    sku  = row["SKU_REL"]
    mask = base_df["SKU_FINAL"] == sku
    if not mask.any():
        raise ValueError(f"SKU_REL {sku} not found in base_df")
    maestro = base_df.loc[mask].iloc[0].copy()
    for col in ["ID", "Etiquetas", "Nombre", "Unidad de medida"]:
        if col in maestro.index and col in row.index:
            maestro[col] = row[col]
    insert_rows.append(maestro)

if insert_rows:
    base_df = pd.concat([base_df, pd.DataFrame(insert_rows)], ignore_index=True)

log.info("BLOCK 5 ✅ — %d related records inserted into base", len(insert_rows))

# ──────────────────────────────────────────────────────────────────────────────
# BLOCK 6 — EXTRACT UNSPSC CODE
# ──────────────────────────────────────────────────────────────────────────────

new_df["CODIGO"] = new_df["Categoría de UNSPSC"] \
    .astype(str).str.extract(r"(\d{8})")[0]
assert not new_df["CODIGO"].isna().any(), \
    "Invalid or missing UNSPSC codes in new products."

log.info("BLOCK 6 ✅ — UNSPSC codes extracted")

# ──────────────────────────────────────────────────────────────────────────────
# BLOCK 7 — MAP FAMILIES AND SUBFAMILIES
# ──────────────────────────────────────────────────────────────────────────────

# Family (first 4 digits of UNSPSC)
fam_df["NUMF"] = fam_df["NUMF"].astype(str).str.zfill(4)
new_df = new_df.merge(
    fam_df[["NUMF", "ASIGNUMF", "FAMILIA"]].rename(columns={"NUMF": "COD_FAM"}),
    left_on=new_df["CODIGO"].str[:4],
    right_on="COD_FAM",
    how="left"
)
new_df["FAM_SKU"] = new_df["ASIGNUMF"].astype(str).str[-2:]
assert new_df["FAM_SKU"].notna().all(), "Some products could not be mapped to a family."

# Subfamily (first 6 digits of UNSPSC)
sub_df["NUMS"] = sub_df["NUMS"].astype(str).str.zfill(6)
new_df = new_df.merge(
    sub_df[["NUMS", "ASIGNUMS", "SUBFAMILIA"]].rename(columns={"NUMS": "COD_SUB"}),
    left_on=new_df["CODIGO"].str[:6],
    right_on="COD_SUB",
    how="left"
)
new_df["SUB_SKU"]  = new_df["ASIGNUMS"].astype(str).str.zfill(2)
new_df["FAM_SUB"]  = new_df["FAM_SKU"] + new_df["SUB_SKU"]
assert new_df["SUB_SKU"].notna().all(), "Some products could not be mapped to a subfamily."

log.info("BLOCK 7 ✅ — Families and subfamilies mapped")

# ──────────────────────────────────────────────────────────────────────────────
# BLOCK 8 — ASSIGN SEQUENTIAL PRODUCT NUMBER
# ──────────────────────────────────────────────────────────────────────────────

# Initialize counters from existing base (so numbers continue, not restart)
counter = defaultdict(int)
for fam_sub, grp in base_df.groupby("FAM_SUB"):
    counter[fam_sub] = grp["NUM_PROD"].astype(int).max()

new_df["NUM_PROD"] = pd.NA
for fam_sub, grp in new_df.groupby("FAM_SUB"):
    for idx in grp.index:
        counter[fam_sub] += 1
        new_df.at[idx, "NUM_PROD"] = counter[fam_sub]

new_df["NUM_PROD"] = new_df["NUM_PROD"].astype(int).astype(str).str.zfill(2)

log.info("BLOCK 8 ✅ — NUM_PROD assigned")

# ──────────────────────────────────────────────────────────────────────────────
# BLOCK 9 — CLEAN AND GENERATE FINAL SKU
# ──────────────────────────────────────────────────────────────────────────────

def checksum_mod10(s: str) -> str:
    """Sum all digits in string s, return last digit of sum (mod 10)."""
    return str(sum(int(d) for d in s if d.isdigit()) % 10)

for col in ["FAM_SKU", "SUB_SKU", "NUM_PROD"]:
    new_df[col] = (
        pd.to_numeric(new_df[col], errors="coerce")
        .fillna(0)
        .astype(int)
        .astype(str)
        .str.zfill(2)
    )

new_df["SKU_BASE"]  = new_df["FAM_SKU"] + new_df["SUB_SKU"] + new_df["NUM_PROD"]
new_df["NUM_CTRL"]  = new_df["SKU_BASE"].apply(checksum_mod10)
new_df["SKU_FINAL"] = new_df["SKU_BASE"] + new_df["NUM_CTRL"]

log.info("BLOCK 9 ✅ — SKU_FINAL generated for %d products", len(new_df))
log.info("Sample output:\n%s",
         new_df[["ID", "Nombre", "FAM_SKU", "SUB_SKU", "NUM_PROD",
                  "NUM_CTRL", "SKU_FINAL"]].head(5).to_string(index=False))

# ──────────────────────────────────────────────────────────────────────────────
# BLOCK 10 — UPDATE RELACION.xlsx
# ──────────────────────────────────────────────────────────────────────────────

# Build name → SKU map (related + new)
map_name_sku = {}
for _, row in related_df.iterrows():
    map_name_sku[row["Nombre"]] = row["SKU_REL"]
for _, row in new_df.iterrows():
    map_name_sku[row["Nombre"]] = row["SKU_FINAL"]

n_cols = [col for col in rel_df.columns if col.startswith("N")]
rel_df["SKU_FINAL"] = pd.NA

for idx, row in rel_df.iterrows():
    for col in n_cols:
        nombre = row[col]
        if pd.notna(nombre) and nombre in map_name_sku:
            rel_df.at[idx, "SKU_FINAL"] = map_name_sku[nombre]
            break

log.info("BLOCK 10 ✅ — RELACION.xlsx updated")

# ──────────────────────────────────────────────────────────────────────────────
# BLOCK 11 — BACKUP AND EXPORT
# ──────────────────────────────────────────────────────────────────────────────

ts = datetime.now().strftime("%Y%m%d_%H%M%S")

# Backup current files before overwriting
shutil.copy(R_BASE, os.path.join(VERSIONES, f"BASE_{ts}.xlsx"))
shutil.copy(R_REL,  os.path.join(VERSIONES, f"RELACION_{ts}.xlsx"))

# Save updated master files
base_updated = pd.concat([base_df, new_df], ignore_index=True)
base_updated.to_excel(R_BASE, index=False)
rel_df.to_excel(R_REL, index=False)

# Export new SKUs to SALIDA/
out_file = os.path.join(SALIDA, f"SKU_NUEVOS_{ts}.xlsx")
new_df.to_excel(out_file, index=False)

log.info("BLOCK 11 ✅ — Files saved")
log.info("  BASE updated  : %s", R_BASE)
log.info("  RELACION updated: %s", R_REL)
log.info("  New SKUs export : %s", out_file)
log.info("  Backups in      : %s", VERSIONES)
log.info("=" * 60)
log.info("DONE — %d new SKUs generated and saved.", len(new_df))
log.info("=" * 60)
