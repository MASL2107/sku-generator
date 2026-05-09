# sku-generator
Automated SKU generation system integrated with Odoo v18 — Python + Pandas
# SKU Generator for Odoo v18

Automated system for generating unique 7-digit SKU codes from product catalogs, integrated with **Odoo v18** via structured Excel files.

Built during a logistics engineering residency at a distribution center (CEDIS) managing supplies for public institutions in Hidalgo, México.

---

## The Problem

The CEDIS managed **762 product records** with no standardized internal coding. A single physical product could appear under 3–5 different descriptions depending on the procurement project or tender it belonged to. This caused:

- Duplicate records in Odoo's inventory module
- Inconsistent stock counts and reporting errors
- Inability to group equivalent products for analysis or reordering

## The Solution

A Python script that:

1. Reads incoming products from an Excel entry file
2. Detects duplicates by matching names against an existing master catalog
3. Maps each product to a family and subfamily using the **UNSPSC classification standard** (SAT México)
4. Assigns a unique sequential number within each family–subfamily group
5. Calculates a checksum digit (mod 10) for integrity validation
6. Exports the final 7-digit SKU ready for import into Odoo as `default_code`

## Results

| Metric | Value |
|---|---|
| Products processed | 762 raw records |
| Unique SKUs generated | ~315 |
| Processing time | From weeks → **under 1 hour** |
| Integration | Odoo v18 inventory module |

## SKU Structure

```
[ FAM (2) ] + [ SUB (2) ] + [ NUM_PROD (2) ] + [ NUM_CTRL (1) ] = 7 digits

Example:
  Family:     ACEITES Y GRASAS COMESTIBLES  → 11
  Subfamily:  Aceites vegetales comestibles → 01
  Product #:  04
  Checksum:   (1+1+0+1+0+4) mod 10 = 7

  SKU_FINAL: 1101047
```

## Project Structure

```
sku-generator/
├── sku_generator.py        # Main script
├── data/
│   ├── RECURSOS/
│   │   ├── FAM.xlsx        # Family catalog (UNSPSC-based)
│   │   ├── SUB.xlsx        # Subfamily catalog
│   │   ├── BASE.xlsx       # Master product catalog
│   │   └── RELACION.xlsx   # Product name equivalences across tenders
│   └── ENTRADA/
│       └── ENTRADA_ejemplo.xlsx   # Sample input file (new products)
├── requirements.txt
└── README.md
```

> **Note:** All sample data files use fictional product names. No real company data is included.

## How to Run

### Option A — Google Colab

1. Upload the `data/` folder to your Google Drive at `MyDrive/CODIGO/SKU/`
2. Open `sku_generator.py` in a new Colab notebook
3. Run all cells

### Option B — Local

```bash
# 1. Clone the repository
git clone https://github.com/MASL2107/sku-generator.git
cd sku-generator

# 2. Install dependencies
pip install -r requirements.txt

# 3. Place your input file in data/ENTRADA/
# (use ENTRADA_ejemplo.xlsx as reference)

# 4. Run
python sku_generator.py
```

Output files are saved to `data/SALIDA/` with a timestamp. Versioned backups are stored in `data/VERSIONES/`.

## Requirements

```
pandas>=1.5.0
openpyxl>=3.0.10
```

## Tech Stack

- **Python 3.x** — core scripting
- **Pandas** — data transformation and SKU logic
- **openpyxl** — Excel read/write
- **Google Colab** — original development environment
- **Odoo v18** — ERP integration target

## Author

**Mariano Antonio Sánchez López**  
Logistics Engineer — ITESA, México  
[LinkedIn](https://www.linkedin.com/in/mariano-antonio-sanchez-lopez-masl21) · masl210701@gmail.com
