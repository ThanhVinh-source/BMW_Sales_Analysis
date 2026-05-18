<h1 align="center">BMW Sales Analysis</h1>

<p align="center">
  <img alt="Python" src="https://img.shields.io/badge/Python-3.10%2B-3776AB?style=for-the-badge&logo=python&logoColor=white">
  <img alt="Pandas" src="https://img.shields.io/badge/Pandas-Data%20Analysis-150458?style=for-the-badge&logo=pandas&logoColor=white">
  <img alt="OpenPyXL" src="https://img.shields.io/badge/OpenPyXL-Excel%20Automation-217346?style=for-the-badge">
  <img alt="Jupyter" src="https://img.shields.io/badge/Jupyter-Notebook-F37626?style=for-the-badge&logo=jupyter&logoColor=white">
  <img alt="Excel" src="https://img.shields.io/badge/Excel-Dashboard-217346?style=for-the-badge&logo=microsoftexcel&logoColor=white">
</p>

<p align="center">
  Analysis project for BMW sales data from 2010 to 2024. The project uses a raw CSV dataset, a Jupyter notebook for exploration and workbook generation, and a Python script that builds an interactive Excel dashboard.
</p>

## 🗂️ Project Structure

```text
.
├── data/
│   └── BMW sales data (2010-2024) (1).csv
├── notebook/
│   └── Sales_analyst.ipynb
├── output/
│   └── BMW sales data (2010-2024).xlsx
├── scripts/
│   └── create_dashboard.py
└── BMW Sales Analysis Report .pdf
```

## 📊 Dataset

The source CSV contains 50,000 BMW sales records with fields for:

- Model, year, region, color, fuel type, and transmission
- Engine size, mileage, price, and sales volume
- Sales classification

## 🧰 Requirements

Use Python 3.10 or newer. The main packages used by the notebook and dashboard script are:

- `pandas`
- `openpyxl`
- `matplotlib`
- `jupyter`

## ⚙️ Setup

Create and activate a virtual environment:

```bash
python -m venv .venv
source .venv/bin/activate
```

Install the required packages:

```bash
pip install pandas openpyxl matplotlib jupyter
```

## 🚀 Usage

Run the notebook to explore the data and generate the Excel workbook:

```bash
jupyter notebook notebook/Sales_analyst.ipynb
```

The notebook reads:

```text
data/BMW sales data (2010-2024) (1).csv
```

and writes:

```text
output/BMW sales data (2010-2024).xlsx
```

After the workbook exists and contains the `Raw_data` sheet, refresh the dashboard:

```bash
python scripts/create_dashboard.py
```

The script updates the Excel file in `output/` by adding or replacing the `Dashboard` sheet.

## 📦 Outputs

- `output/BMW sales data (2010-2024).xlsx`: Excel workbook with raw data, analysis sheets, and dashboard.
- `BMW Sales Analysis Report .pdf`: final report export.

## 📝 Notes

- The dashboard script expects `output/BMW sales data (2010-2024).xlsx` to already exist.
- If you regenerate the workbook from scratch, run the notebook first and then run `scripts/create_dashboard.py`.
- The `.gitignore` keeps local virtual environments, cache files, notebook checkpoints, and temporary Office files out of version control.
