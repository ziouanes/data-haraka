# Data Haraka: Teacher Transfer Results Analysis

Python scripts and a Jupyter notebook to extract, clean and analyse the results of the primary-school teacher transfer movement ("haraka") published as PDF files. The PDFs are converted to tables, the garbled Arabic text produced by the extraction is repaired, and the cleaned data is analysed by province and subject with summary tables and charts.

## Features

- **PDF extraction**: two alternative scripts read every page of the results PDF and save each text line to CSV and Excel
  - `pdf_to_excel.py` uses `pdfplumber`
  - `pdf_to_csv_pypdf.py` uses `PyPDF2` and strips control characters while keeping Arabic text
- **Cleaning** (`clean_duplicates.py`):
  - repairs garbled Arabic characters with a character mapping table and restores the reading order
  - removes exact duplicate rows and reports how many were removed
- **Analysis** (`analyze_data.py`):
  - statistics by assignment province: number of transfers, average and median points, number and rate of first-choice assignments
  - statistics by subject: number of transfers, average and median points
  - heatmap of average points for the top 15 provinces and top 15 subjects
  - histograms of points and of choice rank
- **Notebook** (`analysis_notebook.ipynb`): interactive lookups that list the teachers assigned to a given commune, or coming from a given province, sorted by choice rank and points

## Tech Stack

- Python 3
- pandas and openpyxl (CSV / Excel input and output)
- pdfplumber and PyPDF2 (PDF text extraction)
- matplotlib and seaborn (charts)
- Jupyter Notebook

## Data Files

| File | Description |
|---|---|
| `haraka2024.pdf` | Source results PDF (2024 movement) |
| `haraka2024.xlsx` | 2024 results as a table |
| `Rslt_Mvt_Enseignant_Prim2025_cleaned.xlsx` | Cleaned 2025 primary-school results (a copy is also in `deplac/`) |
| `Final_Clean_Table.xlsx` | Reduced table with the main columns |
| `output.csv`, `output.xlsx` | Raw text lines extracted from the PDF (single `Content` column) |
| `province_stats.csv`, `province_stats.xlsx` | Statistics by assignment province |
| `subject_stats.csv`, `subject_stats.xlsx` | Statistics by subject |
| `heatmap_points.png` | Average points by province and subject |
| `hist_points.png`, `hist_choice_rank.png` | Distributions of points and choice rank |

### Columns of the results tables

| Column | Description |
|---|---|
| `Exchange_Transfer` | Exchange / transfer information |
| `Recruitment_Date` | Recruitment date |
| `Date_Joined_Current_School` | Date the teacher joined the current school |
| `Request_Type` | Type of request |
| `Points` | Total points |
| `Choice_Rank` | Rank of the obtained choice in the teacher's wish list |
| `Subject` | Subject taught |
| `Assignment Province` | Province of the new assignment |
| `Assignment Commune` | Commune of the new assignment |
| `Institution Code` | Code of the new institution |
| `Original_Province` | Province of origin |
| `Original_School` | School of origin |
| `Original Institution` | Institution of origin |
| `Full_Name` | Teacher's name |

`Final_Clean_Table.xlsx` keeps `Full_Name`, `Original_Province`, `Assignment_Province`, `Assignment_Commune`, `Subject`, `Points` and `Choice_Rank`.

## Getting Started

### Prerequisites

Install the required packages:

```bash
pip install pandas openpyxl pdfplumber PyPDF2 matplotlib seaborn jupyter
```

### Configuration

The scripts and the notebook use absolute Windows paths for their input and output files (for example `input_file = r"c:\...\Rslt_Mvt_Enseignant_Prim2025_cleaned.xlsx"`). Update these paths at the top of each script to point to the files on your machine.

### Run

```bash
# 1. Extract the text lines from the PDF (choose one)
python pdf_to_excel.py
python pdf_to_csv_pypdf.py

# 2. Repair the Arabic text and remove duplicates
python clean_duplicates.py

# 3. Compute the statistics and create the charts
python analyze_data.py
```

To explore the data interactively:

```bash
jupyter notebook analysis_notebook.ipynb
```

In the notebook, set the province or commune name to search for, then run the cells to display the matching rows.

## Notes

- `clean_duplicates.py` overwrites its input file by default (input and output paths are the same); change `output_file` to keep the original.
- The character mapping in `clean_duplicates.py` was built by hand and can be extended as new garbled characters are found.
- The data files contain teachers' names; handle them according to the publication rules of the source documents.
