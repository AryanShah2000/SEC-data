# SEC Data Automation

A comprehensive pipeline for extracting, processing, and visualizing SEC financial metrics from quarterly and monthly filings.

## Features

- **Automated ZIP Extraction**: Extract `sub.tsv` and `num.tsv` files from SEC data archives
- **Data Pipeline**: Process and filter financial metrics for tracked companies
- **Interactive Dashboard**: Streamlit web app for filtering and downloading data
- **Export to CSV**: Download filtered financial data with custom date ranges

## Project Structure

```
UsingZipFiles/
├── UnzipAndAnalyze.ipynb      # Jupyter notebook for extracting SEC ZIP files
├── sec_metrics_pipeline.py    # Main pipeline for processing SEC metrics
├── streamlit_app.py            # Interactive web dashboard
├── build_tracked_tickers.py   # Script for managing tracked companies
├── Zips/                       # Input: SEC data ZIP files
├── Extracted/                  # Output: Extracted TSV files
└── sec_metrics_output.xlsx    # Output: Processed metrics
```

## Setup

### Prerequisites

- Python 3.8+
- Required packages:
  ```bash
  pip install pandas numpy openpyxl streamlit jupyter
  ```

### Installation

1. Clone this repository:
   ```bash
   git clone https://github.com/AryanShah2000/SEC-Data-Automation.git
   cd SEC-Data-Automation
   ```

2. Install dependencies:
   ```bash
   pip install -r requirements.txt
   ```

## Usage

### Step 1: Extract SEC Data

Place your SEC ZIP files in the `Zips/` folder, then run:

```python
# Run the Jupyter notebook or execute the extraction script
jupyter notebook UnzipAndAnalyze.ipynb
```

This will extract `sub.tsv` and `num.tsv` files to the `Extracted/` folder.

### Step 2: Process Metrics

Run the pipeline to generate the Excel file:

```bash
python sec_metrics_pipeline.py
```

This creates `sec_metrics_output.xlsx` with processed financial metrics.

### Step 3: Launch the Dashboard

Start the Streamlit app:

```bash
streamlit run streamlit_app.py
```

The dashboard allows you to:
- Filter by company
- Select specific metrics
- Choose date ranges
- Download filtered data as CSV

## Configuration

### Tracked Companies

Edit `tracked_tickers.csv` to specify which companies (by CIK) to track.

### Metrics

Modify the `METRICS` list in `sec_metrics_pipeline.py` to track different financial metrics:

```python
METRICS = [
    "Assets",
    "Revenues",
    "NetIncomeLoss",
    # Add more XBRL tags...
]
```

### Date Range

Set the fiscal year cutoff in `sec_metrics_pipeline.py`:

```python
FY_CUTOFF = 2023  # Process filings from 2023 onwards
```

## Data Sources

This project processes data from the SEC's EDGAR database:
- [SEC EDGAR Company Filings](https://www.sec.gov/edgar/searchedgar/companysearch.html)
- [Financial Statement Data Sets](https://www.sec.gov/dera/data/financial-statement-data-sets.html)

## Features in Detail

### Quarterly Processing
- Automatically identifies Q1, Q2, Q3, Q4 filings
- Computes true Q4 values (FY - Q3 YTD)
- Handles duplicate revenue tags

### Data Quality
- Filters by partition keys
- Removes duplicates
- Normalizes metric names
- Validates date alignment

## License

MIT License - feel free to use and modify as needed.

## Contributing

Contributions are welcome! Please feel free to submit a Pull Request.

## Author

AryanShah2000
