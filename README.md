Egypt Data Analyst Jobs Scraper

A Python automation script that collects **Data Analyst** job listings from [Tanqeeb Egypt](https://egypt.tanqeeb.com) and stores them in an Excel workbook. It compares job URLs against existing records so each listing is added only once.

## Features

- Searches for Data Analyst jobs in Egypt.
- Checks up to 6 pages of search results.
- Collects the job title, company, employment type, workplace, location, posting date, and job URL.
- Adds new listings to the existing workbook without duplicating URLs.
- Records when each new listing was discovered in the `Scraped At` column.
- Saves the results in an Excel worksheet named `Cleaned Jobs`.

## Requirements

- Python 3.9 or newer.
- An internet connection.
- The following Python packages:
  - `requests`
  - `pandas`
  - `beautifulsoup4`
  - `openpyxl` (used by pandas to read and write Excel files)

Install the dependencies with:

```bash
py -m pip install requests pandas beautifulsoup4 openpyxl
```

## Setup and Usage

The script saves the master workbook to your Desktop as:

```text
Data_Analyst_Jobs_Egypt_Cleaned.xlsx
```

To keep previously collected listings, place your existing workbook on the Desktop with this exact filename before running the script. If the workbook does not exist, the script starts a new one.

Run the script from a terminal in the project directory:

```bash
py tanqeeb_automation.py
```

> **Note:** The included `run_automation.bat` expects `tanqeeb_automation.py` to be located in `OneDrive\Desktop`. It appends the run output to `tanqeeb_automation.log` on the Desktop. Use the batch file if your script is in that location, or update its paths to match your setup.

## Workbook Columns

| Column | Description |
|---|---|
| `Job Title` | Job title |
| `Company` | Hiring company |
| `Employment Type` | Employment type shown on the listing |
| `Workplace` | Workplace arrangement shown on the listing |
| `Location` | Job location |
| `Posted Date` | Posting date as displayed on the website |
| `Job URL` | Listing URL; used to identify duplicates |
| `Posted Date Parsed` | Reserved field for a parsed posting date; currently left empty by the script |
| `Scraped At` | Date and time when the listing was first added to the workbook |

## Search Configuration

You can adjust the settings near the top of `tanqeeb_automation.py`:

- `PARAMS`: Search keywords and filters, including country.
- `MAX_PAGES`: Number of search result pages to check (currently 6).
- `MASTER_FILE`: Output workbook path (currently set to the current user's Desktop).

## Notes

- The script waits 3 seconds between pages to avoid sending requests too quickly.
- The scraper depends on Tanqeeb's current page structure. If listings are no longer detected, the job-card selector may need to be updated.
- Collected data reflects the information available on the website when the script runs.
