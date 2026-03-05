# ICD-11 Data Scraper Documentation

This scraper extracts the hierarchical ICD-11 MMS data into an Excel file.

## Prerequisites

- The ICD API must be running locally for this scraper to work.
- API Documentation: https://icd.who.int/docs/icd-api/APIDoc-Version2/
- quickk start
  - docker run -p 80:80 -e acceptLicense=true -e saveAnalytics=true whoicd/icd-api

## Setup

1. Ensure dependencies are installed:
   ```bash
   pip install -r requirements.txt
   ```
2. Configure your `.env` file with the following variables:
   - `DEFAULT_BASE_URL`: Local API address (e.g., http://localhost:80)
   - `RELEASE`: ICD-11 release version (e.g., 2025-01)
   - `REQUEST_DELAY`: Time in seconds between requests

## Usage

Run the script using Python:

```bash
python3 icd_scraper.py
```

## Features

- Extracts Code, Class Kind, Name, Fully Specified Name, and Description.
- Automatically handles WHO canonical URL to local URL conversion.
- Generates a styled Excel file with hierarchical color coding.
