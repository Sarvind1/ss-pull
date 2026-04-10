# SS Pull

A Python application for fetching and transforming data from NetSuite saved searches. Extracts vendor, transaction, and batch detail information, processes it through column mapping, and exports to CSV or Excel formats.

## Features

- OAuth1 authentication with NetSuite API
- Fetch data from NetSuite saved searches
- Flatten nested JSON data into pandas DataFrames
- Column mapping and data transformation
- Export to CSV and Excel formats
- Rate limiting and error handling for API calls

## Tech Stack

- **Python 3.7+**
- **pandas** - Data manipulation and export
- **requests** - HTTP client
- **authlib** - OAuth1 authentication
- **xlwings** - Excel integration
- **oauthlib** - OAuth utilities

## Setup

1. **Clone or download the repository**

2. **Create a virtual environment:**
   ```bash
   python3 -m venv venv
   source venv/bin/activate  # On Windows: venv\Scripts\activate
   ```

3. **Install dependencies:**
   ```bash
   pip install -r requirements.txt
   ```

4. **Configure NetSuite credentials:**
   - Copy `.env.example` to `.env`
   - Fill in your NetSuite API credentials:
     - `NETSUITE_CONSUMER_KEY`
     - `NETSUITE_CONSUMER_SECRET`
     - `NETSUITE_TOKEN_ID`
     - `NETSUITE_TOKEN_SECRET`
     - `NETSUITE_ACCOUNT_ID`
     - `NETSUITE_API_ROOT`

## Usage

The application supports multiple saved searches with different data transformations:

```bash
python main.py
```

Currently configured searches:
- **Search 115452**: Transaction data (YW1 column mapping)
- **Search 115663**: Vendor data with SM/CM email generation
- **Search 115780**: PO batch details

Outputs are saved as CSV files (e.g., `search_115780.csv`, `Batch_Line_OTIF.csv`).

## Environment Variables

All NetSuite credentials are managed via environment variables (see `.env.example` for reference). Never commit actual credentials to version control.

## License

Proprietary - Razor Group
