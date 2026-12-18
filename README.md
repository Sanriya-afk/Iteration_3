
# 📈 Stock Market Monitoring & Dashboard

A Python-based stock monitoring application that retrieves stock market data, tracks price movements, categorises stocks based on percentage changes, and displays the results through a Flask web dashboard.

The application integrates the Finnhub API for stock market data and ExchangeRate-API for currency conversion. It uses Pandas for data processing and Excel workbooks for reporting.

---

## 📑 Table of Contents

1. [Overview](#overview)
2. [Features](#features)
3. [Technologies Used](#technologies-used)
4. [Project Structure](#project-structure)
5. [Installation](#installation)
6. [Configuration](#configuration)
7. [How to Run](#how-to-run)
8. [Excel Reports](#excel-reports)
9. [Application Workflow](#application-workflow)
10. [Automation](#automation)
11. [Future Improvements](#future-improvements)
12. [Disclaimer](#disclaimer)

---

## 1. Overview

The Stock Market Monitoring & Dashboard application helps users monitor stock price movements and organise stocks according to their performance.

The application:

- Retrieves stock market information.
- Calculates stock price changes.
- Converts USD prices into EUR.
- Categorises stocks using a configurable threshold.
- Generates Excel reports.
- Displays stock information through a web dashboard.

---

## 2. Features

- **Stock Data Retrieval:** Retrieves stock information using the Finnhub API.
- **Currency Conversion:** Converts USD prices into EUR.
- **Price Monitoring:** Tracks opening prices, current prices, and percentage changes.
- **Stock Categorisation:** Classifies stocks based on a configurable percentage increase.
- **Historical Comparison:** Compares current prices with previously recorded prices.
- **Personal Watchlist:** Maintains a separate list of personally monitored stocks.
- **Excel Reporting:** Generates formatted Excel reports with multiple worksheets.
- **Web Dashboard:** Displays stock information using Flask.
- **Automated Scheduling:** Supports periodic execution through a Windows batch file.

---

## 3. Technologies Used

| Technology | Purpose |
|---|---|
| Python | Application development |
| Pandas | Data processing |
| Flask | Web dashboard |
| Finnhub API | Stock market data |
| ExchangeRate-API | Currency conversion |
| OpenPyXL | Excel workbook reading |
| XlsxWriter | Excel report generation |
| Requests | API communication |
| Pytz | Timezone management |

---

## 4. Project Structure

```text
Iteration_3/
│
├── app.py
├── iteration_3.py
├── config.ini
├── my_stock.txt
├── new_stocks.txt
├── requirements.txt
├── Auto_scheduler_every_30mins.bat
│
└── stock_data_output_1.xlsx
```

### File Descriptions

| File | Description |
|---|---|
| `app.py` | Runs the Flask web dashboard |
| `iteration_3.py` | Retrieves and processes stock market data |
| `config.ini` | Stores application configuration |
| `my_stock.txt` | Contains personally monitored stock symbols |
| `new_stocks.txt` | Contains stock symbols to analyse |
| `requirements.txt` | Lists Python dependencies |
| `Auto_scheduler_every_30mins.bat` | Automates script execution on Windows |
| `stock_data_output_1.xlsx` | Generated Excel report |

---

## 5. Installation

### Step 1: Clone the Repository

```bash
git clone https://github.com/Sanriya-afk/Iteration_3.git
```

Navigate to the project directory:

```bash
cd Iteration_3
```

### Step 2: Create a Virtual Environment

```bash
python -m venv .venv
```

Activate the environment.

**Windows:**

```bash
.venv\Scripts\activate
```

**macOS/Linux:**

```bash
source .venv/bin/activate
```

### Step 3: Install Dependencies

```bash
pip install -r requirements.txt
```

---

## 6. Configuration

### Stock Symbols

Add stock ticker symbols to the following files:

- `new_stocks.txt` - Stocks to be analysed.
- `my_stock.txt` - Personally monitored stocks.

Add one stock symbol per line.

### Stock Threshold

Configure the percentage increase threshold in `config.ini`:

```ini
[settings]
rise_threshold = 2
```

The threshold determines stock categorisation:

- **NewStock:** Percentage increase above the configured threshold.
- **WatchedStock:** Percentage increase equal to or below the threshold.

### API Configuration

The application requires:

- Finnhub API credentials for stock market data.
- ExchangeRate-API access for currency conversion.

Configure valid credentials before running the application. Never upload private API keys to GitHub.

---

## 7. How to Run

### Step 1: Generate Stock Data

Execute:

```bash
python iteration_3.py
```

This script retrieves stock information, calculates price changes, categorises stocks, and generates the Excel report.

### Step 2: Start the Dashboard

Execute:

```bash
python app.py
```

Open your browser:

```text
http://127.0.0.1:5000
```

The dashboard displays:

- Last refreshed timestamp.
- Timezone information.
- NASDAQ market status.
- NewStock information.
- WatchedStock information.
- MyStock information.

**Note:** Run `iteration_3.py` before starting `app.py` to ensure the Excel report is available.

---

## 8. Excel Reports

The application generates:

`stock_data_output_1.xlsx`

The workbook contains the following worksheets:

| Worksheet | Description |
|---|---|
| Timezonesheet | Last refreshed timestamp and timezone |
| NewStock | Stocks exceeding the configured threshold |
| WatchedStock | Stocks below or equal to the threshold |
| MyStock | Personally monitored stocks |

The workbook contains stock prices, percentage changes, and other relevant monitoring information.

---

## 9. Application Workflow

1. Read stock symbols from input text files.
2. Retrieve stock quotes using Finnhub.
3. Retrieve USD-to-EUR exchange rates.
4. Calculate stock price changes and percentage increases.
5. Compare current and previously recorded prices.
6. Categorise stocks using the configured threshold.
7. Generate formatted Excel reports.
8. Display stock information through the Flask dashboard.

---

## 10. Automation

The repository includes:

`Auto_scheduler_every_30mins.bat`

This Windows batch file supports automated execution of the stock processing script every 30 minutes.

Before execution:

1. Update the project directory path.
2. Ensure Python is installed.
3. Configure the Python environment.
4. Ensure API credentials are available.
5. Run the batch file.

---

## 11. Future Improvements

- Interactive stock price charts.
- Historical stock performance analysis.
- Additional financial indicators.
- Automated price movement notifications.
- Improved API error handling.
- Environment-based API key management.
- Enhanced dashboard visualisation.

---

## 12. Disclaimer

This project is intended for educational and personal stock market monitoring purposes only.

The information generated by this application should not be considered financial advice or a recommendation to buy or sell securities. Stock market data availability may depend on external API providers.

---

## Author

**GitHub Repository:** [Sanriya-afk/Iteration_3](https://github.com/Sanriya-afk/Iteration_3)

**Built with Python, Flask, Pandas, and financial market APIs.**
