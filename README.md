📈 Stock Market Monitoring & Dashboard

A Python-based stock monitoring application that automatically fetches stock market data, tracks price movements, identifies stocks with significant price increases, and presents the results through an interactive web dashboard.

The application uses the Finnhub API to retrieve stock prices and ExchangeRate-API to convert USD prices into EUR. Stock information is processed using Pandas and stored in Excel workbooks for monitoring and analysis.

📑 Table of Contents
Features
Technologies Used
Project Structure
Installation
Configuration
Running the Application
Excel Report Structure
Application Workflow
Automation
Future Enhancements
Disclaimer
✨ Features
Automated Stock Data Retrieval: Fetches stock market data using the Finnhub API.
Currency Conversion: Converts stock prices from USD to EUR using exchange rates.
Stock Performance Tracking: Calculates opening prices, current prices, and percentage price changes.
Stock Categorisation: Categorises stocks based on a configurable percentage increase threshold.
Historical Comparison: Compares current stock prices with previously recorded values.
Personal Stock Portfolio: Maintains a separate list of personally monitored stocks.
Excel Reporting: Generates structured Excel reports with multiple worksheets and colour-coded information.
Interactive Web Dashboard: Displays stock information through a Flask-powered dashboard.
Automated Execution: Supports periodic execution through a Windows batch scheduler.
🛠️ Technologies Used
Technology	Purpose
Python	Core application development
Pandas	Data processing and analysis
Finnhub API	Stock market data retrieval
ExchangeRate-API	Currency conversion
OpenPyXL	Excel workbook reading
XlsxWriter	Excel report generation
Flask	Web dashboard
Pytz	Timezone management
Requests	API communication
📂 Project Structure
text
Iteration_3/
│
├── app.py
│   └── Flask web dashboard
│
├── iteration_3.py
│   └── Stock data retrieval and processing
│
├── config.ini
│   └── Application configuration
│
├── my_stock.txt
│   └── Personally monitored stock symbols
│
├── new_stocks.txt
│   └── Stock symbols to analyse
│
├── requirements.txt
│   └── Python dependencies
│
├── Auto_scheduler_every_30mins.bat
│   └── Automated execution script
│
└── stock_data_output_1.xlsx
    └── Generated stock data and reports

⚙️ Installation
1. Clone the Repository
bash
git clone https://github.com/Sanriya-afk/Iteration_3.git


Navigate to the project directory:

bash
cd Iteration_3

2. Create a Virtual Environment
bash
python -m venv .venv


Activate the virtual environment.

Windows:

bash
.venv\Scripts\activate


macOS/Linux:

bash
source .venv/bin/activate

3. Install Dependencies
bash
pip install -r requirements.txt

⚙️ Configuration
1. Configure Stock Symbols

Add stock ticker symbols to the following text files:

File	Description
new_stocks.txt	Stock symbols to be analysed and categorised
my_stock.txt	Personally monitored stock symbols

Add one stock symbol per line.

2. Configure Stock Threshold

Update the config.ini file:

ini
[settings]
rise_threshold = 2


The threshold determines how stocks are categorised according to their percentage price increase.

NewStock: Stocks with a percentage increase above the configured threshold.
WatchedStock: Stocks with a percentage increase equal to or below the threshold.
3. API Configuration

The application requires API access for:

Finnhub – Stock market data.
ExchangeRate-API – Currency conversion.

Ensure valid API credentials are configured before running the application. Avoid committing API keys or other sensitive credentials to GitHub.

🚀 Running the Application
Step 1: Generate Stock Reports

Run the stock processing script:

bash
python iteration_3.py


This script:

Reads stock symbols from the input files.
Retrieves stock market information.
Fetches the latest currency exchange rate.
Calculates stock price changes.
Compares current and previously recorded prices.
Categorises stocks based on the configured threshold.
Generates the Excel report.
Step 2: Launch the Dashboard

After generating the Excel workbook, run:

bash
python app.py


Open your browser and navigate to:

text
http://127.0.0.1:5000


The dashboard provides an overview of the processed stock information.

Dashboard Information
Last refreshed timestamp.
Timezone information.
NASDAQ market status indicator.
NewStock information.
WatchedStock information.
MyStock information.
📊 Excel Report Structure

The application generates an Excel workbook named:

stock_data_output_1.xlsx

The workbook contains four worksheets:

Worksheet	Description
Timezonesheet	Last refreshed timestamp and timezone information
NewStock	Stocks exceeding the configured percentage increase threshold
WatchedStock	Stocks below or equal to the configured threshold
MyStock	Personally monitored stocks

The reports include relevant stock prices, percentage changes, and execution information.

🔄 Application Workflow
text
       Start Application
              |
              v
    Read Stock Symbols
              |
              v
    Fetch Stock Market Data
        (Finnhub API)
              |
              v
    Retrieve Exchange Rates
              |
              v
    Calculate Price Changes
              |
              v
    Compare Previous Prices
              |
              v
    Categorise Stocks
              |
              v
     Generate Excel Report
              |
              v
     Launch Flask Dashboard
              |
              v
       Display Stock Data

⏰ Automation

The repository includes:

Auto_scheduler_every_30mins.bat

This Windows batch script supports automated execution of the stock data processing script at 30-minute intervals.

Before running the scheduler:

Update the project directory path in the batch file.
Ensure Python is installed and accessible.
Activate or configure the appropriate Python environment.
Ensure API credentials are configured.
Execute the batch file.

Note: The scheduler is designed for Windows environments.

🔮 Future Enhancements
Interactive stock price charts and visualisations.
Historical stock performance analysis.
Additional financial indicators.
Automated alerts for significant stock price movements.
Improved API error handling and data validation.
Secure API key management using environment variables.
Enhanced dashboard design and user experience.
⚠️ Disclaimer

This project is developed for educational and personal stock market monitoring purposes.

The information provided by this application should not be considered financial advice or a recommendation to buy or sell securities. Stock market data may be delayed or subject to API availability.

👩‍💻 Author

Developed using Python, Flask, Pandas, and financial market APIs.

GitHub Repository: Sanriya-afk/Iteration_3
