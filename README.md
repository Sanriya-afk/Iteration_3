📈 Stock Market Monitoring & Dashboard

A Python-based stock monitoring application that automatically fetches stock market data, tracks price movements, identifies stocks with significant price increases, and presents the results through an interactive web dashboard.

The application uses the Finnhub API to retrieve stock prices and ExchangeRate-API to convert USD prices into EUR. Stock information is processed using Pandas and stored in Excel workbooks for monitoring and analysis.

✨ Features
Automated Stock Data Retrieval: Fetches stock market data using the Finnhub API.
Currency Conversion: Converts stock prices from USD to EUR using live exchange rates.
Stock Performance Tracking: Calculates opening prices, current prices, and percentage price changes.
Stock Categorisation: Automatically categorises stocks based on a configurable percentage increase threshold.
Historical Comparison: Compares current stock prices with previously recorded values to identify price differences.
Personal Stock Portfolio: Maintains a separate list of personally monitored stocks.
Excel Reporting: Generates structured Excel reports with multiple worksheets and colour-coded information.
Web Dashboard: Displays stock information through a Flask-powered dashboard.
Automated Execution: Supports periodic execution through a Windows batch scheduler.
🛠️ Technologies Used
Technology	Purpose
Python	Core application
Pandas	Data processing and analysis
Finnhub API	Stock market data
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
1. Clone the repository
bash
git clone https://github.com/Sanriya-afk/Iteration_3.git
cd Iteration_3

2. Create a virtual environment
bash
python -m venv .venv


Activate the environment:

Windows:

bash
.venv\Scripts\activate


macOS/Linux:

bash
source .venv/bin/activate

3. Install dependencies
bash
pip install -r requirements.txt

4. Configure stock symbols

Add the stock ticker symbols you want to monitor to the following files:

new_stocks.txt – Stocks to be analysed and categorised.
my_stock.txt – Stocks in your personal watchlist.

Add one stock symbol per line.

5. Configure the stock threshold

Update config.ini:

ini
[settings]
rise_threshold = 2


The threshold determines how stocks are categorised:

NewStock: Stocks with a percentage increase above the configured threshold.
WatchedStock: Stocks with a percentage increase equal to or below the threshold.
🚀 Running the Application
Step 1: Generate stock reports

Run:

bash
python iteration_3.py


The script fetches stock data, processes the results, compares previous stock prices, and generates an Excel workbook.

Step 2: Launch the dashboard

Run:

bash
python app.py


Open your browser and navigate to:

text
http://127.0.0.1:5000


The dashboard displays:

Timezone and last refreshed information.
NASDAQ market status indicator.
NewStock information.
WatchedStock information.
MyStock information.
Step 3: Automate execution (Optional)

The repository includes Auto_scheduler_every_30mins.bat for Windows.

It repeatedly executes the stock data processing script at 30-minute intervals.

Update the directory paths in the batch file to match your local project location before running it.

📊 Excel Report Structure

The generated Excel workbook contains four worksheets:

Worksheet	Description
Timezonesheet	Last refreshed timestamp and timezone
NewStock	Stocks exceeding the configured rise threshold
WatchedStock	Stocks below or equal to the threshold
MyStock	Personally monitored stocks

The report also includes stock opening prices, current prices, percentage changes, and execution information.

🔄 Application Workflow
Read stock symbols from the input text files.
Fetch stock quotes through the Finnhub API.
Retrieve the USD-to-EUR exchange rate.
Calculate stock price changes and percentage increases.
Compare current prices with previously recorded stock information.
Categorise stocks using the configured threshold.
Generate Excel reports with formatted worksheets.
Display the processed information through the Flask dashboard.
⚠️ Notes
An internet connection is required to retrieve stock market data and exchange rates.
Valid API credentials are required for the external data services.
Stock market data availability depends on the API providers.
The dashboard reads the generated Excel workbook, so run the data processing script before launching the dashboard.
The automated batch scheduler is designed for Windows.
🔮 Future Enhancements
Improved dashboard visualisation with interactive stock charts.
Historical stock performance graphs.
Additional stock market indicators.
Automated alerts for significant price movements.
Improved API error handling and data validation.
Secure API key management through environment variables.
📌 Disclaimer

This project is intended for educational and personal stock market monitoring purposes. It does not provide financial advice or recommendations to buy or sell securities.

Developed using Python, Flask, Pandas, and financial market APIs.
