# Mutual Fund Analysis

This is a desktop application for tracking and analyzing mutual funds. It allows users to manage a portfolio of funds, fetch historical data, perform analysis, and generate reports.

## Features

*   **Fund Management:** Add new mutual funds to track and extend the historical data of existing funds.
*   **Data Scraping:** Scrapes historical NAV data from advisorkhoj.com.
*   **Analysis:** Provides a verdict (e.g., "STRONG BUY", "HOLD", "CAUTION") based on technical indicators like the 200-day SMA and price action.
*   **Profit & Tax Calculation:** A calculator to estimate profits and taxes (STCG/LTCG) for different investment scenarios.
*   **Reporting:** Generate detailed PDF reports for individual funds or a consolidated portfolio report.
*   **Client Management & Communication:**
    *   Manage a list of clients with their contact information (WhatsApp and Email).
    *   Send generated PDF reports to clients via WhatsApp or Email.

## Tech Stack

*   **GUI:** customtkinter, tkinter
*   **Data Manipulation & Analysis:** pandas
*   **Web Scraping:** requests, BeautifulSoup4
*   **Charting:** Matplotlib
*   **PDF Generation:** ReportLab
*   **Email:** smtplib
*   **Data Storage:** Excel (`openpyxl`)

## Usage

1.  Install the required Python libraries:
    ```bash
    pip install customtkinter pandas requests beautifulsoup4 matplotlib reportlab openpyxl
    ```
2.  Run the application:
    ```bash
    python main.py
    ```

## 📸 Application Preview


| Dashboard | Fund Addition |
|-----------|---------------|
| <img src="screenshots/Screenshot%202025-12-06%20204504.png" width="450"/> | <img src="screenshots/Screenshot%202025-12-06%20204642.png" width="450"/> |

| Portfolio | Technical Analysis |
|-----------|-------------------|
| <img src="screenshots/Screenshot%202025-12-06%20204642.png" width="450"/> | <img src="screenshots/Screenshot%202025-12-06%20204707.png" width="450"/> |

| Report Generation | Client Management |
|------------------|------------------|
| <img src="screenshots/Screenshot%202025-12-06%20204816.png" width="450"/> | <img src="screenshots/Screenshot%202025-12-06%20204833.png" width="450"/> |

| Email / WhatsApp Reports | Portfolio Summary |
|--------------------------|------------------|
| <img src="screenshots/Screenshot%202025-12-06%20204900.png" width="450"/> | <img src="screenshots/Screenshot%202025-12-06%20204917.png" width="450"/> |

| Analysis View | Detailed Charts |
|--------------|----------------|
| <img src="screenshots/Screenshot%202025-12-06%20204727.png" width="450"/> | <img src="screenshots/Screenshot%202025-12-06%20204754.png" width="450"/> |

| Profit Calculator | Tax Estimation |
|------------------|---------------|
| <img src="screenshots/Screenshot%202025-12-06%20205923.png" width="450"/> | <img src="screenshots/Screenshot%202025-12-06%20205036.png" width="450"/> |