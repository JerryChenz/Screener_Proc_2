import datetime
import time
import tkinter as tk
import numpy as np
import pandas as pd
import xlwings as xw
import yfinance as yf

"""
Script to scrape financial data from Yahoo Finance and calculate key metrics for a stock screener spreadsheet.

This script performs the following main functions:
1. Displays a graphical UI with buttons to choose which sheet to update
2. Reads stock tickers from a specified sheet in the Excel file
3. Retrieves financial data from Yahoo Finance with error handling
4. Calculates fundamental analysis metrics with currency conversions
5. Generates a combined quality ranking system
6. Updates the specified sheet in the Excel spreadsheet with fresh data
7. Calculates the percentage gain/loss based on the previous update's price
8. Logs the latest and previous update timestamps in the 'Note' sheet

Input Requirements:
- 'financial_models/level2_screener.xlsx' must exist
- The specified sheet (hk_screener, cn_screener, or us_screener) must exist in the workbook
- Tickers list starts in column B (row 2+) in the specified sheet
- Excel file must have write permissions

Output Details:
- Updates columns C-S in the specified sheet with key metrics
"""

# Global parameter for Excel file path
EXCEL_FILE_PATH = 'level2_screener.xlsx'

rate_to_usd = {
    'USD': 1.0,
    'CNY': 1 / 7,
    'HKD': 0.13,
    'MOP': 0.12,
    'JPY': 1 / 142.63,
    'EUR': 1.1381
}


def get_exchange_rate(market_currency, report_currency):
    """Calculate FX rate between market and report currencies."""
    try:
        return rate_to_usd[report_currency] / rate_to_usd[market_currency]
    except KeyError:
        return np.nan


def get_ticker_data(ticker, retries=3, wait_time=10):
    """Enhanced financial data retrieval with proper statement sorting."""
    for attempt in range(retries):
        try:
            stock = yf.Ticker(ticker)
            info = stock.info

            # Base data structure
            data = {
                'Ticker': ticker,
                'Company Name': info.get('shortName', 'N/A'),
                'Industry': info.get('industry', 'N/A'),
                'Market Price': info.get('currentPrice', np.nan),
                'Market Currency': info.get('currency', 'N/A'),
                'Market Capitalization': info.get('marketCap', np.nan),
                '52 week high': info.get('fiftyTwoWeekHigh', np.nan),
                '52 week low': info.get('fiftyTwoWeekLow', np.nan),
                'trailingAnnualDividendRate': info.get('trailingAnnualDividendRate', np.nan),
                'Report Currency': info.get('financialCurrency', 'N/A'),
                'Invested Capital': np.nan,
                'Total Debt': np.nan,
                'Cash': np.nan
            }

            # Get and sort financial statements
            try:
                financials = stock.financials.sort_index(axis=1, ascending=False)
                if not financials.empty:
                    latest = financials.iloc[:, 0]
                    data['EBIT'] = latest.get('EBIT', np.nan)
            except Exception as e:
                print(f"Financials error for {ticker}: {e}")

            # Get and sort balance sheet
            try:
                balance_sheet = stock.balance_sheet.sort_index(axis=1, ascending=False)
                if not balance_sheet.empty:
                    latest_bs = balance_sheet.iloc[:, 0]
                    data['Invested Capital'] = latest_bs.get('Invested Capital', np.nan)
                    data['Total Debt'] = latest_bs.get('Total Debt', np.nan)
                    data['Cash'] = latest_bs.get('Cash And Cash Equivalents', np.nan)
            except Exception as e:
                print(f"Balance sheet error for {ticker}: {e}")

            return data
        except Exception as e:
            print(f"Attempt {attempt + 1} failed for {ticker}: {e}")
            time.sleep(wait_time)
    return {'Ticker': ticker}


def update_level2_screener(sheet_name):
    """Main update function with improved calculations for the specified sheet."""
    print("Connecting...")
    app = xw.App(visible=False)
    wb = app.books.open(EXCEL_FILE_PATH)
    try:
        sheet = wb.sheets[sheet_name]
    except KeyError:
        print(f"Sheet '{sheet_name}' not found.")
        wb.close()
        app.quit()
        return

    # Get tickers
    tickers = sheet.range('B2').expand('down').value
    if not tickers:
        print("No tickers found.")
        wb.save()
        wb.close()
        app.quit()
        return
    tickers = [tickers] if isinstance(tickers, str) else tickers

    # --- Get existing prices before clearing the sheet ---
    num_tickers = len(tickers)
    existing_prices = sheet.range(f'E2:E{1 + num_tickers}').value

    # Standardize to list if only one item is returned
    if not isinstance(existing_prices, list):
        existing_prices = [existing_prices] if existing_prices is not None else [np.nan] * num_tickers

    # Map tickers to their old prices safely
    old_prices_map = {}
    for t, p in zip(tickers, existing_prices):
        try:
            old_prices_map[t] = float(p) if p is not None else np.nan
        except (ValueError, TypeError):
            old_prices_map[t] = np.nan

    # Clear existing data except row 1 (Expanded to column S)
    sheet.range('C2:S1048576').clear_contents()

    # Show progress while processing tickers
    data_list = []
    print(f"Processing {num_tickers} tickers:")
    for idx, t in enumerate(tickers, 1):
        print(f"\r  Progress: {idx}/{num_tickers} ({t})", end="")
        data = get_ticker_data(t)
        data_list.append(data)
    print("\nProcessing complete.")

    df = pd.DataFrame(data_list)

    # Currency conversions and calculations
    df['FX Rate'] = df.apply(
        lambda x: get_exchange_rate(x['Market Currency'], x['Report Currency']),
        axis=1
    )
    df['Debt USD'] = df['Total Debt'] * df['FX Rate']
    df['Cash USD'] = df['Cash'] * df['FX Rate']
    df['Enterprise Value'] = df['Market Capitalization'] + df['Debt USD'] - df['Cash USD']

    # Financial ratios
    df['Dividend Yield'] = df['trailingAnnualDividendRate'] / df['Market Price']
    df['EBIT/EV'] = (df['EBIT'] * df['FX Rate']) / df['Enterprise Value'].replace(0, np.nan)
    df['ROIC'] = df['EBIT'] / df['Invested Capital'].replace(0, np.nan)

    # Quality ranking system
    valid_mask = df[['EBIT/EV', 'ROIC']].notna().all(axis=1)
    df['Combined Rank'] = np.nan
    if valid_mask.any():
        temp = df[valid_mask].copy()
        temp['EBIT/EV Rank'] = temp['EBIT/EV'].rank(ascending=False, method='min')
        temp['ROIC Rank'] = temp['ROIC'].rank(ascending=False, method='min')
        temp['Total Rank'] = temp[['EBIT/EV Rank', 'ROIC Rank']].sum(axis=1)
        df.loc[valid_mask, 'Combined Rank'] = temp['Total Rank'].rank(method='dense')

    # --- Calculate Percentage Gain/Loss ---
    df['Old Price'] = df['Ticker'].map(old_prices_map)
    df['Price Change %'] = (df['Market Price'] - df['Old Price']) / df['Old Price']
    # Clean up infinite values (e.g. if old price was 0)
    df['Price Change %'] = df['Price Change %'].replace([np.inf, -np.inf], np.nan)

    # Add dummy column for percent_from_low to align output columns
    df['percent_from_low'] = np.nan

    # Write to Excel
    output_cols = [
        'Company Name', 'Industry', 'Market Price', 'Market Currency',
        'Market Capitalization', '52 week high', '52 week low', 'percent_from_low',
        'Dividend Yield', 'EBIT', 'Invested Capital', 'Report Currency', 'FX Rate',
        'EBIT/EV', 'ROIC', 'Combined Rank', 'Price Change %'
    ]
    sheet.range('C2').options(index=False, header=False).value = df[output_cols].values

    # Insert formula in column J (percent_from_low)
    if num_tickers > 0:
        last_row = 1 + num_tickers
        j_range = f'J2:J{last_row}'
        sheet.range(j_range).formula = '=E2/I2-1'

    # Update Timestamp in Note sheet
    row_map = {
        'hk_screener': 2,
        'cn_screener': 3,
        'us_screener': 4
    }

    if sheet_name in row_map:
        try:
            note_sheet = wb.sheets['Note']
            target_row = row_map[sheet_name]

            # Read existing timestamp from column C
            existing_time = note_sheet.range(f'C{target_row}').value

            # If C is not empty, move it to D
            if existing_time is not None and str(existing_time).strip() != "":
                note_sheet.range(f'D{target_row}').value = existing_time

            # Insert current datetime into C
            current_time = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            note_sheet.range(f'C{target_row}').value = current_time
            print(f"Timestamps updated in 'Note' sheet (Row {target_row}).")

        except KeyError:
            print("Sheet 'Note' not found. Skipping timestamp update.")
        except Exception as e:
            print(f"Error updating 'Note' sheet timestamps: {e}")

    wb.save()
    wb.close()
    app.quit()


def select_sheet_gui(sheet_options):
    """Displays a GUI window with buttons to select a sheet."""
    selected_sheet = None

    def on_button_click(sheet_name):
        nonlocal selected_sheet
        selected_sheet = sheet_name
        root.destroy()

    root = tk.Tk()
    root.title("Select Screener")
    root.geometry("320x220")
    root.eval('tk::PlaceWindow . center')

    tk.Label(
        root,
        text="Choose the sheet to update:",
        font=("Arial", 11, "bold"),
        pady=15
    ).pack()

    for sheet in sheet_options:
        tk.Button(
            root,
            text=sheet,
            font=("Arial", 10),
            width=20,
            height=1,
            command=lambda s=sheet: on_button_click(s)
        ).pack(pady=4)

    root.mainloop()
    return selected_sheet


if __name__ == "__main__":
    VALID_SHEETS = ['hk_screener', 'cn_screener', 'us_screener']
    sheet_to_update = select_sheet_gui(VALID_SHEETS)

    if sheet_to_update:
        update_level2_screener(sheet_to_update)
    else:
        print("Selection cancelled.")
