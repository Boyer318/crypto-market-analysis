import yfinance as yf
import pandas as pd

# Define the cryptocurrencies we want to anaylze
cryptos = {
    'Bitcoin': 'BTC-USD',
    'Ethereum': 'ETH-USD',
    'Solana': 'SOL-USD',
    'Cardano': 'ADA-USD',
    'XRP': 'XRP-USD'
}

# Pull 1 year of daily price data
print("Fetching cryptocurrency data...")

data = {}
for name, ticker in cryptos.items():
    df = yf.download(ticker, period='1y', interval='1d', auto_adjust=True)
    data[name] = df
    print(f"  {name} -- {len(df)} days of data retrieved")

print("Data fetch complete!")

# Analyze each cryptocurrency
print("\nAnalyzing data...")

summary = []

for name, df in data.items():
    close = df['Close'].squeeze()

    current_price = close.iloc[-1]
    start_price = close.iloc[0]
    yearly_return = ((current_price - start_price) / start_price) * 100
    high_52w = close.max()
    low_52w = close.min()
    avg_price = close.mean()
    volatility = close.pct_change().std() * 100

    summary.append({
        'Cryptocurrency': name,
        'Current Price (USD)': round(current_price, 2),
        '52W High': round(high_52w, 2),
        '52W Low': round(low_52w, 2),
        'Avg Price (1Y)': round(avg_price, 2),
        '1Y Return (%)': round(yearly_return, 2),
        'Daily Volatility (%)': round(volatility, 2)
    })

# Convert to a DataFrame
summary_df = pd.DataFrame(summary)

print("\n--- Cryptocurrency Summary ---")
print(summary_df.to_string(index=False))

# Export results to Excel
print("\nExporting to Excel...")

output_file = 'crypto_analysis_results.xlsx'

with pd.ExcelWriter(output_file, engine="openpyxl") as writer:

    # Sheet 1 - Summary table
    summary_df.to_excel(writer, sheet_name='Summary', index=False)

    # Sheet 2 - Bitcoin price history
    data['Bitcoin'][['Close']].rename(columns={'Close': 'BTC Price (USD)'}).to_excel(
        writer, sheet_name='Bitcoin History')
    
    # Sheet 3 - All closing prices together
    all_closes = pd.DataFrame({
        name: data[name]['Close'].squeeze()
        for name in data
    })
    all_closes.to_excel(writer, sheet_name='All Prices')

print(f"Report saved to {output_file}")
print("\nDone!")