![CryptoAlgo: practice Bitcoin trades on live prices, logged to Excel](docs/readme/banner.png)

A Python script that watches the live Bitcoin price on Binance and makes pretend trades, logging each one to Excel.
**It never places a real order.** I wrote it at school in 2022 and no longer work on it.

## What it does

- **Watches the price.** It fetches BTC/USDT about once a second.
- **Buys on a dip.** When the price falls by your threshold since the last trade, it "buys" a fixed amount.
- **Sells on a rise.** When the price climbs by the threshold, it "sells" the same amount. It always keeps the last lot.
- **Logs to Excel.** Each trade becomes a row, with cash, coins held and total value. A sound plays too.
- **Changes while running.** Edit the threshold (`J5`) or the trade size (`J8`) in the sheet and the script picks it up.

## Getting started

You need Python 3 and Microsoft Excel.

```bash
pip3 install xlwings playsound requests
```

1. Create `key.txt` with any two lines of text. The script reads an API key and secret from it, but fetching prices needs neither, so don't put real ones there.
2. In `main.py`, uncomment the `add_to_excel` function near the top. It was left commented out, and the script stops without it.
3. Open `cryptoalgo_log.xlsx` and fill in `J5` (threshold, in USDT) and `J8` (coins per trade).
4. Run `python3 main.py` and enter the threshold, the starting money and the coins per trade.

The price and the pretend portfolio then update in the sheet every second.

## Files

- `main.py`: the trading rule and the Excel log.
- `b.py`: a small Binance client. It has functions for real orders, but `main.py` only uses `set()` and `prices()`.
