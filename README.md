# Excel Human Bot

Fills Excel Online with a connected supply-chain data set at human typing speed (about 50 words a minute),
with a visible Windows-style pointer, plus a click-to-run control panel. Default run: 4 hours 45 minutes.

Sheets (all from one shared data set, so POs, SKUs, suppliers and dates agree): inventory status, purchase
orders, shipments, vendor scorecard, demand planning, logistics costs, goods received, customs clearance,
returns log, warehouse utilisation, and pie-chart analyses (spend, freight, stock, order pipeline, returns).
Every sheet has 50+ rows (default 70 to 120).

## Setup (Windows)
```
python -m venv .venv
.venv\Scripts\activate
python -m pip install -r requirements.txt
python excel_human_bot.py --login      # sign in to Microsoft once; the session is stored in ./chrome-profile
```

## Run
Double-click `start_panel.bat` (opens http://127.0.0.1:8765), or from a terminal:
```
python excel_human_bot.py --test       # one small table and one pie chart
python excel_human_bot.py --hours 4.75 --pointer-size 1.25
```

If a ribbon button is not found, run `python excel_human_bot.py --diagnose` and check `ribbon_names.txt`.

## Security
`chrome-profile/` contains your logged-in Microsoft session. It is git-ignored. Never commit or share it.
The panel listens on 127.0.0.1 only; to reach it from another machine start it with `--host 0.0.0.0 --password ...`
behind a VPN or tunnel.