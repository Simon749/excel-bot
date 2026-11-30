# Excel Human Bot

Fills Excel Online with a connected supply-chain data set (inventory, purchase orders, shipments,
supplier scorecard, demand planning, logistics costs, pie-chart analyses) at human speed, with a visible
on-screen pointer, plus a click-to-run control panel.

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
python excel_human_bot.py --hours 3
```

If a ribbon button is not found, run `python excel_human_bot.py --diagnose` and check `ribbon_names.txt`.

## Security
`chrome-profile/` contains your logged-in Microsoft session. It is git-ignored. Never commit or share it.
The panel listens on 127.0.0.1 only; to reach it from another machine start it with `--host 0.0.0.0 --password ...`
behind a VPN or tunnel.