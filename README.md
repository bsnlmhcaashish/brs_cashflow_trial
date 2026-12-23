# BRS & Cashflow Dashboard (Streamlit)

GitHub-ready Streamlit application that consolidates **18 BA worksheets** (`CIRCLE OFFICE` through `MTNL`) into a unified **CASHFLOW** consolidation view (both **Cashflow A2:W2** and **Ageing of Uncleared Cheques A59:U59** on the same page), plus a **BRS** tab and individual tabs for every BA.

## Repository Structure
```text
.
├── app.py                  # Main Streamlit dashboard (Consolidated + BRS + 18 BA tabs)
├── src/
│   └── data_loader.py      # Excel parser & BA consolidation engine
├── .streamlit/
│   └── config.toml         # Theme & upload settings
├── data/                   # Optional: place default monthly .xlsx here
└── requirements.txt        # Python dependencies
```

## Local Run
```bash
pip install -r requirements.txt
streamlit run app.py
```

## Deploy to Streamlit Community Cloud (from GitHub)
1. Push this folder to a new GitHub repository.
2. Go to https://share.streamlit.io and click **New app**.
3. Select your repository, branch (`main`), and main file path (`app.py`).
4. Click **Deploy**.
