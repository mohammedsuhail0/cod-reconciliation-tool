# COD & Payout Reconciliation Tool

A simple **Python + Streamlit + Excel** tool for matching **System COD Orders** against **Rider Cash Collections** in e-commerce and quick-commerce operations.

It automatically flags all 5 daily reconciliation issues:
1. **Short Payment** — rider deposited less than expected
2. **Excess Payment** — rider deposited more than expected
3. **Missing in Rider Sheet** — delivered order has no payout entry yet
4. **Missing in System** — rider submitted cash for an unknown Order ID
5. **Duplicate Entry** — same Order ID logged more than once in the rider sheet

Supervisors can filter by area/rider/issue, log resolution notes individually or in bulk (`Apply to all`), adjust the rounding tolerance (`₹`), and export a clean **4-tab Excel Reconciliation Report**.

> **Note:** Built-in datasets (`data/system_orders.csv` and `data/rider_collections.csv`) are **simulated Hyderabad practice data** — not real private company records.

---

## Files

```text
cod-reconciliation-tool/
├── app.py                   # Sidebar-navigated Streamlit web app
├── logic.py                 # Matching, duplicate detection, totals, rider summary
├── excel_report.py          # Styled 4-tab Excel report builder
├── generate_data.py         # Generates simulated system & rider sheets
├── .streamlit/config.toml   # Pinned light ops theme
├── data/
│   ├── system_orders.csv
│   └── rider_collections.csv
├── requirements.txt
└── README.md
```

---

## Run Locally

```bash
pip install -r requirements.txt
python generate_data.py
streamlit run app.py
```

---

## Deploy Free (Streamlit Community Cloud)

1. Open [share.streamlit.io](https://share.streamlit.io) and sign in with GitHub.
2. Click **Create app** → pick this repo, branch `main`, main file `app.py`.
3. Click **Deploy**.
