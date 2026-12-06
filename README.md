# CreditLens v2 - SME Credit Analysis (Streamlit)

Educational prototype for SME credit appraisal.

**Features**
- Multi-year inputs (1-5 years) in an editable table
- Excel/CSV upload to auto-fill (template included: `creditlens_template.xlsx`)
- Ratios with ratings: Current Ratio, Debt-to-Equity, Interest Coverage, DSCR
- Trend analysis across years
- MPBF: Tandon Method 1 & 2, Chore Method 3
- PDF credit appraisal report + CSV download

## Run locally
```
pip install -r requirements.txt
streamlit run app.py
```

## Update the live app
Replace `app.py` and `requirements.txt` in your GitHub repo (Add file -> Upload files -> Commit changes).
Streamlit Cloud redeploys automatically in a minute or two.
