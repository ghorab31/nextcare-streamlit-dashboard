# Nextcare Combined Streamlit Dashboard

This Streamlit app combines the dashboard logic discussed for the assessment:

1. **Claims Performance Overview**
   - Total Count Claims
   - Total Claim Value
   - Claims Per Member
   - Average Claim Value
   - UTR
   - Claims Comparison by UWY
   - Top Providers by Claim Value
   - Monthly Claims Trend

2. **Data Validity & Claim Value Distribution**
   - Dynamic metric selector
   - Mean, Median, Outlier %, Standard Deviation
   - Full distribution histogram
   - Normal distribution histogram
   - Outlier table using IQR boundaries

3. **Helpline Performance Overview**
   - Total Sessions
   - Abandonment Rate
   - Handled Calls
   - Abandoned Calls
   - Handle Rate
   - Avg Queue Time
   - Avg Talk Time
   - Sessions by Application Name
   - Queue Load by Total Sessions
   - Queue Load Trend by Hour
   - Avg Queue Time by Queue
   - Handled vs Abandoned by Queue

## Folder structure

```text
nextcare_streamlit_dashboard/
├── app.py
├── requirements.txt
├── README.md
├── .streamlit/
│   └── config.toml
├── assets/
│   └── nextcare_logo.png          # optional exact logo image
└── data/
    ├── claims/
    │   └── latest_claims.xlsx
    └── helpline/
        └── latest_helpline.xlsx
```

## Run locally

From inside the folder:

```bash
pip install -r requirements.txt
streamlit run app.py
```

## Update data

Open the **Data Upload & Refresh** page in the app, upload the new claims workbook and/or helpline workbook, then click:

```text
Save uploaded files and refresh dashboards
```

The app saves the uploaded files into the `data/` folder and all pages recalculate automatically.

## Expected claims workbook

The app is tailored to the assessment workbook sheet structure:

- `Table1` = claims details
- `Table2` = provider details
- `Table3` = member details
- `Table4` = policy details

Important columns used:

- `Claim_Number`
- `AdmissionDate`
- `Status`
- `Claim Type`
- `Emergency`
- `Policy_Category`
- `Product_Code`
- `Member_ID`
- `Provider_ID`
- `Claim Value AED`
- `ProviderType`

## Expected helpline workbook

The app is tailored to the Task 2 workbook sheet:

- `dataTable`

Important columns used:

- `Node ID - Session ID - Sequence Number`
- `Start Time`
- `End Time`
- `Contact\Disposition`
- `Application Name`
- `Queue Name`
- `Queue Time`
- `Talk Time`
- `Hold Time`
- `Work Time`

The app interprets Contact Disposition as:

- `1` = Abandoned
- `2` = Handled

The helpline time fields are converted from seconds to minutes by default. You can switch this off from the sidebar if the source file is confirmed to already be in minutes.
