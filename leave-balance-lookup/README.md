# Employee Leave Balance Lookup

Streamlit app for employees to look up their own FY 2026 leave balance by Employee ID and submit a Confirm or Deny response.

## Project files

- `app.py` — Streamlit application
- `requirements.txt` — Python dependencies
- `leave_balance.xlsx` — **private source workbook; intentionally not stored in this public repository**
- `leave_responses.xlsx` — response workbook created automatically at runtime; intentionally ignored by Git

## Run locally

1. Keep the approved employee workbook in this folder as `leave_balance.xlsx`.
2. Install dependencies:

   ```bash
   python -m pip install -r requirements.txt
   ```

3. Start the app:

   ```bash
   streamlit run app.py
   ```

## Data and privacy

This repository is public. Employee source data and submitted employee comments must not be committed here. The `.gitignore` excludes both Excel workbooks.

The app currently stores responses in a local `leave_responses.xlsx` file. This is suitable only for a single local instance; cloud hosting with ephemeral storage can lose responses on restart, and multiple replicas can cause write conflicts. Before cloud deployment, configure durable, access-controlled storage (for example, an approved SharePoint/OneDrive location) and proper employee/admin authentication.

The current admin view uses Employee ID `5481` as a simple gate, not secure authentication. Do not expose the app publicly with real employee data until access control and storage are upgraded.
