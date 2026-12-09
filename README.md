# AUTOLIV DC Management (v3)

Light-themed Delivery Challan & GST Invoice ERP connected directly to **Google Sheets** via Google Apps Script.

## What's New in Version 3
1. **Light, Airy Modern UI:** Clean daylight color palette (`#f4f7fb` background, crisp white surfaces, royal blue & sky accents) with smooth view transitions.
2. **Three Dedicated Menus:**
   - **1. Dashboard:** Live KPI cards, Dispatch Trend Bar Chart, Customer Distribution Pie Chart, and automatic Visual Data Insights text.
   - **2. DC Creation:** Matches your physical **Autoliv Delivery Challan (`CWC`)** layout with grouped `CGST / SGST / IGST (RATE | Amount)` columns, right-aligned totals table, and blank rows on printout.
   - **3. Records & SQL:** Filterable records table with role-based **Edit / Delete** permissions plus an interactive **SQL Query Console** (`SELECT`, `WHERE`, `GROUP BY`, `ORDER BY`).
3. **Unlocked Editable Addresses:** Default `FROM` and `TO` addresses prefill automatically, remain freely editable on every DC, and include a **Saved Customers** dropdown (`+ Save`).
4. **Google Sheets Database + Security:** Incremental sync (`Code.gs`), 5-attempt failed login lockout, and **Forgot Password / User ID** email recovery (`MailApp`).

## Setup Guide
1. Open a new **Google Sheet** -> **Extensions > Apps Script**.
2. Paste all of `Code.gs` and set your own `API_KEY` at line 6.
3. Click **Deploy > New deployment > Web app** (Execute as: **Me**, Who has access: **Anyone**). Copy the `/exec` URL.
4. Open `config.js`, paste the `/exec` URL into `SCRIPT_URL` and the matching `API_KEY`.
5. Host the folder (`index.html`, `config.js`, `cloud-db.js`) on Netlify Drop, GitHub Pages, or any static host.
