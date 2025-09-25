# Shaver Shop → AMS Order Template Converter

This is a Streamlit app to automate converting monthly **Shaver Shop Invoice Orders** into the **AMS Order Template**.

## Features
- Upload **Invoice** + **Store Listing** to generate the AMS template.
- (Optional) Upload an existing **AMS template** to auto-extract target column order.
- (Optional) Upload **Stock Report** to validate SKUs and on-hand quantities.
- Smart column detection + sidebar overrides for Invoice, Store Listing, and Stock Report.
- **Validation checks**:
  - 🔴 Blockers: Unknown store codes, Missing Ship-To fields
  - ⚠️ Warnings: Missing SKUs in Stock Report, Ordered qty > On-hand
- Download AMS Excel with Diagnostics sheet.
- Download validation CSVs (unknown stores, missing addresses, missing SKUs, qty mismatches).

## Deployment

### Run locally
```bash
git clone https://github.com/<your-username>/shavershop-ams-converter.git
cd shavershop-ams-converter
python -m venv .venv
# Windows: .venv\Scripts\activate
# Mac/Linux: source .venv/bin/activate
pip install -r requirements.txt
streamlit run app.py
```

### Deploy on Streamlit Community Cloud
1. Create a new GitHub repo, upload the files:
   - `app.py`
   - `requirements.txt`
   - `runtime.txt`
   - `mapping.yaml`
   - `README.md`
2. Go to https://streamlit.io/cloud → New app.
3. Select your repo and branch, set **main file** to `app.py`, click **Deploy**.

## Usage
1. Upload the monthly **Invoice** and **Store Listing**.
2. Optionally upload:
   - AMS template (to extract correct column order).
   - Stock Report (for SKU / on-hand checks).
3. Adjust column overrides or aliases if needed.
4. Click **Generate AMS Template**.
5. Fix any critical errors (unknown stores / missing ship-to).
6. Download the AMS Excel file.
