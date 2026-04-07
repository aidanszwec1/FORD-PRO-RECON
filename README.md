# Ford Pro Invoice Reconciliation Tool

A Streamlit web application for reconciling Ford Pro invoice data with enrollment database records.

## 🚀 Quick Start

### Local Development
```bash
pip install -r requirements.txt
streamlit run app.py
```

### Streamlit Cloud Deployment
1. Push this repository to GitHub
2. Go to [share.streamlit.io](https://share.streamlit.io)
3. Deploy with:
   - Repository: `YOUR_USERNAME/FORD-PRO-RECON`
   - Branch: `main`
   - Main file path: `app.py`

## 📊 Features

- **Drag & Drop Interface**: Easy file uploads for monthly reconciliation
- **Automated VIN Comparison**: Identifies VINs in invoices missing from enrollment database
- **Excel Output**: Formatted results with multiple sheets
- **Real-time Summary**: Key metrics displayed immediately

## 📁 File Requirements

- **Combined Invoice CSV**: Combined Canada and USA invoices with VIN column
- **Current Enrolled CSV**: Database export with VIN column (DAYS_ENROLLED optional)

## 🔧 Output Sheets

- **Summary**: Overall reconciliation metrics
- **Missing_Ford_VINs**: VINs found in invoices but not in enrollment database
- **Matched_VINs_with_Days**: VINs that match between datasets (if DAYS_ENROLLED exists)

## 📅 Monthly Workflow

1. **Download invoices** from Canada and USA sources
2. **Combine into single CSV** with VIN column
3. **Export enrolled VINs** from database
4. **Upload both files** to this tool
5. **Download reconciliation results**

## 💾 Database Query Example

```sql
SELECT * 
FROM DEALERWARE_DB.SILVERCAR.TELEMATIC_VEHICLES_HISTORY
WHERE TELEMATICS_PROVIDER = 'motorq'
```
