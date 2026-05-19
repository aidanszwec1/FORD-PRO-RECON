/env python3
import streamlit as st
import pandas as pd
import tempfile
import os
import re
from typing import Optional, Tuple
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side

st.set_page_config(
    page_title="Ford Pro Reconciliation",
    page_icon="🚚",
    layout="wide"
)

# Ford Pro reconciliation functions (copied from ford_vin_reconciliation.py)

def infer_run_tag(combined_path: str, enrolled_path: str) -> Optional[str]:
    """Infer a run tag from file names for output naming."""
    for p in (os.path.basename(enrolled_path), os.path.basename(combined_path)):
        m = re.search(r'(?<!\d)(\d{4})(?!\d)', p)
        if m:
            return m.group(1)
    return None

def normalize_vin_column(df: pd.DataFrame, source_name: str) -> pd.DataFrame:
    """Ensure VIN column exists and standardize format (strip + uppercase)."""
    if 'VIN' not in df.columns:
        raise ValueError(f"Required column 'VIN' not found in {source_name}. Found columns: {list(df.columns)}")
    
    df = df.copy()
    df['VIN'] = df['VIN'].astype(str).str.strip().str.upper()
    df = df[df['VIN'].notna() & (df['VIN'] != '') & (df['VIN'] != 'NAN')]
    return df

def maybe_normalize_status_columns(df: pd.DataFrame) -> Tuple[pd.DataFrame, bool, bool]:
    """Strip STATUS and DAYS_IN_STATUS if present. Return (df, has_status, has_days_in_status)."""
    df = df.copy()
    has_status = 'STATUS' in df.columns
    has_days_in_status = 'DAYS_IN_STATUS' in df.columns
    if has_status:
        df['STATUS'] = df['STATUS'].astype(str).str.strip()
    if has_days_in_status:
        df['DAYS_IN_STATUS'] = df['DAYS_IN_STATUS'].astype(str).str.strip()
    return df, has_status, has_days_in_status

def export_missing_vins(combined_vins: pd.DataFrame, enrolled_vins: pd.DataFrame) -> Tuple[pd.DataFrame, int]:
    """Export VINs in combined not present in enrolled. Returns (missing_df, count)."""
    missing = combined_vins[~combined_vins['VIN'].isin(enrolled_vins['VIN'])]
    return missing, len(missing)

def export_matched_with_status(combined_vins: pd.DataFrame, enrolled: pd.DataFrame, has_status: bool, has_days_in_status: bool) -> Tuple[pd.DataFrame, int]:
    """Export matched VINs with STATUS and DAYS_IN_STATUS if available."""
    merge_cols = ['VIN']
    if has_status:
        merge_cols.append('STATUS')
    if has_days_in_status:
        merge_cols.append('DAYS_IN_STATUS')
    
    if len(merge_cols) == 1:
        # No extra columns to bring in, just return matched VINs
        matched_vins = combined_vins[combined_vins['VIN'].isin(enrolled['VIN'])][['VIN']].drop_duplicates()
        return matched_vins, len(matched_vins)
    
    # Deduplicate by VIN to avoid multiple values per VIN (keep first occurrence)
    dedup_enrolled = enrolled.drop_duplicates(subset=['VIN'], keep='first')
    matched = pd.merge(
        combined_vins[['VIN']].drop_duplicates(),
        dedup_enrolled[merge_cols],
        on='VIN',
        how='inner'
    )
    return matched, len(matched)

def _style_headers(ws):
    """Apply header styling to Excel worksheet."""
    header_fill = PatternFill(start_color="4F81BD", end_color="4F81BD", fill_type="solid")
    header_font = Font(color="FFFFFF", bold=True)
    align_center = Alignment(horizontal="center", vertical="center")
    thin = Side(border_style="thin", color="D9D9D9")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    for cell in ws[1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = align_center
        cell.border = border

def _autofit_columns(ws):
    """Auto-fit column widths in Excel worksheet."""
    widths = {}
    for row in ws.iter_rows(values_only=True):
        for i, val in enumerate(row, start=1):
            val_str = "" if val is None else str(val)
            widths[i] = max(widths.get(i, 0), len(val_str))
    for i, w in widths.items():
        ws.column_dimensions[chr(64 + i)].width = min(max(w + 2, 12), 60)

def run_ford_reconciliation(combined_csv: str, enrolled_csv: str, output_xlsx: str):
    """Run Ford Pro reconciliation and generate Excel output."""
    # Read and validate files
    combined_df = pd.read_csv(combined_csv, dtype=str)
    enrolled_df = pd.read_csv(enrolled_csv, dtype=str)
    
    # Normalize VIN columns
    combined_df = normalize_vin_column(combined_df, "Combined Invoice CSV")
    enrolled_df = normalize_vin_column(enrolled_df, "Current Enrolled CSV")
    enrolled_df, has_status, has_days_in_status = maybe_normalize_status_columns(enrolled_df)
    
    # Generate reconciliation results
    missing_df, missing_count = export_missing_vins(combined_df, enrolled_df)
    matched_df, matched_count = export_matched_with_status(combined_df, enrolled_df, has_status, has_days_in_status)
    
    # Create summary
    summary_data = [
        ["Total VINs in Combined Invoice", len(combined_df)],
        ["Total VINs in Current Enrolled", len(enrolled_df)],
        ["Missing VINs (in invoice, not enrolled)", missing_count],
        ["Matched VINs", matched_count],
    ]
    
    summary_df = pd.DataFrame(summary_data, columns=["Metric", "Value"])
    
    # Write to Excel with multiple sheets
    os.makedirs(os.path.dirname(output_xlsx) or ".", exist_ok=True)
    
    with pd.ExcelWriter(output_xlsx, engine="openpyxl") as writer:
        summary_df.to_excel(writer, index=False, sheet_name="Summary")
        missing_df.to_excel(writer, index=False, sheet_name="Missing_Ford_VINs")
        
        if not matched_df.empty:
            matched_df.to_excel(writer, index=False, sheet_name="Matched_VINs")
        
        # Apply styling
        wb = writer.book
        for sheet_name in wb.sheetnames:
            ws = wb[sheet_name]
            _style_headers(ws)
            _autofit_columns(ws)
            ws.freeze_panes = "A2"
    
    return summary_df

# Streamlit UI
st.title("🚚 Ford Pro Invoice Reconciliation")
st.markdown("Upload the combined invoice CSV and current enrolled CSV, then run the reconciliation to find missing VINs.")

# Create two columns for file uploads
col1, col2 = st.columns(2)

with col1:
    st.subheader("Combined Invoice Data (CSV)")
    combined_file = st.file_uploader(
        "Upload Combined Invoice CSV file",
        type=['csv'],
        help="Expected format: CSV with VIN column (combined Canada and USA invoices)",
        key="combined"
    )
    if combined_file:
        st.success(f"✅ {combined_file.name} uploaded ({combined_file.size} bytes)")

with col2:
    st.subheader("Current Enrolled Data (CSV)")
    enrolled_file = st.file_uploader(
        "Upload Current Enrolled CSV file", 
        type=['csv'],
        help="Expected format: CSV with VIN column (and optional STATUS, DAYS_IN_STATUS columns)",
        key="enrolled"
    )
    if enrolled_file:
        st.success(f"✅ {enrolled_file.name} uploaded ({enrolled_file.size} bytes)")

# Run reconciliation button
if st.button("🔄 Run Reconciliation", type="primary", use_container_width=True):
    if not combined_file or not enrolled_file:
        st.error("❌ Please upload both files before running the reconciliation.")
    else:
        with st.spinner("Running reconciliation..."):
            try:
                # Create temporary files
                with tempfile.TemporaryDirectory() as temp_dir:
                    # Save uploaded files to temporary directory
                    combined_path = os.path.join(temp_dir, "combined_invoice.csv")
                    enrolled_path = os.path.join(temp_dir, "current_enrolled.csv")
                    output_path = os.path.join(temp_dir, "FORD_PRO_RECON_OUTPUT.xlsx")
                    
                    # Write uploaded files
                    with open(combined_path, "wb") as f:
                        f.write(combined_file.getbuffer())
                    
                    with open(enrolled_path, "wb") as f:
                        f.write(enrolled_file.getbuffer())
                    
                    # Run the reconciliation
                    summary_df = run_ford_reconciliation(combined_path, enrolled_path, output_path)
                    
                    # Read the output file for download
                    with open(output_path, "rb") as f:
                        output_data = f.read()
                    
                    # Display success message and download button
                    st.success("✅ Reconciliation completed successfully!")
                    
                    # Create download button
                    st.download_button(
                        label="📥 Download Reconciliation Results",
                        data=output_data,
                        file_name=f"FORD_PRO_RECON_{pd.Timestamp.now().strftime('%Y%m%d_%H%M%S')}.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        use_container_width=True
                    )
                    
                    # Show preview of results
                    st.subheader("📊 Reconciliation Summary")
                    
                    # Display metrics in columns
                    metrics_col1, metrics_col2 = st.columns(2)
                    
                    for idx, row in summary_df.iterrows():
                        metric_name = row['Metric']
                        metric_value = row['Value']
                        
                        if idx % 2 == 0:
                            with metrics_col1:
                                st.metric(metric_name, metric_value)
                        else:
                            with metrics_col2:
                                st.metric(metric_name, metric_value)
                    
                    # Show the summary table
                    st.dataframe(summary_df, use_container_width=True)
                    
            except Exception as e:
                st.error(f"❌ Error during reconciliation: {str(e)}")
                st.error("Please check that your files are in the correct format and try again.")

# Instructions section
with st.expander("📋 Instructions", expanded=False):
    st.markdown("""
    ### How to use this tool:
    
    1. **Combined Invoice Data (CSV)**: Upload your combined invoice CSV file containing VINs from Canada and USA invoices
    2. **Current Enrolled Data (CSV)**: Upload the current enrolled CSV file with VINs from your database
    3. Click **Run Reconciliation** to process the files
    4. Download the results Excel file when processing is complete
    
    ### Monthly Workflow:
    1. **Download Canada and USA invoices** from your sources
    2. **Combine them** into a single CSV file with a VIN column
    3. **Query your database** for all currently enrolled VINs and export as CSV
    4. **Upload both files** to this tool and run reconciliation
    
    ### Output file contains:
    - **Summary**: Overall reconciliation metrics
    - **Missing_Ford_VINs**: VINs found in invoices but not in enrollment database
    - **Matched_VINs**: VINs that match between datasets (with STATUS and DAYS_IN_STATUS if available)
    
    ### File format requirements:
    - **Combined Invoice CSV**: Must contain 'VIN' column
    - **Current Enrolled CSV**: Must contain 'VIN' column (STATUS and DAYS_IN_STATUS columns are optional)
    
    ### Example SQL for enrolled data:
    ```sql
    SELECT * 
    FROM DEALERWARE_DB.SILVERCAR.TELEMATIC_VEHICLES_HISTORY
    WHERE TELEMATICS_PROVIDER = 'motorq'
    ```
    """)

# Footer
st.markdown("---")
st.markdown("*Ford Pro Invoice Reconciliation Tool - Monthly reconciliation between invoices and enrollment database*")

