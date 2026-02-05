import streamlit as st
import pandas as pd
import io
import zipfile
import warnings

# Suppress warnings
warnings.filterwarnings("ignore")

# --- PAGE CONFIGURATION ---
st.set_page_config(page_title="Audit Tool", layout="wide")

# ==========================================
# 0. SECURITY (Project Password Only)
# ==========================================
# Layer 1 (Email Access) is handled by Streamlit Cloud Settings.
# This code handles Layer 2 (Data Protection).

def check_password():
    """Checks the shared password stored in secrets."""
    def password_entered():
        if st.session_state["password"] == st.secrets["password"]:
            st.session_state["password_correct"] = True
            del st.session_state["password"]
        else:
            st.session_state["password_correct"] = False

    if "password_correct" not in st.session_state:
        st.header("🔒 Project Access")
        st.text_input("Please enter the project password", type="password", on_change=password_entered, key="password")
        return False
    elif not st.session_state["password_correct"]:
        st.header("🔒 Project Access")
        st.text_input("Please enter the project password", type="password", on_change=password_entered, key="password")
        st.error("😕 Password incorrect")
        return False
    else:
        return True

if not check_password():
    st.stop()

# ==========================================
# APP LOGIC STARTS HERE
# ==========================================

st.title("📊 Zoho vs Location Reconciliation Tool")
st.markdown("""
**New Feature:** "Missing in Zoho" reports are now fully formatted for import with:
* **Status:** Draft | **Exchange Rate:** 1 | **Taxes:** 0
* **Smart GST Treatment:** 'business_sez' if tax is 0, else 'business_gst'.
* **Reporting Tags:** Automatically added for SubLocation, Location, and Department.
""")

# ==========================================
# 1. HELPER FUNCTIONS & MAPPING
# ==========================================

# --- SERIES MAPPING LOGIC ---
SERIES_MAP = {
    'KGLKC': {'SubLocation': 'MHNSH-D03-KCT 1 (VIVEK YARD)', 'Location': 'MHNSH - Nhava Shava'},
    'KGLKY': {'SubLocation': 'MHNSH-D05-KCD-1 REEFER',       'Location': 'MHNSH - Nhava Shava'},
    'KGLVL': {'SubLocation': 'MHNSH-D01-VIRGO YARD',         'Location': 'MHNSH - Nhava Shava'},
    'KGNSA': {'SubLocation': 'MHNSH-D04-KCD-ONE DEPOT',      'Location': 'MHNSH - Nhava Shava'},
    'KGLGH': {'SubLocation': 'GJHAZ-D02-KCD (HAZIRA DEPOT)', 'Location': 'GJHAZ - Hazira'},
    'KGLMD': {'SubLocation': 'GJMUN-D01-KCD 1 (MUNDRA)',     'Location': 'GJMUN - Mundra'},
    'KGMUN': {'SubLocation': 'GJMUN-D02-KCD - 2 - ONE- MUNDRA', 'Location': 'GJMUN - Mundra'},
    'KGMBK': {'SubLocation': 'GJMUN-D03-KCD - 3 - MBK LOGISTIX', 'Location': 'GJMUN - Mundra'},
    'KGLVD': {'SubLocation': 'MHNSH-D02-VICTORY',            'Location': 'MHNSH - Nhava Shava'}
}

def get_location_details(invoice_no):
    """Returns (SubLocation, Location, Department) based on Invoice Series."""
    if pd.isna(invoice_no): return None, None, "MNR and Yard Operations"
    
    series = str(invoice_no).strip().upper()[:5] # Take first 5 chars
    
    # Default Department
    dept = "MNR and Yard Operations"
    
    if series in SERIES_MAP:
        return SERIES_MAP[series]['SubLocation'], SERIES_MAP[series]['Location'], dept
    else:
        return None, None, dept

def get_branch_and_customer(main_location, igst, cgst, sgst):
    """
    Determines Branch and Customer Name based on logic:
    1. Branch based on Location Prefix (GJ or MH).
    2. Customer based on Branch + Tax Type.
    """
    branch = ""
    customer_name = ""
    
    # 1. Determine Branch
    if pd.isna(main_location):
        branch = "Unknown"
    elif str(main_location).startswith("GJ"):
        branch = "KEAVY GUJARAT"
    elif str(main_location).startswith("MH"):
        branch = "Head Office"
    else:
        branch = "Head Office" # Default fallback

    # 2. Determine Customer Name
    has_igst = igst > 0
    has_local_tax = (cgst > 0) or (sgst > 0)
    
    if branch == "KEAVY GUJARAT":
        if has_igst:
            customer_name = "Yard Inter State – gj"
        else:
            customer_name = "Yard Intra State - gj"
            
    elif branch == "Head Office":
        if has_igst:
            customer_name = "Yard Inter State – MH"
        else:
            customer_name = "Yard Intra State – MH"

    return branch, customer_name

def clean_currency(val):
    try:
        if pd.isna(val) or str(val).strip() == '': return 0.0
        clean_str = str(val).replace(',', '').strip()
        return float(clean_str)
    except: return 0.0

def get_fiscal_year(date_obj):
    if pd.isna(date_obj): return 'Unknown'
    try:
        year = date_obj.year
        month = date_obj.month
        return f"{year}-{str(year+1)[-2:]}" if month >= 4 else f"{year-1}-{str(year)[-2:]}"
    except: return 'Unknown'

def safe_parse_date(date_str):
    if pd.isna(date_str) or str(date_str).strip() == '': return pd.NaT
    date_str = str(date_str).strip()
    for fmt in ['%Y-%m-%d', '%d-%m-%Y', '%d/%m/%Y', '%m/%d/%Y', '%d-%b-%Y']:
        try: return pd.to_datetime(date_str, format=fmt)
        except: continue
    return pd.NaT

def find_header_row(file_obj, file_type):
    keywords = ['invoice no', 'invoice number', 'inv no', 'document no']
    try:
        if file_type == 'csv':
            preview_df = pd.read_csv(file_obj, header=None, nrows=25, dtype=str)
        else:
            preview_df = pd.read_excel(file_obj, header=None, nrows=25, dtype=str)
        
        for idx, row in preview_df.iterrows():
            row_text = " ".join([str(x).lower() for x in row.values])
            if any(k in row_text for k in keywords):
                return idx
    except: return 0
    return 0

# ==========================================
# 2. FILE UPLOAD SECTION
# ==========================================
col1, col2 = st.columns(2)
with col1:
    st.subheader("1. Zoho Data")
    zoho_files = st.file_uploader("Upload Zoho CSVs", type=['csv'], accept_multiple_files=True, key="z")

with col2:
    st.subheader("2. Location Data")
    loc_files = st.file_uploader("Upload Location Files (Excel/CSV)", type=['xlsx', 'xls', 'csv'], accept_multiple_files=True, key="l")

# ==========================================
# 3. PROCESSING LOGIC
# ==========================================
if zoho_files and loc_files:
    
    # --- STEP A: PRE-PROCESS ZOHO ---
    zoho_dfs = []
    
    # Zoho Column Mapping
    Z_MAP = {
        'inv': 'Invoice Number',
        'date': 'Invoice Date',
        'net': 'Item Total',
        'cgst': 'CGST',
        'sgst': 'SGST',
        'igst': 'IGST'
    }

    try:
        zoho_template_columns = []
        
        for i, f in enumerate(zoho_files):
            f.seek(0)
            df = pd.read_csv(f, dtype=str, low_memory=False)
            if i == 0:
                zoho_template_columns = list(df.columns)
            zoho_dfs.append(df)
        
        if zoho_dfs:
            master_zoho = pd.concat(zoho_dfs, ignore_index=True)
            master_zoho['Parsed_Date'] = master_zoho[Z_MAP['date']].apply(safe_parse_date)
            master_zoho['Fiscal_Year'] = master_zoho['Parsed_Date'].apply(get_fiscal_year)
            
            # --- FISCAL YEAR DROPDOWN ---
            available_years = sorted([x for x in master_zoho['Fiscal_Year'].unique() if x != 'Unknown'])
            
            st.divider()
            c_fy, c_btn = st.columns([1, 2])
            with c_fy:
                default_idx = len(available_years) - 1 if available_years else 0
                target_fy = st.selectbox("Select Fiscal Year to Audit:", available_years, index=default_idx)
            
            with c_btn:
                st.write("") 
                st.write("") 
                run_pressed = st.button("🚀 Run Reconciliation for " + str(target_fy), type="primary")

            if run_pressed:
                with st.spinner("Processing Data..."):
                    
                    # ------------------------------------------------
                    # B. FILTER ZOHO (Date & Void)
                    # ------------------------------------------------
                    zoho_fy = master_zoho[master_zoho['Fiscal_Year'] == target_fy].copy()
                    zoho_fy = zoho_fy.dropna(subset=[Z_MAP['inv']])
                    
                    void_invoices_set = set()
                    if 'Invoice Status' in zoho_fy.columns:
                        void_mask = zoho_fy['Invoice Status'].astype(str).str.lower().isin(['void', 'draft'])
                        raw_void_ids = zoho_fy.loc[void_mask, Z_MAP['inv']].unique()
                        void_invoices_set = {str(x).strip().upper() for x in raw_void_ids}
                        zoho_fy = zoho_fy[~void_mask]

                    numeric_cols = [Z_MAP['net'], Z_MAP['cgst'], Z_MAP['sgst'], Z_MAP['igst']]
                    for col in numeric_cols:
                        if col in zoho_fy.columns:
                            zoho_fy[col] = zoho_fy[col].apply(clean_currency)
                        else:
                            zoho_fy[col] = 0.0

                    zoho_grouped = zoho_fy.groupby(Z_MAP['inv']).agg({
                        'Parsed_Date': 'first',
                        Z_MAP['net']: 'sum',
                        Z_MAP['cgst']: 'sum',
                        Z_MAP['sgst']: 'sum',
                        Z_MAP['igst']: 'sum'
                    }).reset_index()

                    zoho_grouped['Z_Grand_Total'] = (
                        zoho_grouped[Z_MAP['net']] + 
                        zoho_grouped[Z_MAP['cgst']] + 
                        zoho_grouped[Z_MAP['sgst']] + 
                        zoho_grouped[Z_MAP['igst']]
                    )
                    
                    zoho_grouped.rename(columns={
                        Z_MAP['inv']: 'Invoice_No',
                        Z_MAP['net']: 'Z_Net',
                        Z_MAP['cgst']: 'Z_CGST',
                        Z_MAP['sgst']: 'Z_SGST',
                        Z_MAP['igst']: 'Z_IGST'
                    }, inplace=True)

                    # ------------------------------------------------
                    # C. PROCESS LOCATION FILES
                    # ------------------------------------------------
                    loc_dfs = []
                    L_MAP_CANDIDATES = {
                        'inv': ['Invoice No.', 'Invoice No', 'Inv No'],
                        'date': ['Invoice Date', 'Date'],
                        'net': ['Net Total', 'Net Amount', 'Taxable Value'],
                        'cgst': ['CGST'],
                        'sgst': ['SGST'],
                        'igst': ['IGST'],
                        'total': ['Grand Total', 'Total Amount', 'Invoice Amount'],
                        'gstin': ['GST Identification Number', 'GSTIN', 'GST No', 'GST No.']
                    }

                    for f in loc_files:
                        try:
                            ftype = 'csv' if f.name.endswith('.csv') else 'excel'
                            f.seek(0)
                            header_idx = find_header_row(f, ftype)
                            f.seek(0)
                            
                            if ftype == 'csv':
                                df = pd.read_csv(f, skiprows=header_idx, dtype=str)
                            else:
                                df = pd.read_excel(f, skiprows=header_idx, dtype=str)
                            
                            df['Source_File'] = f.name
                            loc_dfs.append(df)
                        except: pass

                    if not loc_dfs:
                        st.error("No valid Location files found.")
                        st.stop()
                        
                    master_loc = pd.concat(loc_dfs, ignore_index=True)

                    # Find Columns
                    l_cols = {}
                    for key, candidates in L_MAP_CANDIDATES.items():
                        found = next((c for c in master_loc.columns if c in candidates), None)
                        if not found:
                            found = next((c for c in master_loc.columns if key in c.lower()), None)
                        l_cols[key] = found

                    if not l_cols['inv'] or not l_cols['total']:
                        st.error(f"Missing essential headers in Location files. Found: {list(master_loc.columns)}")
                        st.stop()
                    
                    # Filter Void from Location
                    master_loc['Temp_Match_Key'] = master_loc[l_cols['inv']].astype(str).str.strip().str.upper()
                    master_loc = master_loc[~master_loc['Temp_Match_Key'].isin(void_invoices_set)]
                    
                    # Clean Numerics
                    val_cols = ['net', 'cgst', 'sgst', 'igst', 'total']
                    for k in val_cols:
                        col_name = l_cols.get(k)
                        clean_col_name = f"Clean_{k}"
                        if col_name:
                            master_loc[clean_col_name] = master_loc[col_name].apply(clean_currency)
                        else:
                            master_loc[clean_col_name] = 0.0
                    
                    # Aggregation
                    agg_dict = {
                        'Clean_net': 'sum',
                        'Clean_cgst': 'sum',
                        'Clean_sgst': 'sum',
                        'Clean_igst': 'sum',
                        'Clean_total': 'sum',
                        'Source_File': 'first',
                        l_cols['date']: 'first'
                    }
                    if l_cols['gstin']:
                         agg_dict[l_cols['gstin']] = 'first' # Extract GSTIN

                    loc_grouped = master_loc.groupby(l_cols['inv']).agg(agg_dict).reset_index()

                    loc_grouped.rename(columns={
                        l_cols['inv']: 'Invoice_No',
                        'Clean_net': 'L_Net',
                        'Clean_cgst': 'L_CGST',
                        'Clean_sgst': 'L_SGST',
                        'Clean_igst': 'L_IGST',
                        'Clean_total': 'L_Grand_Total',
                        l_cols['date']: 'Original_Date_Str'
                    }, inplace=True)
                    
                    if l_cols['gstin']:
                        loc_grouped['L_GSTIN'] = loc_grouped[l_cols['gstin']]
                    else:
                        loc_grouped['L_GSTIN'] = ""

                    # ------------------------------------------------
                    # D. RECONCILIATION
                    # ------------------------------------------------
                    zoho_grouped['Match_Key'] = zoho_grouped['Invoice_No'].astype(str).str.strip().str.upper()
                    loc_grouped['Match_Key'] = loc_grouped['Invoice_No'].astype(str).str.strip().str.upper()

                    merged = pd.merge(zoho_grouped, loc_grouped, on='Match_Key', how='outer', suffixes=('_z', '_l'), indicator=True)

                    missing_in_zoho = merged[merged['_merge'] == 'right_only'].copy()
                    missing_in_loc = merged[merged['_merge'] == 'left_only'].copy()
                    matched = merged[merged['_merge'] == 'both'].copy()

                    # Series Filter for Missing in Loc
                    valid_prefixes = set(loc_grouped['Match_Key'].astype(str).str[:5].unique())
                    if not missing_in_loc.empty:
                        missing_in_loc['Prefix'] = missing_in_loc['Match_Key'].astype(str).str[:5]
                        missing_in_loc = missing_in_loc[missing_in_loc['Prefix'].isin(valid_prefixes)]
                        missing_in_loc.drop(columns=['Prefix'], inplace=True)

                    # Mismatches
                    def check_diff(row):
                        d_net = abs(row['Z_Net'] - row['L_Net'])
                        d_cgst = abs(row['Z_CGST'] - row['L_CGST'])
                        d_sgst = abs(row['Z_SGST'] - row['L_SGST'])
                        d_igst = abs(row['Z_IGST'] - row['L_IGST'])
                        d_total = abs(row['Z_Grand_Total'] - row['L_Grand_Total'])
                        return (d_net > 1.0) or (d_cgst > 1.0) or (d_sgst > 1.0) or (d_igst > 1.0) or (d_total > 1.0)

                    matched['Has_Mismatch'] = matched.apply(check_diff, axis=1)
                    mismatches = matched[matched['Has_Mismatch']].copy()
                    
                    if not mismatches.empty:
                        mismatches['Diff_Net'] = mismatches['Z_Net'] - mismatches['L_Net']
                        mismatches['Diff_Total'] = mismatches['Z_Grand_Total'] - mismatches['L_Grand_Total']

                    # ------------------------------------------------
                    # E. GENERATE IMPORT-READY ZOHO FILE
                    # ------------------------------------------------
                    import_ready_df = pd.DataFrame()
                    if not missing_in_zoho.empty:
                        # Init with original columns
                        import_ready_df = pd.DataFrame(columns=zoho_template_columns)
                        
                        rows = []
                        for _, row in missing_in_zoho.iterrows():
                            # 1. Location & Logic
                            sub_loc, main_loc, dept = get_location_details(row['Invoice_No_l'])
                            
                            # 2. Branch & Customer Logic
                            branch_val, customer_val = get_branch_and_customer(
                                main_loc, row['L_IGST'], row['L_CGST'], row['L_SGST']
                            )
                            
                            # 3. Calculate Taxes for Logic
                            total_tax = row['L_IGST'] + row['L_CGST'] + row['L_SGST']
                            gst_treatment = 'business_sez' if total_tax == 0 else 'business_gst'

                            new_row = {col: "" for col in zoho_template_columns}
                            
                            # 4. Map Fields
                            inv_col = next((c for c in zoho_template_columns if 'Invoice Number' in c), 'Invoice Number')
                            date_col = next((c for c in zoho_template_columns if 'Invoice Date' in c), 'Invoice Date')
                            
                            # FIX: Explicitly exclude 'Exchange Rate' when looking for Rate/Price
                            rate_col = next((c for c in zoho_template_columns if ('Item Price' in c or 'Item Rate' in c or 'Item Total' in c) and 'Exchange' not in c), 'Item Price')
                            
                            # Fixed / Logic Mappings
                            new_row[inv_col] = row['Invoice_No_l']
                            new_row[date_col] = row['Original_Date_Str']
                            
                            # --- HARDCODED UPDATES ---
                            new_row['Invoice Status'] = 'Draft'
                            new_row['Exchange Rate'] = '1'
                            new_row['CGST'] = 0
                            new_row['SGST'] = 0
                            new_row['IGST'] = 0
                            
                            new_row['Branch Name'] = branch_val
                            new_row['Customer Name'] = customer_val
                            new_row['HSN/SAC'] = '996711'
                            new_row['Item Name'] = 'Yard Income'
                            new_row['Account'] = 'Income from Empty Yard'
                            new_row['Currency Code'] = 'INR'
                            new_row['GST Treatment'] = gst_treatment
                            
                            # Financials (Aggregated as one line item) - Net Amount goes to Rate/Price
                            new_row[rate_col] = row['L_Net'] 
                            
                            # GSTIN from Location file
                            gstin_col = next((c for c in zoho_template_columns if 'GSTIN' in c or 'GST Identification' in c), 'GST Identification Number (GSTIN)')
                            new_row[gstin_col] = row['L_GSTIN']

                            # Extra Logic Fields
                            new_row['SubLocation'] = sub_loc
                            new_row['Location'] = main_loc
                            new_row['Department'] = dept
                            
                            # --- REPORTING TAGS ---
                            new_row['reporting tag_sublocation'] = sub_loc
                            new_row['reporting tag_location'] = main_loc
                            new_row['reporting tag_department'] = dept
                                
                            rows.append(new_row)
                        
                        import_ready_df = pd.DataFrame(rows)
                        
                        # Ensure all columns exist
                        req_cols = ['Branch Name', 'Customer Name', 'HSN/SAC', 'Item Name', 'Account', 'GST Identification Number (GSTIN)', 
                                    'SubLocation', 'Location', 'Department', 'reporting tag_sublocation', 'reporting tag_location', 'reporting tag_department']
                        for c in req_cols:
                            if c not in import_ready_df.columns:
                                import_ready_df[c] = ""
                                for i, r in enumerate(rows):
                                    import_ready_df.at[i, c] = r.get(c, "")
                        
                        # --- REMOVE UNWANTED COLUMNS ---
                        drop_cols = ['Place of Supply', 'Invoice Type', 'Reverse Charge Tax Name', 'Item Desc', 'Subject']
                        # Filter to only drop columns that actually exist in the dataframe
                        cols_to_drop = [c for c in drop_cols if c in import_ready_df.columns]
                        if cols_to_drop:
                            import_ready_df.drop(columns=cols_to_drop, inplace=True)

                    # ------------------------------------------------
                    # F. DISPLAY & DOWNLOAD
                    # ------------------------------------------------
                    st.success("Analysis Complete!")
                    m1, m2, m3 = st.columns(3)
                    m1.metric("Missing in Zoho", len(missing_in_zoho))
                    m2.metric("Missing in Location", len(missing_in_loc))
                    m3.metric("Value Mismatches", len(mismatches))

                    zip_buffer = io.BytesIO()
                    with zipfile.ZipFile(zip_buffer, "w") as zf:
                        
                        if not import_ready_df.empty:
                            s_buf = io.StringIO()
                            import_ready_df.to_csv(s_buf, index=False)
                            zf.writestr("1_Missing_In_Zoho_IMPORT_READY.csv", s_buf.getvalue())
                        elif not missing_in_zoho.empty:
                            s_buf = io.StringIO()
                            missing_in_zoho.to_csv(s_buf, index=False)
                            zf.writestr("1_Missing_In_Zoho_Raw.csv", s_buf.getvalue())
                        
                        if not missing_in_loc.empty:
                            s_buf = io.StringIO()
                            missing_in_loc.to_csv(s_buf, index=False)
                            zf.writestr("2_Missing_In_Location.csv", s_buf.getvalue())
                            
                        if not mismatches.empty:
                            s_buf = io.StringIO()
                            mismatches.to_csv(s_buf, index=False)
                            zf.writestr("3_Value_Mismatches.csv", s_buf.getvalue())

                        s_buf = io.StringIO()
                        zoho_fy.to_csv(s_buf, index=False)
                        zf.writestr(f"Clean_Zoho_Master_{target_fy}.csv", s_buf.getvalue())

                    st.download_button("📥 Download Audit Reports", data=zip_buffer.getvalue(), file_name=f"Audit_{target_fy}.zip", mime="application/zip")

    except Exception as e:
        st.error(f"Error processing files: {e}")
else:
    st.info("👋 Upload files to begin.")