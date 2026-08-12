"""
NSR / DPMT / Special Category processor.

This is the browser (Pyodide) port of code.py. Same logic, same verified
Special Category / NSR / Value rules -- only the I/O layer changed:
no tkinter file picker, no writing to disk. process_file() takes the raw
uploaded bytes and returns the finished .xlsx as bytes, which the page
then offers as a download. The file is never sent anywhere; everything
below runs inside the visitor's own browser.
"""

import io
import pandas as pd
import numpy as np


def process_file(data: bytes) -> bytes:
    df = pd.read_excel(io.BytesIO(data))

    # Clean headers
    df.columns = (
        df.columns.astype(str)
        .str.strip()
        .str.replace(r'\s+', ' ', regex=True)
    )

    # Map alternate column names to the names used in this script
    column_map = {
        'MATERIAL': 'Material',
        'PRODUCT': 'Material Desc',
        'CUST_GRADE': 'Cus. Grade',
        'MAT.GROUP': 'Material Group',
        'PROD. HIERARCHY': 'Prod. hierarchy',
        'BASIC PRICE': 'UPR',
        'Freight TPI': 'Freight Per Ton',
        'FREIGHT': 'Freight',
        'ORD_DATE': 'Ord. Date',
        'ORD_TYP': 'Order Type',
        'SOLD TO PARTY': 'Cust. Name',
        'ZONE': 'Sales Group',
    }
    df = df.rename(columns=column_map)

    # Whether this is an order-booking file (has ORD_QTY) vs an already-dispatched
    # file (native 'Quantity' column). A couple of Special Category rules below differ
    # between the booking stage and the dispatch stage.
    is_booking_file = 'ORD_QTY' in df.columns

    # Quantity source: order-booking files use ORD_QTY (the booked/ordered quantity) as
    # the basis for NSR/Value, since Dispatch Qty is often partial/not yet fulfilled.
    # Dispatch files already have a native 'Quantity' column and are left untouched.
    if 'Quantity' not in df.columns:
        if 'ORD_QTY' in df.columns:
            df = df.rename(columns={'ORD_QTY': 'Quantity'})
        elif 'Dispatch Qty' in df.columns:
            df = df.rename(columns={'Dispatch Qty': 'Quantity'})

    # Standardize key text columns
    if 'Order Type' in df.columns:
        df['Order Type'] = df['Order Type'].astype(str).str.lower().str.strip()

    if 'Cust. Name' in df.columns:
        df['Cust. Name'] = df['Cust. Name'].astype(str).str.strip()

    df.columns = df.columns.str.strip()

    if 'Order Type' in df.columns:
        df['Order Type'] = df['Order Type'].astype(str).str.lower().str.strip()

    # =========================================================================
    # PHASE 1: Initial Filtering & Financial Calculations
    # =========================================================================

    keep_types = ['zau', 'zjco', 'zprm', 'znco']
    df = df[df['Order Type'].isin(keep_types)].copy()

    df['DPMT'] = df['Discount'] / df['Quantity']
    df['DPMT'] = df['DPMT'].replace([np.inf, -np.inf], 0).fillna(0)

    if 'Discount' in df.columns:
        col_idx = df.columns.get_loc('Discount') + 1
        dpmt_col = df.pop('DPMT')
        df.insert(col_idx, 'DPMT', dpmt_col)

    # NSR = UPR - Freight Per Ton ; Value = NSR * Quantity
    nsr_supplied = 'NSR' in df.columns
    if not nsr_supplied:
        df['NSR'] = df['UPR'] - df['Freight Per Ton']
    df['Value'] = df['NSR'] * df['Quantity']

    # Exception for specific customers: NSR = UPR + DPMT
    cust_prefixes = ('denotics', 'ironspire', 'irometal', 'metal hub', 'steel bridge')
    customer_mask = df['Cust. Name'].astype(str).str.lower().str.startswith(cust_prefixes)

    if not nsr_supplied:
        df.loc[customer_mask, 'NSR'] = df.loc[customer_mask, 'UPR'] + df.loc[customer_mask, 'DPMT']
        df.loc[customer_mask, 'Value'] = df.loc[customer_mask, 'NSR'] * df.loc[customer_mask, 'Quantity']

    # =========================================================================
    # PHASE 2: "Special Category" - Sales Group / Order Type mappings
    # =========================================================================

    df['Special Category'] = pd.Series(dtype='object')

    if 'Quantity' in df.columns:
        sc_idx = df.columns.get_loc('Quantity') + 1
        sc_col = df.pop('Special Category')
        df.insert(sc_idx, 'Special Category', sc_col)

    df['Sales Group'] = pd.to_numeric(df['Sales Group'], errors='coerce')
    mask_sales_100 = (df['Sales Group'] == 100)
    mask_sales_not_100 = (df['Sales Group'] != 100)

    df.loc[mask_sales_100, 'Special Category'] = 'Own plant'

    mask_zjco = (df['Order Type'] == 'zjco')
    df.loc[mask_sales_not_100 & mask_zjco, 'Special Category'] = 'prime surplus'

    mask_zau = (df['Order Type'] == 'zau')
    mask_mat_group_apcbp = df['Material Group'].astype(str).str.lower().isin(['apc', 'bp'])
    df.loc[mask_sales_not_100 & mask_zau & mask_mat_group_apcbp, 'Special Category'] = 'arising'
    df.loc[mask_sales_not_100 & mask_zau & ~mask_mat_group_apcbp, 'Special Category'] = 'NCO'

    # =========================================================================
    # PHASE 3 & 4: Material level mappings
    # =========================================================================

    combined_material = df['Material Desc'].astype(str) + " " + df['Material'].astype(str)
    combined_material = combined_material.str.lower()

    def contains(keyword):
        return combined_material.str.contains(keyword, na=False)

    material_code = df['Material'].astype(str).str.extract(r'\d([A-Za-z]{2,4})\d')[0].str.upper()

    def has_code(*codes):
        return material_code.isin(codes)

    # CRCA stays "CRCA" on dispatch files; order-booking files label it
    # "CRCA Special 1.2" instead.
    crca_label = 'CRCA Special 1.2' if is_booking_file else 'CRCA'
    df.loc[contains('crca'), 'Special Category'] = crca_label
    df.loc[contains('crfh'), 'Special Category'] = 'CRFH'
    df.loc[contains('gc'), 'Special Category'] = 'GC'
    df.loc[contains('gp') | contains('GP COIL'), 'Special Category'] = 'GP'

    las_exact = ['las01', 'las02', 'las03', 'las05', 'las12', 'las23']
    mask_las_1 = combined_material.str.contains('|'.join(las_exact), na=False)
    mask_las_2 = combined_material.str.contains('las', na=False) & ~mask_las_1
    df.loc[mask_las_1, 'Special Category'] = 'Special 1.1'
    df.loc[mask_las_2, 'Special Category'] = 'Special 1.2'

    df.loc[contains('hpc'), 'Special Category'] = 'Special 1.2'
    df.loc[contains('agri') | contains('mcg'), 'Special Category'] = 'Special 2.1'
    df.loc[contains('stm') | contains('hfm') | contains('cfm'), 'Special Category'] = 'Special 2.2'

    combined_grade_mat = df['Cus. Grade'].astype(str) + " " + combined_material
    mask_cu = combined_grade_mat.str.lower().str.contains('cu', na=False)
    df.loc[mask_cu, 'Special Category'] = 'Special 2.2'

    mask_23 = contains('lpc') | contains('chq') | contains('ptm') | contains('cfg') | has_code('ES', 'SH')
    df.loc[mask_23, 'Special Category'] = 'Special 2.3'

    df.loc[contains('cfg') & mask_cu, 'Special Category'] = 'Special 2.2'
    df.loc[contains('ptm') & mask_cu, 'Special Category'] = 'Special 2.2'

    # STR: default to Special 2.3, upgraded to commodity when Prod. hierarchy explicitly
    # says so. Copper (Cu) grade always overrides to Special 2.2, checked last.
    mask_str = contains('str')
    mask_commodity_hier = df['Prod. hierarchy'].astype(str).str.lower().str.contains('commodity', na=False)
    df.loc[mask_str, 'Special Category'] = 'Special 2.3'
    df.loc[mask_str & mask_commodity_hier, 'Special Category'] = 'commodity'
    df.loc[contains('ddq'), 'Special Category'] = 'Special 2.3'

    df.loc[mask_str & mask_cu, 'Special Category'] = 'Special 2.2'

    df.loc[contains('ptg'), 'Special Category'] = 'commodity'

    df.loc[contains('crca'), 'Special Category'] = crca_label
    df.loc[contains('crfh'), 'Special Category'] = 'CRFH'
    df.loc[contains('gc'), 'Special Category'] = 'GC'
    df.loc[contains('gp'), 'Special Category'] = 'GP'

    df.loc[mask_sales_100, 'Special Category'] = 'Own plant'

    mask_zjco = (df['Order Type'] == 'zjco')
    df.loc[mask_sales_not_100 & mask_zjco, 'Special Category'] = 'prime surplus'

    mask_zau = (df['Order Type'] == 'zau')
    mask_mat_group_apcbp = df['Material Group'].astype(str).str.lower().isin(['apc', 'bp'])
    df.loc[mask_sales_not_100 & mask_zau & mask_mat_group_apcbp, 'Special Category'] = 'arising'
    df.loc[mask_sales_not_100 & mask_zau & ~mask_mat_group_apcbp, 'Special Category'] = 'NCO'

    # =========================================================================
    # FINAL OUTPUT: main sheet + 3 summary sheets, written to an in-memory buffer
    # =========================================================================

    def summary_table(data, group_col):
        grp = data.groupby(group_col, dropna=True)[['Quantity', 'Value']].sum().sort_index()
        grp.loc['Grand Total'] = grp.sum()
        grp['NSR'] = grp['Value'] / grp['Quantity']
        return grp.reset_index().rename(columns={
            group_col: 'Row Labels', 'Quantity': 'Sum of Quantity', 'Value': 'Sum of Value',
        })

    date_col = 'Inv.Date' if 'Inv.Date' in df.columns else ('Ord. Date' if 'Ord. Date' in df.columns else None)

    output_buffer = io.BytesIO()
    with pd.ExcelWriter(output_buffer, engine='openpyxl') as writer:
        df.to_excel(writer, sheet_name='Data', index=False)

        summary_table(df, 'Special Category').to_excel(writer, sheet_name='Summary - All', index=False)

        if date_col is not None and df[date_col].notna().any():
            latest_date = df[date_col].max()
            summary_latest = summary_table(df[df[date_col] == latest_date], 'Special Category')
            summary_latest.to_excel(writer, sheet_name='Summary - Latest Date', index=False, startrow=2)
            ws = writer.sheets['Summary - Latest Date']
            ws['A1'] = date_col
            ws['B1'] = latest_date

        gc_gp = df[df['Special Category'].isin(['GC', 'GP'])].copy()
        gc_gp['Sales Group'] = gc_gp['Sales Group'].astype('Int64')
        summary_zone = summary_table(gc_gp, 'Sales Group')
        summary_zone.to_excel(writer, sheet_name='Summary - GC+GP by Zone', index=False, startrow=2)
        ws2 = writer.sheets['Summary - GC+GP by Zone']
        ws2['A1'] = 'Special Category'
        ws2['B1'] = '(Multiple Items)'

    return output_buffer.getvalue()
