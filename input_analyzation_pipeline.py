"""
Input Analyzation Pipeline - MY (Malaysia)
Consolidates Content File, Ecom Tracking, Inventory, Lazada SC, Shopee Mass
Update ZIP, Zalora SC, and TikTok (Active + Inactive) reports into a single
'Input Analyzation' output workbook with two sheets:
    1. Input Analyzation
    2. Input

Usage:
    python input_analyzation_pipeline.py

Configure the UPLOADS_DIR / OUTPUT_PATH / file names below to match your
environment before running.
"""

import glob
import os
import re
import datetime as dt

import numpy as np
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

pd.set_option('mode.chained_assignment', None)

# =====================================================================
# CONFIG - update these paths/filenames for your environment
# =====================================================================
UPLOADS_DIR = '/mnt/user-data/uploads'
OUTPUT_DIR = '/mnt/user-data/outputs'
OUTPUT_PATH = os.path.join(OUTPUT_DIR, 'Input_Analyzation_MY.xlsx')

CONTENT_FILE = os.path.join(UPLOADS_DIR, 'Content_File_11_6Tracker.xlsx')
ECOM_FILE = os.path.join(UPLOADS_DIR, 'zeCOM_Tracking_File_11_06.xlsx')
INVENTORY_FILE = os.path.join(UPLOADS_DIR, 'PUMA_MY_B2C_Channel_Inventory_01_07_2026.xlsx')
LAZADA_FILE = os.path.join(UPLOADS_DIR, 'pricestock300163185538export1782747641974_0629-23-40-41_Lazada_SC.xlsx')
ZALORA_FILE = os.path.join(UPLOADS_DIR, 'SellerStatusTemplate_2026-07-01T103623_0800_Zalora_SC.xlsx')
TIKTOK_ACTIVE_FILE = os.path.join(UPLOADS_DIR, 'Tiktoksellercenter_batchedit_20260630_sales_information_template_Active.xlsx')
TIKTOK_INACTIVE_FILE = os.path.join(UPLOADS_DIR, 'Tiktoksellercenter_batchedit_20260630_sales_information_template_Inactive.xlsx')
SHOPEE_ZIP = os.path.join(UPLOADS_DIR, 'mass_update_sales_info_341487315_20260630120838.zip')
SHOPEE_EXTRACT_DIR = '/home/claude/work/shopee_zip'  # working dir to unzip into

# Execution date - drives "current month" / "current year" dynamic comparisons.
# Defaults to today; override manually if you need a fixed run date.
TODAY = dt.date.today()
CUR_YEAR = TODAY.year
CUR_MONTH = TODAY.month
if CUR_MONTH == 12:
    END_OF_MONTH = dt.date(CUR_YEAR, 12, 31)
else:
    END_OF_MONTH = dt.date(CUR_YEAR, CUR_MONTH + 1, 1) - dt.timedelta(days=1)

# =====================================================================
# HELPERS
# =====================================================================

def norm(s):
    if pd.isna(s):
        return ''
    return str(s).strip().upper()


def blank(v):
    return pd.isna(v) or str(v).strip() == ''


def insert_underscore(style):
    """ABC12345 -> ABC123_45 (insert '_' before last two digits, preserve leading zeros)."""
    s = str(style).strip()
    if len(s) < 2:
        return s
    return s[:-2] + '_' + s[-2:]


def parse_launch_year(v):
    if pd.isna(v):
        return None
    if isinstance(v, (dt.datetime, dt.date)):
        return v.year
    if isinstance(v, str):
        try:
            return pd.to_datetime(v.strip(), errors='raise').year
        except Exception:
            return None
    return None


def is_future(v, end_of_month):
    if pd.isna(v):
        return False
    if isinstance(v, (dt.datetime, dt.date)):
        vv = v.date() if isinstance(v, dt.datetime) else v
        return vv > end_of_month
    if isinstance(v, str):
        try:
            return pd.to_datetime(v.strip(), errors='raise').date() > end_of_month
        except Exception:
            return False
    return False


def raw_or_blank(v):
    return '' if pd.isna(v) else v


# =====================================================================
# STEP 1 - CONTENT FILE
# =====================================================================

def load_content():
    content = pd.read_excel(CONTENT_FILE, sheet_name='Sheet1', dtype=str)
    slim = content[['Color No', 'EAN', 'Print Size Code (UK)', 'Product Division', 'Article Type',
                     'Regional Display Name (English)', 'Long Description (English)']].copy()
    slim['Color No'] = slim['Color No'].astype(str).str.strip()
    slim['EAN'] = slim['EAN'].astype(str).str.strip()
    slim['_key'] = slim['Color No'].apply(norm)
    slim = slim.drop_duplicates(subset=['Color No', 'EAN']).reset_index(drop=True)
    return content, slim


# =====================================================================
# STEP 2 - ECOM DATA (MY: match on Style#)
# =====================================================================

def load_ecom_my():
    ecom = pd.read_excel(ECOM_FILE, sheet_name='MY', header=3)
    ecom = ecom[['Style#', 'Shopee & Lazada Launch Dates', 'Tiktok & Zalora Launch Dates',
                 'Lazada', 'Shopee', 'Zalora MP', 'TIKTOK', 'MY RRP']].copy()
    ecom.columns = ['Style#', 'SL_Launch', 'TZ_Launch', 'Lazada', 'Shopee', 'Zalora', 'TikTok', 'MY_RRP']
    ecom['Style#'] = ecom['Style#'].astype(str).str.strip()
    ecom['_key'] = ecom['Style#'].apply(norm)
    return ecom.drop_duplicates(subset=['_key'], keep='first').reset_index(drop=True)


# =====================================================================
# STEP 3 - QUANTITY (MY: Style with '_' before last 2 digits, sum QtyAvailable)
# =====================================================================

def load_quantity_my():
    inv = pd.read_excel(INVENTORY_FILE, sheet_name='Sheet1', dtype=str)
    inv['QtyAvailable'] = pd.to_numeric(inv['QtyAvailable'], errors='coerce').fillna(0)
    inv['ModStyle'] = inv['Style'].apply(insert_underscore)
    inv['_key'] = inv['ModStyle'].apply(norm)
    qty = inv.groupby('_key', as_index=False)['QtyAvailable'].sum()
    qty.columns = ['_key', 'Total_Avail_Qty']
    return qty


# =====================================================================
# STEP 4 - SHOPEE MASS UPDATE ZIP (extract, combine, blank SKU -> Parent SKU)
# =====================================================================

def load_shopee_zip():
    os.makedirs(SHOPEE_EXTRACT_DIR, exist_ok=True)
    import zipfile
    with zipfile.ZipFile(SHOPEE_ZIP) as z:
        z.extractall(SHOPEE_EXTRACT_DIR)

    files = sorted(glob.glob(os.path.join(SHOPEE_EXTRACT_DIR, '*.xlsx')),
                    key=lambda x: int(re.sub(r'\D', '', os.path.basename(x)) or 0))
    frames = []
    for f in files:
        df = pd.read_excel(f, sheet_name='Sheet1', header=2, engine='calamine')
        df = df.iloc[1:].reset_index(drop=True)  # drop leftover instruction row
        df = df.dropna(subset=['Product ID'])
        frames.append(df[['Product ID', 'Parent SKU', 'SKU']])

    shopee = pd.concat(frames, ignore_index=True)
    shopee['SKU'] = shopee['SKU'].astype(str).str.replace(r'\.0$', '', regex=True)
    shopee['Parent SKU'] = shopee['Parent SKU'].astype(str)

    def resolve_sku(row):
        sku = row['SKU']
        if sku in ('nan', 'None', '') or pd.isna(row['SKU']):
            return row['Parent SKU']
        return sku

    shopee['EAN'] = shopee.apply(resolve_sku, axis=1).astype(str).str.strip()
    shopee['_key'] = shopee['EAN'].str.upper().str.strip()
    shopee['Product ID'] = shopee['Product ID'].astype(str).str.replace(r'\.0$', '', regex=True)

    shopee = shopee.drop_duplicates(subset=['_key']).reset_index(drop=True)
    return shopee[shopee['_key'].str.len() > 0][['_key', 'Product ID']]


# =====================================================================
# MARKETPLACE REPORTS - Lazada, Zalora, TikTok (Active + Inactive)
# =====================================================================

def load_lazada():
    laz = pd.read_excel(LAZADA_FILE, sheet_name='template', header=0, skiprows=[1, 2, 3])
    laz = laz[['Product ID', 'SellerSKU']].copy()
    laz['SellerSKU'] = laz['SellerSKU'].astype(str).str.replace(r'\.0$', '', regex=True).str.strip()
    laz['Product ID'] = laz['Product ID'].astype(str).str.replace(r'\.0$', '', regex=True)
    laz['_key'] = laz['SellerSKU'].str.upper()
    laz = laz.drop_duplicates(subset=['_key']).reset_index(drop=True)
    return laz[laz['_key'].str.len() > 0][['_key', 'Product ID']]


def load_zalora():
    zal = pd.read_excel(ZALORA_FILE, sheet_name='ProductStatuses')
    zal = zal[['SellerSku', 'ShopSku']].copy()
    zal['SellerSku'] = zal['SellerSku'].astype(str).str.replace(r'\.0$', '', regex=True).str.strip()
    zal['_key'] = zal['SellerSku'].str.upper()
    zal = zal.drop_duplicates(subset=['_key']).reset_index(drop=True)
    return zal[zal['_key'].str.len() > 0][['_key', 'ShopSku']]


def load_tiktok():
    def load_one(path):
        df = pd.read_excel(path, sheet_name='Template', header=0, skiprows=[1, 2, 3])
        df = df.iloc[1:].reset_index(drop=True)  # drop 'Uneditable' row
        df = df[['product_id', 'seller_sku']].copy()
        df['seller_sku'] = df['seller_sku'].astype(str).str.replace(r'\.0$', '', regex=True).str.strip()
        df['product_id'] = df['product_id'].astype(str).str.replace(r'\.0$', '', regex=True)
        df['_key'] = df['seller_sku'].str.upper()
        return df.dropna(subset=['seller_sku'])

    tt_active = load_one(TIKTOK_ACTIVE_FILE)
    tt_inactive = load_one(TIKTOK_INACTIVE_FILE)
    tt_all = pd.concat([tt_active, tt_inactive], ignore_index=True)
    tt_all = tt_all.drop_duplicates(subset=['_key']).reset_index(drop=True)
    return tt_all[tt_all['_key'].str.len() > 0][['_key', 'product_id']]


# =====================================================================
# STEP 5 - STATUS VALIDATION
# =====================================================================

def status_generic(mp_value, product_id, launch_date_val, qty_val):
    pid_exists = pd.notna(product_id) and str(product_id).strip() not in ('', 'nan')
    if pid_exists:
        return str(product_id).strip()
    mp_norm = norm(mp_value)
    if mp_norm in ('NO', 'OFF'):
        return mp_value if pd.notna(mp_value) else ''
    if is_future(launch_date_val, END_OF_MONTH):
        return 'Future Launch'
    yr = parse_launch_year(launch_date_val)
    if yr is not None and yr < CUR_YEAR and (pd.isna(qty_val) or qty_val == 0):
        return 'No Stock Listing'
    return 'To List'


def status_zalora(mp_value, shopsku, launch_date_val, qty_val):
    shop_exists = pd.notna(shopsku) and str(shopsku).strip() not in ('', 'nan')
    if shop_exists:
        return str(shopsku).strip()
    mp_norm = norm(mp_value)
    if mp_norm in ('NO', 'OFF'):
        return 'QC Pending/Rejection'
    if is_future(launch_date_val, END_OF_MONTH):
        return 'Future Launch'
    yr = parse_launch_year(launch_date_val)
    if yr is not None and yr < CUR_YEAR and (pd.isna(qty_val) or qty_val == 0):
        return 'No Stock Listing'
    return 'To List'


def build_input_analyzation(content_slim, ecom, qty, shopee, lazada, zalora, tiktok):
    base = content_slim.merge(ecom, on='_key', how='left', suffixes=('', '_ecom'))
    base = base.merge(qty, on='_key', how='left')
    base['Total_Avail_Qty'] = base['Total_Avail_Qty'].fillna(0)

    base['_ean_key'] = base['EAN'].astype(str).str.strip().str.upper()
    base = base.merge(shopee.rename(columns={'_key': '_ean_key', 'Product ID': 'Shopee_ProductID'}),
                       on='_ean_key', how='left')
    base = base.merge(lazada.rename(columns={'_key': '_ean_key', 'Product ID': 'Lazada_ProductID'}),
                       on='_ean_key', how='left')
    base = base.merge(zalora.rename(columns={'_key': '_ean_key', 'ShopSku': 'Zalora_ShopSKU'}),
                       on='_ean_key', how='left')
    base = base.merge(tiktok.rename(columns={'_key': '_ean_key', 'product_id': 'TikTok_ProductID'}),
                       on='_ean_key', how='left')

    lz_status, sp_status, za_status, tk_status = [], [], [], []
    for _, r in base.iterrows():
        qv = r['Total_Avail_Qty']
        sl_launch, tz_launch = r.get('SL_Launch'), r.get('TZ_Launch')
        lz_status.append(status_generic(r.get('Lazada'), r.get('Lazada_ProductID'), sl_launch, qv))
        sp_status.append(status_generic(r.get('Shopee'), r.get('Shopee_ProductID'), sl_launch, qv))
        za_status.append(status_zalora(r.get('Zalora'), r.get('Zalora_ShopSKU'), tz_launch, qv))
        tk_status.append(status_generic(r.get('TikTok'), r.get('TikTok_ProductID'), tz_launch, qv))

    base['Lazada Status'] = lz_status
    base['Shopee Status'] = sp_status
    base['Zalora Status'] = za_status
    base['TikTok Status'] = tk_status

    out = pd.DataFrame({
        'Color No': base['Color No'],
        'EAN': base['EAN'],
        'Shopee & Lazada Launch Dates': base['SL_Launch'].apply(raw_or_blank),
        'TikTok & Zalora Launch Dates': base['TZ_Launch'].apply(raw_or_blank),
        'Lazada': base['Lazada'].apply(raw_or_blank),
        'Shopee': base['Shopee'].apply(raw_or_blank),
        'Zalora': base['Zalora'].apply(raw_or_blank),
        'TikTok': base['TikTok'].apply(raw_or_blank),
        'Quantity': base['Total_Avail_Qty'],
        'Lazada Status': base['Lazada Status'],
        'Shopee Status': base['Shopee Status'],
        'Zalora Status': base['Zalora Status'],
        'TikTok Status': base['TikTok Status'],
    })
    return base, out


# =====================================================================
# STEP 6 - INPUT SHEET (Missing Details logic)
# =====================================================================

DUAL_SIZE_CONVERT = {
    '46240': '6-8', '46335': '9-11', '41974': '1-12', '46054': '6-8', '46178': '9-11',
    '46115': '6-8', '46145': '9-11', '46065': '6-8', '46366': '9-11', '46364': '9-11',
}
APPAREL_DUAL_SKIP = {
    'S/M', 'L/XL', 'M/L', 'XXS/S', 'XS/S', 'S/S', 'M/S', 'L/S', 'XL/S', 'XXL/S', 'XXS/L', 'XS/L',
    'S/L', 'L/L', 'XL/L', 'XXL/L', '8/S', '10/S', '12/S', '14/S', '16/S', '18/S', '6/L', '8/L',
    '10/L', '12/L', '14/L', '16/L', '18/L', '6/S',
}
SOCKS_VALID = {'2.5-5', '6-8', '9-11'}
INVALID_SIZES = {
    '12-2', '1-12', '10-11', '9-11.5', '12-1.5', '12-1½', '9-1.5', '1-2', '5-6', '3-4', '3-5',
    '10-12', '8-12',
}


def build_missing(row):
    missing = []
    if blank(row.get('Regional Display Name (English)')):
        missing.append('Title')
    if blank(row.get('Long Description (English)')):
        missing.append('Long Desc')
    size_raw = row.get('Print Size Code (UK)')
    if blank(size_raw) or str(size_raw).strip() == '-':
        missing.append('Size')
    if blank(row.get('MY_RRP')):
        missing.append('RRP')

    size_val = '' if blank(size_raw) else str(size_raw).strip()
    size_val_conv = DUAL_SIZE_CONVERT.get(size_val, size_val)

    division = row.get('Product Division') or ''
    article_type = row.get('Article Type') or ''

    extra = []
    if size_val == '' or size_val == '-':
        pass  # blank size -> "Missing : Size" only, no size-value checks
    elif division.strip().lower() == 'apparel' and size_val in APPAREL_DUAL_SKIP:
        extra.append('Skipped : Dual Size')
    elif 'sock' in article_type.lower():
        if size_val_conv in SOCKS_VALID:
            extra.append('To List')
        else:
            extra.append('To List, Skipped : Invalid Size')
    elif size_val in INVALID_SIZES:
        extra.append('To List, Skipped : Invalid Size')

    base_missing = 'Missing : ' + ', '.join(missing) if missing else ''

    if extra:
        final = base_missing + '; ' + '; '.join(extra) if base_missing else '; '.join(extra)
    else:
        final = base_missing if base_missing else 'To List'

    return final, size_val_conv


def build_input_sheet(base, content_full):
    status_cols = ['Lazada Status', 'Shopee Status', 'Zalora Status', 'TikTok Status']

    def has_to_list(row):
        return any(pd.notna(row[c]) and 'To List' in str(row[c]) for c in status_cols)

    to_list_rows = base[base.apply(has_to_list, axis=1)].copy()
    to_list_rows = to_list_rows.drop_duplicates(subset=['EAN']).reset_index(drop=True)

    input_df = to_list_rows.merge(
        content_full.drop_duplicates(subset=['EAN']), on='EAN', suffixes=('', '_full'), how='left'
    )

    results = input_df.apply(build_missing, axis=1)
    input_df['Missing Details'] = [r[0] for r in results]
    input_df['Print Size Code (UK)'] = [r[1] for r in results]
    return input_df


# =====================================================================
# FINAL UPDATE + WORKBOOK OUTPUT
# =====================================================================

def apply_final_update(analyz, input_df):
    md_by_ean = input_df.set_index('EAN')['Missing Details'].to_dict()
    status_cols = ['Lazada Status', 'Shopee Status', 'Zalora Status', 'TikTok Status']

    def apply_row(row):
        md = md_by_ean.get(row['EAN'])
        if md is None:
            return row
        for c in status_cols:
            if pd.notna(row[c]) and str(row[c]).strip() == 'To List':
                row[c] = md
        return row

    return analyz.apply(apply_row, axis=1)


def write_workbook(analyz, input_df, content_file_cols, output_path):
    wb = Workbook()
    header_font = Font(bold=True, color='FFFFFF', name='Arial')
    header_fill = PatternFill('solid', start_color='2F5496')

    # ---- Sheet 1: Input Analyzation ----
    ws1 = wb.active
    ws1.title = 'Input Analyzation'
    headers1 = ['Color No', 'EAN', 'Shopee & Lazada Launch Dates', 'TikTok & Zalora Launch Dates',
                'Lazada', 'Shopee', 'Zalora', 'TikTok', 'Quantity', 'Lazada Status', 'Shopee Status',
                'Zalora Status', 'TikTok Status']
    ws1.append(headers1)
    for cell in ws1[1]:
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal='center')

    for _, r in analyz.iterrows():
        row_vals = []
        for h in headers1:
            v = r[h]
            if isinstance(v, pd.Timestamp):
                v = v.to_pydatetime()
            row_vals.append(v)
        ws1.append(row_vals)

    for i, h in enumerate(headers1, start=1):
        ws1.column_dimensions[get_column_letter(i)].width = max(14, len(h) + 2)
    ws1.freeze_panes = 'A2'

    # ---- Sheet 2: Input (headers exactly match Content File order) ----
    ws2 = wb.create_sheet('Input')
    final_input_cols = content_file_cols + ['Missing Details']
    ws2.append(final_input_cols)
    for cell in ws2[1]:
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal='center')

    for _, r in input_df.iterrows():
        row_vals = []
        for h in final_input_cols:
            v = r.get(h, '')
            if isinstance(v, pd.Timestamp):
                v = v.to_pydatetime()
            if pd.isna(v):
                v = ''
            row_vals.append(v)
        ws2.append(row_vals)

    for i in range(1, len(final_input_cols) + 1):
        ws2.column_dimensions[get_column_letter(i)].width = 18
    ws2.freeze_panes = 'A2'

    os.makedirs(os.path.dirname(output_path), exist_ok=True)
    wb.save(output_path)


# =====================================================================
# MAIN
# =====================================================================

def main():
    print(f'Execution date: {TODAY} | End of month: {END_OF_MONTH}')

    content_full, content_slim = load_content()
    ecom = load_ecom_my()
    qty = load_quantity_my()
    shopee = load_shopee_zip()
    lazada = load_lazada()
    zalora = load_zalora()
    tiktok = load_tiktok()

    base, analyz = build_input_analyzation(content_slim, ecom, qty, shopee, lazada, zalora, tiktok)
    input_df = build_input_sheet(base, content_full)
    analyz = apply_final_update(analyz, input_df)

    content_file_cols = list(content_full.columns)
    write_workbook(analyz, input_df, content_file_cols, OUTPUT_PATH)

    print(f'Input Analyzation rows: {len(analyz)}')
    print(f'Input rows: {len(input_df)}')
    print(f'Saved: {OUTPUT_PATH}')


if __name__ == '__main__':
    main()
