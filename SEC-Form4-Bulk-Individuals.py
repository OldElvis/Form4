"""
SEC Form 4 - Individual Open Market Purchase Scanner (Bulk Data Edition)
========================================================================
Reads the SEC's quarterly "Insider Transactions Data Sets" (free bulk files,
https://www.sec.gov/data-research/sec-markets-data/insider-transactions-data-sets)
and produces a formatted Excel report of open-market purchases (transaction
code 'P') made by INDIVIDUAL insiders -- weeding out hedge funds and other
institutional 10% owners, and excluding grants, exercises, sales, gifts, etc.

Handles Form 4 and Form 4/A: an amendment supersedes (replaces) the original
filing it corrects, so corrected numbers are used and nothing double-counts.

No web requests. Point DATA_DIR at the extracted quarterly folder (or the .zip
itself) and run. Typical runtime: under a minute.

Usage:
    python SEC-Form4-Bulk-Individuals.py
    python SEC-Form4-Bulk-Individuals.py "C:\\path\\to\\2026q2_form345"   (optional override)
"""

import os
import re
import sys
import csv
import zipfile
from datetime import datetime
from pathlib import Path

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment

# ---------------------------------------------------------------------------
# Configuration
# ---------------------------------------------------------------------------

# Folder (extracted) OR .zip file of one SEC quarterly insider data set
DATA_DIR = r"C:\Users\justi\OneDrive\Python\Work\SEC Form 4\Data\2026q2_form345"

# THE TOGGLE:
#   True  -> keep officers/directors PLUS 10%-owners whose name looks like a
#            person (founders, family members, etc.)
#   False -> strict mode: officers and directors only
INCLUDE_INDIVIDUAL_10PCT_OWNERS = True

# Limit to specific calendar months within the quarter, by transaction date.
# Examples: None (whole quarter), [4], [4, 5], [6]
FILTER_MONTHS = None
FILTER_YEAR = None          # e.g. 2026; None = don't filter on year

# Ignore purchases below this dollar value (0 = keep everything).
# Useful for cutting dividend-reinvestment noise; try 10000 if the report is huge.
MIN_TOTAL_VALUE = 0

# Where the Excel file goes. Default: same folder as this script.
OUTPUT_DIR = Path(__file__).resolve().parent

# Name tokens that mark a 10%-owner as an entity rather than a person.
# (Officers/directors are kept regardless of name -- funds can't be officers.)
# Matched as whole words, case-insensitive, after punctuation is stripped,
# so 'TRUST' matches "SMITH FAMILY TRUST" but not "TRUSTEE".
ENTITY_NAME_TOKENS = {
    'LLC', 'LP', 'LLP', 'LLLP', 'PLLC', 'LTD', 'INC', 'CORP', 'CO',
    'COMPANY', 'CORPORATION', 'INCORPORATED', 'LIMITED', 'PLC',
    'FUND', 'FUNDS', 'CAPITAL', 'PARTNERS', 'PARTNERSHIP', 'MANAGEMENT',
    'MGMT', 'TRUST', 'HOLDINGS', 'HOLDING', 'ADVISORS', 'ADVISERS',
    'GP', 'GENPAR', 'VENTURES', 'VENTURE', 'GROUP', 'ASSOCIATES',
    'FOUNDATION', 'INVESTMENTS', 'INVESTMENT', 'INVESTORS', 'ASSET',
    'ASSETS', 'EQUITY', 'EQUITIES', 'BANK', 'INSURANCE', 'PENSION',
    'ENTERPRISES', 'INTERNATIONAL', 'GLOBAL', 'SECURITIES', 'FINANCIAL',
    # foreign / specialty legal forms
    'SA', 'SARL', 'SRL', 'SCSP', 'SCA', 'NV', 'BV', 'AG', 'GMBH',
    'KG', 'KGAA', 'AB', 'AS', 'ASA', 'APS', 'OY', 'SPA',
    'PTE', 'PTY', 'SDN', 'BHD', 'ULC',
}

# ---------------------------------------------------------------------------
# Data loading
# ---------------------------------------------------------------------------

REQUIRED_TABLES = ('SUBMISSION', 'REPORTINGOWNER', 'NONDERIV_TRANS')

def _read_tsv(handle_or_path, usecols):
    """Read one SEC tab-delimited file. Everything as string; no quoting rules."""
    return pd.read_csv(
        handle_or_path,
        sep='\t',
        dtype=str,
        usecols=lambda c: c.upper() in usecols,
        quoting=csv.QUOTE_NONE,
        encoding='utf-8',
        encoding_errors='replace',
        on_bad_lines='skip',
        low_memory=False,
    )

def load_tables(data_path):
    """Load the three needed tables from an extracted folder or a .zip."""
    wanted = {
        'SUBMISSION': {'ACCESSION_NUMBER', 'FILING_DATE', 'DATE_OF_ORIG_SUB',
                       'DOCUMENT_TYPE', 'ISSUERCIK', 'ISSUERNAME',
                       'ISSUERTRADINGSYMBOL'},
        'REPORTINGOWNER': {'ACCESSION_NUMBER', 'RPTOWNERCIK', 'RPTOWNERNAME',
                           'RPTOWNER_RELATIONSHIP', 'RPTOWNER_TITLE'},
        'NONDERIV_TRANS': {'ACCESSION_NUMBER', 'NONDERIV_TRANS_SK',
                           'SECURITY_TITLE', 'TRANS_DATE', 'TRANS_CODE',
                           'TRANS_SHARES', 'TRANS_PRICEPERSHARE',
                           'TRANS_ACQUIRED_DISP_CD'},
    }
    data_path = Path(data_path)
    tables = {}

    if data_path.is_file() and data_path.suffix.lower() == '.zip':
        with zipfile.ZipFile(data_path) as zf:
            names = {Path(n).stem.upper(): n for n in zf.namelist()
                     if n.lower().endswith('.tsv')}
            for tbl in REQUIRED_TABLES:
                if tbl not in names:
                    raise FileNotFoundError(f"{tbl}.tsv not found inside {data_path.name}")
                with zf.open(names[tbl]) as fh:
                    tables[tbl] = _read_tsv(fh, wanted[tbl])
    elif data_path.is_dir():
        files = {p.stem.upper(): p for p in data_path.iterdir()
                 if p.suffix.lower() == '.tsv'}
        for tbl in REQUIRED_TABLES:
            if tbl not in files:
                raise FileNotFoundError(
                    f"{tbl}.tsv not found in {data_path}\n"
                    f"  Files present: {sorted(p.name for p in data_path.iterdir())}")
            tables[tbl] = _read_tsv(files[tbl], wanted[tbl])
    else:
        raise FileNotFoundError(f"DATA_DIR does not exist: {data_path}")

    # Normalize column names to upper case
    for tbl in tables:
        tables[tbl].columns = [c.upper() for c in tables[tbl].columns]
    return tables

# ---------------------------------------------------------------------------
# Owner classification (the fund filter)
# ---------------------------------------------------------------------------

_token_re = re.compile(r'[^A-Z0-9]+')

def name_looks_like_entity(name):
    """True if the owner name shows any entity marker.

    Checks three things:
      1. Structural tells no person name has: parentheses ("(Lux)") or a
         4-digit vintage year ("Partners 2020").
      2. Whole-word entity tokens after punctuation -> space ("SMITH & CO").
      3. Same check with periods/slashes DELETED first, so dotted
         abbreviations match: "L.P." -> "LP", "S.a r.l." -> "SA RL".
    """
    if not isinstance(name, str):
        return False
    up = name.upper()
    if '(' in up or ')' in up:
        return True
    if re.search(r'\b\d{4}\b', up):
        return True
    words = set(_token_re.sub(' ', up).split())
    words |= set(_token_re.sub(' ', up.replace('.', '').replace('/', '')).split())
    return bool(words & ENTITY_NAME_TOKENS)

def classify_owner(row):
    """Return (keep: bool, role: str, drop_reason: str)."""
    rel = row['RPTOWNER_RELATIONSHIP'].upper() if isinstance(row['RPTOWNER_RELATIONSHIP'], str) else ''
    # (simple containment is safe: 'TENPERCENTOWNER' does not contain 'OFFICER')
    is_officer = 'OFFICER' in rel
    is_director = 'DIRECTOR' in rel
    is_tenpct = 'TENPERCENTOWNER' in rel

    entity_name = name_looks_like_entity(row['RPTOWNERNAME'])

    if is_officer and is_director:
        role = 'Officer & Director'
    elif is_officer:
        role = 'Officer'
    elif is_director:
        role = 'Director'
    elif is_tenpct:
        role = '10% Owner'
    else:
        role = 'Other'

    title = row.get('RPTOWNER_TITLE')
    if isinstance(title, str) and title.strip() and (is_officer or is_director):
        role = f"{role} ({title.strip()})"

    # HARD VETO: an entity-looking name is dropped no matter what boxes are
    # checked. Funds routinely file with the DIRECTOR flag set ("director by
    # deputization") when their principal sits on the board -- they are still
    # not individuals.
    if entity_name:
        return False, role, 'entity_name'
    if is_officer or is_director:
        return True, role, ''
    if is_tenpct:
        if INCLUDE_INDIVIDUAL_10PCT_OWNERS:
            return True, role, ''
        return False, role, 'strict_mode_10pct'
    return False, role, 'other_relationship'

# ---------------------------------------------------------------------------
# Core pipeline
# ---------------------------------------------------------------------------

def build_dataset(tables):
    sub = tables['SUBMISSION']
    own = tables['REPORTINGOWNER']
    tr = tables['NONDERIV_TRANS']

    stats = {}

    # --- Form 4 / 4/A submissions only -----------------------------------
    sub = sub[sub['DOCUMENT_TYPE'].isin(['4', '4/A'])].copy()
    stats['form4_filings'] = len(sub)

    # --- Open-market purchases only ---------------------------------------
    tr = tr[(tr['TRANS_CODE'] == 'P') &
            (tr['TRANS_ACQUIRED_DISP_CD'] == 'A')].copy()
    tr['SHARES'] = pd.to_numeric(tr['TRANS_SHARES'], errors='coerce')
    tr['PRICE'] = pd.to_numeric(tr['TRANS_PRICEPERSHARE'], errors='coerce')
    stats['p_transactions_raw'] = len(tr)

    # Drop footnote-priced / zero rows (price or shares missing)
    good = (tr['SHARES'] > 0) & (tr['PRICE'] > 0)
    stats['dropped_no_price'] = int((~good).sum())
    tr = tr[good]

    tr['DATE'] = pd.to_datetime(tr['TRANS_DATE'], format='%d-%b-%Y', errors='coerce')

    # --- Join: transactions + filing info + owners ------------------------
    df = tr.merge(sub, on='ACCESSION_NUMBER', how='inner')
    df = df.merge(own, on='ACCESSION_NUMBER', how='inner')
    stats['owner_level_rows'] = len(df)

    # --- Amendment supersedes original ------------------------------------
    # A 4/A carries DATE_OF_ORIG_SUB = filing date of the form it amends.
    # Drop any original-4 rows for the same (issuer, owner, original filing
    # date); if several 4/As amend the same original, keep only the latest.
    df['FILING_DT'] = pd.to_datetime(df['FILING_DATE'], format='%d-%b-%Y', errors='coerce')
    df['ORIG_DT'] = pd.to_datetime(df['DATE_OF_ORIG_SUB'], format='%d-%b-%Y', errors='coerce')

    amends = df[df['DOCUMENT_TYPE'] == '4/A']
    amend_keys = set(zip(amends['ISSUERCIK'], amends['RPTOWNERCIK'], amends['ORIG_DT']))

    key_hits = pd.Series(
        [(i, o, f) in amend_keys
         for i, o, f in zip(df['ISSUERCIK'], df['RPTOWNERCIK'], df['FILING_DT'])],
        index=df.index)
    is_superseded = (df['DOCUMENT_TYPE'] == '4') & key_hits
    stats['superseded_rows'] = int(is_superseded.sum())
    df = df[~is_superseded]

    # Among multiple amendments of the same original, keep newest accession
    a = df[df['DOCUMENT_TYPE'] == '4/A']
    if len(a):
        keep_acc = (a.sort_values(['FILING_DT', 'ACCESSION_NUMBER'])
                      .groupby(['ISSUERCIK', 'RPTOWNERCIK', 'ORIG_DT'], dropna=False)
                      ['ACCESSION_NUMBER'].last())
        keep_set = set(keep_acc)
        drop_amend = (df['DOCUMENT_TYPE'] == '4/A') & (~df['ACCESSION_NUMBER'].isin(keep_set))
        stats['older_amendments_dropped'] = int(drop_amend.sum())
        df = df[~drop_amend]
    else:
        stats['older_amendments_dropped'] = 0

    # --- Classify owners: keep individuals, drop funds --------------------
    results = df.apply(classify_owner, axis=1, result_type='expand')
    df[['KEEP', 'ROLE', 'DROP_REASON']] = results
    stats['dropped_entity_name'] = int((df['DROP_REASON'] == 'entity_name').sum())
    stats['dropped_strict_10pct'] = int((df['DROP_REASON'] == 'strict_mode_10pct').sum())
    stats['dropped_other_rel'] = int((df['DROP_REASON'] == 'other_relationship').sum())
    df = df[df['KEEP']]

    # --- Collapse joint filings so one trade isn't counted twice ----------
    # After filtering, a filing with multiple qualifying humans (e.g. spouses)
    # still describes ONE transaction; combine their names into one row.
    df = (df.groupby(['ACCESSION_NUMBER', 'NONDERIV_TRANS_SK'], as_index=False)
            .agg(TICKER=('ISSUERTRADINGSYMBOL', 'first'),
                 COMPANY=('ISSUERNAME', 'first'),
                 DATE=('DATE', 'first'),
                 OWNER=('RPTOWNERNAME', lambda s: '; '.join(dict.fromkeys(s))),
                 ROLE=('ROLE', lambda s: '; '.join(dict.fromkeys(s))),
                 FORM=('DOCUMENT_TYPE', 'first'),
                 SHARES=('SHARES', 'first'),
                 PRICE=('PRICE', 'first')))

    # --- Ticker sanity + date/value filters -------------------------------
    df['TICKER'] = df['TICKER'].fillna('').str.strip()
    df = df[~df['TICKER'].str.upper().isin(['', 'NONE', 'NA', 'N/A'])]

    if FILTER_YEAR:
        df = df[df['DATE'].dt.year == FILTER_YEAR]
    if FILTER_MONTHS:
        df = df[df['DATE'].dt.month.isin(FILTER_MONTHS)]

    df['TOTAL'] = df['SHARES'] * df['PRICE']
    if MIN_TOTAL_VALUE > 0:
        stats['dropped_below_min'] = int((df['TOTAL'] < MIN_TOTAL_VALUE).sum())
        df = df[df['TOTAL'] >= MIN_TOTAL_VALUE]

    df = df.sort_values('TOTAL', ascending=False).reset_index(drop=True)
    stats['final_transactions'] = len(df)
    return df, stats

def build_summary(df):
    """Aggregate by insider + company: total shares, DCA price, latest date."""
    g = (df.groupby(['OWNER', 'COMPANY', 'TICKER'], as_index=False)
           .agg(DATE=('DATE', 'max'),
                ROLE=('ROLE', 'first'),
                SHARES=('SHARES', 'sum'),
                TOTAL=('TOTAL', 'sum'),
                BUYS=('SHARES', 'size')))
    g['PRICE'] = g['TOTAL'] / g['SHARES']
    return g.sort_values('TOTAL', ascending=False).reset_index(drop=True)

# ---------------------------------------------------------------------------
# Excel output (same look as the original scripts)
# ---------------------------------------------------------------------------

HEADERS = ['Ticker', 'Company', 'Date', 'Owner', 'Role', 'Form/Buys',
           'Shares', 'Price', 'Total Value']

def _write_sheet(ws, rows, sixth_col_key):
    ws.append(HEADERS)
    for r in rows:
        ws.append([r['TICKER'], r['COMPANY'],
                   r['DATE'].to_pydatetime() if pd.notna(r['DATE']) else None,
                   r['OWNER'], r['ROLE'], r[sixth_col_key],
                   r['SHARES'], r['PRICE'], ''])
    for row in range(2, ws.max_row + 1):
        ws[f'I{row}'] = f'=G{row}*H{row}'

    header_font = Font(bold=True, color='FFFFFF', name='Arial', size=11)
    header_fill = PatternFill('solid', fgColor='2F5496')
    for col in range(1, 10):
        c = ws.cell(row=1, column=col)
        c.font, c.fill = header_font, header_fill
        c.alignment = Alignment(horizontal='center')

    data_font = Font(name='Arial', size=11)
    for row in range(2, ws.max_row + 1):
        for col in range(1, 10):
            ws.cell(row=row, column=col).font = data_font
        ws.cell(row=row, column=3).number_format = 'MM/DD/YYYY'
        ws.cell(row=row, column=7).number_format = '#,##0'
        ws.cell(row=row, column=8).number_format = '$#,##0.00'
        ws.cell(row=row, column=9).number_format = '$#,##0'

    for col_letter, w in {'A': 10, 'B': 35, 'C': 12, 'D': 34, 'E': 28,
                          'F': 10, 'G': 12, 'H': 12, 'I': 15}.items():
        ws.column_dimensions[col_letter].width = w
    ws.freeze_panes = 'A2'
    ws.auto_filter.ref = f'A1:I{ws.max_row}'

def build_excel(detail, summary, output_path):
    wb = Workbook()
    ws1 = wb.active
    ws1.title = 'Open Market Buys'
    _write_sheet(ws1, detail.to_dict('records'), 'FORM')

    ws2 = wb.create_sheet('Summary')
    _write_sheet(ws2, summary.to_dict('records'), 'BUYS')
    wb.save(output_path)

# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------

def main():
    data_path = sys.argv[1] if len(sys.argv) > 1 else DATA_DIR

    print('=' * 68)
    print('  SEC Form 4 - Individual Open Market Purchases (Bulk Data)')
    print('=' * 68)
    print(f'Data source : {data_path}')
    mode = ('Officers/Directors + individual-looking 10% owners'
            if INCLUDE_INDIVIDUAL_10PCT_OWNERS else 'Officers/Directors only (strict)')
    print(f'Filter mode : {mode}')
    if FILTER_MONTHS or FILTER_YEAR:
        print(f'Date filter : year={FILTER_YEAR or "any"} months={FILTER_MONTHS or "all"}')
    print()

    print('Loading tables...')
    tables = load_tables(data_path)
    for t in REQUIRED_TABLES:
        print(f'  {t:<16} {len(tables[t]):>9,} rows')
    print()

    print('Filtering...')
    detail, stats = build_dataset(tables)
    summary = build_summary(detail) if len(detail) else pd.DataFrame()

    print(f"  Form 4/4A filings in quarter        : {stats['form4_filings']:,}")
    print(f"  Code-P purchase rows                : {stats['p_transactions_raw']:,}")
    print(f"  Dropped (no usable price/shares)    : {stats['dropped_no_price']:,}")
    print(f"  Superseded by a 4/A amendment       : {stats['superseded_rows']:,}")
    print(f"  Dropped (entity/fund name)          : {stats['dropped_entity_name']:,}")
    if not INCLUDE_INDIVIDUAL_10PCT_OWNERS:
        print(f"  Dropped (10% owners, strict mode)   : {stats['dropped_strict_10pct']:,}")
    print(f"  Dropped ('Other' relationship only) : {stats['dropped_other_rel']:,}")
    if MIN_TOTAL_VALUE > 0:
        print(f"  Dropped (below ${MIN_TOTAL_VALUE:,} value)  : {stats.get('dropped_below_min', 0):,}")
    print(f"  FINAL purchase transactions         : {stats['final_transactions']:,}")
    print()

    if not len(detail):
        print('No qualifying purchases found. Nothing to export.')
        return

    label = Path(data_path).stem
    m = re.search(r'(\d{4})q(\d)', label, re.IGNORECASE)
    label = f'{m.group(1)}Q{m.group(2)}' if m else datetime.now().strftime('%Y%m%d_%H%M%S')
    if FILTER_MONTHS:
        label += '_M' + '-'.join(str(x) for x in FILTER_MONTHS)

    out = Path(OUTPUT_DIR) / f'Open_Market_Buys_Individuals_{label}.xlsx'
    build_excel(detail, summary, out)

    print(f'Excel report saved: {out}')
    print(f"  Tab 1 'Open Market Buys': {len(detail):,} transactions")
    print(f"  Tab 2 'Summary'         : {len(summary):,} insider/company combinations")
    print('\nDone!')

if __name__ == '__main__':
    main()
