#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
shangshicollect - 上市公司财报数据采集工具

从上市公司年度报告PDF中批量提取财务数据，写入Excel并美化。
支持断点续传、异常值清洗、缺失公司扫描。

用法:
    python shangshicollect.py --excel input.xlsx --pdf-dir ./pdfs --output output.xlsx
    python shangshicollect.py --beautify file.xlsx
"""

import os
import re
import sys
import json
import time
import argparse
from pathlib import Path

# Windows encoding fix
if sys.platform == 'win32':
    sys.stdout.reconfigure(encoding='utf-8')
    sys.stderr.reconfigure(encoding='utf-8')

try:
    import pandas as pd
except ImportError:
    print("ERROR: pandas not installed. Run: pip install pandas openpyxl")
    sys.exit(1)

try:
    import PyPDF2
except ImportError:
    print("ERROR: PyPDF2 not installed. Run: pip install PyPDF2")
    sys.exit(1)

try:
    from openpyxl import load_workbook
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter
except ImportError:
    print("ERROR: openpyxl not installed. Run: pip install openpyxl")
    sys.exit(1)


# ============================================================
# Name normalization & matching
# ============================================================

def normalize_name(name):
    """Normalize company name for matching."""
    if not name:
        return ""
    name = str(name).strip()
    for ch in ['*', ' ', '　']:
        name = name.replace(ch, '')
    name = name.replace('Ａ', 'A').replace('Ｂ', 'B').replace('Ｃ', 'C')
    return name


def build_name_index(index_df):
    """Build name -> PDF path mapping from index CSV."""
    name_to_info = {}
    for _, row in index_df.iterrows():
        name = normalize_name(row['company_name'])
        path = row.get('local_file_path', '')
        if name and path:
            name_to_info[name] = {
                'path': str(path),
                'industry': str(row.get('industry', '')),
                'market_cap': parse_market_cap(row.get('market_cap')),
                'security_code': str(row.get('security_code', '')),
                'exchange': str(row.get('exchange', '')),
            }
    return name_to_info


def parse_market_cap(val):
    """Parse market cap value, handling '亿' suffix."""
    if val is None or (isinstance(val, float) and pd.isna(val)):
        return None
    try:
        s = str(val).replace('亿', '').replace(',', '').strip()
        return float(s)
    except:
        return None


def match_company(company_name, name_to_info):
    """Find PDF path for a company using fuzzy matching."""
    norm = normalize_name(company_name)

    # Exact match
    if norm in name_to_info:
        return name_to_info[norm]

    # Substring match
    for idx_name, info in name_to_info.items():
        if norm in idx_name or idx_name in norm:
            return info

    # Suffix-stripped match
    for suffix in ['股份', '集团', '科技', '电子', '光电', '能源', '材料', '医药', '生物']:
        norm2 = norm.replace(suffix, '')
        if len(norm2) >= 2:
            for idx_name, info in name_to_info.items():
                if norm2 in idx_name or idx_name in norm2:
                    return info

    return None


# ============================================================
# PDF text extraction
# ============================================================

def extract_text_from_pdf(pdf_path, max_pages=60):
    """Extract text from first N pages of a PDF."""
    texts = []
    try:
        with open(pdf_path, 'rb') as f:
            reader = PyPDF2.PdfReader(f)
            for i in range(min(max_pages, len(reader.pages))):
                try:
                    text = reader.pages[i].extract_text()
                    texts.append(text if text else "")
                except:
                    texts.append("")
    except:
        pass
    return texts


# ============================================================
# Financial data extraction
# ============================================================

def parse_number(s):
    """Parse a number string, removing commas and spaces."""
    if not s:
        return None
    s = s.replace(',', '').replace(' ', '').replace('　', '')
    try:
        return float(s)
    except:
        return None


def extract_net_profit(text_norm):
    """Extract net profit (归母净利润) in 亿元."""
    # Strategy 1: Narrative with 亿
    for pat in [
        r'归属于上市公司股东.*?净利润\s*([-+]?\d[\d,]*\.?\d*)\s*亿',
        r'归属于母公司.*?净利润\s*([-+]?\d[\d,]*\.?\d*)\s*亿',
        r'归母净利润\s*([-+]?\d[\d,]*\.?\d*)\s*亿',
    ]:
        m = re.search(pat, text_norm)
        if m:
            val = parse_number(m.group(1))
            if val and abs(val) > 0.01:
                return val

    # Strategy 2: Table with unit header
    pat = r'归属于上市公司股东.*?净利润\s*[（(]?[元千亿百万元]*[)）]?\s*([\d,]+\.?\d*)'
    m = re.search(pat, text_norm, re.DOTALL)
    if m:
        val = parse_number(m.group(1))
        if val:
            return val / 1e8 if val > 1e6 else val

    return None


def extract_net_profit_growth(text_norm):
    """Extract net profit growth rate (%)."""
    for pat, decline in [
        (r'归属于.*?净利润.*?同比下降\s*([\d.]+)\s*%', True),
        (r'归属于.*?净利润.*?同比增长\s*([\d.]+)\s*%', False),
        (r'归母净利润.*?同比下降\s*([\d.]+)\s*%', True),
        (r'归母净利润.*?同比增长\s*([\d.]+)\s*%', False),
    ]:
        m = re.search(pat, text_norm)
        if m:
            return -float(m.group(1)) if decline else float(m.group(1))

    # Fallback: table format
    pat = r'归属于上市公司股东.*?净利润\s+[\d,]+\.?\d*\s+[\d,]+\.?\d*\s+([-+]?\d+\.?\d*)'
    m = re.search(pat, text_norm, re.DOTALL)
    if m:
        val = parse_number(m.group(1))
        if val and abs(val) < 1000:
            return val

    return None


def extract_rd_investment(text_norm):
    """Extract R&D investment in 亿元."""
    # Strategy 1: With explicit unit
    pat = r'研发投入金额[（(]?(千元|万元|亿元|元|百万)[)）]?\s*([\d,]+\.?\d*)'
    m = re.search(pat, text_norm)
    if m:
        unit, val_str = m.group(1), m.group(2)
        val = parse_number(val_str)
        if val:
            if unit == '千元':
                return val / 10000
            elif unit == '万元':
                return val / 10000
            elif unit == '亿元':
                return val
            elif unit == '百万':
                return val / 100
            elif unit == '元':
                return val / 1e8

    # Strategy 2: 研发投入合计 / 研发投入金额 without unit
    for pat in [r'研发投入合计\s*([\d,]+\.?\d*)', r'研发投入金额\s*([\d,]+\.?\d*)']:
        m = re.search(pat, text_norm)
        if m:
            val = parse_number(m.group(1))
            if val:
                return val / 1e8 if val > 1e6 else val

    # Strategy 3: Narrative with 亿
    pat = r'研发投入\s*([\d,]+\.?\d*)\s*亿'
    m = re.search(pat, text_norm)
    if m:
        val = parse_number(m.group(1))
        if val and val > 0:
            return val

    # Strategy 4: 研发费用 fallback
    pat = r'研发费用\s*([\d,]{4,}\.?\d*)'
    m = re.search(pat, text_norm)
    if m:
        val = parse_number(m.group(1))
        if val:
            return val / 1e8 if val > 1e6 else val

    return None


def extract_rd_personnel(text_norm):
    """Extract R&D personnel count (2025 and calculate new vs 2024)."""
    # Pattern 1: Table with two years "研发人员数量（人） 6,511 4,583"
    for pat in [
        r'研发人员数量[（(]人[)）]\s*([\d,]+)\s+([\d,]+)',
        r'研发人员数量\s*([\d,]+)\s+([\d,]+)',
        r'研发人员[（(]人[)）]\s*([\d,]+)\s+([\d,]+)',
    ]:
        m = re.search(pat, text_norm)
        if m:
            v25 = parse_number(m.group(1))
            v24 = parse_number(m.group(2))
            personnel_2025 = int(v25) if v25 and v25 > 10 else None
            new_personnel = None
            if personnel_2025 and v24 and v24 > 10:
                new_personnel = personnel_2025 - int(v24)
            return personnel_2025, new_personnel

    # Pattern 2: "公司研发人员的数量 806"
    pat = r'公司研发人员.*?数量\s*([\d,]+)'
    m = re.search(pat, text_norm)
    if m:
        val = parse_number(m.group(1))
        if val and val > 10:
            return int(val), None

    return None, None


def extract_rd_ratio(text_norm):
    """Extract R&D expense / revenue ratio (%)."""
    patterns = [
        r'研发投入总额占营业收入比例[（(]?%[)）]?\s*([\d.]+)',
        r'研发投入占营业收入比例[（(]?%[)）]?\s*([\d.]+)',
        r'研发费用占营业收入比例[（(]?%[)）]?\s*([\d.]+)',
        r'研发投入占营业收入比例\s*([\d.]+)\s*%',
        r'研发费用占营业收入比例\s*([\d.]+)\s*%',
        r'研发投入占.*?收入比例\s*([\d.]+)',
        r'研发费用占.*?收入比例\s*([\d.]+)',
    ]
    for pat in patterns:
        m = re.search(pat, text_norm)
        if m:
            val = float(m.group(1))
            if 0 < val < 50:
                return val
    return None


def extract_all_data(pdf_path):
    """Extract all financial data from a single PDF."""
    result = {
        'net_profit': None,
        'net_profit_growth': None,
        'rd_investment': None,
        'rd_personnel_2025': None,
        'rd_personnel_new': None,
        'rd_ratio': None,
    }

    texts = extract_text_from_pdf(pdf_path)
    if not texts:
        return result

    text_norm = "\n".join(texts).replace('\n', ' ')

    result['net_profit'] = extract_net_profit(text_norm)
    result['net_profit_growth'] = extract_net_profit_growth(text_norm)
    result['rd_investment'] = extract_rd_investment(text_norm)
    result['rd_personnel_2025'], result['rd_personnel_new'] = extract_rd_personnel(text_norm)
    result['rd_ratio'] = extract_rd_ratio(text_norm)

    return result


def extract_personnel_only(pdf_path):
    """Quick extraction: only R&D personnel count."""
    texts = extract_text_from_pdf(pdf_path, max_pages=40)
    if not texts:
        return None
    text_norm = "\n".join(texts).replace('\n', ' ')
    for pat in [
        r'研发人员数量[（(]人[)）]\s*([\d,]+)',
        r'公司研发人员.*?数量\s*([\d,]+)',
        r'研发人员[（(]人[)）]\s*([\d,]+)',
        r'研发人员数量\s*([\d,]+)',
    ]:
        m = re.search(pat, text_norm)
        if m:
            val = parse_number(m.group(1))
            if val and val > 10:
                return int(val)
    return None


# ============================================================
# Outlier cleaning
# ============================================================

def clean_outlier(value, max_val=5000, market_cap=None, cap_ratio=5):
    """Clean outlier values based on sanity checks."""
    if value is None:
        return None
    if abs(value) > max_val:
        return None
    if market_cap and market_cap > 0 and abs(value) > market_cap * cap_ratio:
        return None
    return value


# ============================================================
# Cache management
# ============================================================

def load_cache(path):
    """Load JSON cache file."""
    if os.path.exists(path):
        with open(path, 'r', encoding='utf-8') as f:
            return json.load(f)
    return {}


def save_cache(cache, path):
    """Save JSON cache file."""
    with open(path, 'w', encoding='utf-8') as f:
        json.dump(cache, f, ensure_ascii=False, indent=2)


# ============================================================
# Excel beautification
# ============================================================

def auto_width(ws, min_width=8, max_width=40):
    """Auto-fit column widths based on content."""
    for col_idx in range(1, ws.max_column + 1):
        col_letter = get_column_letter(col_idx)
        max_len = min_width
        for row in ws.iter_rows(min_col=col_idx, max_col=col_idx, min_row=1, max_row=min(ws.max_row, 200)):
            for cell in row:
                if cell.value:
                    val = str(cell.value)
                    width = sum(2 if ord(ch) > 127 else 1 for ch in val)
                    max_len = max(max_len, width)
        ws.column_dimensions[col_letter].width = min(max_len + 2, max_width)


def beautify_sheet(ws):
    """Apply formatting to a worksheet."""
    header_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
    header_font = Font(name="微软雅黑", size=11, bold=True, color="FFFFFF")
    header_alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    data_font = Font(name="微软雅黑", size=10)
    data_alignment = Alignment(vertical="center", wrap_text=True)
    center_alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    thin_border = Border(
        left=Side(style='thin', color='D0D0D0'),
        right=Side(style='thin', color='D0D0D0'),
        top=Side(style='thin', color='D0D0D0'),
        bottom=Side(style='thin', color='D0D0D0'),
    )
    alt_fill = PatternFill(start_color="F2F7FB", end_color="F2F7FB", fill_type="solid")

    # Identify column types
    pct_cols = set()
    num_cols = set()
    for col_idx in range(1, ws.max_column + 1):
        header_val = str(ws.cell(row=1, column=col_idx).value or '')
        if '（%）' in header_val or '增速' in header_val or '比例' in header_val:
            pct_cols.add(col_idx)
        elif '（亿' in header_val:
            num_cols.add(col_idx)

    # Format header
    for cell in ws[1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = header_alignment
        cell.border = thin_border

    # Format data rows
    for row_idx in range(2, ws.max_row + 1):
        is_alt = row_idx % 2 == 0
        for col_idx in range(1, ws.max_column + 1):
            cell = ws.cell(row=row_idx, column=col_idx)
            cell.font = data_font
            cell.border = thin_border

            if col_idx in num_cols:
                cell.alignment = center_alignment
                if cell.value is not None and isinstance(cell.value, (int, float)):
                    cell.number_format = '#,##0.00'
            elif col_idx in pct_cols:
                cell.alignment = center_alignment
                if cell.value is not None and isinstance(cell.value, (int, float)):
                    cell.number_format = '0.00'
            else:
                cell.alignment = data_alignment

            if is_alt:
                cell.fill = alt_fill

    ws.freeze_panes = 'A2'


def beautify_excel(filepath):
    """Beautify all sheets in an Excel file."""
    print(f"  Loading {filepath}...", flush=True)
    wb = load_workbook(filepath)
    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        print(f"  Formatting: {sheet_name} ({ws.max_row} rows x {ws.max_column} cols)", flush=True)
        beautify_sheet(ws)
        auto_width(ws)
    wb.save(filepath)
    print(f"  Saved: {filepath}", flush=True)


# ============================================================
# Main workflow
# ============================================================

def cmd_extract(args):
    """Extract financial data for companies already in Excel."""
    print("=" * 60, flush=True)
    print("Step 1: Extract financial data from PDFs", flush=True)
    print("=" * 60, flush=True)

    pdf_dir = Path(args.pdf_dir)
    index_file = pdf_dir / "annual_reports_index.csv"
    cache_dir = Path(args.cache_dir) if args.cache_dir else Path(args.excel).parent
    cache_file = cache_dir / "extraction_cache.json"

    print(f"\n  Loading Excel: {args.excel}", flush=True)
    df = pd.read_excel(args.excel, sheet_name='完整数据')
    print(f"  Companies: {len(df)}", flush=True)

    print(f"\n  Loading index: {index_file}", flush=True)
    index_df = pd.read_csv(index_file)
    name_to_info = build_name_index(index_df)
    print(f"  Indexed: {len(name_to_info)}", flush=True)

    cache = load_cache(cache_file)
    print(f"  Cache: {len(cache)} entries", flush=True)

    results = []
    success = fail = 0
    total_start = time.time()

    for idx, row in df.iterrows():
        company = str(row['公司名字']).strip()

        if company in cache:
            results.append(cache[company])
            if any(v is not None for v in cache[company].values() if v is not None):
                success += 1
            else:
                fail += 1
            continue

        info = match_company(company, name_to_info)
        if not info:
            result = {k: None for k in ['net_profit', 'net_profit_growth', 'rd_investment', 'rd_personnel_2025', 'rd_personnel_new', 'rd_ratio']}
            cache[company] = result
            results.append(result)
            fail += 1
            continue

        pdf_path = pdf_dir / info['path']
        if not pdf_path.exists():
            result = {k: None for k in ['net_profit', 'net_profit_growth', 'rd_investment', 'rd_personnel_2025', 'rd_personnel_new', 'rd_ratio']}
            cache[company] = result
            results.append(result)
            fail += 1
            continue

        start = time.time()
        result = extract_all_data(str(pdf_path))
        elapsed = time.time() - start

        # Clean outliers using market cap
        mcap = info.get('market_cap')
        result['net_profit'] = clean_outlier(result['net_profit'], 5000, mcap, 10)
        result['rd_investment'] = clean_outlier(result['rd_investment'], 5000, mcap, 5)

        has_data = any(v is not None for v in result.values())
        if has_data:
            success += 1
        else:
            fail += 1

        cache[company] = result
        results.append(result)

        if (idx + 1) % 10 == 0:
            save_cache(cache, cache_file)
            elapsed_total = time.time() - total_start
            rate = (idx + 1) / elapsed_total
            eta = (len(df) - idx - 1) / rate / 60
            print(f"  [{idx+1}/{len(df)}] {company}: profit={result['net_profit']}, rd={result['rd_investment']}亿, staff={result['rd_personnel_2025']} ({elapsed:.1f}s, ETA: {eta:.0f}min)", flush=True)

    save_cache(cache, cache_file)
    total_elapsed = time.time() - total_start
    print(f"\n  Done: {success} success, {fail} no data ({total_elapsed:.0f}s)", flush=True)

    # Add columns to DataFrame
    df['2025年净利润（亿）'] = [r.get('net_profit') for r in results]
    df['净利润增速（%）'] = [r.get('net_profit_growth') for r in results]
    df['25年研发经费（亿元）'] = [r.get('rd_investment') for r in results]
    df['研发人员数量'] = [r.get('rd_personnel_2025') for r in results]
    df['25年新增研发人员'] = [r.get('rd_personnel_new') for r in results]
    df['研发费用占营收比例（%）'] = [r.get('rd_ratio') for r in results]

    return df


def cmd_scan_missing(args):
    """Scan index for companies not in Excel with R&D personnel >= threshold."""
    print("\n" + "=" * 60, flush=True)
    print(f"Step 2: Scan for missing companies (R&D >= {args.min_rd})", flush=True)
    print("=" * 60, flush=True)

    pdf_dir = Path(args.pdf_dir)
    index_file = pdf_dir / "annual_reports_index.csv"
    cache_dir = Path(args.cache_dir) if args.cache_dir else Path(args.excel).parent
    scan_cache_file = cache_dir / "new_rd_companies.json"

    df = pd.read_excel(args.output or args.excel, sheet_name='完整数据')
    current_names = set(normalize_name(str(n)) for n in df['公司名字'])
    print(f"  Current companies: {len(current_names)}", flush=True)

    index_df = pd.read_csv(index_file)
    name_to_info = build_name_index(index_df)
    print(f"  Total indexed: {len(index_df)}", flush=True)

    candidates = []
    for _, row in index_df.iterrows():
        name = normalize_name(row['company_name'])
        if name and name not in current_names:
            candidates.append({
                'name': row['company_name'],
                'norm_name': name,
                'info': name_to_info.get(name, {}),
            })
    print(f"  Candidates: {len(candidates)}", flush=True)

    scan_cache = load_cache(scan_cache_file)
    print(f"  Scan cache: {len(scan_cache)}", flush=True)

    found = []
    scanned = 0
    total_start = time.time()

    for idx, cand in enumerate(candidates):
        name = cand['name']

        if name in scan_cache:
            cached = scan_cache[name]
            if cached.get('rd_personnel') and cached['rd_personnel'] >= args.min_rd:
                found.append({**cand, **cached})
            scanned += 1
            continue

        info = cand['info']
        if not info or not info.get('path'):
            scan_cache[name] = {'rd_personnel': None}
            scanned += 1
            continue

        pdf_path = pdf_dir / info['path']
        if not pdf_path.exists():
            scan_cache[name] = {'rd_personnel': None}
            scanned += 1
            continue

        personnel = extract_personnel_only(str(pdf_path))

        if personnel and personnel >= args.min_rd:
            data = extract_all_data(str(pdf_path))
            mcap = info.get('market_cap')
            data['net_profit'] = clean_outlier(data['net_profit'], 5000, mcap, 10)
            data['rd_investment'] = clean_outlier(data['rd_investment'], 5000, mcap, 5)
            scan_cache[name] = data
            found.append({**cand, **data})
            print(f"  FOUND: {name} - R&D={personnel}, profit={data['net_profit']}亿, rd={data['rd_investment']}亿", flush=True)
        else:
            scan_cache[name] = {'rd_personnel': personnel}

        scanned += 1
        if scanned % 100 == 0:
            save_cache(scan_cache, scan_cache_file)
            elapsed = time.time() - total_start
            rate = scanned / elapsed
            eta = (len(candidates) - scanned) / rate / 60
            print(f"  [{scanned}/{len(candidates)}] Found: {len(found)} ({elapsed:.0f}s, ETA: {eta:.0f}min)", flush=True)

    save_cache(scan_cache, scan_cache_file)
    total_elapsed = time.time() - total_start
    print(f"\n  Done: Scanned {scanned} in {total_elapsed:.0f}s, Found {len(found)} companies", flush=True)

    # Append found companies to DataFrame
    if found:
        new_rows = []
        for f in found:
            idx_info = f.get('info', {})
            new_rows.append({
                '一级行业': idx_info.get('industry', ''),
                '概念行业': '',
                '产业链位置': '',
                '公司名字': f['name'],
                '省份': '',
                '城市': '',
                '公司简述': '',
                '市值（亿）': idx_info.get('market_cap'),
                '研发人数': f.get('rd_personnel'),
                '25年研发经费（万）': None,
                '25年报主要研发项目': None,
                '2025年净利润（亿）': f.get('net_profit'),
                '净利润增速（%）': f.get('net_profit_growth'),
                '25年研发经费（亿元）': f.get('rd_investment'),
                '研发人员数量': f.get('rd_personnel'),
                '25年新增研发人员': None,
                '研发费用占营收比例（%）': f.get('rd_ratio'),
            })
        new_df = pd.DataFrame(new_rows)
        df = pd.concat([df, new_df], ignore_index=True)
        print(f"  Added {len(new_rows)} companies to DataFrame", flush=True)

    return df


def save_excel(df, output_path, input_path):
    """Save DataFrame to Excel, preserving other sheets from input."""
    print(f"\n  Saving to: {output_path}", flush=True)
    with pd.ExcelWriter(output_path, engine='openpyxl') as writer:
        df.to_excel(writer, sheet_name='完整数据', index=False)
        try:
            xl = pd.ExcelFile(input_path)
            for sheet in xl.sheet_names:
                if sheet != '完整数据':
                    sheet_df = pd.read_excel(input_path, sheet_name=sheet)
                    sheet_df.to_excel(writer, sheet_name=sheet, index=False)
        except:
            pass
    print(f"  Saved: {output_path}", flush=True)


def main():
    parser = argparse.ArgumentParser(
        description='shangshicollect - 上市公司财报数据采集工具',
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
示例:
  python shangshicollect.py --excel data.xlsx --pdf-dir ./pdfs --output result.xlsx
  python shangshicollect.py --excel data.xlsx --pdf-dir ./pdfs --extract-only
  python shangshicollect.py --excel data.xlsx --pdf-dir ./pdfs --scan-missing --min-rd 300
  python shangshicollect.py --beautify result.xlsx
        """
    )

    parser.add_argument('--excel', help='输入Excel文件路径')
    parser.add_argument('--pdf-dir', help='年报PDF所在目录（含annual_reports_index.csv）')
    parser.add_argument('--output', help='输出文件路径')
    parser.add_argument('--extract-only', action='store_true', help='仅提取数据，不扫描缺失公司')
    parser.add_argument('--scan-missing', action='store_true', help='扫描index中未收录的公司')
    parser.add_argument('--min-rd', type=int, default=300, help='扫描时的最低研发人员数（默认300）')
    parser.add_argument('--beautify', help='仅美化指定Excel文件')
    parser.add_argument('--cache-dir', help='缓存目录')

    args = parser.parse_args()

    # Beautify-only mode
    if args.beautify:
        beautify_excel(args.beautify)
        return

    # Validate required args
    if not args.excel or not args.pdf_dir:
        parser.error("--excel and --pdf-dir are required (unless using --beautify)")

    if not args.output:
        stem = Path(args.excel).stem
        args.output = str(Path(args.excel).parent / f"{stem}_补充版.xlsx")

    start_time = time.time()

    # Step 1: Extract data
    df = cmd_extract(args)

    # Step 2: Scan missing (if requested)
    if not args.extract_only:
        df = cmd_scan_missing(args)

    # Step 3: Save Excel
    print("\n" + "=" * 60, flush=True)
    print("Step 3: Save Excel", flush=True)
    print("=" * 60, flush=True)
    save_excel(df, args.output, args.excel)

    # Step 4: Beautify
    print("\n" + "=" * 60, flush=True)
    print("Step 4: Beautify Excel", flush=True)
    print("=" * 60, flush=True)
    beautify_excel(args.output)

    total = time.time() - start_time
    print(f"\n{'=' * 60}", flush=True)
    print(f"All done in {total:.0f}s", flush=True)
    print(f"Output: {args.output}", flush=True)
    print(f"Total companies: {len(df)}", flush=True)
    print(f"{'=' * 60}", flush=True)


if __name__ == '__main__':
    main()
