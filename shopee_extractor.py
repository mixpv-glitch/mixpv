#!/usr/bin/env python3
"""
Shopee / Flash Express shipping label PDF extractor.
Extracts: tracking number, sender name/address, recipient name/address, Shopee order number.
Outputs results to Excel.

Usage:
    python shopee_extractor.py                        # process all PDFs in ./pdfs/
    python shopee_extractor.py invoice.pdf            # single file
    python shopee_extractor.py /path/to/folder        # batch folder
    python shopee_extractor.py *.pdf -o results.xlsx  # custom output name
"""

import re
import sys
import glob
from pathlib import Path
import pdfplumber
import pandas as pd


# ── regex patterns ────────────────────────────────────────────────────────────

RE_TRACKING   = re.compile(r'\b(TH[A-Z0-9]{8,})\b')
RE_ORDER_NO   = re.compile(r'Shopee\s+Order\s+No[.\s]+([A-Z0-9]+)', re.IGNORECASE)
RE_FROM_LABEL = re.compile(r'ผู้ส่ง\s*\(FROM\)\s*', re.IGNORECASE)
RE_TO_LABEL   = re.compile(r'ผู้รับ\s*\(TO\)\s*', re.IGNORECASE)
RE_PICKUP     = re.compile(r'PICKUP\s+DATE', re.IGNORECASE)


def clean(text: str) -> str:
    """Collapse whitespace and strip."""
    return re.sub(r'\s+', ' ', text or '').strip()


def extract_section_after(text: str, start_pattern: re.Pattern, end_pattern: re.Pattern) -> str:
    """Return text between start_pattern match and end_pattern match."""
    m_start = start_pattern.search(text)
    if not m_start:
        return ''
    after = text[m_start.end():]
    m_end = end_pattern.search(after)
    chunk = after[:m_end.start()] if m_end else after
    return clean(chunk)


def split_name_address(section: str) -> tuple[str, str]:
    """
    The first line (up to first newline or comma-group) is the name,
    the rest is the address.
    """
    # Name ends at first newline-equivalent. pdfplumber may join lines with spaces,
    # so we split on the first occurrence of a Thai address keyword.
    addr_start = re.search(
        r'(?:เลขที่|บ้านเลขที่|\d+[,/]|\d+\s*,|\bหมู่|ร้าน|ซอย|ถนน|ตำบล|อำเภอ)',
        section
    )
    if addr_start and addr_start.start() > 0:
        name    = clean(section[:addr_start.start()])
        address = clean(section[addr_start.start():])
    else:
        # fallback: split on first comma
        parts   = section.split(',', 1)
        name    = clean(parts[0])
        address = clean(parts[1]) if len(parts) > 1 else ''
    return name, address


def parse_label(text: str) -> dict:
    """Parse one shipping label page and return a dict of fields."""
    result = {
        'tracking_number': '',
        'shopee_order_no': '',
        'sender_name':     '',
        'sender_address':  '',
        'recipient_name':  '',
        'recipient_address': '',
    }

    # tracking number
    m = RE_TRACKING.search(text)
    if m:
        result['tracking_number'] = m.group(1)

    # Shopee order number
    m = RE_ORDER_NO.search(text)
    if m:
        result['shopee_order_no'] = m.group(1)

    # sender section: between FROM label and TO label
    from_section = extract_section_after(text, RE_FROM_LABEL, RE_TO_LABEL)
    if from_section:
        result['sender_name'], result['sender_address'] = split_name_address(from_section)

    # recipient section: between TO label and PICKUP DATE (or end)
    to_section = extract_section_after(text, RE_TO_LABEL, RE_PICKUP)
    if to_section:
        result['recipient_name'], result['recipient_address'] = split_name_address(to_section)

    return result


def process_pdf(pdf_path: Path) -> list[dict]:
    """Extract data from every page of a PDF that looks like a shipping label."""
    records = []
    with pdfplumber.open(pdf_path) as pdf:
        for page in pdf.pages:
            text = page.extract_text(layout=False) or ''
            if 'Shopee' not in text and 'ผู้ส่ง' not in text:
                continue  # skip non-label pages
            row = parse_label(text)
            row['source_file'] = pdf_path.name
            records.append(row)
    return records


def collect_pdfs(args: list[str]) -> list[Path]:
    """Resolve CLI arguments to a list of PDF paths."""
    paths = []
    for arg in args:
        p = Path(arg)
        if p.is_file() and p.suffix.lower() == '.pdf':
            paths.append(p)
        elif p.is_dir():
            paths.extend(sorted(p.glob('*.pdf')))
        else:
            # glob pattern
            paths.extend(Path(f) for f in glob.glob(arg) if f.endswith('.pdf'))
    return paths


def main():
    cli_args = sys.argv[1:]

    # strip -o / --output option
    output_file = 'shopee_orders.xlsx'
    if '-o' in cli_args:
        idx = cli_args.index('-o')
        output_file = cli_args[idx + 1]
        cli_args = cli_args[:idx] + cli_args[idx + 2:]
    elif '--output' in cli_args:
        idx = cli_args.index('--output')
        output_file = cli_args[idx + 1]
        cli_args = cli_args[:idx] + cli_args[idx + 2:]

    # default: look in ./pdfs/ folder
    if not cli_args:
        default_dir = Path('pdfs')
        if default_dir.exists():
            cli_args = [str(default_dir)]
        else:
            print("Usage: python shopee_extractor.py [pdf_file | folder | *.pdf] [-o output.xlsx]")
            print("       Put your PDF files in a 'pdfs/' folder and run without arguments.")
            sys.exit(1)

    pdf_files = collect_pdfs(cli_args)
    if not pdf_files:
        print("No PDF files found.")
        sys.exit(1)

    print(f"Processing {len(pdf_files)} PDF file(s)...")
    all_records = []
    for pdf_path in pdf_files:
        print(f"  → {pdf_path.name}")
        records = process_pdf(pdf_path)
        if records:
            all_records.extend(records)
            print(f"     {len(records)} label(s) found")
        else:
            print(f"     no labels detected")

    if not all_records:
        print("No data extracted.")
        sys.exit(1)

    df = pd.DataFrame(all_records, columns=[
        'source_file',
        'tracking_number',
        'shopee_order_no',
        'sender_name',
        'sender_address',
        'recipient_name',
        'recipient_address',
    ])

    with pd.ExcelWriter(output_file, engine='openpyxl') as writer:
        df.to_excel(writer, index=False, sheet_name='Shopee Labels')
        ws = writer.sheets['Shopee Labels']

        # auto-size columns
        for col in ws.columns:
            max_len = max(len(str(cell.value or '')) for cell in col)
            ws.column_dimensions[col[0].column_letter].width = min(max_len + 4, 60)

        # freeze header row
        ws.freeze_panes = 'A2'

    print(f"\nDone! {len(all_records)} record(s) saved to: {output_file}")


if __name__ == '__main__':
    main()
