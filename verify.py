"""Audit saved worksheet values in the supplied Excel files, without modifying them."""
from pathlib import Path
from xml.etree import ElementTree as ET
from zipfile import ZipFile
import re


def read(filename, index):
    # The input export uses Sheet1. Cleaned_Data is the fifth saved worksheet.
    with ZipFile(filename) as book:
        strings = [''.join(item.itertext()) for item in ET.fromstring(book.read('xl/sharedStrings.xml'))]
        sheet = ET.fromstring(book.read(f'xl/worksheets/sheet{index}.xml'))

    def value(cell):
        text = cell.findtext('{*}v')
        return strings[int(text)] if cell.get('t') == 's' else text

    rows = [
        {re.sub('[0-9]', '', cell.get('r')): value(cell) for cell in row.findall('{*}c')}
        for row in sheet.findall('.//{*}row')
    ]
    return rows[0], rows[1:]


if __name__ == "__main__":
    base = Path(__file__).parent / 'datasets'
    header, raw = read(base/'raw_file/Product-Sales_Raw.xlsx', 1)
    fields, clean = read(base/'cleaned_dataset/Product_Sales_Cleaned.xlsx', 5)
    assert len(raw) == 1502 and len({r['N'] for r in raw}) == 1500
    assert len({tuple(r.get(k) for k in header) for r in raw}) == 1500
    assert len(clean) == len({r['S'] for r in clean}) == 1500
    assert sum(not r.get(k) for r in raw for k in header) == 378
    assert sum(r.get('Q') == 'No Promotion' for r in clean) == 370
    assert sum(not r.get(k) or r[k].lower() == 'null' for r in clean for k in fields) == 8
    assert sum(int(r['R']) for r in clean) == 372
    assert sum(int(r['G']) for r in clean) == 15616
    sales = sum(float(r['O']) for r in clean)
    assert round(sales, 2) == 4379992.43
    differences = [abs(float(r['O']) - float(r['G'])*float(r['H'])*(1-float(r['L']))) for r in clean]
    assert sum(x > 0.01 for x in differences) == 1 and round(max(differences),2) == 10.93
    print(f'{len(clean)} orders | {sales:,.2f} sales | one pricing exception of {max(differences):.2f}')
