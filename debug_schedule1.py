# -*- coding: utf-8 -*-
import pdfplumber, re, sys

pdf_path = r'd:\code\pdf-read\pdf\1月增值税及附加税费申报（一般纳税人适用）-本部.pdf'

with pdfplumber.open(pdf_path) as pdf:
    for i, page in enumerate(pdf.pages):
        text = page.extract_text() or ''
        if '附列资料' not in text:
            continue
        print(f'=== Page {i+1} ===')
        tables = page.extract_tables()
        print(f'Tables: {len(tables)}')
        for ti, table in enumerate(tables):
            print(f'\nTable {ti} ({len(table)} rows):')
            for ri, row in enumerate(table):
                if row is None:
                    continue
                cells = []
                for ci, c in enumerate(row):
                    v = str(c).replace('\n','|') if c else ''
                    if len(v) > 35:
                        v = v[:35]+'..'
                    cells.append(f'[{ci}]{v}')
                print(f'  R{ri}: {" | ".join(cells)}')
        print()
