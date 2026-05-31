import os, sys
sys.path.insert(0, r'd:\code\pdf-read')
from extractor import process_multiple_pdfs
from excel_writer import save_to_excel

pdf_dir = r'd:\code\pdf-read\pdf'
pdfs = [os.path.join(pdf_dir, f) for f in sorted(os.listdir(pdf_dir)) if f.endswith('.pdf')]
print(f'Found {len(pdfs)} PDFs')
result = process_multiple_pdfs(pdfs)

output = os.path.join(pdf_dir, '..', 'test_output.xlsx')
save_to_excel(result, output)
print(f'Saved to {output}')

# Print schedule1 summary
for item in result['schedule1']:
    print(f'  时间: {item.get("时间")}')
    for cat in ['13%税率的货物及加工修理修配劳务', '13%税率的服务、不动产和无形资产',
                '9%税率的货物及加工修理修配劳务', '9%税率的服务、不动产和无形资产',
                '6%税率的货物及加工修理修配劳务']:
        vals = item.get(cat, [None]*6)
        non_zero = [v for v in vals if v and v != 0]
        if non_zero:
            print(f'    {cat}: {vals}')
