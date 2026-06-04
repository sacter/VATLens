import os, sys
sys.path.insert(0, r'd:\code\pdf-read')
from extractor import process_multiple_pdfs

pdf_dir = r'd:\code\pdf-read\pdf'
pdfs = [os.path.join(pdf_dir, f) for f in sorted(os.listdir(pdf_dir)) if f.endswith('.pdf')]
result = process_multiple_pdfs(pdfs)

print('主表时间顺序:')
for item in result['main_table']:
    print(f'  {item.get("时间")}')

print('\n附列资料(一)一般计税:')
for item in result['schedule1']:
    print(f'  {item.get("时间")}')

print('\n附列资料(一)简易计税:')
for item in result['schedule1_simple']:
    print(f'  {item.get("时间")}')

print('\n附列资料(二):')
for item in result['schedule2']:
    print(f'  {item.get("时间")}  认证:{item.get("认证专票税额")}  旅客:{item.get("旅客运输税额")}')
