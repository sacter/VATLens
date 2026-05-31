"""测试脚本 - 用实际PDF验证提取结果"""
import json
from extractor import process_pdf

result = process_pdf(r'd:\code\pdf-read\增值税及附加税费申报表（一般纳税人适用）6月.pdf')

print('=== 主表 ===')
if result['main_table']:
    for k, v in result['main_table'][0].items():
        print(f'  {k}: {v}')
else:
    print('  无数据')

print()
print('=== 附列资料一 ===')
for item in result['schedule1']:
    name = item.get('孙级', '')
    vals = [
        item.get('专用发票销售额', ''),
        item.get('专用发票销项税额', ''),
        item.get('其他发票销售额', ''),
        item.get('其他发票销项税额', ''),
        item.get('未开具发票销售额', ''),
        item.get('未开具发票销项税额', ''),
    ]
    print(f'  {name}: {vals}')

print()
print('=== 错误 ===')
for err in result['errors']:
    print(f'  {err}')
