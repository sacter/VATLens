"""调试脚本 - 查看pdfplumber从PDF中提取的原始内容"""
import pdfplumber
import sys
import os

# 查找PDF文件
pdf_dir = r'd:\code\pdf-read'
pdf_files = [f for f in os.listdir(pdf_dir) if f.endswith('.pdf')]
if not pdf_files:
    # 尝试其他位置
    for d in [r'd:\code', r'd:\Downloads', r'C:\Users\Administrator\Desktop', r'C:\Users\Administrator\Downloads']:
        if os.path.exists(d):
            pdf_files = [f for f in os.listdir(d) if f.endswith('.pdf')]
            if pdf_files:
                pdf_dir = d
                break

if not pdf_files:
    print("未找到PDF文件，请将PDF放在脚本同目录下")
    sys.exit(1)

pdf_path = os.path.join(pdf_dir, pdf_files[0])
print(f"使用PDF: {pdf_path}")
print("=" * 60)

with pdfplumber.open(pdf_path) as pdf:
    for page_idx, page in enumerate(pdf.pages):
        text = page.extract_text() or ""
        page_type = "未知"
        if "增值税及附加税费申报表附列资料（一）" in text[:500]:
            page_type = "附列资料一"
        elif "增值税及附加税费申报表" in text[:500] and "附列资料" not in text[:500]:
            page_type = "主表"

        print(f"\n{'='*60}")
        print(f"第{page_idx+1}页 - 识别为: {page_type}")
        print(f"{'='*60}")

        # 显示前1500字符的文本
        print("\n--- 文本前1500字符 ---")
        print(text[:1500])

        # 显示表格结构
        tables = page.extract_tables()
        print(f"\n--- 表格数量: {len(tables)} ---")
        for t_idx, table in enumerate(tables):
            if not table:
                continue
            print(f"\n表格{t_idx+1} (行数={len(table)}, 列数={len(table[0]) if table else 0}):")
            # 只显示前10行
            for r_idx, row in enumerate(table[:10]):
                cells = [str(c)[:30] if c else '' for c in row]
                print(f"  行{r_idx}: {cells}")
            if len(table) > 10:
                print(f"  ... 还有{len(table)-10}行")
