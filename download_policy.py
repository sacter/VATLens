#!/usr/bin/env python3
"""
国家税务总局政策法规下载工具
===============================
根据搜索关键词，自动从 chinatax.gov.cn 获取政策法规数据，
生成 Excel 汇总表，并逐条下载为 .doc 格式文件。

用法：python3 download_policy.py
运行后输入搜索关键词（如「股权激励」「资管产品」「增值税优惠」），按回车执行。

参考：plan.md（同目录下）
"""

import json
import os
import re
import sys
import time
import base64
import requests
from openpyxl import Workbook
from openpyxl.styles import Font
from urllib.parse import urljoin

# ============================================================
# 配置
# ============================================================
BASE_DIR = os.path.dirname(os.path.abspath(__file__))

HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/131.0.0.0 Safari/537.36"
    ),
    "Accept": "application/json, text/plain, */*",
    "Referer": "https://www.chinatax.gov.cn/",
    "Origin": "https://www.chinatax.gov.cn",
}

PAGE_HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/131.0.0.0 Safari/537.36"
    ),
    "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
    "Accept-Language": "zh-CN,zh;q=0.9,en;q=0.8",
    "Referer": "https://www.chinatax.gov.cn/",
}

API_URL = (
    "https://www.chinatax.gov.cn/search5/search/s"
    "?siteCode=bm29000002"
    "&column=%E6%94%BF%E7%AD%96%E6%B3%95%E8%A7%84,%E6%94%BF%E7%AD%96%E8%A7%A3%E8%AF%BB,%E6%94%BF%E7%AD%96%E6%8C%87%E5%BC%95"
    "&label=%E6%96%87%E5%AD%97%E6%94%BF%E7%AD%96%E8%A7%A3%E8%AF%BB,%E6%B3%95%E5%BE%8B,%E8%A1%8C%E6%94%BF%E6%B3%95%E8%A7%84,%E5%9B%BD%E5%8A%A1%E9%99%A2%E6%96%87%E4%BB%B6,%E7%A8%8E%E5%8A%A1%E9%83%A8%E9%97%A8%E8%A7%84%E7%AB%A0,%E7%A8%8E%E5%8A%A1%E8%A7%84%E8%8C%83%E6%80%A7%E6%96%87%E4%BB%B6,%E8%B4%A2%E7%A8%8E%E6%96%87%E4%BB%B6,%E5%85%B6%E4%BB%96%E6%96%87%E4%BB%B6,%E5%B7%A5%E4%BD%9C%E9%80%9A%E7%9F%A5,%E6%94%BF%E7%AD%96%E6%8C%87%E5%BC%95"
    "&searchWord={searchWord}"
    "&wordPlace=0"
    "&orderBy=5"
    "&likeDoc=0"
    "&indexCode=1"
    "&participleRule=5"
    "&pageNum={pageNum}"
    "&searchSiteName=GSFFK"
)

# ============================================================
# 工具函数
# ============================================================

def strip_html_tags(text):
    """去除 HTML 标签（如 <span>）"""
    return re.sub(r"<[^>]+>", "", text).strip()


def sanitize_filename(name):
    """去除文件名中的非法字符"""
    name = re.sub(r'[\\/:*?"<>|]', "", name).strip()
    return name[:200] if len(name) > 200 else name


# ============================================================
# 第 1 步：获取 API 数据（分页 + 防反爬 + 重试）
# ============================================================

def fetch_api_page(search_word, page_num, retries=3):
    """请求单页 API，带重试机制"""
    url = API_URL.format(searchWord=search_word, pageNum=page_num)
    for attempt in range(retries):
        try:
            resp = requests.get(url, headers=HEADERS, timeout=30)
            resp.raise_for_status()
            return resp.json()
        except Exception as e:
            print(f"    ⚠ 第 {page_num + 1} 页第 {attempt + 1}/{retries} 次失败: {e}")
            if attempt < retries - 1:
                time.sleep(2 ** attempt)  # 1s / 2s / 4s
    raise Exception(f"第 {page_num + 1} 页请求失败（已重试 {retries} 次）")


def fetch_all_data(search_word):
    """获取全部政策数据，返回记录列表"""
    print(f"\n{'=' * 60}")
    print(f"  🔍 搜索关键词: {search_word}")
    print(f"{'=' * 60}")

    # 2.1 首次请求 pageNum=0
    print("\n📡 [步骤 1/4] 请求 API 数据...")
    print(f"  → pageNum=0 …")
    data = fetch_api_page(search_word, 0)

    # 2.3 前置校验：打印关键字段信息
    sra = data.get("searchResultAll", {})
    total = sra.get("total", 0)
    records = sra.get("searchTotal", [])
    print(f"    ✓ searchResultAll.total = {total}")
    print(f"    ✓ searchResultAll.searchTotal 本页条数 = {len(records)}")
    if records:
        r0 = records[0]
        gd = r0.get("govDoc", {})
        print(f"    ✓ 字段校验: title={strip_html_tags(r0.get('title', ''))[:30]}...")
        print(f"                 govDoc.docNum={gd.get('docNum', '(空)') if isinstance(gd, dict) else '(非dict)'}")
        print(f"                 url={r0.get('url', '(空)')[:50]}...")

    # 2.2 计算分页
    PAGE_SIZE = 10
    total_pages = max(1, -(-total // PAGE_SIZE))  # ceil
    print(f"\n  📊 总条数: {total}，总页数: {total_pages}")

    all_records = list(records)

    # 循环请求剩余页面
    for p in range(1, total_pages):
        delay = 0.5 + (p % 3) * 0.3  # 500ms ~ 1s 间隔
        time.sleep(delay)
        print(f"  → pageNum={p} …")
        page_data = fetch_api_page(search_word, p)
        page_records = page_data.get("searchResultAll", {}).get("searchTotal", [])
        print(f"    获取 {len(page_records)} 条")
        all_records.extend(page_records)

    print(f"\n  ✅ 数据获取完成，共计 {len(all_records)} 条")
    return all_records


# ============================================================
# 第 2 步：生成 Excel 汇总表
# ============================================================

def generate_excel(records, search_word, folder_path):
    """生成政策总结 Excel 文件"""
    excel_path = os.path.join(folder_path, f"{search_word}政策总结.xlsx")
    print(f"\n📊 [步骤 2/4] 生成 Excel: {excel_path}")

    wb = Workbook()
    ws = wb.active
    ws.title = f"{search_word}政策总结"

    # 表头
    headers = ["序号", "文件全称（文号）", "官方原文链接", "本地文件链接"]
    header_font = Font(bold=True, size=11)
    for col_idx, h in enumerate(headers, 1):
        cell = ws.cell(row=1, column=col_idx, value=h)
        cell.font = header_font

    # 列宽
    ws.column_dimensions["A"].width = 6
    ws.column_dimensions["B"].width = 70
    ws.column_dimensions["C"].width = 55
    ws.column_dimensions["D"].width = 55

    for idx, record in enumerate(records, 1):
        title = strip_html_tags(record.get("title", ""))
        gov_doc = record.get("govDoc")
        doc_num = ""
        if isinstance(gov_doc, dict):
            doc_num = gov_doc.get("docNum", "")
        url = record.get("url", "")

        full_name = f"《{title}》（{doc_num}）" if doc_num else f"《{title}》"
        ws.append([idx, full_name, url, ""])

    wb.save(excel_path)
    print(f"  ✅ 已保存 {len(records)} 条记录")
    return excel_path


# ============================================================
# 第 3 步：下载 .doc 文件（wordExport 模拟）
# ============================================================

# --- HTML 解析（深度计数法） ---

def find_tag_content(html, tag, class_name=None, id_name=None):
    """
    使用标签深度计数法，找到指定 tag 的起始/结束位置。
    返回 (start, end)，未找到返回 None。
    """
    if class_name:
        pattern = re.compile(
            rf'<{tag}\b[^>]*\bclass\s*=\s*["\'][^"\']*\b{re.escape(class_name)}\b[^"\']*["\'][^>]*>',
            re.IGNORECASE | re.DOTALL,
        )
    elif id_name:
        pattern = re.compile(
            rf'<{tag}\b[^>]*\bid\s*=\s*["\']\s*{re.escape(id_name)}\s*["\'][^>]*>',
            re.IGNORECASE | re.DOTALL,
        )
    else:
        pattern = re.compile(rf"<{tag}\b[^>]*>", re.IGNORECASE)

    m = pattern.search(html)
    if not m:
        return None

    depth = 1
    pos = m.end()
    close_pat = re.compile(rf"</{tag}\s*>", re.IGNORECASE)
    open_pat = re.compile(rf"<{tag}\b[^>]*>", re.IGNORECASE)

    while depth > 0 and pos < len(html):
        close_m = close_pat.search(html, pos)
        open_m = open_pat.search(html, pos)
        if close_m is None:
            return None
        if open_m and open_m.start() < close_m.start():
            depth += 1
            pos = open_m.end()
        else:
            depth -= 1
            if depth == 0:
                return (m.start(), close_m.end())
            pos = close_m.end()
    return None


def remove_elements(html):
    """
    移除页面正文中的隐藏/无关元素。
    全部使用深度计数法匹配，避免简单正则截断。
    """
    # HTML 注释
    html = re.sub(r"<!--.*?-->", "", html, flags=re.DOTALL)

    # 按 id 移除
    for elem_id in ["zwxz", "actdy", "send", "div_div", "qr_container"]:
        while True:
            result = find_tag_content(html, "div", id_name=elem_id)
            if not result:
                break
            html = html[: result[0]] + html[result[1] :]

    # 按 class 移除
    remove_classes = [
        "num_fs", "func", "article-qrcode", "bot-btns-box",
        "xxgk-download-box", "jcjy", "share", "collect",
        "sets", "actbtsm", "wechat-qrcode",
    ]
    for cls in remove_classes:
        while True:
            result = find_tag_content(html, "div", class_name=cls)
            if not result:
                break
            html = html[: result[0]] + html[result[1] :]

    # 移除 <script> / <style> / <audio> 标签
    for tag in ["script", "style", "audio"]:
        while True:
            result = find_tag_content(html, tag)
            if not result:
                break
            html = html[: result[0]] + html[result[1] :]

    return html


def embed_images(html, base_url):
    """将 <img> 的 src 转为 base64 Data URL"""
    img_pat = re.compile(
        r'<img\b[^>]*\bsrc\s*=\s*["\']([^"\']+)["\'][^>]*>', re.IGNORECASE
    )

    def replace_img(match):
        full_tag = match.group(0)
        src = match.group(1)
        if src.startswith("//"):
            img_url = "https:" + src
        elif src.startswith("/"):
            img_url = urljoin(base_url, src)
        elif src.startswith("http"):
            img_url = src
        else:
            img_url = urljoin(base_url, src)
        try:
            r = requests.get(img_url, headers=PAGE_HEADERS, timeout=15)
            if r.status_code == 200:
                ct = r.headers.get("Content-Type", "image/png")
                b64 = base64.b64encode(r.content).decode("ascii")
                return full_tag.replace(src, f"data:{ct};base64,{b64}")
        except Exception:
            pass
        return full_tag

    return img_pat.sub(replace_img, html)


def build_mime_doc(html_body, base_url):
    """
    将清理后的 HTML 正文包装为 MIME HTML .doc 文件。
    样式: 楷体 / 小四(12pt) / 行距 1.5 倍(line-height: 150%) / 标题居中加粗。
    """
    css = """
body { font-family: KaiTi, 楷体; font-size: 12pt; line-height: 150%; color: #333; }
span { color: #333; font-family: KaiTi, 楷体 !important; font-size: 12pt !important; line-height: 150%; }
p { color: #333; font-family: KaiTi, 楷体 !important; font-size: 12pt !important; line-height: 150%; }
div { color: #333; font-family: KaiTi, 楷体 !important; font-size: 12pt !important; line-height: 150%; }
.arc_cont p { color: #333; font-family: KaiTi, 楷体 !important; font-size: 12pt !important; line-height: 150%; }
h3 { text-align: center; font-size: 12pt; font-weight: bold; color: #323534; padding-bottom: 10px; font-family: KaiTi, 楷体; line-height: 150%; }
h4 { text-align: center; font-size: 12pt; font-weight: bold; color: #323534; font-family: KaiTi, 楷体; line-height: 150%; }
h5 { text-align: center; font-size: 12pt; font-weight: bold; color: #323534; font-family: KaiTi, 楷体; line-height: 150%; }
.tl { font-size: 12pt; font-weight: 700; line-height: 150%; background: #d9e5f9; text-indent: 30px; color: #35569D; font-family: KaiTi, 楷体; }
.zscont p { text-indent: 30px; padding: 30px; line-height: 150%; background: #eee; font-family: KaiTi, 楷体; font-size: 12pt; }
.arc_date { text-align: right; line-height: 150%; margin-top: 0; font-family: KaiTi, 楷体; font-size: 12pt; }
.actfwzh { margin-top: 15px; font-size: 12pt; text-align: center; color: #000 !important; margin-bottom: 15px; font-family: KaiTi, 楷体; line-height: 150%; }
.arctips h5 { margin-top: 15px; font-size: 12pt; text-align: center; color: #000; margin-bottom: 15px; font-family: KaiTi, 楷体; line-height: 150%; }
.actbtsm span { font-size: 12pt !important; font-family: KaiTi, 楷体; line-height: 150%; }
.xg{text-align: left;}
.gzh{text-align: center;}
.gzh span { font-size: 12pt !important; color: #df0000; font-family: KaiTi, 楷体; line-height: 150%; }
.gzh img{display: none;}
.gudownload a{display: none;}
#zwxz{display: none;}#actdy{display: none;}#send{display: none;}#div_div{display: none;}#qr_container{display: none;}
.num_fs{display: none;}
.func{display: none;}
.article-qrcode{display: none;}
.bot-btns-box{display: none;}
.xxgk-download-box{display: none;}
.jcjy{display: none;}
.share{display: none;}#share-1{display: none;}
.collect{display: none;}
.sets{display: none;}
.actbtsm{display: none;}
.wechat-qrcode{display: none;}.wechat-qrcode h4{display: none;}
"""

    return f"""Mime-Version: 1.0
Content-Base: {base_url}
Content-Type: Multipart/related; boundary="NEXT.ITEM-BOUNDARY";type="text/html"

--NEXT.ITEM-BOUNDARY
Content-Type: text/html; charset="utf-8"
Content-Location: {base_url}

<!DOCTYPE html>
<html xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:w="urn:schemas-microsoft-com:office:word" xmlns:m="http://schemas.microsoft.com/office/2004/12/omml" xmlns="http://www.w3.org/TR/REC-html40">
<head>
<meta http-equiv="Content-Type" content="text/html; charset=utf-8">
<style>
{css}
</style>
<!--[if gte mso 9]><xml><w:WordDocument><w:View>Print</w:View><w:TrackMoves>false</w:TrackMoves><w:TrackFormatting/><w:ValidateAgainstSchemas/><w:SaveIfXMLInvalid>false</w:SaveIfXMLInvalid><w:IgnoreMixedContent>false</w:IgnoreMixedContent><w:AlwaysShowPlaceholderText>false</w:AlwaysShowPlaceholderText><w:DoNotPromoteQF/><w:LidThemeOther>EN-US</w:LidThemeOther><w:LidThemeAsian>ZH-CN</w:LidThemeAsian><w:LidThemeComplexScript>X-NONE</w:LidThemeComplexScript><w:Compatibility><w:BreakWrappedTables/><w:SnapToGridInCell/><w:WrapTextWithPunct/><w:UseAsianBreakRules/><w:DontGrowAutofit/><w:SplitPgBreakAndParaMark/><w:EnableOpenTypeKerning/><w:DontFlipMirrorIndents/><w:OverrideTableStyleHps/></w:Compatibility><w:BrowserLevel>MicrosoftInternetExplorer4</w:BrowserLevel></w:WordDocument></xml><![endif]-->
</head>
<body>
{html_body}
</body>
</html>
--NEXT.ITEM-BOUNDARY--
"""


def download_one_doc(url, folder_path):
    """
    下载并转换单个政策页面为 .doc 文件。
    成功返回文件名，失败返回错误描述字符串。
    """
    try:
        # 3.2.1 — 获取页面 HTML
        resp = requests.get(url, headers=PAGE_HEADERS, timeout=30)
        resp.raise_for_status()
        resp.encoding = "utf-8"
        html = resp.text

        # 3.2.2 — 提取 <div class="detials"> 正文（深度计数法）
        result = find_tag_content(html, "div", class_name="detials")
        if not result:
            return "下载失败：未找到正文内容(detials div)"

        # 取 opening tag 之后、closing tag 之前的内容
        open_tag_end = html.find(">", result[0]) + 1
        inner = html[open_tag_end : result[1] - len("</div>")]

        if not inner.strip():
            return "下载失败：正文内容为空"

        # 3.2.2.2 — 移除隐藏/无关元素
        inner = remove_elements(inner)

        # 3.2.2.3 — 图片转 base64
        inner = embed_images(inner, url)

        # 3.2.2.4-5 — 包装为 MIME .doc
        doc_content = build_mime_doc(inner, url)

        # 写入文件
        # 注意: 文件名将在调用方构建后传入, 这里直接返回内容让调用方写
        return doc_content

    except requests.exceptions.RequestException as e:
        return f"下载失败：页面无法访问 ({str(e)[:60]})"
    except Exception as e:
        return f"下载失败：处理异常 ({str(e)[:80]})"


def download_all_docs(records, folder_path, excel_path):
    """遍历 Excel 逐条下载，回填本地文件链接列"""
    print(f"\n📥 [步骤 3/4] 下载政策文档 (.doc) …")
    from openpyxl import load_workbook

    wb = load_workbook(excel_path)
    ws = wb.active

    success = 0
    fail = 0
    total = len(records)

    for idx, record in enumerate(records):
        title = strip_html_tags(record.get("title", ""))
        gov_doc = record.get("govDoc")
        doc_num = ""
        if isinstance(gov_doc, dict):
            doc_num = gov_doc.get("docNum", "")
        url = record.get("url", "")

        # 文件名
        full_name = f"《{title}》（{doc_num}）" if doc_num else f"《{title}》"
        safe_name = sanitize_filename(full_name)
        doc_filename = f"{safe_name}.doc"
        doc_path = os.path.join(folder_path, doc_filename)

        progress = f"[{idx + 1}/{total}]"
        print(f"  {progress} {full_name[:55]}…", end=" ", flush=True)

        # 跳过已存在的文件
        if os.path.exists(doc_path) and os.path.getsize(doc_path) > 100:
            print("⏭ 已存在")
        else:
            result = download_one_doc(url, folder_path)
            if isinstance(result, str) and result.startswith("下载失败"):
                print(f"❌ {result}")
                row_num = idx + 2
                ws.cell(row=row_num, column=4).value = result
                fail += 1
                # 不中断，继续下一条
                if idx < total - 1:
                    time.sleep(0.8)
                continue
            else:
                # 写入文件
                with open(doc_path, "w", encoding="utf-8") as f:
                    f.write(result)
                file_size = os.path.getsize(doc_path)
                print(f"✅ {file_size} bytes")

        # 回填 Excel 超链接
        row_num = idx + 2
        cell = ws.cell(row=row_num, column=4)
        cell.value = doc_filename
        cell.hyperlink = doc_filename
        cell.style = "Hyperlink"
        success += 1

        # 防反爬
        if idx < total - 1:
            time.sleep(0.8)

    # 保存 Excel
    wb.save(excel_path)

    # 统计摘要
    print(f"\n{'=' * 60}")
    print(f"  📋 [步骤 4/4] 下载统计摘要")
    print(f"  ✅ 成功: {success} 条")
    print(f"  ❌ 失败: {fail} 条")
    print(f"  📊 总计: {total} 条")
    print(f"{'=' * 60}")

    return success, fail


# ============================================================
# 主流程
# ============================================================

def main():
    print("=" * 60)
    print("  国家税务总局政策法规下载工具")
    print("  数据来源: chinatax.gov.cn")
    print("=" * 60)

    # ---- 0. 用户输入 searchWord ----
    try:
        search_word = input("\n🔍 请输入搜索关键词: ").strip()
    except (KeyboardInterrupt, EOFError):
        print("\n\n👋 已取消")
        sys.exit(0)

    if not search_word:
        print("❌ 搜索关键词不能为空，程序退出。")
        sys.exit(1)

    input("\n⏎ 按回车键开始执行…")

    # ---- 1. 创建本地文件夹 ----
    folder_name = f"{search_word}政策文件"
    folder_path = os.path.join(BASE_DIR, folder_name)
    os.makedirs(folder_path, exist_ok=True)
    print(f"\n📁 [步骤 0/4] 创建文件夹: {folder_path}")

    # ---- 2. 获取 API 数据 ----
    try:
        records = fetch_all_data(search_word)
    except Exception as e:
        print(f"\n❌ 获取数据失败: {e}")
        sys.exit(1)

    if not records:
        print("\n❌ 未搜索到任何数据，程序退出。")
        sys.exit(1)

    # 保存原始数据
    raw_path = os.path.join(folder_path, f"{search_word}_raw_data.json")
    with open(raw_path, "w", encoding="utf-8") as f:
        json.dump(records, f, ensure_ascii=False, indent=2)
    print(f"  💾 原始数据已保存: {raw_path}")

    # ---- 3. 生成 Excel ----
    excel_path = generate_excel(records, search_word, folder_path)

    # ---- 4. 下载 .doc 文件 ----
    download_all_docs(records, folder_path, excel_path)

    # ---- 完成 ----
    print(f"\n🎉 全部完成！")
    print(f"   📂 文件夹: {folder_path}")
    print(f"   📊 Excel:  {excel_path}")
    print(f"   📄 .doc 文件: {folder_path}/")


if __name__ == "__main__":
    main()
