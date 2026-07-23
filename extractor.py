"""
PDF增值税申报表信息提取模块
- 页面标题识别分类
- 主表字段提取（一般项目列）
- 附列资料（一）字段提取（按税目列式数据结构）
"""

import re
from typing import Dict, List, Optional, Any
import pdfplumber


# ============================================================
# 通用工具函数
# ============================================================

def _normalize_text(text: str) -> str:
    """规范化文本：去除所有空白字符（空格、换行、制表符等），用于模糊匹配。

    PDF中的税目名称可能被pdfplumber拆分为含空格或换行的形式，
    如 "13%税率 的货物及加工修理 修配劳\n务"，
    去除空白后变成 "13%税率的货物及加工修理修配劳务" 才能正确匹配。
    """
    return re.sub(r'\s+', '', str(text))


def parse_page_numbers(page_str: str, total_pages: int) -> List[int]:
    """解析页码范围字符串，返回0-based页码列表。"""
    if not page_str or not page_str.strip():
        return list(range(total_pages))

    pages = []
    for part in page_str.split(','):
        part = part.strip()
        if '-' in part:
            start, end = part.split('-', 1)
            start = int(start.strip())
            end = int(end.strip())
            for p in range(start, end + 1):
                if 1 <= p <= total_pages:
                    pages.append(p - 1)
        else:
            p = int(part)
            if 1 <= p <= total_pages:
                pages.append(p - 1)

    return sorted(set(pages))


def identify_page_type(page: pdfplumber.pdf.Page) -> str:
    """识别页面类型：主表、附列资料一、附列资料二、或其他。

    兼容多种标题变体：
    - 附列资料（一）/ 附列资料(一) / 附列资料（表一）
    - 附列资料（二）/ 附列资料(二) / 附列资料（表二）
    - 增值税及附加税费申报表 / 增值税纳税申报表
    """
    text = page.extract_text() or ""
    # 扫描更大范围，因为标题可能不在最前面
    header_text = text[:1000]
    # 规范化后匹配，处理PDF中空格/换行导致标题被拆分的情况
    norm_header = _normalize_text(header_text)

    # 附列资料（一）：兼容 附列资料（一）/ 附列资料(一) / 附列资料（表一）
    if ('附列资料（一）' in norm_header or '附列资料(一)' in norm_header
            or '附列资料（表一）' in norm_header or '附列资料(表一)' in norm_header):
        return "附列资料一"
    # 附列资料（二）：兼容 附列资料（二）/ 附列资料(二) / 附列资料（表二）
    elif ('附列资料（二）' in norm_header or '附列资料(二)' in norm_header
            or '附列资料（表二）' in norm_header or '附列资料(表二)' in norm_header):
        return "附列资料二"
    elif '增值税及附加税费申报表' in norm_header and '附列资料' not in norm_header:
        return "主表"
    elif '增值税纳税申报表' in norm_header and '附列资料' not in norm_header:
        return "主表"

    return "未知"


def parse_numeric_value(val) -> Optional[float]:
    """解析数值字符串

    pdfplumber可能将大数字拆为多行，如 '5,351,731.1\n8'，
    需先去除内部空白字符再解析。
    """
    if val is None:
        return None
    val = str(val).strip()
    # 去除内部换行/空白（pdfplumber拆行导致的数字断裂）
    val = re.sub(r'\s+', '', val)
    if not val or val == '-' or set(val) <= set('—－-'):
        return 0.0
    val = val.replace(',', '').replace('，', '')
    if val.startswith('(') and val.endswith(')'):
        val = '-' + val[1:-1]
    try:
        return float(val)
    except ValueError:
        return None


def extract_tax_period(text: str) -> Optional[str]:
    """提取税款所属时间，格式如'2025年6月'。

    支持多种日期格式：
    - 中文格式：自2025年11月1日至2025年11月30日 → 2025年11月
    - ISO格式：2024-07-01 至 2024-07-31 → 2024年7月
    """
    # Pattern 1: 中文日期带"自"前缀，如 自2025年11月1日
    pattern = r'自\s*(\d{4})\s*年\s*(\d{1,2})\s*月'
    match = re.search(pattern, text)
    if match:
        year = match.group(1)
        month = match.group(2).lstrip('0') or '0'
        return f"{year}年{month}月"

    # Pattern 2: 无"自"前缀的中文日期，如 税款所属时间：2025年11月
    pattern2 = r'(\d{4})\s*年\s*(\d{1,2})\s*月'
    match = re.search(pattern2, text)
    if match:
        year = match.group(1)
        month = match.group(2).lstrip('0') or '0'
        return f"{year}年{month}月"

    # Pattern 3: ISO 日期格式，匹配"税款所属时间/期间"后的 ISO 日期
    # 如 税款所属期间：2024-07-01 至 2024-07-31
    pattern3 = r'税款所属[时期]间[：:\s]*(\d{4})-(\d{2})-\d{2}'
    match = re.search(pattern3, text)
    if match:
        year = match.group(1)
        month = match.group(2).lstrip('0') or '0'
        return f"{year}年{month}月"

    # Pattern 4: 通用 ISO 日期回退（取全文第一个 YYYY-MM-DD）
    pattern4 = r'(\d{4})-(\d{2})-\d{2}'
    match = re.search(pattern4, text)
    if match:
        year = match.group(1)
        month = match.group(2).lstrip('0') or '0'
        return f"{year}年{month}月"

    return None


def _parse_time_key(time_str: str):
    """将 '2025年1月' 或 '2025年12月' 解析为可排序的元组 (year, month)。"""
    if not time_str:
        return (0, 0)
    match = re.search(r'(\d{4})\s*年\s*(\d{1,2})\s*月', time_str)
    if match:
        return (int(match.group(1)), int(match.group(2)))
    return (0, 0)


def _get_row_numeric_values(row, start_col=0) -> List[float]:
    """从表格行中提取所有数值，跳过None和项目名列"""
    values = []
    for i in range(start_col, len(row)):
        v = parse_numeric_value(row[i])
        if v is not None:
            values.append(v)
    return values


def _extract_numbers_after_keyword(line: str, keyword: str) -> List[float]:
    """从一行文本中提取关键词后面的数值。"""
    idx = line.find(keyword)
    if idx < 0:
        return []

    after = line[idx + len(keyword):].strip()

    # 策略1：如果有空格，按空格分割提取数字
    if ' ' in after or '\t' in after:
        parts = re.split(r'[\s\t]+', after)
        numbers = []
        for part in parts:
            v = parse_numeric_value(part)
            if v is not None:
                numbers.append(v)
        # 跳过栏次（1-50的小整数）
        if numbers and numbers[0] == int(numbers[0]) and 1 <= numbers[0] <= 50:
            numbers = numbers[1:]
        return numbers[:2]  # 只返回一般项目的2个值

    # 策略2：数字连接在一起，用千分位模式拆分
    numbers = []
    pattern = r'(\d{1,3}(?:,\d{3})*(?:\.\d{2})?|\d+\.\d{2})'
    for match in re.finditer(pattern, after):
        num_str = match.group(1)
        v = parse_numeric_value(num_str)
        if v is not None:
            if not numbers and v == int(v) and 1 <= v <= 50:
                continue
            numbers.append(v)

    return numbers[:2]


# ============================================================
# 主表提取
# ============================================================

MAIN_FIELD_MAPPINGS = {
    '按适用税率计税销售额': '一般计税销售额',
    '按简易办法计税销售额': '简易计税销售额',
    '销项税额': '销项税额',
    '进项税额': '进项税额',
    '进项税额转出': '进项税额转出',
    '期末留抵税额': '期末留抵税额',
    '简易计税办法计算的应纳税额': '简易计税税额',
}

SURCHARGE_MAPPINGS = {
    '城市维护建设税本期应补（退）税额': '附加税费的城市维护建设税',
    '城市维护建设税本期应补(退)税额': '附加税费的城市维护建设税',
    '教育费附加本期应补（退）费额': '教育费附加',
    '教育费附加本期应补(退)费额': '教育费附加',
    '地方教育附加本期应补（退）费额': '地方教育附加',
    '地方教育附加本期应补(退)费额': '地方教育附加',
}


def _find_general_project_columns(table) -> tuple:
    """查找'一般项目本月数'和'一般项目本年累计'的列索引。

    主表表头结构通常为：
    项目 | 栏次 | 一般项目 | 即征即退项目
                    本月数 | 本年累计 | 本月数 | 本年累计

    我们需要第一对"本月数"和"本年累计"（对应一般项目）。
    """
    month_cols = []
    year_cols = []

    for row in table:
        if row is None:
            continue
        for col_idx, cell in enumerate(row):
            if cell:
                cell_str = str(cell).strip()
                if '本月数' in cell_str and '本年' not in cell_str:
                    month_cols.append(col_idx)
                elif '本年累计' in cell_str:
                    year_cols.append(col_idx)

    # 取第一对（一般项目）
    month_col = month_cols[0] if month_cols else None
    year_col = year_cols[0] if year_cols else None
    return month_col, year_col


def extract_main_table(page: pdfplumber.pdf.Page) -> Dict[str, Any]:
    """从主表页面提取所有需要的字段"""
    text = page.extract_text() or ""
    result = {}
    result['时间'] = extract_tax_period(text)

    tables = page.extract_tables()

    # === 方法1：表格提取 ===
    for table in tables:
        if not table:
            continue

        month_col, year_col = _find_general_project_columns(table)

        for row in table:
            if row is None:
                continue
            row_text = ' '.join([str(c) for c in row if c])

            # 检查主表字段
            for keyword, output_name in MAIN_FIELD_MAPPINGS.items():
                if keyword in row_text and f'{output_name}(本月数)' not in result:
                    month_val = None
                    year_val = None
                    if month_col is not None and month_col < len(row):
                        month_val = parse_numeric_value(row[month_col])
                    if year_col is not None and year_col < len(row):
                        year_val = parse_numeric_value(row[year_col])

                    # 如果指定列取不到值，尝试从该行所有数值中取前2个
                    if month_val is None and year_val is None:
                        numeric_vals = _get_row_numeric_values(row, start_col=2)
                        if len(numeric_vals) >= 2:
                            month_val = numeric_vals[0]
                            year_val = numeric_vals[1]

                    result[f'{output_name}(本月数)'] = month_val
                    result[f'{output_name}(本年累计)'] = year_val

            # 检查附加税费字段
            for keyword, output_name in SURCHARGE_MAPPINGS.items():
                if keyword in row_text and f'{output_name}(本月数)' not in result:
                    month_val = None
                    year_val = None
                    if month_col is not None and month_col < len(row):
                        month_val = parse_numeric_value(row[month_col])
                    if year_col is not None and year_col < len(row):
                        year_val = parse_numeric_value(row[year_col])

                    if month_val is None and year_val is None:
                        numeric_vals = _get_row_numeric_values(row, start_col=0)
                        if len(numeric_vals) >= 3:
                            month_val = numeric_vals[1]
                            year_val = numeric_vals[2]
                        elif len(numeric_vals) >= 2:
                            month_val = numeric_vals[0]
                            year_val = numeric_vals[1]

                    result[f'{output_name}(本月数)'] = month_val
                    result[f'{output_name}(本年累计)'] = year_val

    # === 方法2：文本正则提取（补充缺失字段）===
    _extract_main_from_text(text, result)

    return result


def _extract_main_from_text(text, result):
    """从文本中使用正则提取字段值（补充方案）"""
    lines = text.split('\n')

    for line in lines:
        for keyword, output_name in MAIN_FIELD_MAPPINGS.items():
            if keyword in line and f'{output_name}(本月数)' not in result:
                numbers = _extract_numbers_after_keyword(line, keyword)
                if len(numbers) >= 2:
                    result[f'{output_name}(本月数)'] = numbers[0]
                    result[f'{output_name}(本年累计)'] = numbers[1]

        for keyword, output_name in SURCHARGE_MAPPINGS.items():
            if keyword in line and f'{output_name}(本月数)' not in result:
                numbers = _extract_numbers_after_keyword(line, keyword)
                if len(numbers) >= 2:
                    result[f'{output_name}(本月数)'] = numbers[0]
                    result[f'{output_name}(本年累计)'] = numbers[1]


# ============================================================
# 附列资料（一）提取
# ============================================================

# 税目搜索名 -> Excel列名映射
# search_name: PDF中的行名（用于匹配行）
# category_name: Excel中的列标题名
SCHEDULE1_ITEM_MAP = [
    ('13%税率的货物及加工修理修配劳务', '13%税率的货物及加工修理修配劳务'),
    ('13%税率的服务、不动产和无形资产', '13%税率的服务、不动产和无形资产'),
    ('9%税率的货物及加工修理修配劳务', '9%税率的货物及加工修理修配劳务'),
    ('9%税率的服务、不动产和无形资产', '9%税率的服务、不动产和无形资产'),
    ('6%税率', '6%税率的货物及加工修理修配劳务'),
]

# Excel中的税目列名列表（与excel_writer.py中SCHEDULE1_CATEGORIES一致）
SCHEDULE1_CATEGORIES = [
    '13%税率的货物及加工修理修配劳务',
    '13%税率的服务、不动产和无形资产',
    '9%税率的货物及加工修理修配劳务',
    '9%税率的服务、不动产和无形资产',
    '6%税率的货物及加工修理修配劳务',
]

# 附列资料（一）需要提取的6个字段，按顺序
SCHEDULE1_FIELDS = [
    '专用发票销售额',
    '专用发票销项税额',
    '其他发票销售额',
    '其他发票销项税额',
    '未开具发票销售额',
    '未开具发票销项税额',
]

# 附列资料（一）简易计税模块项目映射（行名 → 显示名）
SCHEDULE1_SIMPLE_ITEM_MAP = [
    ('6%征收率', '6%征收率'),
    ('5%征收率的货物及加工修理修配劳务', '5%征收率的货物及加工修理修配劳务'),
    ('5%征收率的服务、不动产和无形资产', '5%征收率的服务、不动产和无形资产'),
    ('4%征收率', '4%征收率'),
    ('3%征收率的货物及加工修理修配劳务', '3%征收率的货物及加工修理修配劳务'),
    ('3%征收率的服务、不动产和无形资产', '3%征收率的服务、不动产和无形资产'),
    ('预征率a%', '预征率a%'),
    ('预征率b%', '预征率b%'),
    ('预征率c%', '预征率c%'),
]

SCHEDULE1_SIMPLE_CATEGORIES = [name for _, name in SCHEDULE1_SIMPLE_ITEM_MAP]


def _find_schedule1_columns(table) -> tuple:
    """从附列资料（一）表格中识别列位置。

    PDF表头结构通常为：
    Row1: 项目 | 栏次 | 开具增值税专用发票 |        | 开具其他发票 |    | 未开具发票 |    | ...
    Row2:      |      | 销售额            | 销项(应纳)税额 | 销售额 | 销项(应纳)税额 | 销售额 | 销项(应纳)税额 | ...

    pdfplumber将合并单元格的第一个子格设为值，其余为None。
    因此需要将Row1的父级表头传播到所有子列，再与Row2的子表头拼接。

    Returns:
        (col_map, skip_cols)
        col_map: dict mapping field_name -> column_index
        skip_cols: set of column indices to skip (项目名, 栏次)
    """
    if not table or len(table) < 2:
        return {}, set()

    # 每个字段需要的匹配关键词
    field_matchers = {
        '专用发票销售额': lambda t: '专用发票' in t and '销售额' in t and '销项' not in t and '应纳' not in t,
        '专用发票销项税额': lambda t: '专用发票' in t and ('销项' in t or '应纳' in t) and '销售额' not in t,
        '其他发票销售额': lambda t: '其他发票' in t and '销售额' in t and '销项' not in t and '应纳' not in t,
        '其他发票销项税额': lambda t: '其他发票' in t and ('销项' in t or '应纳' in t) and '销售额' not in t,
        '未开具发票销售额': lambda t: '未开具' in t and '销售额' in t and '销项' not in t and '应纳' not in t,
        '未开具发票销项税额': lambda t: '未开具' in t and ('销项' in t or '应纳' in t) and '销售额' not in t,
    }

    # Step 1: 从Row0建立父级表头映射（传播到所有子列）
    parent_map = {}  # col_idx -> 父级表头文本
    current_parent = None
    skip_cols = set()  # 需要跳过的列索引（项目名、栏次）
    if table[0]:
        for col_idx, cell in enumerate(table[0]):
            if cell and str(cell).strip():
                current_parent = str(cell).strip()
            parent_map[col_idx] = current_parent

    # Step 1b: 识别需要跳过的列（项目名列和栏次列）
    for col_idx, parent in parent_map.items():
        norm_parent = _normalize_text(parent or '')
        if norm_parent in ('项目', '栏次'):
            skip_cols.add(col_idx)

    # 额外检查：扫描Row0+Row1寻找"栏次"所在列
    for row_idx in range(min(len(table), 3)):
        row = table[row_idx]
        if row is None:
            continue
        for col_idx, cell in enumerate(row):
            if cell and '栏次' in str(cell):
                skip_cols.add(col_idx)

    # Step 2: 从Row1+收集子表头文本
    header_keywords = ['销售额', '销项', '应纳', '发票', '项目', '栏次', '合计']
    sub_text = {}  # col_idx -> 拼接的子表头文本

    for row_idx in range(1, min(len(table), 5)):
        row = table[row_idx]
        if row is None:
            continue
        row_str = ' '.join([str(c) for c in row if c])
        # 判断是否仍为表头行
        if not any(kw in row_str for kw in header_keywords):
            break
        for col_idx, cell in enumerate(row):
            if cell and str(cell).strip():
                text = str(cell).strip()
                if col_idx in sub_text:
                    sub_text[col_idx] += ' ' + text
                else:
                    sub_text[col_idx] = text

    # Step 3: 合并父级+子表头文本（规范化：去除空格/换行）
    col_text = {}
    all_cols = set(list(parent_map.keys()) + list(sub_text.keys()))
    for col_idx in all_cols:
        # 跳过项目名列和栏次列
        if col_idx in skip_cols:
            continue
        parent = _normalize_text(parent_map.get(col_idx, '') or '')
        sub = _normalize_text(sub_text.get(col_idx, '') or '')
        if parent and sub:
            col_text[col_idx] = parent + sub
        elif parent:
            col_text[col_idx] = parent
        elif sub:
            col_text[col_idx] = sub

    # Step 4: 匹配列
    col_map = {}
    used_cols = set()
    for field_name, matcher in field_matchers.items():
        for col_idx in sorted(col_text.keys()):
            if col_idx in used_cols:
                continue
            text = col_text[col_idx]
            if matcher(text):
                col_map[field_name] = col_idx
                used_cols.add(col_idx)
                break

    return col_map, skip_cols


def extract_schedule1(page: pdfplumber.pdf.Page) -> Dict[str, Any]:
    """从附列资料（一）页面提取数据（一般计税 + 简易计税）。

    返回一个字典，key为税目名，value为6个值的列表：
    [专用发票销售额, 专用发票销项税额, 其他发票销售额,
     其他发票销项税额, 未开具发票销售额, 未开具发票销项税额]

    一般计税税目直接使用类别名，简易计税税目使用'{名称}_simple'后缀。
    同时包含'时间'字段。
    """
    text = page.extract_text() or ""
    tax_period = extract_tax_period(text)

    # 用字典收集每个税目的数据
    general_items = {}
    simple_items = {}

    # 通过行名+列名交叉定位提取
    _extract_schedule1_from_tables(page, general_items, simple_items, debug=False)

    # 如果表格提取不完整，用文本补充
    _extract_schedule1_from_text(text, general_items)

    # 构建返回结构
    result = {'时间': tax_period}
    for _search_name, category_name in SCHEDULE1_ITEM_MAP:
        if category_name in general_items:
            result[category_name] = general_items[category_name]
        else:
            result[category_name] = [None] * 6

    # 简易计税项目
    for _search_name, category_name in SCHEDULE1_SIMPLE_ITEM_MAP:
        key = category_name + '_simple'
        if category_name in simple_items:
            result[key] = simple_items[category_name]
        else:
            result[key] = [None] * 6

    return result


def _extract_schedule1_from_tables(page, general_items: Dict[str, List[float]],
                                  simple_items: Dict[str, List[float]], debug=False):
    """从表格提取附列资料（一）数据 - 通过行名+列名交叉定位

    核心逻辑：
    1. 解析表头行（Row0父表头+Row1子表头），构建 列索引→字段名 映射
    2. 用正则匹配发票类型（如 开具.*增值税专用发票）
    3. 遍历数据行，按行名匹配税目，按列映射提取对应字段值
    4. 自动检测列偏移（因"项目及栏次"合并单元格导致）
    """
    tables = page.extract_tables()

    # Phase 1: 从所有表格构建列映射
    col_map = _build_schedule1_col_map(tables, debug)

    if not col_map:
        if debug:
            print("[DEBUG] 未找到表头映射，跳过表格提取")
        return

    if debug:
        print(f"[DEBUG] 列映射: {col_map}")

    # Phase 2: 提取数据
    for table in tables:
        if not table or len(table) < 2:
            continue

        # 检测列偏移
        offset = _detect_col_offset(table, col_map, debug)
        adjusted_map = {k: v + offset for k, v in col_map.items()}

        if debug and offset:
            print(f"[DEBUG] 列偏移={offset}, 调整后映射: {adjusted_map}")

        # 遍历数据行
        for row in table:
            if row is None:
                continue

            row_text_norm = _normalize_text(' '.join([str(c) for c in row if c]))

            for search_name, category_name in SCHEDULE1_ITEM_MAP:
                search_norm = _normalize_text(search_name)
                if search_norm in row_text_norm and category_name not in general_items:
                    # 用调整后的列映射提取值
                    values = []
                    for field_name in SCHEDULE1_FIELDS:
                        col_idx = adjusted_map.get(field_name)
                        if col_idx is not None and col_idx < len(row):
                            v = parse_numeric_value(row[col_idx])
                            values.append(v if v is not None else 0.0)
                        else:
                            values.append(0.0)

                    if debug:
                        print(f"[DEBUG] 匹配(一般): {category_name}")
                        print(f"[DEBUG]   提取值: {dict(zip(SCHEDULE1_FIELDS, values))}")

                    general_items[category_name] = values
                    break

            # 匹配简易计税项目
            for search_name, category_name in SCHEDULE1_SIMPLE_ITEM_MAP:
                search_norm = _normalize_text(search_name)
                if search_norm in row_text_norm and category_name not in simple_items:
                    values = []
                    for field_name in SCHEDULE1_FIELDS:
                        col_idx = adjusted_map.get(field_name)
                        if col_idx is not None and col_idx < len(row):
                            v = parse_numeric_value(row[col_idx])
                            values.append(v if v is not None else 0.0)
                        else:
                            values.append(0.0)

                    if debug:
                        print(f"[DEBUG] 匹配(简易): {category_name}")
                        print(f"[DEBUG]   提取值: {dict(zip(SCHEDULE1_FIELDS, values))}")

                    simple_items[category_name] = values
                    break


# 发票类型正则匹配模式
INVOICE_TYPE_PATTERNS = [
    ('专用发票', re.compile(r'开具.*增值税专用发票')),
    ('其他发票', re.compile(r'开具其他发票')),
    ('未开具发票', re.compile(r'未开具发票')),
]


def _find_header_start_row(table):
    """找到表头起始行索引。

    不同PDF的表格结构不同：
    - 有些PDF的table[0]就是表头行（如1月PDF）
    - 有些PDF的table[0]是标题行，表头在第4-5行（如2月/6月PDF）

    判断依据：找到包含"项目及栏次"或"开具"+"发票"的行。
    """
    for row_idx, row in enumerate(table):
        if row is None:
            continue
        row_norm = _normalize_text(' '.join([str(c) for c in row if c]))
        if '项目及栏次' in row_norm:
            return row_idx
        if '开具' in row_norm and '发票' in row_norm and '销售额' not in row_norm:
            return row_idx
    return 0


def _build_schedule1_col_map(tables, debug=False):
    """从所有表格的表头行构建列映射：field_name -> col_idx

    自动检测表头起始行，解析父表头（发票类型）+ 子表头（销售额/销项税额），
    组合后用正则匹配确定每个字段对应的列索引。
    """
    best_col_map = {}

    for table in tables:
        if not table or len(table) < 2:
            continue

        # Step 0: 找到表头起始行
        header_start = _find_header_start_row(table)
        if debug:
            print(f"[DEBUG] 表头起始行: {header_start}")

        # Step 1: 构建父表头映射 (header_start 行)
        parent_map = {}
        current_parent = None
        for col_idx, cell in enumerate(table[header_start] or []):
            if cell and str(cell).strip():
                current_parent = _normalize_text(str(cell).strip())
            parent_map[col_idx] = current_parent

        # Step 2: 构建子表头映射 (header_start+1 起)
        sub_map = {}
        for row_idx in range(header_start + 1, min(len(table), header_start + 6)):
            row = table[row_idx]
            if row is None:
                continue
            row_str = _normalize_text(' '.join([str(c) for c in row if c]))
            if not any(kw in row_str for kw in ['销售额', '销项', '应纳', '栏次', '发票']):
                break
            for col_idx, cell in enumerate(row):
                if cell and str(cell).strip():
                    text = _normalize_text(str(cell).strip())
                    if col_idx in sub_map:
                        sub_map[col_idx] += text
                    else:
                        sub_map[col_idx] = text

        # Step 3: 组合父+子，排除'项目及栏次'等非数据列
        col_texts = {}
        all_cols = set(list(parent_map.keys()) + list(sub_map.keys()))
        for col_idx in all_cols:
            parent = parent_map.get(col_idx, '') or ''
            sub = sub_map.get(col_idx, '') or ''
            combined = parent + sub
            if combined and combined not in ('项目及栏次', '项目', '栏次'):
                col_texts[col_idx] = combined

        if debug:
            print(f"[DEBUG] 表头解析:")
            print(f"[DEBUG]   col_texts: {col_texts}")

        # Step 4: 匹配字段
        col_map = {}
        used_cols = set()
        for field_name in SCHEDULE1_FIELDS:
            inv_type = None
            if '专用发票' in field_name:
                inv_type = '专用发票'
            elif '其他发票' in field_name:
                inv_type = '其他发票'
            elif '未开具发票' in field_name:
                inv_type = '未开具发票'
            if not inv_type:
                continue

            is_sales = '销售额' in field_name and '销项' not in field_name
            is_tax = '销项' in field_name
            if not is_sales and not is_tax:
                continue

            inv_pattern = None
            for name, pattern in INVOICE_TYPE_PATTERNS:
                if name == inv_type:
                    inv_pattern = pattern
                    break
            if not inv_pattern:
                continue

            for col_idx in sorted(col_texts.keys()):
                if col_idx in used_cols:
                    continue
                text = col_texts[col_idx]
                if not inv_pattern.search(text):
                    continue
                if is_sales and '销售额' in text and '销项' not in text and '应纳' not in text:
                    col_map[field_name] = col_idx
                    used_cols.add(col_idx)
                    break
                elif is_tax and ('销项' in text or '应纳' in text) and '销售额' not in text:
                    col_map[field_name] = col_idx
                    used_cols.add(col_idx)
                    break

        if len(col_map) > len(best_col_map):
            best_col_map = col_map

    return best_col_map


def _detect_col_offset(table, col_map, debug=False):
    """检测数据行相对于表头行的列偏移。

    当"项目及栏次"在表头中合并为1列，但在数据行中拆为
    "项目名"+"栏次"2列时，数据行的列索引需要整体右移。

    Returns:
        int: 列偏移量（0或正整数）
    """
    data_row = None
    for row in table:
        if row is None:
            continue
        row_norm = _normalize_text(' '.join([str(c) for c in row if c]))
        for search_name, _ in SCHEDULE1_ITEM_MAP:
            if _normalize_text(search_name) in row_norm:
                data_row = row
                break
        if data_row:
            break

    if not data_row:
        return 0

    sales_col = col_map.get('专用发票销售额')
    if sales_col is not None and sales_col < len(data_row):
        val = parse_numeric_value(data_row[sales_col])
        if val is not None and val == int(val) and 1 <= val <= 10:
            if debug:
                print(f"[DEBUG] 检测到列偏移: col {sales_col} 值={val}(应为销售额)，偏移量=1")
            return 1

    return 0


def _extract_schedule1_from_table_fallback(table, items_data: Dict[str, List[float]]):
    """表格数据行提取的备选方法（已合并到主方法，保留接口兼容）"""
    pass



def _extract_schedule1_from_text(text: str, items_data: Dict[str, List[float]]):
    """从文本提取附列资料（一）数据（备选方案，补充缺失税目）"""
    # 规范化全文，用于模糊匹配
    norm_text = _normalize_text(text)

    for search_name, category_name in SCHEDULE1_ITEM_MAP:
        if category_name in items_data:
            continue  # 已通过表格提取到，跳过

        search_norm = _normalize_text(search_name)
        idx = norm_text.find(search_norm)
        if idx < 0:
            continue

        # 在规范化文本中找到了项目名，现在在原文中定位该位置附近提取数值
        # 由于规范化去除了空格，原文位置无法直接对应，用项目名首字定位
        first_char = search_name[0]
        orig_idx = text.find(first_char)
        if orig_idx >= 0:
            after_item = text[orig_idx + 1:]
        else:
            after_item = text[idx:]
        numbers = _extract_schedule1_numbers(after_item)
        if numbers:
            items_data[category_name] = numbers


def _extract_schedule1_numbers(text_after_item: str) -> Optional[List[float]]:
    """从项目名后面提取6个数值"""
    # 策略1：按空格分割
    if ' ' in text_after_item or '\t' in text_after_item:
        parts = re.split(r'[\s\t]+', text_after_item.strip())
        numbers = []
        for part in parts:
            v = parse_numeric_value(part)
            if v is not None:
                numbers.append(v)
            if len(numbers) >= 6:
                break
        # 跳过栏次
        if numbers and numbers[0] == int(numbers[0]) and 1 <= numbers[0] <= 10:
            numbers = numbers[1:]
        if len(numbers) >= 6:
            return numbers[:6]

    # 策略2：用千分位模式匹配
    pattern = r'(\d{1,3}(?:,\d{3})*(?:\.\d{2})?|\d+\.\d{2})'
    numbers = []
    for match in re.finditer(pattern, text_after_item):
        num_str = match.group(1)
        v = parse_numeric_value(num_str)
        if v is not None:
            if not numbers and v == int(v) and 1 <= v <= 10:
                continue  # 跳过栏次
            numbers.append(v)
        if len(numbers) >= 6:
            break

    if len(numbers) >= 6:
        return numbers[:6]
    elif len(numbers) >= 2:
        while len(numbers) < 6:
            numbers.append(0.0)
        return numbers
    return None


# ============================================================
# 附列资料（二）提取
# ============================================================

def extract_schedule2(page: pdfplumber.pdf.Page) -> Dict[str, Any]:
    """从附列资料（二）页面提取进项税额数据。

    提取字段：
    - 认证相符的增值税专用发票税额：来自"(一)认证相符的增值税专用发票"行税额列
    - 本期用于抵扣的旅客运输服务扣税凭证税额：来自"(四)本期用于抵扣的..."行税额列

    返回格式: {'时间': '2025年2月', '认证专票税额': 525505.13, '旅客运输税额': 24.48}
    """
    text = page.extract_text() or ""
    tax_period = extract_tax_period(text)

    result = {
        '时间': tax_period,
        '认证专票税额': None,
        '旅客运输税额': None,
    }

    tables = page.extract_tables()
    for table in tables:
        if not table:
            continue

        # 先找到税额列（表头中"税额"所在的列）
        tax_col = None
        for row in table:
            if row is None:
                continue
            for col_idx, cell in enumerate(row):
                if cell and str(cell).strip() == '税额':
                    tax_col = col_idx
                    break
            if tax_col is not None:
                break

        if tax_col is None:
            # 尝试从文本提取
            break

        # 扫描数据行匹配关键词
        for row in table:
            if row is None:
                continue
            row_text = ' '.join([str(c) for c in row if c])
            row_norm = _normalize_text(row_text)

            # 匹配 (一)认证相符的增值税专用发票
            if '认证相符的增值税专用发票' in row_norm and result['认证专票税额'] is None:
                if tax_col < len(row):
                    v = parse_numeric_value(row[tax_col])
                    result['认证专票税额'] = v if v is not None else 0.0

            # 匹配 (四)本期用于抵扣的旅客运输服务扣税凭证
            if '旅客运输服务扣税凭证' in row_norm and result['旅客运输税额'] is None:
                if tax_col < len(row):
                    v = parse_numeric_value(row[tax_col])
                    result['旅客运输税额'] = v if v is not None else 0.0

        # 如果都找到了，提前退出
        if result['认证专票税额'] is not None and result['旅客运输税额'] is not None:
            break

    # 表格未提取到的，用文本补充
    if result['认证专票税额'] is None:
        result['认证专票税额'] = _extract_s2_from_text(text, '认证相符的增值税专用发票')
    if result['旅客运输税额'] is None:
        result['旅客运输税额'] = _extract_s2_from_text(text, '旅客运输服务扣税凭证')

    return result


def _extract_s2_from_text(text: str, keyword: str) -> Optional[float]:
    """从文本中提取附列资料（二）某字段的税额值"""
    idx = text.find(keyword)
    if idx < 0:
        return None

    after = text[idx + len(keyword):].strip()
    # 提取最后的数值（税额列）
    numbers = []
    pattern = r'(\d{1,3}(?:,\d{3})*(?:\.\d{2})?|\d+\.\d{2})'
    for match in re.finditer(pattern, after):
        num_str = match.group(1)
        v = parse_numeric_value(num_str)
        if v is not None:
            numbers.append(v)

    # 税额通常是最后一个数值
    if numbers:
        return numbers[-1]
    return None


# ============================================================
# PDF处理入口
# ============================================================

def process_pdf(pdf_path: str, page_str: str = "", progress_callback=None) -> Dict[str, Any]:
    """处理PDF文件，返回提取结果。"""
    result = {
        'main_table': [],
        'schedule1': [],  # List[Dict]，每个dict是一个税期的一般计税列式数据
        'schedule1_simple': [],  # List[Dict]，每个dict是一个税期的简易计税列式数据
        'schedule2': [],  # List[Dict]，附列资料（二）数据
        'errors': []
    }

    try:
        with pdfplumber.open(pdf_path) as pdf:
            total_pages = len(pdf.pages)
            page_indices = parse_page_numbers(page_str, total_pages)

            if not page_indices:
                result['errors'].append(f"无效的页码范围，PDF共{total_pages}页")
                return result

            for idx in page_indices:
                if idx >= total_pages:
                    result['errors'].append(f"页码{idx+1}超出范围")
                    continue

                page = pdf.pages[idx]
                page_type = identify_page_type(page)

                if progress_callback:
                    progress_callback(idx + 1, total_pages,
                                      f"处理第{idx+1}页 - 识别为: {page_type}")

                if page_type == "主表":
                    main_data = extract_main_table(page)
                    if main_data.get('时间'):
                        result['main_table'].append(main_data)
                    else:
                        result['errors'].append(f"第{idx+1}页(主表)未找到税款所属时间")

                elif page_type == "附列资料一":
                    schedule1_data = extract_schedule1(page)
                    if schedule1_data.get('时间'):
                        # 分离一般计税和简易计税
                        general = {'时间': schedule1_data['时间']}
                        simple = {'时间': schedule1_data['时间']}
                        for cat in SCHEDULE1_CATEGORIES:
                            general[cat] = schedule1_data.get(cat, [None] * 6)
                        for cat in SCHEDULE1_SIMPLE_CATEGORIES:
                            key = cat + '_simple'
                            simple[cat] = schedule1_data.get(key, [None] * 6)
                        result['schedule1'].append(general)
                        result['schedule1_simple'].append(simple)
                    else:
                        result['errors'].append(f"第{idx+1}页(附列资料一)未找到税款所属时间")

                elif page_type == "附列资料二":
                    s2_data = extract_schedule2(page)
                    if s2_data.get('时间'):
                        result['schedule2'].append(s2_data)
                    else:
                        result['errors'].append(f"第{idx+1}页(附列资料二)未找到税款所属时间")

                else:
                    result['errors'].append(f"第{idx+1}页标题未识别，跳过")

    except Exception as e:
        result['errors'].append(f"处理PDF出错: {str(e)}")

    return result


def _merge_schedule1(existing: Dict[str, Any], new: Dict[str, Any]) -> Dict[str, Any]:
    """合并同一税期的附列资料数据，优先保留已有非None值"""
    merged = {'时间': existing.get('时间') or new.get('时间')}
    for category in SCHEDULE1_CATEGORIES:
        existing_vals = existing.get(category, [None] * 6)
        new_vals = new.get(category, [None] * 6)
        # 逐个值合并：优先取非None值
        merged_vals = []
        for i in range(6):
            ev = existing_vals[i] if i < len(existing_vals) else None
            nv = new_vals[i] if i < len(new_vals) else None
            merged_vals.append(ev if ev is not None else nv)
        merged[category] = merged_vals
    return merged


def _merge_schedule1_simple(existing: Dict[str, Any], new: Dict[str, Any]) -> Dict[str, Any]:
    """合并同一税期的简易计税附列资料数据，优先保留已有非None值"""
    merged = {'时间': existing.get('时间') or new.get('时间')}
    for category in SCHEDULE1_SIMPLE_CATEGORIES:
        existing_vals = existing.get(category, [None] * 6)
        new_vals = new.get(category, [None] * 6)
        merged_vals = []
        for i in range(6):
            ev = existing_vals[i] if i < len(existing_vals) else None
            nv = new_vals[i] if i < len(new_vals) else None
            merged_vals.append(ev if ev is not None else nv)
        merged[category] = merged_vals
    return merged


def process_multiple_pdfs(pdf_paths: List[str], page_str: str = "", progress_callback=None) -> Dict[str, Any]:
    """处理多个PDF文件，合并结果"""
    combined = {
        'main_table': [],
        'schedule1': [],
        'schedule1_simple': [],
        'schedule2': [],
        'errors': []
    }

    # 用字典按税期合并附列资料数据
    schedule1_by_period: Dict[str, Dict[str, Any]] = {}
    simple_by_period: Dict[str, Dict[str, Any]] = {}

    for i, pdf_path in enumerate(pdf_paths):
        if progress_callback:
            progress_callback(0, len(pdf_paths), f"处理文件 {i+1}/{len(pdf_paths)}: {pdf_path}")

        result = process_pdf(pdf_path, page_str, progress_callback)
        combined['main_table'].extend(result['main_table'])
        combined['errors'].extend(result['errors'])
        combined['schedule2'].extend(result['schedule2'])

        # 按税期合并附列资料（一般计税）
        for item in result['schedule1']:
            period = item.get('时间', '')
            if period in schedule1_by_period:
                schedule1_by_period[period] = _merge_schedule1(
                    schedule1_by_period[period], item)
            else:
                schedule1_by_period[period] = item

        # 按税期合并附列资料（简易计税）
        for item in result['schedule1_simple']:
            period = item.get('时间', '')
            if period in simple_by_period:
                simple_by_period[period] = _merge_schedule1_simple(
                    simple_by_period[period], item)
            else:
                simple_by_period[period] = item

    # 排序主表
    combined['main_table'].sort(key=lambda x: _parse_time_key(x.get('时间', '')))

    # 转换附列资料为排序列表
    for period in sorted(schedule1_by_period.keys(), key=_parse_time_key):
        combined['schedule1'].append(schedule1_by_period[period])

    for period in sorted(simple_by_period.keys(), key=_parse_time_key):
        combined['schedule1_simple'].append(simple_by_period[period])

    # 排序附列资料（二）
    combined['schedule2'].sort(key=lambda x: _parse_time_key(x.get('时间', '')))

    return combined
