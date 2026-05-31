"""
Excel文件生成模块
- Sheet 1: 增值税及附加税费申报表（主表）- 两行合并表头
- Sheet 2: 增值税及附加税费申报表附列资料（一）- 三行合并表头，税目作为列
"""

from typing import Dict, List, Any
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
from openpyxl.utils import get_column_letter
import os


# ============================================================
# 颜色和样式定义
# ============================================================
COLOR_DARK_BLUE = '4472C4'
COLOR_MEDIUM_BLUE = '8DB4E2'
COLOR_LIGHT_BLUE = 'D6E4F0'

FONT_WHITE_BOLD = Font(name='微软雅黑', bold=True, size=11, color='FFFFFF')
FONT_DARK_BOLD = Font(name='微软雅黑', bold=True, size=10)
FONT_DATA = Font(name='微软雅黑', size=10)

FILL_DARK = PatternFill(start_color=COLOR_DARK_BLUE, end_color=COLOR_DARK_BLUE, fill_type='solid')
FILL_MEDIUM = PatternFill(start_color=COLOR_MEDIUM_BLUE, end_color=COLOR_MEDIUM_BLUE, fill_type='solid')
FILL_LIGHT = PatternFill(start_color=COLOR_LIGHT_BLUE, end_color=COLOR_LIGHT_BLUE, fill_type='solid')

# 5个税目各自的配色方案：dark=Row1大类, medium=Row2发票类型, light=Row3销售额, alt=Row3销项税额
CATEGORY_COLORS = [
    {'dark': '4472C4', 'medium': '8DB4E2', 'light': 'D6E4F0', 'alt': 'B4C6E7'},  # 蓝色系 - 13%税率货物
    {'dark': '548235', 'medium': 'A9D18E', 'light': 'E2EFDA', 'alt': 'C5E0B4'},  # 绿色系 - 13%税率服务
    {'dark': 'ED7D31', 'medium': 'F4B183', 'light': 'FCE4D6', 'alt': 'F8CBAD'},  # 橙色系 - 9%税率货物
    {'dark': '7030A0', 'medium': 'B4A7D6', 'light': 'E8DFF5', 'alt': 'D6CCE4'},  # 紫色系 - 9%税率服务
    {'dark': 'C00000', 'medium': 'FF6B6B', 'light': 'FCE4EC', 'alt': 'F4CCCC'},  # 红色系 - 6%税率货物
]


def _make_fill(hex_color: str) -> PatternFill:
    """快捷创建PatternFill"""
    return PatternFill(start_color=hex_color, end_color=hex_color, fill_type='solid')

THIN_BORDER = Border(
    left=Side(style='thin'),
    right=Side(style='thin'),
    top=Side(style='thin'),
    bottom=Side(style='thin')
)

CENTER_ALIGN = Alignment(horizontal='center', vertical='center', wrap_text=True)


# ============================================================
# 主表列定义
# ============================================================
# Row1: 组名及跨列数
MAIN_TABLE_GROUPS = [
    ('时间', 1),
    ('一般计税销售额', 2),
    ('简易计税销售额', 2),
    ('销项税额', 2),
    ('进项税额', 2),
    ('进项税额转出', 2),
    ('城市维护建设税', 2),
    ('教育费附加', 2),
    ('地方教育附加', 2),
]

# Row2: 子表头
MAIN_TABLE_SUBHEADERS = [
    '时间',
    '本月', '本年累计',
    '本月', '本年累计',
    '本月', '本年累计',
    '本月', '本年累计',
    '本月', '本年累计',
    '本月', '本年累计',
    '本月', '本年累计',
    '本月', '本年累计',
]

# 数据字段映射（与extractor输出的key对应）
MAIN_TABLE_FIELD_NAMES = [
    '时间',
    '一般计税销售额(本月数)', '一般计税销售额(本年累计)',
    '简易计税销售额(本月数)', '简易计税销售额(本年累计)',
    '销项税额(本月数)', '销项税额(本年累计)',
    '进项税额(本月数)', '进项税额(本年累计)',
    '进项税额转出(本月数)', '进项税额转出(本年累计)',
    '附加税费的城市维护建设税(本月数)', '附加税费的城市维护建设税(本年累计)',
    '教育费附加(本月数)', '教育费附加(本年累计)',
    '地方教育附加(本月数)', '地方教育附加(本年累计)',
]


# ============================================================
# 附列资料（一）列定义
# ============================================================
SCHEDULE1_CATEGORIES = [
    '13%税率的货物及加工修理修配劳务',
    '13%税率的服务、不动产和无形资产',
    '9%税率的货物及加工修理修配劳务',
    '9%税率的服务、不动产和无形资产',
    '6%税率的货物及加工修理修配劳务',
]

# Row2: 每个税目下的发票类型（名称, 跨列数）
SCHEDULE1_INVOICE_TYPES = [
    ('开具增值税专用发票', 2),
    ('开具其他发票', 2),
    ('未开具发票', 2),
]

# Row3: 每个发票类型下的明细列
SCHEDULE1_DETAIL_SUBHEADERS = ['销售额', '销项税额']


def _apply_cell_style(cell, font=None, fill=None, alignment=None, border=None):
    """统一设置单元格样式"""
    if font:
        cell.font = font
    if fill:
        cell.fill = fill
    if alignment:
        cell.alignment = alignment
    if border:
        cell.border = border


def _fill_range_style(ws, row, start_col, end_col, font=None, fill=None, alignment=None, border=None):
    """给一个矩形区域的所有单元格设置样式（包括合并后的隐藏单元格）"""
    for c in range(start_col, end_col + 1):
        cell = ws.cell(row=row, column=c)
        _apply_cell_style(cell, font=font, fill=fill, alignment=alignment, border=border)


def write_main_table_sheet(ws, data_list: List[Dict[str, Any]]):
    """写入主表Sheet数据（两行合并表头格式）"""

    # === Row 1: 组名表头（合并单元格）===
    col = 1
    for group_name, span in MAIN_TABLE_GROUPS:
        if span > 1:
            ws.merge_cells(start_row=1, start_column=col, end_row=1, end_column=col + span - 1)
        cell = ws.cell(row=1, column=col, value=group_name)
        _apply_cell_style(cell, font=FONT_WHITE_BOLD, fill=FILL_DARK,
                          alignment=CENTER_ALIGN, border=THIN_BORDER)
        # 合并区域内所有单元格也要设置样式
        _fill_range_style(ws, 1, col, col + span - 1,
                          fill=FILL_DARK, border=THIN_BORDER)
        col += span

    # === Row 2: 子表头 ===
    for col_idx, sub_name in enumerate(MAIN_TABLE_SUBHEADERS, 1):
        cell = ws.cell(row=2, column=col_idx, value=sub_name)
        _apply_cell_style(cell, font=FONT_DARK_BOLD, fill=FILL_LIGHT,
                          alignment=CENTER_ALIGN, border=THIN_BORDER)

    # 时间列纵向合并 Row1~Row2（合并后Row2的col1自动变为MergedCell）
    ws.merge_cells(start_row=1, start_column=1, end_row=2, end_column=1)

    # === 数据行（从Row 3开始）===
    for row_idx, data in enumerate(data_list, 3):
        for col_idx, field_name in enumerate(MAIN_TABLE_FIELD_NAMES, 1):
            value = data.get(field_name, None)
            cell = ws.cell(row=row_idx, column=col_idx)
            cell.font = FONT_DATA
            cell.border = THIN_BORDER
            cell.alignment = Alignment(horizontal='center', vertical='center')
            if isinstance(value, (int, float)):
                cell.number_format = '#,##0.00'
            cell.value = value

    # === 列宽 ===
    ws.column_dimensions['A'].width = 14
    for col_idx in range(2, len(MAIN_TABLE_SUBHEADERS) + 1):
        ws.column_dimensions[get_column_letter(col_idx)].width = 16

    # === 冻结前两行 ===
    ws.freeze_panes = 'A3'


def write_schedule1_sheet(ws, data_list: List[Dict[str, Any]]):
    """写入附列资料（一）Sheet数据（三行合并表头格式）

    data_list中每个dict代表一个税期，格式如：
    {
        '时间': '2025年6月',
        '13%税率的货物及加工修理修配劳务': [销售额, 销项税额, 销售额, 销项税额, 销售额, 销项税额],
        '13%税率的服务、不动产和无形资产': [...],
        ...
    }
    每个税目的列表为6个值：专用发票销售额, 专用发票销项税额, 其他发票销售额,
    其他发票销项税额, 未开具发票销售额, 未开具发票销项税额
    """

    total_data_cols = len(SCHEDULE1_CATEGORIES) * 6  # 30

    # === Row 1: 税目大类（每个跨6列）===
    col = 2
    for cat_idx, category in enumerate(SCHEDULE1_CATEGORIES):
        colors = CATEGORY_COLORS[cat_idx]
        end_col = col + 5
        ws.merge_cells(start_row=1, start_column=col, end_row=1, end_column=end_col)
        cell = ws.cell(row=1, column=col, value=category)
        fill_dark = _make_fill(colors['dark'])
        _apply_cell_style(cell, font=FONT_WHITE_BOLD, fill=fill_dark,
                          alignment=CENTER_ALIGN, border=THIN_BORDER)
        _fill_range_style(ws, 1, col, end_col, fill=fill_dark, border=THIN_BORDER)
        col = end_col + 1

    # === Row 2: 发票类型（每个跨2列），每个税目内重复3次 ===
    col = 2
    for cat_idx, _category in enumerate(SCHEDULE1_CATEGORIES):
        colors = CATEGORY_COLORS[cat_idx]
        fill_medium = _make_fill(colors['medium'])
        for inv_type, span in SCHEDULE1_INVOICE_TYPES:
            end_col = col + span - 1
            ws.merge_cells(start_row=2, start_column=col, end_row=2, end_column=end_col)
            cell = ws.cell(row=2, column=col, value=inv_type)
            _apply_cell_style(cell, font=FONT_DARK_BOLD, fill=fill_medium,
                              alignment=CENTER_ALIGN, border=THIN_BORDER)
            _fill_range_style(ws, 2, col, end_col, fill=fill_medium, border=THIN_BORDER)
            col = end_col + 1

    # === Row 3: 销售额/销项税额交替，每个税目6列（销售额用light，销项税额用alt）===
    col = 2
    for cat_idx, _category in enumerate(SCHEDULE1_CATEGORIES):
        colors = CATEGORY_COLORS[cat_idx]
        fill_light = _make_fill(colors['light'])
        fill_alt = _make_fill(colors['alt'])
        for _inv_idx in range(3):  # 3种发票类型
            for sub_idx, sub in enumerate(SCHEDULE1_DETAIL_SUBHEADERS):
                cell = ws.cell(row=3, column=col, value=sub)
                fill = fill_light if sub_idx == 0 else fill_alt  # 销售额=light, 销项税额=alt
                _apply_cell_style(cell, font=FONT_DARK_BOLD, fill=fill,
                                  alignment=CENTER_ALIGN, border=THIN_BORDER)
                col += 1

    # === 时间列纵向合并 Row1~Row3（最后合并，避免MergedCell冲突）===
    # 时间列不需要背景色，仅用深色加粗字体
    cell = ws.cell(row=1, column=1, value='时间')
    _apply_cell_style(cell, font=FONT_DARK_BOLD,
                      alignment=CENTER_ALIGN, border=THIN_BORDER)
    for r in range(1, 4):
        _fill_range_style(ws, r, 1, 1, border=THIN_BORDER)
    ws.merge_cells(start_row=1, start_column=1, end_row=3, end_column=1)

    # === 数据行（从Row 4开始）===
    for row_idx, data in enumerate(data_list, 4):
        # 时间 - 无背景色
        cell = ws.cell(row=row_idx, column=1, value=data.get('时间', ''))
        cell.font = FONT_DATA
        cell.border = THIN_BORDER
        cell.alignment = Alignment(horizontal='center', vertical='center')

        # 各税目数据 - 销售额用light，销项税额用alt
        col = 2
        for cat_idx, category in enumerate(SCHEDULE1_CATEGORIES):
            colors = CATEGORY_COLORS[cat_idx]
            fill_light = _make_fill(colors['light'])
            fill_alt = _make_fill(colors['alt'])
            values = data.get(category, [None] * 6)
            for v_idx, v in enumerate(values):
                cell = ws.cell(row=row_idx, column=col)
                fill = fill_light if v_idx % 2 == 0 else fill_alt  # 偶数=销售额, 奇数=销项税额
                _apply_cell_style(cell, font=FONT_DATA, fill=fill,
                                  border=THIN_BORDER,
                                  alignment=Alignment(horizontal='center', vertical='center'))
                if isinstance(v, (int, float)):
                    cell.number_format = '#,##0.00'
                cell.value = v
                col += 1

    # === 列宽 ===
    ws.column_dimensions['A'].width = 14
    for col_idx in range(2, 2 + total_data_cols):
        ws.column_dimensions[get_column_letter(col_idx)].width = 18

    # === 冻结前三行 ===
    ws.freeze_panes = 'A4'


def save_to_excel(data: Dict[str, Any], output_path: str) -> str:
    """
    将提取结果保存到Excel文件。

    Args:
        data: extractor模块返回的结构化数据
        output_path: 输出Excel文件路径

    Returns:
        保存的文件路径
    """
    wb = Workbook()

    # Sheet 1: 主表
    ws1 = wb.active
    ws1.title = "增值税及附加税费申报表"
    if data.get('main_table'):
        write_main_table_sheet(ws1, data['main_table'])
    else:
        # 空表头
        col = 1
        for group_name, span in MAIN_TABLE_GROUPS:
            if span > 1:
                ws1.merge_cells(start_row=1, start_column=col, end_row=1, end_column=col + span - 1)
            cell = ws1.cell(row=1, column=col, value=group_name)
            _apply_cell_style(cell, font=FONT_WHITE_BOLD, fill=FILL_DARK,
                              alignment=CENTER_ALIGN, border=THIN_BORDER)
            _fill_range_style(ws1, 1, col, col + span - 1, fill=FILL_DARK, border=THIN_BORDER)
            col += span
        ws1.cell(row=2, column=1, value="未提取到主表数据")

    # Sheet 2: 附列资料（一）
    ws2 = wb.create_sheet(title="增值税及附加税费申报表附列资料（一）")
    if data.get('schedule1'):
        write_schedule1_sheet(ws2, data['schedule1'])
    else:
        # 空表头 - 只写Row1
        ws2.merge_cells(start_row=1, start_column=1, end_row=3, end_column=1)
        cell = ws2.cell(row=1, column=1, value='时间')
        _apply_cell_style(cell, font=FONT_DARK_BOLD,
                          alignment=CENTER_ALIGN, border=THIN_BORDER)
        for r in range(1, 4):
            _fill_range_style(ws2, r, 1, 1, border=THIN_BORDER)
        col = 2
        for cat_idx, category in enumerate(SCHEDULE1_CATEGORIES):
            colors = CATEGORY_COLORS[cat_idx]
            end_col = col + 5
            ws2.merge_cells(start_row=1, start_column=col, end_row=1, end_column=end_col)
            cell = ws2.cell(row=1, column=col, value=category)
            fill_dark = _make_fill(colors['dark'])
            _apply_cell_style(cell, font=FONT_WHITE_BOLD, fill=fill_dark,
                              alignment=CENTER_ALIGN, border=THIN_BORDER)
            _fill_range_style(ws2, 1, col, end_col, fill=fill_dark, border=THIN_BORDER)
            col = end_col + 1
        ws2.cell(row=4, column=1, value="未提取到附列资料（一）数据")

    # 确保输出目录存在
    output_dir = os.path.dirname(output_path)
    if output_dir and not os.path.exists(output_dir):
        os.makedirs(output_dir)

    wb.save(output_path)
    return output_path
