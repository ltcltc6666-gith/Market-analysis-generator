#!/usr/bin/env python3
"""
市场分析表生成器
从原始数据文件(市场分析表-原始数据.xlsx)生成市场分析表。
不使用数据透视表，直接计算写入数值，总计行/列使用AVERAGE公式。
格式：宋体11pt、居中、四面细边框、一位小数、蓝色底色(D9E1F4)、冻结第一列。
"""

import openpyxl
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
from openpyxl.formatting.rule import ColorScaleRule, CellIsRule
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.views import Selection
from collections import defaultdict
from datetime import datetime, date, time, timedelta
import sys
import os
import glob
from pathlib import Path

# ============================================================
# 格式常量
# ============================================================
FONT_SONG = Font(name='宋体', size=11)
FONT_SONG_BOLD = Font(name='宋体', size=11, bold=True)
ALIGN_CENTER = Alignment(horizontal='center', vertical='center')
BORDER_THIN = Border(
    left=Side(style='thin'),
    right=Side(style='thin'),
    top=Side(style='thin'),
    bottom=Side(style='thin')
)
NUM_FMT_1DEC = '0.0'

# 条件格式填充色
FILL_RED = PatternFill(fill_type='solid', fgColor='FFFFC7CE')   # RGB(255,199,206)
FILL_GREEN = PatternFill(fill_type='solid', fgColor='FFC6EFCE') # RGB(198,239,206)

# 蓝色底色 (RGB 217,225,244)
FILL_BLUE = PatternFill(fill_type='solid', fgColor='FFD9E1F4')

# 光照/光出力色阶阈值
LIGHT_THRESHOLD = 50

# ============================================================
# 工具函数
# ============================================================

def parse_numeric(val):
    """将值转换为float，支持百分比字符串(如'90.3%')"""
    if val is None:
        return None
    if isinstance(val, (int, float)):
        return float(val)
    if isinstance(val, str):
        s = val.strip()
        if s.endswith('%'):
            return float(s[:-1]) / 100.0
        return float(s)
    return None


def parse_time_to_hour(time_val):
    """将时间值(字符串/datetime.time/数字)转换为小时数字(1-24)"""
    if time_val is None:
        return None
    if isinstance(time_val, str):
        parts = time_val.strip().split(':')
        h = int(parts[0])
        return 24 if h == 0 else h
    elif isinstance(time_val, time):
        h = time_val.hour
        return 24 if h == 0 else h
    elif isinstance(time_val, datetime):
        h = time_val.hour
        return 24 if h == 0 else h
    elif isinstance(time_val, (int, float)):
        return int(time_val)
    return None


def date_to_str(d):
    """将日期值转换为YYYY-MM-DD字符串"""
    if isinstance(d, datetime):
        return d.strftime('%Y-%m-%d')
    elif isinstance(d, date):
        return d.strftime('%Y-%m-%d')
    return str(d)[:10]


# ============================================================
# 数据读取
# ============================================================

def read_market_data(ws):
    """读取分时市场披露，返回 {(date_str, hour): {field: value}} 和 字段列表"""
    fields = []
    for c in range(1, ws.max_column + 1):
        v = ws.cell(row=1, column=c).value
        fields.append(v if v else f'col{c}')

    data = {}
    for r in range(2, ws.max_row + 1):
        date_val = ws.cell(row=r, column=1).value
        time_val = ws.cell(row=r, column=2).value
        if date_val is None:
            continue
        date_str = date_to_str(date_val)
        hour = parse_time_to_hour(time_val)
        if hour is None:
            continue

        row_data = {}
        for c in range(3, ws.max_column + 1):
            field = fields[c - 1]
            val = ws.cell(row=r, column=c).value
            row_data[field] = parse_numeric(val)
        data[(date_str, hour)] = row_data

    return data, fields[2:]


def read_weather_data(ws):
    """读取天气数据，返回 {(date_str, hour): {field: value}} 和 字段列表"""
    fields = ['风速', '光照', '温度', '降水']
    data = {}
    for r in range(2, ws.max_row + 1):
        date_val = ws.cell(row=r, column=1).value
        time_val = ws.cell(row=r, column=2).value
        if date_val is None:
            continue
        if isinstance(date_val, (datetime, date)):
            date_str = date_val.strftime('%m/%d')
        else:
            date_str = str(date_val).strip()
        hour = parse_time_to_hour(time_val)
        if hour is None:
            continue

        row_data = {}
        for i, field in enumerate(fields):
            val = ws.cell(row=r, column=3 + i).value
            row_data[field] = parse_numeric(val)
        data[(date_str, hour)] = row_data

    return data, fields


def read_roll_data(ws):
    """读取滚搓市场成交均价，返回列表[{target_date, hour, volume, weighted_price, cost}]"""
    data = []
    for r in range(2, ws.max_row + 1):
        target_start = ws.cell(row=r, column=2).value
        time_slot = ws.cell(row=r, column=4).value
        if target_start is None:
            continue
        target_str = date_to_str(target_start)
        hour = parse_time_to_hour(time_slot)
        if hour is None:
            continue

        volume = float(ws.cell(row=r, column=5).value or 0)
        weighted_price = float(ws.cell(row=r, column=8).value or 0)
        data.append({
            'target_date': target_str,
            'hour': hour,
            'volume': volume,
            'weighted_price': weighted_price,
            'cost': volume * weighted_price,
        })
    return data


def read_clear_data(ws):
    """读取出清价格，返回 {(date_str, hour): {日前价格, 实时价格}}，None保留"""
    data = {}
    for r in range(2, ws.max_row + 1):
        date_val = ws.cell(row=r, column=1).value
        time_val = ws.cell(row=r, column=2).value
        if date_val is None:
            continue
        date_str = date_to_str(date_val)
        hour = parse_time_to_hour(time_val)
        if hour is None:
            continue

        v_day = ws.cell(row=r, column=3).value
        v_real = ws.cell(row=r, column=4).value
        data[(date_str, hour)] = {
            '日前价格': parse_numeric(v_day),
            '实时价格': parse_numeric(v_real),
        }
    return data


# ============================================================
# 计算函数
# ============================================================

def calculate_roll_avg(roll_data):
    """计算滚搓市场均价：按(标的日期, 时段)分组，跨所有D+N窗口加权平均"""
    groups = defaultdict(lambda: {'total_cost': 0.0, 'total_volume': 0.0})
    for row in roll_data:
        key = (row['target_date'], row['hour'])
        groups[key]['total_cost'] += row['cost']
        groups[key]['total_volume'] += row['volume']

    roll_avg = {}
    for key, vals in groups.items():
        if vals['total_volume'] > 0:
            roll_avg[key] = vals['total_cost'] / vals['total_volume']
        else:
            roll_avg[key] = None
    return roll_avg


def get_sorted_dates(date_set):
    """对YYYY-MM-DD格式日期排序"""
    return sorted(date_set)


def get_sorted_weather_dates(date_set):
    """对MM/DD格式日期排序"""
    return sorted(date_set, key=lambda x: (int(x.split('/')[0]), int(x.split('/')[1])))


def find_last_date_with_field(data_dict, field):
    """找出最后一个有指定field非None数据的日期。
    
    对于dict类型的值（如clear_data/market_data），检查field对应的值是否非None；
    对于非dict类型的值（如roll_avg中的标量），检查值本身是否非None。
    """
    dates_with_data = set()
    for (d, h), vals in data_dict.items():
        if isinstance(vals, dict):
            if vals.get(field) is not None:
                dates_with_data.add(d)
        elif vals is not None:
            dates_with_data.add(d)
    if dates_with_data:
        return max(dates_with_data)
    return None


def find_last_date_with_realtime(clear_data):
    """兼容主流程调用：查找最后一个有实时价格的日期。"""
    return find_last_date_with_field(clear_data, '实时价格')


def dates_until_last_available(dates, last_date):
    """按指定最大可用日期截断日期列表。"""
    if last_date:
        return [d for d in dates if d <= last_date]
    return dates


# ============================================================
# 写入函数
# ============================================================

def write_block(ws, start_row, title, dates, data_func, number_format=NUM_FMT_1DEC,
                row_label='时段', date_header_label='日期'):
    """
    写一个数据块到工作表。
    结构: 标题行 + 表头行 + 24数据行 + 总计行 + 2空行 = 29行

    蓝色底色规则:
      - 标题行(start_row): 所有列蓝色
      - 表头行(start_row+1): 所有列蓝色
      - 数据行(data_start~data_end): 仅第1列(时段标签)蓝色，数据区白色
      - 总计行(total_row): 所有列蓝色
      - 总计列(n_cols): 仅总计行单元格蓝色，数据行部分白色

    返回: (下一个块的起始行, 本块日期列数)
    """
    n_dates = len(dates)
    n_cols = 1 + n_dates + 1  # 标签列 + 日期列 + 总计列

    # 标题行
    ws.cell(row=start_row, column=1, value=f'平均值项:{title}')
    ws.cell(row=start_row, column=2, value=date_header_label)

    # 表头行
    header_row = start_row + 1
    ws.cell(row=header_row, column=1, value=row_label)
    for i, d in enumerate(dates):
        ws.cell(row=header_row, column=2 + i, value=d)
    ws.cell(row=header_row, column=n_cols, value='总计')

    # 数据行 (时段1~24)
    data_start = start_row + 2
    for h in range(1, 25):
        row = data_start + h - 1
        ws.cell(row=row, column=1, value=h)
        for i, d in enumerate(dates):
            val = data_func(h, d)
            if val is not None:
                ws.cell(row=row, column=2 + i, value=val)

    # 总计行
    total_row = data_start + 24
    ws.cell(row=total_row, column=1, value='总计')

    first_data_col = get_column_letter(2)
    last_data_col = get_column_letter(n_cols - 1)

    # 总计行: 每列AVERAGE
    for i in range(n_dates):
        col = 2 + i
        col_letter = get_column_letter(col)
        ws.cell(row=total_row, column=col,
                value=f'=AVERAGE({col_letter}{data_start}:{col_letter}{data_start + 23})')

    # 总计列: Python算好写死数值（避免Excel绿色小三角提示）
    for h in range(1, 25):
        row = data_start + h - 1
        vals = []
        for i in range(n_dates):
            v = ws.cell(row=row, column=2 + i).value
            if v is not None and isinstance(v, (int, float)):
                vals.append(v)
        avg = sum(vals) / len(vals) if vals else None
        if avg is not None:
            ws.cell(row=row, column=n_cols, value=round(avg, 3))

    # 交叉单元格(总计行×总计列)
    ws.cell(row=total_row, column=n_cols,
            value=f'=AVERAGE({first_data_col}{data_start}:{last_data_col}{data_start + 23})')

    # 应用格式
    for r in range(start_row, total_row + 1):
        for c in range(1, n_cols + 1):
            cell = ws.cell(row=r, column=c)
            is_title_row = (r == start_row)
            is_header_row = (r == header_row)
            is_total_row = (r == total_row)
            # 蓝色底色行使用加粗字体
            if is_title_row or is_header_row or is_total_row:
                cell.font = FONT_SONG_BOLD
            else:
                cell.font = FONT_SONG
            cell.alignment = ALIGN_CENTER
            cell.border = BORDER_THIN
            cell.number_format = number_format if (r >= data_start and c >= 2) else 'General'

    # 蓝色底色: 仅标题行、表头行、总计行的第2列起（A列永远不加蓝色）
    # 数据区和A列都保持白色
    FILL_NONE = PatternFill(fill_type=None)
    for r in range(start_row, total_row + 1):
        for c in range(1, n_cols + 1):
            is_title_row = (r == start_row)
            is_header_row = (r == header_row)
            is_total_row = (r == total_row)
            if is_title_row or is_header_row or is_total_row:
                ws.cell(row=r, column=c).fill = FILL_BLUE
            else:
                # 数据行: 无填充（A列和数据区均白色）
                ws.cell(row=r, column=c).fill = FILL_NONE

    return total_row + 3, n_dates  # 跳过2空行，返回日期列数


def apply_block_conditional_formatting(ws, block_start_row, n_dates, fmt_type):
    """
    对一个数据块的条件格式（仅数据行1-24的日期列，不含总计行/列）。

    参数:
        ws: 工作表
        block_start_row: 该块传给write_block时的start_row
        n_dates: 日期列数
        fmt_type: 'positive_red_negative_green' — >0红, <0绿
                  'negative_red_positive_green' — <0红, >0绿, =0无色
                  'color_scale' — 大值红色小值绿色色阶
    """
    data_start = block_start_row + 2   # 时段1所在行
    data_end = block_start_row + 25    # 时段24所在行
    first_col = 2
    last_col = 1 + n_dates             # 最后一个日期列的列号

    first_col_letter = get_column_letter(first_col)
    last_col_letter = get_column_letter(last_col)
    range_str = f'{first_col_letter}{data_start}:{last_col_letter}{data_end}'

    if fmt_type == 'positive_red_negative_green':
        ws.conditional_formatting.add(range_str,
            CellIsRule(operator='greaterThan', formula=['0'], fill=FILL_RED))
        ws.conditional_formatting.add(range_str,
            CellIsRule(operator='lessThan', formula=['0'], fill=FILL_GREEN))

    elif fmt_type == 'negative_red_positive_green':
        ws.conditional_formatting.add(range_str,
            CellIsRule(operator='lessThan', formula=['0'], fill=FILL_RED))
        ws.conditional_formatting.add(range_str,
            CellIsRule(operator='greaterThan', formula=['0'], fill=FILL_GREEN))

    elif fmt_type == 'color_scale':
        # 大值=红色, 小值=绿色
        ws.conditional_formatting.add(range_str,
            ColorScaleRule(
                start_type='min', start_color='63BE7B',
                mid_type='percentile', mid_value=50, mid_color='FFEB84',
                end_type='max', end_color='F8696B'
            ))


def apply_block_conditional_formatting_filtered(ws, block_start_row, n_dates, threshold=50):
    """
    对光照/光出力类数据块的条件格式：
    选出均值>threshold的时段行，将这些行的全部日期数据（多行×多列）
    共同添加一个ColorScaleRule色阶。
    均值<=threshold的时段行：移除蓝色底色，恢复为无填充（白色）。

    参数:
        threshold: 均值阈值，光出力默认50，光照强度默认10
    """
    data_start = block_start_row + 2
    first_col = 2
    last_col = 1 + n_dates

    qualifying_rows = []
    for h in range(1, 25):
        row = data_start + h - 1
        # 从已写入的单元格读取数据计算均值（跳过总计列）
        values = []
        for c in range(first_col, last_col + 1):
            val = ws.cell(row=row, column=c).value
            if val is not None and isinstance(val, (int, float)):
                values.append(val)

        avg = sum(values) / len(values) if values else 0
        if avg > threshold:
            qualifying_rows.append(row)
        else:
            # 均值<=threshold: 移除数据区的蓝色底色，恢复白色
            for c in range(first_col, last_col + 1):
                ws.cell(row=row, column=c).fill = PatternFill(fill_type=None)

    # 将所有符合阈值要求的行合并为一个色阶范围
    if qualifying_rows:
        first_col_letter = get_column_letter(first_col)
        last_col_letter = get_column_letter(last_col)
        min_row = min(qualifying_rows)
        max_row = max(qualifying_rows)
        range_str = f'{first_col_letter}{min_row}:{last_col_letter}{max_row}'
        ws.conditional_formatting.add(range_str,
            ColorScaleRule(
                start_type='min', start_color='63BE7B',
                mid_type='percentile', mid_value=50, mid_color='FFEB84',
                end_type='max', end_color='F8696B'
            ))


def apply_precipitation_formatting(ws, block_start_row, n_dates):
    """
    降水块条件格式：
    取消色阶，直接对数值>1的单元格设置红色填充(255,199,206)。
    使用直接填充而非条件格式规则，确保在Excel中可见。
    """
    data_start = block_start_row + 2
    data_end = block_start_row + 25
    first_col = 2
    last_col = 1 + n_dates

    fill_red = PatternFill(fill_type='solid', fgColor='FFFFC7CE')
    for r in range(data_start, data_end + 1):
        for c in range(first_col, last_col + 1):
            val = ws.cell(row=r, column=c).value
            if val is not None and isinstance(val, (int, float)) and val > 1:
                ws.cell(row=r, column=c).fill = fill_red


def apply_direct_fill_sign_based(ws, block_start_row, n_dates, direction='positive_red'):
    """
    对数据块的1-24时段行（仅日期列，不含总计列）按值正负直接填充：
    direction='positive_red': >0红(255,199,206), <0绿(198,239,206), =0无色
    direction='negative_red': <0红(255,199,206), >0绿(198,239,206), =0无色
    使用直接填充而非CellIsRule条件格式，确保在Excel中可见。
    """
    data_start = block_start_row + 2
    data_end = block_start_row + 25
    first_col = 2
    last_col = 1 + n_dates  # 仅日期列，不含总计列

    fill_red = PatternFill(fill_type='solid', fgColor='FFFFC7CE')
    fill_green = PatternFill(fill_type='solid', fgColor='FFC6EFCE')
    for r in range(data_start, data_end + 1):
        for c in range(first_col, last_col + 1):
            val = ws.cell(row=r, column=c).value
            if val is not None and isinstance(val, (int, float)):
                if direction == 'positive_red':
                    if val > 0:
                        ws.cell(row=r, column=c).fill = fill_red
                    elif val < 0:
                        ws.cell(row=r, column=c).fill = fill_green
                else:  # negative_red
                    if val < 0:
                        ws.cell(row=r, column=c).fill = fill_red
                    elif val > 0:
                        ws.cell(row=r, column=c).fill = fill_green
                # val == 0: 无填充


def format_title_row(ws, row, n_cols):
    """对价差表标题行应用格式（仅格式化有内容的列1-2，其余列不加格式不加边框）"""
    for c in range(1, 3):  # 只格式化列1和列2
        cell = ws.cell(row=row, column=c)
        cell.font = FONT_SONG_BOLD
        cell.alignment = ALIGN_CENTER
        cell.border = BORDER_THIN


def apply_column_widths(ws, n_cols, label_width=20.5, data_width=11.2):
    """设置列宽"""
    ws.column_dimensions['A'].width = label_width
    for i in range(2, n_cols + 1):
        ws.column_dimensions[get_column_letter(i)].width = data_width


def set_scroll_and_zoom(ws, dates, date_format='ymd', scroll_row=1):
    """
    设置工作表视图：
    1. 页面缩放60%
    2. 横轴滚动到(当天日期-16)对应的列
    3. 纵轴滚动到scroll_row指定的行（默认第1行）
    仅控制滚动条位置，不影响冻结窗格（冻结仍为第一列B1）。
    date_format: 'ymd' = YYYY-MM-DD格式日期, 'md' = MM/DD格式日期
    """
    # 缩放60%
    ws.sheet_view.zoomScale = 60

    # 横向滚动目标：当天-16天
    target_date = datetime.now() - timedelta(days=16)
    if date_format == 'ymd':
        target = f"{target_date.year}-{target_date.month:02d}-{target_date.day:02d}"
    else:  # md format
        target = f"{target_date.month:02d}/{target_date.day:02d}"

    col_idx = None
    for i, d in enumerate(dates):
        if d >= target:
            col_idx = 2 + i  # 日期从第2列(B)开始
            break

    if col_idx is not None and col_idx > 2:
        col_letter = get_column_letter(col_idx)
        target_cell = f'{col_letter}{scroll_row}'
        # 当freeze_panes生效时，滚动位置由pane.topLeftCell控制
        if ws.sheet_view.pane is not None:
            ws.sheet_view.pane.topLeftCell = target_cell
            # 同时设置sheet_view.topLeftCell作为纵向滚动的备用方案
            # 当pane只有xSplit(冻结列)时，topRight pane不支持纵向滚动，
            # sheet_view.topLeftCell可以控制整个视图的纵向位置
            ws.sheet_view.topLeftCell = f'A{scroll_row}'
        else:
            ws.sheet_view.topLeftCell = target_cell
        # 设置selection，pane属性匹配activePane确保Excel正确定位
        ws.sheet_view.selection = []
        from openpyxl.worksheet.views import Selection
        active_pane = ws.sheet_view.pane.activePane if ws.sheet_view.pane else None
        sel = Selection(pane=active_pane, activeCell=target_cell, sqref=target_cell)
        ws.sheet_view.selection.append(sel)


# ============================================================
# 分析表创建函数
# ============================================================

def create_sheet_market_conditions(wb, market_data):
    """创建"分时边界条件分析"表 (7个指标块，每块各自色阶)"""
    ws = wb.create_sheet('分时边界条件分析')
    dates = get_sorted_dates({d for (d, h) in market_data.keys()})

    metrics = [
        '竞价空间',
        '日前负荷预测',
        '日前新能源出力预测',
        '日前联络线计划',
        '日前风电出力预测',
        '日前光伏出力预测',
        '非市场化机组出力值',
    ]

    current_row = 2
    for metric in metrics:
        def data_func(hour, date_str, m=metric):
            d = market_data.get((date_str, hour))
            return d.get(m) if d else None

        block_start = current_row
        is_filtered = (metric == '日前光伏出力预测')
        current_row, n_dates = write_block(ws, current_row, metric, dates, data_func,
                                  NUM_FMT_1DEC, '时段', '日期')
        # 光出力(日前光伏出力预测)只对均值>50的时段加色阶，其余白色
        if is_filtered:
            apply_block_conditional_formatting_filtered(ws, block_start, n_dates, threshold=50)
        else:
            apply_block_conditional_formatting(ws, block_start, n_dates, 'color_scale')

    apply_column_widths(ws, 1 + len(dates) + 1)
    ws.freeze_panes = 'B1'
    ws.sheet_properties.tabColor = 'F1C949'  # RGB(241,201,73)
    set_scroll_and_zoom(ws, dates, date_format='ymd')
    return ws


def create_sheet_border_weather(wb, market_data, weather_data):
    """创建"边界&天气对比"表 (6个指标块，市场+气象交替，各自日期范围+各自色阶)"""
    ws = wb.create_sheet('边界&天气对比')

    # 各数据源各自排序日期（不取并集）
    market_dates = get_sorted_dates({d for (d, h) in market_data.keys()})  # YYYY-MM-DD
    weather_dates = get_sorted_weather_dates({d for (d, h) in weather_data.keys()})  # MM/DD

    max_dates = max(len(market_dates), len(weather_dates))

    # 6个块: 市场/天气交替
    blocks = [
        ('日前负荷预测', 'market', '时段', '日期'),
        ('温度', 'weather', '时间', '日期'),
        ('日前风电出力预测', 'market', '时段', '日期'),
        ('风速', 'weather', '时间', '日期'),
        ('日前光伏出力预测', 'market', '时段', '日期'),
        ('光照', 'weather', '时间', '日期'),
    ]

    current_row = 1
    for metric, source, row_label, date_header in blocks:
        if source == 'market':
            def data_func(hour, date_str, m=metric):
                d = market_data.get((date_str, hour))
                return d.get(m) if d else None
            block_dates = market_dates
        else:
            def data_func(hour, date_str, m=metric):
                d = weather_data.get((date_str, hour))
                return d.get(m) if d else None
            block_dates = weather_dates

        block_start = current_row
        is_filtered = (metric in ('光照', '日前光伏出力预测'))
        current_row, n_dates = write_block(ws, current_row, metric, block_dates, data_func,
                                  NUM_FMT_1DEC, row_label, date_header)
        # 光照/光出力只对均值>阈值的时段加色阶，其余白色
        if metric == '日前光伏出力预测':
            apply_block_conditional_formatting_filtered(ws, block_start, n_dates, threshold=50)
        elif metric == '光照':
            apply_block_conditional_formatting_filtered(ws, block_start, n_dates, threshold=10)
        else:
            apply_block_conditional_formatting(ws, block_start, n_dates, 'color_scale')

    apply_column_widths(ws, 1 + max_dates + 1)
    ws.freeze_panes = 'B1'
    ws.sheet_properties.tabColor = 'FA4747'  # RGB(250,71,71)
    set_scroll_and_zoom(ws, market_dates, date_format='ymd')
    return ws


def create_sheet_weather_analysis(wb, weather_data):
    """创建"天气分析"表 (4个指标块: 温度/风速/光照/降水，每块各自色阶)"""
    ws = wb.create_sheet('天气分析')
    dates = get_sorted_weather_dates({d for (d, h) in weather_data.keys()})

    metrics = ['温度', '风速', '光照', '降水']

    current_row = 3  # 前2行留空(与6.20一致)
    for metric in metrics:
        def data_func(hour, date_str, m=metric):
            d = weather_data.get((date_str, hour))
            return d.get(m) if d else None

        block_start = current_row
        is_filtered = (metric == '光照')
        is_precipitation = (metric == '降水')
        current_row, n_dates = write_block(ws, current_row, metric, dates, data_func,
                                  NUM_FMT_1DEC, '时间', '日期')
        # 光照只对均值>10的时段加色阶，其余白色
        if is_filtered:
            apply_block_conditional_formatting_filtered(ws, block_start, n_dates, threshold=10)
        elif is_precipitation:
            # 降水: 取消色阶，值>1的单元格加红色填充
            apply_precipitation_formatting(ws, block_start, n_dates)
        else:
            apply_block_conditional_formatting(ws, block_start, n_dates, 'color_scale')

    apply_column_widths(ws, 1 + len(dates) + 1)
    ws.freeze_panes = 'B1'
    ws.sheet_properties.tabColor = 'F1C949'  # RGB(241,201,73)
    set_scroll_and_zoom(ws, dates, date_format='md')
    return ws


def create_sheet_roll_spread_analysis(wb, market_data, clear_data, roll_avg):
    """创建"滚搓-实时价差分析"表 (6个指标块，带条件格式)"""
    ws = wb.create_sheet('滚搓-实时价差分析')

    # 各指标块按自身数据源的最大可用日期独立截断。
    clear_dates = get_sorted_dates({d for (d, h) in clear_data.keys()})
    market_dates = get_sorted_dates({d for (d, h) in market_data.keys()})
    roll_dates = get_sorted_dates({d for (d, h) in roll_avg.keys()})

    day_ahead_dates = dates_until_last_available(
        clear_dates, find_last_date_with_field(clear_data, '日前价格'))
    realtime_dates = dates_until_last_available(
        clear_dates, find_last_date_with_realtime(clear_data))
    bid_space_dates = dates_until_last_available(
        market_dates, find_last_date_with_field(market_data, '竞价空间'))
    roll_avg_dates = dates_until_last_available(
        roll_dates, find_last_date_with_field(roll_avg, ''))

    # 价差类按需求选定参照：滚搓交易机会跟随日前价格，实时价差跟随实时价格。
    trade_opportunity_dates = day_ahead_dates
    realtime_spread_dates = realtime_dates

    all_block_dates = [
        trade_opportunity_dates,
        day_ahead_dates,
        bid_space_dates,
        roll_avg_dates,
        realtime_spread_dates,
        realtime_dates,
    ]
    max_dates = max((len(d) for d in all_block_dates), default=0)
    n_cols = 1 + max_dates + 1  # 标签列 + 最长日期列 + 总计列

    current_row = 2  # 第1行留空

    # 块1标题行之前有一个额外的表标题（行2）
    ws.cell(row=2, column=1, value='价差表')
    ws.cell(row=2, column=2, value='盘面-现货（绿：买入机会、红：卖出机会）')
    format_title_row(ws, 2, n_cols)
    ws.merge_cells('B2:C2')
    current_row = 3

    # 块1: 滚搓交易机会 (>0红, <0绿, =0无色)
    block_start = current_row
    def get_trade_opportunity(hour, date_str):
        ra = roll_avg.get((date_str, hour))
        cd = clear_data.get((date_str, hour))
        if ra is not None and cd and cd.get('日前价格') is not None:
            return ra - cd['日前价格']
        return None
    current_row, n_dates = write_block(ws, current_row, '滚搓交易机会', trade_opportunity_dates,
                              get_trade_opportunity, NUM_FMT_1DEC, '时段', '标的日期')
    apply_direct_fill_sign_based(ws, block_start, n_dates)

    # 块2: 日前价格 (大值红小值绿色阶)
    block_start = current_row
    def get_day_ahead_price(hour, date_str):
        cd = clear_data.get((date_str, hour))
        return cd['日前价格'] if cd and cd.get('日前价格') is not None else None
    current_row, n_dates = write_block(ws, current_row, '日前价格', day_ahead_dates,
                              get_day_ahead_price, NUM_FMT_1DEC, '时段', '标的日期')
    apply_block_conditional_formatting(ws, block_start, n_dates, 'color_scale')

    # 块3: 竞价空间 (大值红小值绿色阶)
    block_start = current_row
    def get_bid_space(hour, date_str):
        md = market_data.get((date_str, hour))
        return md.get('竞价空间') if md else None
    current_row, n_dates = write_block(ws, current_row, '竞价空间', bid_space_dates,
                              get_bid_space, NUM_FMT_1DEC, '时段', '日期')
    apply_block_conditional_formatting(ws, block_start, n_dates, 'color_scale')

    # 块4: 滚搓市场均价 (大值红小值绿色阶)
    block_start = current_row
    def get_roll_avg_price(hour, date_str):
        return roll_avg.get((date_str, hour))
    current_row, n_dates = write_block(ws, current_row, '滚搓市场均价', roll_avg_dates,
                              get_roll_avg_price, NUM_FMT_1DEC, '时段', '标的日期')
    apply_block_conditional_formatting(ws, block_start, n_dates, 'color_scale')

    # 块5标题行（仅格式化列1-2，然后合并B:C）
    title_row_2 = current_row
    ws.cell(row=title_row_2, column=1, value='价差表')
    ws.cell(row=title_row_2, column=2, value='日前-实时（绿：正价差、红：负价差）')
    format_title_row(ws, title_row_2, n_cols)
    ws.merge_cells(f'B{title_row_2}:C{title_row_2}')
    current_row += 1

    # 块5: 实时价差 = 日前价格 - 实时价格 (<0红, >0绿, =0无色)
    block_start = current_row
    def get_realtime_spread(hour, date_str):
        cd = clear_data.get((date_str, hour))
        if cd and cd.get('日前价格') is not None and cd.get('实时价格') is not None:
            return cd['日前价格'] - cd['实时价格']
        return None
    current_row, n_dates = write_block(ws, current_row, '实时价差', realtime_spread_dates,
                              get_realtime_spread, NUM_FMT_1DEC, '时段', '标的日期')
    apply_direct_fill_sign_based(ws, block_start, n_dates, direction='negative_red')

    # 块6: 实时价格 (大值红小值绿色阶)
    block_start = current_row
    def get_realtime_price(hour, date_str):
        cd = clear_data.get((date_str, hour))
        return cd['实时价格'] if cd and cd.get('实时价格') is not None else None
    current_row, n_dates = write_block(ws, current_row, '实时价格', realtime_dates,
                              get_realtime_price, NUM_FMT_1DEC, '时段', '标的日期')
    apply_block_conditional_formatting(ws, block_start, n_dates, 'color_scale')

    apply_column_widths(ws, n_cols)
    # 仅冻结第一列(B1)，不冻结行
    ws.freeze_panes = 'B1'
    ws.sheet_properties.tabColor = 'F1C949'  # RGB(241,201,73)
    # 纵向滚动到"日前价格"块（块2标题行，固定在第32行）
    scroll_dates = max(all_block_dates, key=len) if all_block_dates else []
    set_scroll_and_zoom(ws, scroll_dates, date_format='ymd', scroll_row=32)
    return ws


# ============================================================
# 主函数
# ============================================================

def validate_raw_data(clear_data, weather_data, market_data, roll_data):
    """
    数据质量检查：在生成前检查原始数据的常见问题，打印警告。
    检查项：
    1. clear_data 中是否有时段缺失（应有24个时段/天）
    2. 日前价格是否为0（可能是读取失败）
    3. 天气数据中是否有缺失时段
    4. parse_time_to_hour 是否能处理所有时间格式
    """
    print('数据质量检查:')
    issues = 0

    # 1. 检查 clear_data 的时段完整性
    from collections import defaultdict
    date_hours = defaultdict(set)
    for (d, h) in clear_data.keys():
        date_hours[d].add(h)
    for d, hours in sorted(date_hours.items()):
        if len(hours) != 24:
            missing = set(range(1, 25)) - hours
            print(f'  ⚠️ {d}: 缺失时段 {sorted(missing)}')
            issues += 1

    # 2. 检查日前价格是否为0（原始数据中可能为0，但如果是整块为0则可能是读取问题）
    zero_dates = defaultdict(int)
    for (d, h), val in clear_data.items():
        if val.get('日前价格') == 0:
            zero_dates[d] += 1
    for d, cnt in zero_dates.items():
        if cnt > 12:  # 超过半天为0，发出警告
            print(f'  ⚠️ {d}: {cnt}个时段日前价格=0，请检查原始数据')
            issues += 1

    # 3. 检查天气数据时段完整性
    weather_hours = defaultdict(set)
    for (d, h) in weather_data.keys():
        weather_hours[d].add(h)
    for d, hours in sorted(weather_hours.items()):
        if len(hours) != 24:
            missing = set(range(1, 25)) - hours
            print(f'  ⚠️ 天气 {d}: 缺失时段 {sorted(missing)}')
            issues += 1

    # 4. 检查 roll_data 时段完整性
    roll_hours = defaultdict(set)
    for rec in roll_data:
        d = rec.get('标的日期') or rec.get('date')
        h = rec.get('时段') or rec.get('hour')
        if d and h:
            roll_hours[d].add(h)
    for d, hours in sorted(roll_hours.items()):
        if len(hours) != 24:
            missing = set(range(1, 25)) - hours
            print(f'  ⚠️ 滚搓 {d}: 缺失时段 {sorted(missing)}')
            issues += 1

    if issues == 0:
        print('  ✓ 未发现数据质量问题')
    else:
        print(f'  ⚠️ 共发现 {issues} 项数据质量问题，请检查原始数据')
    print()


def format_raw_data_sheet(ws, max_row, max_col):
    """
    对原始数据sheet应用格式，保持与原始数据文件相同的格式：
    - 保留原始字体、对齐、数字格式
    - 表头行（第1行）蓝色底色 RGB(217,225,244)
    - 四面thin细边框
    - 天气sheet：只对有数据的列应用格式
    - 自动调整列宽使所有数据可见
    """
    # 检测哪些列有数据（天气sheet可能只有前几列有数据）
    cols_with_data = set()
    for c in range(1, max_col + 1):
        has_data = False
        for r in range(1, max_row + 1):
            if ws.cell(row=r, column=c).value is not None:
                has_data = True
                break
        if has_data:
            cols_with_data.add(c)
    
    # 应用格式（只对有数据的列）
    for r in range(1, max_row + 1):
        for c in cols_with_data:
            cell = ws.cell(row=r, column=c)
            # 保留原始字体和对齐方式，只加边框
            cell.border = BORDER_THIN
            # 表头行蓝色底色
            if r == 1:
                cell.fill = FILL_BLUE
            # 数字格式：如果有数字值且没有明确格式，设为1位小数
            if r > 1 and cell.value is not None and isinstance(cell.value, (int, float)):
                if not cell.number_format or cell.number_format == 'General':
                    cell.number_format = NUM_FMT_1DEC
    
    # 自动调整列宽（考虑表头和数据）
    for c in cols_with_data:
        col_letter = openpyxl.utils.get_column_letter(c)
        max_length = 0
        # 检查表头（第1行）和前100行数据
        for r in range(1, min(max_row + 1, 101)):
            cell = ws.cell(row=r, column=c)
            if cell.value:
                val_str = str(cell.value)
                # 计算中文字符（每个中文算2个字符宽度）
                chinese_count = sum(1 for ch in val_str if '\u4e00' <= ch <= '\u9fff')
                other_count = len(val_str) - chinese_count
                char_width = chinese_count * 2 + other_count
                # 考虑字体大小
                font_size = cell.font.size if cell.font and cell.font.size else 11
                # 考虑加粗
                bold_factor = 1.2 if cell.font and cell.font.bold else 1.0
                length = char_width * (font_size / 11.0) * bold_factor + 2
                max_length = max(max_length, length)
        # 设置列宽（最小8，最大50）
        ws.column_dimensions[col_letter].width = max(8, min(50, max_length))
    
    # 对没有数据的列，隐藏这些列
    for c in range(1, max_col + 1):
        if c not in cols_with_data:
            col_letter = openpyxl.utils.get_column_letter(c)
            ws.column_dimensions[col_letter].hidden = True


# 分日价格分析表的标签颜色 RGB(45, 82, 159)
FILL_DAILY_TAB = PatternFill(fill_type='solid', fgColor='FF2D529F')


def create_sheet_daily_price_analysis(wb_out, wb_in):
    """
    创建分日价格分析表。
    直接从原始数据文件中的"分日价格分析"sheet读取数据，应用格式：
    - 宋体11pt、水平+垂直居中、四面thin细边框
    - 表头行蓝色底色 RGB(217,225,244)
    - 负载率计算列为百分数(0.0%)，其余列为一位小数(0.0)
    - 除日期列外，每列单独添加红黄绿色阶（大值红，小值绿）
    - Sheet标签颜色 RGB(45,82,159)
    """
    ws = wb_out.create_sheet('分日价格分析')

    # 从原始数据文件读取数据
    if '分日价格分析' not in wb_in.sheetnames:
        print('  ⚠️ 原始数据中未找到"分日价格分析"sheet，跳过')
        return

    ws_src = wb_in['分日价格分析']
    max_row = ws_src.max_row
    max_col = ws_src.max_column

    # 表头定义（用于确定列数和列名）
    headers = ['日期', '日前价格', '日前竞价空间', '负载率计算', '日前开机容量',
               '日前负荷', '日前风电', '日前光伏', '日前联络线', '日前水电']
    n_cols = len(headers)

    # 写入表头
    for c, header in enumerate(headers, 1):
        cell = ws.cell(row=1, column=c, value=header)
        cell.font = FONT_SONG_BOLD
        cell.alignment = ALIGN_CENTER
        cell.border = BORDER_THIN
        cell.fill = FILL_BLUE

    # 复制数据行
    data_rows = 0
    for r in range(2, max_row + 1):
        for c in range(1, n_cols + 1):
            src_val = ws_src.cell(row=r, column=c).value
            cell = ws.cell(row=r, column=c, value=src_val)
            cell.font = FONT_SONG
            cell.alignment = ALIGN_CENTER
            cell.border = BORDER_THIN

            # 数字格式：负载率计算(第4列)为百分数，其余一位小数
            if c == 4:  # 负载率计算
                cell.number_format = '0.0%'
            elif c > 1:  # 其他数值列
                cell.number_format = NUM_FMT_1DEC
        if ws_src.cell(row=r, column=1).value is not None:
            data_rows += 1

    # 自动调整列宽（考虑表头+数据内容）
    for c in range(1, n_cols + 1):
        col_letter = get_column_letter(c)
        max_length = 0
        for r in range(1, min(max_row + 1, 200)):
            cell = ws.cell(row=r, column=c)
            if cell.value is not None:
                val_str = str(cell.value)
                chinese_count = sum(1 for ch in val_str if '\u4e00' <= ch <= '\u9fff')
                font_size = cell.font.size if cell.font and cell.font.size else 11
                bold_factor = 1.1 if (cell.font and cell.font.bold) else 1.0
                length = (chinese_count * 2 + (len(val_str) - chinese_count)) * (font_size / 11.0) * 0.85 * bold_factor + 2
                max_length = max(max_length, length)
        ws.column_dimensions[col_letter].width = max(10, min(25, max_length))

    # 设置Sheet标签颜色 RGB(45,82,159)
    ws.sheet_properties.tabColor = FILL_DAILY_TAB.fgColor

    # 冻结第一行
    ws.freeze_panes = 'A2'

    # 页面缩放85%（分日价格分析单独控制）
    ws.sheet_view.zoomScale = 85

    # 默认滚动到D-30（当天减30天对应的行）
    target_date = datetime.now() - timedelta(days=30)
    target_row = None
    for r in range(2, data_rows + 2):
        cell_val = ws.cell(row=r, column=1).value
        if cell_val is None:
            continue
        # 处理不同日期格式
        if isinstance(cell_val, datetime):
            cell_date = cell_val
        elif isinstance(cell_val, str):
            try:
                cell_date = datetime.strptime(cell_val, '%Y-%m-%d')
            except ValueError:
                try:
                    cell_date = datetime.strptime(cell_val, '%Y/%m/%d')
                except ValueError:
                    continue
        else:
            continue
        if cell_date >= target_date:
            target_row = r
            break
    if target_row is not None and target_row > 2:
        target_cell = f'A{target_row}'
        if ws.sheet_view.pane is not None:
            ws.sheet_view.pane.topLeftCell = target_cell
        else:
            ws.sheet_view.topLeftCell = target_cell
        ws.sheet_view.selection = []
        sel = Selection(activeCell=target_cell, sqref=target_cell)
        ws.sheet_view.selection.append(sel)

    # 为除日期列外的每列单独添加红黄绿色阶（大值红，小值绿）
    last_row = data_rows + 1
    for c in range(2, n_cols + 1):
        col_letter = get_column_letter(c)
        range_str = f'{col_letter}2:{col_letter}{last_row}'
        ws.conditional_formatting.add(range_str,
            ColorScaleRule(
                start_type='min', start_color='63BE7B',
                mid_type='percentile', mid_value=50, mid_color='FFEB84',
                end_type='max', end_color='F8696B'
            )
        )

    print(f'  分日价格分析: {data_rows}天（直接从原始数据读取）')


def main(input_file, output_file):
    print(f'读取原始数据: {input_file}')
    wb_in = openpyxl.load_workbook(input_file)

    # 读取各表数据
    market_data, market_fields = read_market_data(wb_in['分时市场披露'])
    print(f'  分时市场披露: {len(market_data)}条记录')

    weather_data, weather_fields = read_weather_data(wb_in['天气'])
    print(f'  天气: {len(weather_data)}条记录')

    roll_data = read_roll_data(wb_in['滚搓市场成交均价'])
    print(f'  滚搓市场成交均价: {len(roll_data)}条记录')

    clear_data = read_clear_data(wb_in['出清价格'])
    print(f'  出清价格: {len(clear_data)}条记录')

    # 计算滚搓市场均价
    roll_avg = calculate_roll_avg(roll_data)
    print(f'  滚搓市场均价(计算): {len(roll_avg)}个(标的日期×时段)组合')

    # 数据质量检查
    validate_raw_data(clear_data, weather_data, market_data, roll_data)

    # 创建输出工作簿
    wb_out = Workbook()
    wb_out.remove(wb_out.active)

    # 创建分析表（顺序: 滚搓-实时价差分析 → 边界&天气对比 → 分时边界条件分析 → 天气分析 → 分日价格分析）
    print('创建: 滚搓-实时价差分析...')
    create_sheet_roll_spread_analysis(wb_out, market_data, clear_data, roll_avg)

    print('创建: 边界&天气对比...')
    create_sheet_border_weather(wb_out, market_data, weather_data)

    print('创建: 分时边界条件分析...')
    create_sheet_market_conditions(wb_out, market_data)

    print('创建: 天气分析...')
    create_sheet_weather_analysis(wb_out, weather_data)

    print('创建: 分日价格分析...')
    create_sheet_daily_price_analysis(wb_out, wb_in)

    # 复制原始数据表并格式化
    print('复制原始数据表...')
    for sheet_name in ['分时市场披露', '天气', '滚搓市场成交均价', '出清价格']:
        if sheet_name in wb_in.sheetnames:
            ws_src = wb_in[sheet_name]
            ws_dst = wb_out.create_sheet(sheet_name)
            # 复制值和格式
            for r in range(1, ws_src.max_row + 1):
                for c in range(1, ws_src.max_column + 1):
                    src_cell = ws_src.cell(row=r, column=c)
                    dst_cell = ws_dst.cell(row=r, column=c)
                    # 复制值
                    dst_cell.value = src_cell.value
                    # 复制格式
                    if src_cell.has_style:
                        dst_cell.font = Font(name=src_cell.font.name, size=src_cell.font.size,
                                           bold=src_cell.font.bold, italic=src_cell.font.italic,
                                           color=src_cell.font.color)
                        if src_cell.alignment:
                            dst_cell.alignment = Alignment(horizontal=src_cell.alignment.horizontal,
                                                          vertical=src_cell.alignment.vertical,
                                                          wrap_text=src_cell.alignment.wrap_text)
                        if src_cell.border:
                            dst_cell.border = Border(left=src_cell.border.left,
                                                     right=src_cell.border.right,
                                                     top=src_cell.border.top,
                                                     bottom=src_cell.border.bottom)
                        if src_cell.fill and src_cell.fill.fill_type:
                            dst_cell.fill = PatternFill(fill_type=src_cell.fill.fill_type,
                                                       fgColor=src_cell.fill.fgColor)
                        dst_cell.number_format = src_cell.number_format
            # 格式化：添加蓝色底色和边框（保持原始格式的基础上）
            format_raw_data_sheet(ws_dst, ws_src.max_row, ws_src.max_column)

    # 保存
    wb_out.save(output_file)
    
    # 后处理：修改滚搓-实时价差分析的XML，使topRight pane变为bottomRight
    # 技术背景：freeze_panes='B1'（仅冻结列）时pane为topRight，不支持纵向滚动
    # 改为bottomRight后可支持双向滚动，但不加ySplit避免冻结行
    post_process_roll_spread_pane(output_file)
    
    print(f'\n输出文件已保存: {output_file}')
    print(f'工作表: {wb_out.sheetnames}')


def post_process_roll_spread_pane(output_file):
    """
    后处理：修改滚搓-实时价差分析的pane配置。
    将topRight pane改为bottomRight，使Excel支持双向滚动。
    不加ySplit，避免冻结行——只冻结第一列。
    """
    import zipfile, shutil, re
    
    temp_file = output_file + '.tmp'
    modified = False
    
    with zipfile.ZipFile(output_file, 'r') as zin:
        with zipfile.ZipFile(temp_file, 'w', zipfile.ZIP_DEFLATED) as zout:
            for item in zin.namelist():
                data = zin.read(item)
                if item.startswith('xl/worksheets/sheet') and item.endswith('.xml'):
                    content = data.decode('utf-8')
                    if 'activePane="topRight"' in content:
                        # 只修改topLeftCell行号>1的sheet（滚搓表scroll_row=32）
                        match = re.search(r'topLeftCell="[A-Z]+(\d+)"', content)
                        if match and int(match.group(1)) > 1:
                            content = content.replace('activePane="topRight"', 'activePane="bottomRight"')
                            content = content.replace('pane="topRight"', 'pane="bottomRight"')
                            print(f'  后处理: {item} pane topRight→bottomRight（支持双向滚动）')
                            modified = True
                    data = content.encode('utf-8')
                zout.writestr(item, data)
    
    shutil.move(temp_file, output_file)
    if not modified:
        print('  后处理: 未找到需要修改的pane配置')


if __name__ == '__main__':
    import glob

    # Auto-detect input file if not provided
    if len(sys.argv) > 1:
        input_file = sys.argv[1]
    else:
        # Auto-find latest merged raw data file
        data_dir = Path(__file__).resolve().parents[2] / "数据表"
        pattern = str(data_dir / "数据库获取_原始数据合并_*.xlsx")
        matched_files = glob.glob(pattern)
        if matched_files:
            # Use the most recent file (by modification time)
            input_file = max(matched_files, key=os.path.getmtime)
            print(f'自动找到输入文件: {input_file}')
        else:
            input_file = '市场分析表-原始数据.xlsx'
            print(f'未找到合并文件，使用默认输入文件: {input_file}')

    # Auto-generate output file if not provided
    if len(sys.argv) > 2:
        output_file = sys.argv[2]
    else:
        # Generate output filename based on input file's date suffix
        input_path = Path(input_file)
        date_suffix = ""
        if input_path.name.startswith("数据库获取_原始数据合并_"):
            # Extract date suffix from filename (e.g., "6.23" from "数据库获取_原始数据合并_6.23.xlsx")
            name_without_ext = input_path.stem
            date_suffix = name_without_ext.replace("数据库获取_原始数据合并_", "")
        
        if date_suffix:
            output_file = str(input_path.parent / f"市场分析表{date_suffix}.xlsx")
        else:
            output_file = '市场分析表-输出.xlsx'
        print(f'自动生成输出文件: {output_file}')

    main(input_file, output_file)
