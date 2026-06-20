# -*- coding: utf-8 -*-
"""Excel 生成模块。

从结构化发票数据生成格式化 Excel（3 个 Sheet），使用方案D 深蓝白金风。
可作为独立脚本运行，也可作为模块被 main.py 导入。
"""

import json
import os
import sys
import io
import re
import yaml
from collections import OrderedDict
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
from openpyxl.utils import get_column_letter


# ---- 中文大写金额 ----

def number_to_chinese_upper(amount):
    """将金额转换为中文大写金额，如 6169.90 -> 陆仟壹佰陆拾玖元玖角整"""
    if amount == 0:
        return "零元整"

    digits_cn = "零壹贰叁肆伍陆柒捌玖"
    units_radix = ["", "拾", "佰", "仟"]
    units_major = ["", "万", "亿"]

    s = f"{amount:.2f}"
    int_part, dec_part = s.split('.')

    result = ""
    int_val = int(int_part)

    if int_val > 0:
        digits = list(int_part)
        n = len(digits)
        need_zero = False
        parts = []

        for i, ch in enumerate(digits):
            pos_from_right = n - i - 1
            radix_idx = pos_from_right % 4
            major_idx = pos_from_right // 4

            d = int(ch)
            if d == 0:
                need_zero = True
                if radix_idx == 0 and major_idx > 0:
                    parts.append(units_major[major_idx])
                    need_zero = False
            else:
                if need_zero:
                    parts.append("零")
                    need_zero = False
                parts.append(digits_cn[d])
                parts.append(units_radix[radix_idx])
                if radix_idx == 0 and major_idx > 0:
                    parts.append(units_major[major_idx])

        while parts and parts[-1] == "零":
            parts.pop()

        result += "".join(parts) + "元"
    elif int_val == 0:
        result = "零元"

    jiao = int(dec_part[0])
    fen = int(dec_part[1])

    if jiao == 0 and fen == 0:
        result += "整"
    else:
        if jiao > 0:
            result += digits_cn[jiao] + "角"
        if fen > 0:
            result += digits_cn[fen] + "分"
        else:
            result += "整"

    return result


# ---- 样式构建 ----

def build_styles(cfg):
    sty = cfg['excel_style']
    fn = sty['font_name']
    return {
        'thin_border': Border(
            left=Side(style='thin'), right=Side(style='thin'),
            top=Side(style='thin'), bottom=Side(style='thin'),
        ),
        'header_fill': PatternFill(start_color=sty['header_bg_color'],
                                   end_color=sty['header_bg_color'], fill_type='solid'),
        'header_font': Font(name=fn, bold=True, size=11, color=sty['header_font_color']),
        'data_font': Font(name=fn, size=10),
        'total_font': Font(name=fn, bold=True, size=11),
        'total_fill': PatternFill(start_color=sty['total_bg_color'],
                                  end_color=sty['total_bg_color'], fill_type='solid'),
    }


def apply_header(ws, row, ncols, st):
    for c in range(1, ncols + 1):
        cell = ws.cell(row=row, column=c)
        cell.font = st['header_font']
        cell.fill = st['header_fill']
        cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        cell.border = st['thin_border']


def apply_row(ws, row, ncols, st, is_total=False):
    for c in range(1, ncols + 1):
        cell = ws.cell(row=row, column=c)
        cell.font = st['total_font'] if is_total else st['data_font']
        cell.border = st['thin_border']
        if is_total:
            cell.fill = st['total_fill']


def text_width(value):
    if value is None:
        return 0
    lines = str(value).split('\n')
    return max(sum(2 if ord(ch) > 127 else 1 for ch in line) for line in lines)


def auto_width(ws, min_w=6, max_w=34):
    for col_cells in ws.columns:
        m = 0
        letter = get_column_letter(col_cells[0].column)
        for cell in col_cells:
            m = max(m, text_width(cell.value))
        ws.column_dimensions[letter].width = min(max(m + 3, min_w), max_w)


def auto_row_heights(ws, base=22, max_height=160):
    widths = {idx: ws.column_dimensions[get_column_letter(idx)].width or 12 for idx in range(1, ws.max_column + 1)}
    for row in ws.iter_rows():
        row_lines = 1
        for cell in row:
            value = cell.value
            if value is None:
                continue
            width = max(widths.get(cell.column, 12), 8)
            cell_lines = 0
            for part in str(value).split('\n'):
                if part == '':
                    cell_lines += 1
                else:
                    cell_lines += max(1, int(text_width(part) / width) + 1)
            row_lines = max(row_lines, cell_lines)
        ws.row_dimensions[row[0].row].height = min(max(base, row_lines * 18), max_height)


def align_for(a):
    return Alignment(horizontal=a, vertical='center', wrap_text=True)


def write_title_row(ws, row, ncols, title, cfg, size=16, height=32):
    fn = cfg['excel_style']['font_name']
    accent = cfg['excel_style'].get('accent_color', 'C4A43E')
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=ncols)
    c = ws.cell(row=row, column=1, value=title)
    c.font = Font(name=fn, bold=True, size=size, color='1E3A5F')
    c.alignment = Alignment(horizontal='center', vertical='center')
    c.border = Border(bottom=Side(style='double', color=accent))
    ws.row_dimensions[row].height = height


# ---- Sheet 1: 逐张明细 ----

def write_sheet_detail(ws, data, cfg, st):
    cols = cfg['sheet_detail']['columns']
    ncols = len(cols)
    title = cfg['sheet_detail'].get('title', '逐张明细')

    write_title_row(ws, 1, ncols, title, cfg)

    headers = [c['header'] for c in cols]
    for i, h in enumerate(headers, 1):
        ws.cell(row=2, column=i, value=h)
    apply_header(ws, 2, ncols, st)

    for i, r in enumerate(data):
        row = i + 3
        for c, cd in enumerate(cols, 1):
            field = cd['field']
            if field == 'verify_link':
                # 高铁票走 12306，其余走国税局查验
                if r.get('category') == '高铁票':
                    url = 'https://kyfw.12306.cn/otn/view/invoice_info.html'
                else:
                    url = 'https://inv-veri.chinatax.gov.cn/'
                cell = ws.cell(row=row, column=c, value=f'=HYPERLINK("{url}","点击查验")')
                cell.font = Font(name=st['data_font'].name, size=10, color='0563C1', underline='single')
                cell.alignment = align_for(cd.get('align', 'center'))
                continue
            val = (i + 1) if field == 'index' else r.get(field, '')
            cell = ws.cell(row=row, column=c, value=val)
            if cd.get('format'):
                cell.number_format = cd['format']
            cell.alignment = align_for(cd.get('align', 'left'))
        apply_row(ws, row, ncols, st)

    tr = len(data) + 3
    for c, cd in enumerate(cols, 1):
        field = cd['field']
        if field == 'index':
            ws.cell(row=tr, column=c, value='')
        elif field == 'category':
            ws.cell(row=tr, column=c, value='合计')
        elif field == 'quantity':
            ws.cell(row=tr, column=c, value=sum(r.get('quantity', 0) for r in data))
        elif field == 'amount_pretax':
            ws.cell(row=tr, column=c, value=sum(r.get('amount_pretax', 0) for r in data))
        elif field == 'tax':
            ws.cell(row=tr, column=c, value=sum(r.get('tax', 0) for r in data))
        elif field == 'total':
            ws.cell(row=tr, column=c, value=sum(r['total'] for r in data))
        else:
            ws.cell(row=tr, column=c, value='')
    for c, cd in enumerate(cols, 1):
        if cd.get('format'):
            ws.cell(row=tr, column=c).number_format = cd['format']
        ws.cell(row=tr, column=c).alignment = align_for(cd.get('align', 'left'))
    apply_row(ws, tr, ncols, st, is_total=True)
    auto_width(ws)
    auto_row_heights(ws)
    ws.row_dimensions[1].height = 32
    ws.freeze_panes = 'A3'


# ---- Sheet 2: 按品类汇总 ----

def write_sheet_summary(ws, data, cfg, st):
    cols = cfg['sheet_summary']['columns']
    ncols = len(cols)
    title = cfg['sheet_summary'].get('title', '按品类汇总')

    write_title_row(ws, 1, ncols, title, cfg)

    headers = [c['header'] for c in cols]
    for i, h in enumerate(headers, 1):
        ws.cell(row=2, column=i, value=h)
    apply_header(ws, 2, ncols, st)

    groups = OrderedDict()
    for r in data:
        cat = r['category']
        if cat not in groups:
            groups[cat] = []
        groups[cat].append(r)

    row = 3
    for cat, items in groups.items():
        invoice_nos = '\n'.join(it['invoice_no'] for it in items)
        remarks = '\n'.join(it.get('remark', '') for it in items if it.get('remark'))
        vals = {
            'cat_no': items[0]['cat_no'],
            'category': cat,
            'count': len(items),
            'total_qty': sum(it.get('quantity', 0) for it in items),
            'total_pretax': sum(it.get('amount_pretax', 0) for it in items),
            'total_tax': sum(it.get('tax', 0) for it in items),
            'total_amount': sum(it['total'] for it in items),
            'invoice_nos': invoice_nos,
            'remarks': remarks,
        }
        for c, cd in enumerate(cols, 1):
            val = vals.get(cd['field'], '')
            cell = ws.cell(row=row, column=c, value=val)
            if cd.get('format'):
                cell.number_format = cd['format']
            cell.alignment = align_for(cd.get('align', 'left'))
        apply_row(ws, row, ncols, st)
        row += 1

    # 总计行
    for c, cd in enumerate(cols, 1):
        field = cd['field']
        if field == 'category':
            ws.cell(row=row, column=c, value='总计')
        elif field == 'count':
            ws.cell(row=row, column=c, value=len(data))
        elif field == 'total_qty':
            ws.cell(row=row, column=c, value=sum(r.get('quantity', 0) for r in data))
        elif field == 'total_pretax':
            ws.cell(row=row, column=c, value=sum(r.get('amount_pretax', 0) for r in data))
        elif field == 'total_tax':
            ws.cell(row=row, column=c, value=sum(r.get('tax', 0) for r in data))
        elif field == 'total_amount':
            ws.cell(row=row, column=c, value=sum(r['total'] for r in data))
        elif field == 'remarks':
            ws.cell(row=row, column=c,
                    value=f"全部{len(groups)}个品类，共{len(data)}张发票，"
                          f"合计{sum(r['total'] for r in data):.2f}元")
        else:
            ws.cell(row=row, column=c, value='')
    for c, cd in enumerate(cols, 1):
        if cd.get('format'):
            ws.cell(row=row, column=c).number_format = cd['format']
        ws.cell(row=row, column=c).alignment = align_for(cd.get('align', 'left'))
    apply_row(ws, row, ncols, st, is_total=True)
    auto_width(ws)
    auto_row_heights(ws, base=24, max_height=220)
    ws.row_dimensions[1].height = 32
    ws.freeze_panes = 'A3'


# ---- Sheet 3: 费用报销审批单 ----

def write_sheet_approval(ws, data, cfg, department='办公室', reimburser=''):
    """生成费用报销审批单 — 方案D 深蓝白金风"""
    acfg = cfg['sheet_approval']
    cols = acfg['columns']
    ncols = len(cols)
    fn = cfg['excel_style']['font_name']
    thin_border = Border(
        left=Side(style='thin'), right=Side(style='thin'),
        top=Side(style='thin'), bottom=Side(style='thin'),
    )

    accent_color = cfg['excel_style'].get('accent_color', 'C4A43E')
    accent_line = Border(bottom=Side(style='double', color=accent_color))
    zebra_fill = PatternFill(start_color='EBF0F7', end_color='EBF0F7', fill_type='solid')
    info_fill = PatternFill(start_color='F5F6F8', end_color='F5F6F8', fill_type='solid')
    card_border = Border(
        left=Side(style='hair', color='D0D5DD'),
        right=Side(style='hair', color='D0D5DD'),
        top=Side(style='hair', color='D0D5DD'),
        bottom=Side(style='hair', color='D0D5DD'),
    )

    # 一张发票一行，便于核对
    rows_data = list(data)

    date_min = min(r['invoice_date'] for r in data)
    date_max = max(r['invoice_date'] for r in data)
    total_count = len(data)
    grand_total = sum(r['total'] for r in data)

    # Row 1: 标题
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=ncols)
    c = ws.cell(row=1, column=1, value='费  用  报  销  审  批  单')
    c.font = Font(name=fn, bold=True, size=20, color='1E3A5F')
    c.alignment = Alignment(horizontal='center', vertical='center')
    c.border = accent_line
    ws.row_dimensions[1].height = 42

    # Row 2: 空行
    ws.row_dimensions[2].height = 6

    # Row 3: 信息栏
    ws.row_dimensions[3].height = 28
    info_items = [
        ('A', 'B', '报销部门', department),
        ('C', 'D', '报销时间', f'{date_min} 至 {date_max}'),
        ('E', 'F', '附件', f'{total_count} 张'),
    ]
    for col_start, col_end, label, value in info_items:
        ws.merge_cells(start_row=3, start_column=ord(col_start) - 64,
                       end_row=3, end_column=ord(col_end) - 64)
        c = ws.cell(row=3, column=ord(col_start) - 64,
                    value=f'{label}：{value}')
        c.font = Font(name=fn, size=11, bold=True, color='1E3A5F')
        c.alignment = Alignment(horizontal='center', vertical='center')
        c.fill = info_fill
        c.border = card_border
        for cc in range(ord(col_start) - 64, ord(col_end) - 64 + 1):
            ws.cell(row=3, column=cc).fill = info_fill
            ws.cell(row=3, column=cc).border = card_border

    # Row 4: 空行
    ws.row_dimensions[4].height = 4

    # Row 5: 表头
    headers = [col['header'] for col in cols]
    for i, h in enumerate(headers, 1):
        ws.cell(row=5, column=i, value=h)
    apply_header(ws, 5, ncols, build_styles(cfg))
    ws.row_dimensions[5].height = 24

    # 数据行：一张发票一行
    row = 6
    idx = 0
    st = build_styles(cfg)
    for r in rows_data:
        idx += 1
        total_amount = r['total']
        file_count = 1
        file_names = r['new_name']

        # 用途日期优先取付款日期（date_short），回退开票日期
        ds = r.get('date_short') or r.get('invoice_date', '').replace('-', '')[:6]
        if ds and len(ds) == 6:
            date_str = f'{ds[2:4]}.{ds[4:6]}'
        else:
            date_str = r.get('invoice_date', '')[5:].replace('-', '.')
        cat_str = r['category']

        purpose = r.get('purpose') or f'{date_str}-{cat_str}'
        remark = r.get('remark') or ''

        # 无手写备注时回退自动生成
        if not remark:
            seller = r.get('seller', '')
            item_label = r.get('item_label') or r.get('item_name', '')
            qty = r.get('quantity', 0)
            parts = []
            if seller:
                parts.append(seller)
            if item_label:
                parts.append(item_label)
            if 0 < qty < 100000:
                parts.append(f'{qty}{r.get("unit", "")}')
            remark = '，'.join(parts)
            if r.get('route'):
                route_pass = r['route']
                if r.get('passenger'):
                    route_pass += f'（{r["passenger"]}）'
                remark = route_pass if not remark else f'{remark}，{route_pass}'

        vals = {
            'index': idx,
            'purpose': purpose,
            'amount': total_amount,
            'remark': remark,
            'file_names': file_names,
            'file_count': file_count,
        }

        is_zebra = (idx % 2 == 0)
        for c_idx, cd in enumerate(cols, 1):
            val = vals.get(cd['field'], '')
            cell = ws.cell(row=row, column=c_idx, value=val)
            if cd.get('format'):
                cell.number_format = cd['format']
            cell.alignment = align_for(cd.get('align', 'left'))
            cell.font = st['data_font']
            cell.border = thin_border
            if is_zebra:
                cell.fill = zebra_fill

        row += 1

    # 合计行
    remark_text = f'共{len(data)}张发票'
    for c_idx, cd in enumerate(cols, 1):
        field = cd['field']
        if field == 'index':
            ws.cell(row=row, column=c_idx, value='')
        elif field == 'purpose':
            ws.cell(row=row, column=c_idx, value='合  计')
        elif field == 'amount':
            ws.cell(row=row, column=c_idx, value=grand_total)
        elif field == 'file_count':
            ws.cell(row=row, column=c_idx, value=len(data))
        elif field == 'file_names':
            ws.cell(row=row, column=c_idx, value=remark_text)
        elif field == 'remark':
            ws.cell(row=row, column=c_idx, value='')
        else:
            ws.cell(row=row, column=c_idx, value='')
        if cd.get('format'):
            ws.cell(row=row, column=c_idx).number_format = cd['format']
        ws.cell(row=row, column=c_idx).alignment = align_for(cd.get('align', 'left'))
    apply_row(ws, row, ncols, st, is_total=True)
    ws.row_dimensions[row].height = 22
    row += 2

    # 金额大写 + 签名
    cn_amount = number_to_chinese_upper(grand_total)
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=3)
    c = ws.cell(row=row, column=1, value=f'金额大写：{cn_amount}')
    c.font = Font(name=fn, bold=True, size=11, color='C00000')
    c.alignment = Alignment(horizontal='left', vertical='center')

    ws.merge_cells(start_row=row, start_column=4, end_row=row, end_column=ncols)
    c = ws.cell(row=row, column=4,
                value=f'报销人：{reimburser}          审核：              审批：')
    c.font = Font(name=fn, size=11, color='333333')
    c.alignment = Alignment(horizontal='right', vertical='center')
    ws.row_dimensions[row].height = 28

    amount_row = row

    # 列宽
    for c_idx, cd in enumerate(cols, 1):
        letter = get_column_letter(c_idx)
        ws.column_dimensions[letter].width = cd.get('width', 14)
    auto_row_heights(ws, base=24, max_height=110)
    ws.row_dimensions[2].height = 8
    ws.row_dimensions[3].height = 30
    ws.row_dimensions[4].height = 8
    ws.row_dimensions[amount_row].height = 35


# ---- 主入口 ----

def generate_excel(data, cfg, output_path, department='办公室', reimburser=''):
    """
    生成完整 Excel 工作簿。

    参数:
        data: 发票数据列表
        cfg: 完整配置（固定 + 项目合并后）
        output_path: 输出 xlsx 路径
        department: 报销部门名称
    """
    st = build_styles(cfg)
    wb = Workbook()

    ws0 = wb.active
    ws0.title = '费用报销审批单'
    write_sheet_approval(ws0, data, cfg, department, reimburser)

    ws1 = wb.create_sheet('逐张明细')
    write_sheet_detail(ws1, data, cfg, st)

    ws2 = wb.create_sheet('按品类汇总')
    write_sheet_summary(ws2, data, cfg, st)

    os.makedirs(os.path.dirname(output_path), exist_ok=True)
    wb.save(output_path)

    cats = len(set(r['category'] for r in data))
    print(f"Excel saved: {output_path}")
    print(f"  Sheet 1 费用报销审批单: {len(data)}张发票, {cats}个品类")
    print(f"  Sheet 2 逐张明细: {len(data)} rows")
    print(f"  Sheet 3 按品类汇总: {cats} categories")


# ---- 独立运行 ----

def main():
    sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8')
    import argparse
    parser = argparse.ArgumentParser(description='Excel 生成（从 JSON 数据）')
    parser.add_argument('project_dir', nargs='?', default='.',
                        help='项目目录（包含 project_config.yaml）')
    parser.add_argument('--json', '-j', default=None,
                        help='输入 JSON 路径（默认从项目目录读取 _extracted_data.json）')
    args = parser.parse_args()

    project_dir = os.path.abspath(args.project_dir)
    project_config_path = os.path.join(project_dir, 'project_config.yaml')

    if not os.path.exists(project_config_path):
        print(f"ERROR: 未找到项目配置文件: {project_config_path}")
        sys.exit(1)

    toolkit_dir = os.path.dirname(os.path.abspath(__file__))
    fixed_config_path = os.path.join(toolkit_dir, 'config_fixed.yaml')

    if not os.path.exists(fixed_config_path):
        print(f"ERROR: 未找到固定配置文件: {fixed_config_path}")
        sys.exit(1)

    with open(fixed_config_path, 'r', encoding='utf-8') as f:
        fixed_cfg = yaml.safe_load(f)
    with open(project_config_path, 'r', encoding='utf-8') as f:
        project_cfg = yaml.safe_load(f)

    merged = dict(fixed_cfg)
    merged.update({k: v for k, v in project_cfg.items() if k not in ('project', 'paths', 'categories')})

    json_path = args.json or os.path.join(project_dir, '_extracted_data.json')
    if not os.path.exists(json_path):
        print(f"ERROR: 未找到数据文件: {json_path}")
        print("请先运行 extract.py 提取 PDF 数据")
        sys.exit(1)

    with open(json_path, 'r', encoding='utf-8') as f:
        data = json.load(f)

    output_rel = project_cfg.get('paths', {}).get('output_excel', './Excel汇总/发票汇总.xlsx')
    output_path = os.path.join(project_dir, output_rel)
    department = project_cfg.get('project', {}).get('department', '办公室')

    generate_excel(data, merged, output_path, department)


if __name__ == '__main__':
    main()
