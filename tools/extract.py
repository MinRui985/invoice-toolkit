# -*- coding: utf-8 -*-
"""PDF 发票数据提取模块。

可作为独立脚本运行，也可作为模块被 main.py 导入。
"""

import pdfplumber
import os
import re
import sys
import io
import json
import yaml
from pathlib import Path

# ---- 工具函数 ----

def norm(s):
    """折叠多余空白"""
    return re.sub(r'\s+', ' ', s)


def clean_seller_name(name):
    for marker in [' 买 ', ' 购买方', ' 统一社会信用代码', ' 纳税人识别号', ' 项目名称', ' 销方开户银行', ' 开户银行']:
        if marker in name:
            name = name.split(marker, 1)[0]
    return name.strip(' ：:，,')


def extract_pdf_data(filepath, patterns, templates=None):
    """从单个 PDF 提取所有字段，返回 dict。

    优先用模板匹配（templates 非空时）；未命中模板或模板缺字段时回退到 patterns。
    商品表格解析（item_name/unit/quantity 等）对所有路径一致。
    """
    with pdfplumber.open(filepath) as pdf:
        raw_text = ""
        for page in pdf.pages:
            t = page.extract_text()
            if t:
                raw_text += t + "\n"
    text = norm(raw_text)
    data = {}

    template = match_template(text, templates) if templates else None
    if template:
        data = extract_with_template(text, template)
    else:
        data = _extract_with_default_patterns(text, patterns)

    # ---- 商品名称：分词解析表格列，处理跨行产品名 ----
    UNITS = '台件个套本张支包箱瓶桶卷把只对副'
    UNITS_SET = set(UNITS)
    raw_lines = raw_text.split('\n')
    main_tokens = []
    continuation_text = ''
    got_main = False

    for line in raw_lines:
        m_cat = re.search(r'\*([^*]+)\*', line)
        if m_cat:
            if got_main:
                break
            got_main = True
            after = line[m_cat.end():].strip()
            main_tokens = after.split()
        elif got_main and line.strip():
            s = line.strip()
            # 仅收集紧跟的短续行（≤6字符），用于拼接被截断的产品名
            if (len(s) <= 6
                    and re.match(r'^[一-鿿\w]', s)
                    and not re.match(r'^[-¥\d]', s)
                    and '*' not in s
                    and '合 计' not in s
                    and '价税合计' not in s):
                continuation_text = s
            break  # 无论是否拼接，只检查一行续行

    # 分词解析：产品名 [规格型号] [单位] [数量] ...
    product_tokens = []
    unit = ''
    i = 0
    while i < len(main_tokens):
        tok = main_tokens[i]
        # 产品名 token：以中文开头（可含英文数字后缀如 S400）
        m = re.match(r'^([一-鿿]+)', tok)
        if m:
            cn_part = m.group(1)
            # 单字且在单位集合中 → 应该是单位，不是产品名
            if len(cn_part) == 1 and cn_part in UNITS_SET and product_tokens:
                break
            # 保留短型号后缀（≤4字符的字母数字）
            suffix = tok[m.end():]
            if suffix and len(suffix) <= 4 and re.match(r'^[A-Za-z0-9]+$', suffix):
                cn_part += suffix
            product_tokens.append(cn_part)
            i += 1
        else:
            break
    # 跳过规格型号列（纯数字≥4位 或 大写字母开头≥2字符编码）
    while i < len(main_tokens):
        tok = main_tokens[i]
        if re.match(r'^\d{4,}$', tok) or re.match(r'^[A-Z]{2,}[A-Z0-9]*$', tok):
            i += 1
        else:
            break
    # 提取单位
    if i < len(main_tokens) and main_tokens[i] in UNITS_SET:
        unit = main_tokens[i]
        i += 1
    # 跳过数量列
    if i < len(main_tokens):
        try:
            qty_test = float(main_tokens[i])
            if qty_test == int(qty_test) and qty_test < 10000:
                i += 1
        except ValueError:
            pass

    product_name = ''.join(product_tokens)
    if continuation_text and len(product_name) <= 4:
        product_name += continuation_text
    data['item_name'] = product_name
    data['unit'] = unit

    # ---- 数量/单价/金额/税率/税额 ----
    m = re.search(
        r'\*[^*]+\*.+?(\d+(?:\.\d+)?)\s+(\d+(?:\.\d+)?)\s+(\d+(?:\.\d+)?)\s+(\d{1,2}%)\s+(-?\d+(?:\.\d+)?)',
        text
    )
    if m:
        data['quantity'] = int(float(m.group(1)))
        data['unit_price'] = float(m.group(2))
        data['amount_pretax'] = float(m.group(3))
        data['tax_rate'] = m.group(4)
        data['tax'] = float(m.group(5))
    else:
        data['quantity'] = 0
        data['unit_price'] = 0.0
        data['amount_pretax'] = 0.0
        data['tax_rate'] = ''
        data['tax'] = 0.0

    # ---- item_label: {产品名}-{数量}{单位} ----
    item_label = data['item_name']
    if data['quantity'] > 0 and data['unit']:
        item_label = f"{data['item_name']}-{data['quantity']}{data['unit']}"
    item_label = re.sub(r'[（(][^)）]*[)）]?', '', item_label)
    # 仅清理单独的量词（前面不是数字），保留 "3台" 这种格式
    item_label = re.sub(rf'(?<!\d)[{UNITS}]$', '', item_label)
    data['item_label'] = item_label

    # total / issuer / route / passenger：模板已提取则保留，否则回退到默认逻辑
    if not data.get('total'):
        m = re.search(patterns['total'], text)
        if not m:
            # 铁路电子客票回退：二等座 ¥135.00
            m = re.search(r'(?:二等座|一等座|商务座|特等座|硬卧|软卧|硬座|无座|一等|二等)\s*[¥￥]\s*(\d+\.\d{2})', text)
        if not m:
            # 最后回退：任意 ¥金额（取第一个匹配）
            m = re.search(r'[¥￥]\s*(\d+\.\d{2})', text)
        data['total'] = float(m.group(1)) if m else 0.0
    else:
        # 模板提取的 total 可能是字符串
        try:
            data['total'] = float(data['total'])
        except (ValueError, TypeError):
            data['total'] = 0.0

    if not data.get('issuer'):
        m = re.search(patterns['issuer'], text)
        data['issuer'] = m.group(1) if m else ''

    # 铁路电子客票：提取路线（A站→B站）和乘客姓名
    if not data.get('route'):
        m_route = re.search(r'(\S+)\s+[GDCKZ]\d+\s+(\S+)\s+站\s+站', text)
        if m_route:
            data['route'] = f"{m_route.group(1)}→{m_route.group(2)}"
    if not data.get('passenger'):
        m_name = re.search(r'\d{4}\*{4}\d{4}\s+(\S{2,4})', text)
        if m_name:
            data['passenger'] = m_name.group(1)

    # 确保字段齐全
    data.setdefault('invoice_no', '')
    data.setdefault('invoice_date', '')
    data.setdefault('date_short', '')
    data.setdefault('seller', '')
    data.setdefault('issuer', '')
    data.setdefault('route', '')
    data.setdefault('passenger', '')
    data.setdefault('total', 0.0)

    return data


def _extract_with_default_patterns(text, patterns):
    """原 patterns 提取逻辑（模板未命中时使用）。"""
    data = {}

    m = re.search(patterns['invoice_no'], text)
    data['invoice_no'] = m.group(1) if m else ''

    m = re.search(patterns['invoice_date'], text)
    if m:
        data['invoice_date'] = f"{m.group(1)}-{m.group(2).zfill(2)}-{m.group(3).zfill(2)}"
        data['date_short'] = f"{m.group(1)[2:]}{m.group(2).zfill(2)}{m.group(3).zfill(2)}"
    else:
        data['invoice_date'] = ''
        data['date_short'] = ''

    m = re.search(patterns['seller'], text)
    data['seller'] = clean_seller_name(m.group(1)) if m else ''

    return data


# ---- 模板系统 ----

def load_templates(templates_dir):
    """加载 templates/ 目录下所有 YAML 模板，按 priority 降序排列。"""
    if not templates_dir or not os.path.isdir(templates_dir):
        return []
    templates = []
    for fn in sorted(os.listdir(templates_dir)):
        if not (fn.endswith('.yaml') or fn.endswith('.yml')):
            continue
        try:
            with open(os.path.join(templates_dir, fn), 'r', encoding='utf-8') as f:
                t = yaml.safe_load(f)
                if t and t.get('fields'):
                    templates.append(t)
        except (yaml.YAMLError, OSError) as e:
            print(f"WARNING: 模板 {fn} 加载失败: {e}")
    templates.sort(key=lambda t: t.get('priority', 0), reverse=True)
    return templates


def match_template(text, templates):
    """返回第一个 issuer_keywords 全部出现在 text 中的模板；否则 None。"""
    for t in templates:
        kws = t.get('issuer_keywords', [])
        if kws and all(kw in text for kw in kws):
            return t
    return None


def extract_with_template(text, template):
    """按模板 fields 提取字段。"""
    data = {}
    for field_name, spec in template.get('fields', {}).items():
        regex = spec.get('regex', '')
        m = re.search(regex, text) if regex else None

        if m:
            groups_tag = spec.get('groups', [])
            fmt = spec.get('format')

            if groups_tag == ['year', 'month', 'day'] and m.lastindex and m.lastindex >= 3:
                # invoice_date 特殊处理：同时生成 invoice_date 和 date_short
                y, mo, d = m.group(1), m.group(2), m.group(3)
                data['invoice_date'] = f"{y}-{mo.zfill(2)}-{d.zfill(2)}"
                data['date_short'] = f"{y[2:]}{mo.zfill(2)}{d.zfill(2)}"
                continue

            if fmt:
                vals = {f'g{i}': (m.group(i) or '') for i in range(1, (m.lastindex or 0) + 1)}
                value = fmt.format(**vals)
            else:
                value = m.group(1) if m.lastindex else m.group(0)

            pp = spec.get('post_process')
            if pp == 'clean_seller_name':
                value = clean_seller_name(value)
            data[field_name] = value
        else:
            # 尝试 fallback_regex
            fb = spec.get('fallback_regex')
            if fb:
                m2 = re.search(fb, text)
                if m2:
                    data[field_name] = m2.group(1) if m2.lastindex else m2.group(0)
    return data


def parse_filename(filename, keywords):
    """从文件名解析品类、第几张和原始用途说明。"""
    name = filename.replace('.pdf', '')

    category = '未知'
    source_label = ''
    sorted_kw = sorted(keywords.items(), key=lambda x: len(x[0]), reverse=True)
    for kw, cat in sorted_kw:
        if kw in name:
            category = cat
            source_label = kw
            break

    m_label = re.search(r'-\s*([^\-]*?[一-鿿][^\-]*?)\s*-\s*\d+(?:\.\d+)?元?$', name)
    if m_label:
        label = re.sub(r'^\d+张', '', m_label.group(1).strip())
        if label and (not source_label or source_label in label):
            source_label = label

    purpose = extract_purpose_from_name(name)

    m = re.search(r'第([一二三四五六七八九十\d]+)张', name)
    if m:
        sheet_num = m.group(1)
        sheet_map = {
            '一': '1', '二': '2', '三': '3', '四': '4',
            '五': '5', '六': '6', '七': '7', '八': '8',
            '九': '9', '十': '10'
        }
        sheet_num = sheet_map.get(sheet_num, sheet_num)
    elif category != '未知':
        m = re.search(re.escape(category) + r'-(\d+)-', name)
        sheet_num = m.group(1) if m else '1'
    else:
        sheet_num = '1'

    return {'category': category, 'sheet_no': int(sheet_num), 'source_label': source_label, 'purpose': purpose}


def _parse_date_to_mmdd(date_part):
    """将各种日期写法标准化为 MM.DD 格式（月日两位零填充，点分隔）。

    支持：YYYY.MM.DD / YY.MM.DD / YYYY-MM-DD / YY-MM-DD / YYMMDD / MMDD / MM.DD / M.D / MM-DD / M-D
    """
    dp = date_part.strip()

    # 两段：MM.DD / M.D / MM-DD / M-D
    m = re.match(r'^(\d{1,2})[.\-](\d{1,2})$', dp)
    if m:
        return f"{int(m.group(1)):02d}.{int(m.group(2)):02d}"

    # 纯数字：YYMMDD (6位) 或 MMDD (4位)
    m = re.match(r'^(\d{4}|\d{6})$', dp)
    if m:
        s = m.group(1)
        if len(s) == 6:
            return f"{int(s[2:4]):02d}.{int(s[4:6]):02d}"
        else:
            return f"{int(s[0:2]):02d}.{int(s[2:4]):02d}"

    # 三段：YYYY.MM.DD / YY.MM.DD / YYYY-MM-DD / YY-MM-DD
    m = re.match(r'^(\d{2,4})[.\-](\d{1,2})[.\-](\d{1,2})$', dp)
    if m:
        return f"{int(m.group(2)):02d}.{int(m.group(3)):02d}"

    return dp


def extract_purpose_from_name(name):
    """从原文件名提取「MM.DD-用途说明」整段。

    支持的日期开头写法：
        YYYY.MM.DD / YY.MM.DD / YYYY-MM-DD / YY-MM-DD
        YYMMDD / MMDD
        MM.DD / M.D / MM-DD / M-D   ← v2.0 新增
    所有日期统一标准化为 MM.DD（月日零填充，点分隔），与用途内容以「-」连接。
    仅适用于未整理的原始文件名；标准命名格式（cat_no 开头）不提取。
    """
    if re.match(r'^\d{2}-\d{6}-', name):
        return ''

    m = re.match(
        r'^\s*('
        r'\d{4}[.\-]\d{1,2}[.\-]\d{1,2}|'        # YYYY.MM.DD / YYYY-MM-DD
        r'\d{2}[.\-]\d{1,2}[.\-]\d{1,2}|'         # YY.MM.DD / YY-MM-DD
        r'\d{6}|'                                   # YYMMDD
        r'\d{1,2}[.\-]\d{1,2}(?![.\-]?\d)|'       # MM.DD / M.D / MM-DD / M-D
        r'\d{4}(?![.\-]?\d)'                       # MMDD（加负向前瞻防误匹配年份）
        r')\s*(.+)$',
        name
    )
    if not m:
        return ''

    date_part = m.group(1)
    rest = m.group(2).strip()

    # 剥离尾部金额段（如 " -56元"、" 100.00"）
    rest = re.sub(r'\s*[-\s]*\d+(?:\.\d+)?\s*元?\s*$', '', rest)
    rest = re.sub(r'\s*[-\s]*\d+(?:\.\d+)?\s*元?\s*$', '', rest)

    # 折叠空白，清理首尾分隔符
    rest = re.sub(r'\s+', ' ', rest).strip(' -')
    if not rest:
        return ''

    mmdd = _parse_date_to_mmdd(date_part)
    return f'{mmdd}-{rest}'


def generate_new_name(record, template):
    """根据命名模板生成新文件名。

    支持的占位符:
        {cat_no}       品类序号 (如 01)
        {invoice_date} 发票日期 (如 2026-05-07)
        {date_short}   短日期 (如 260507)
        {category}     品类名称
        {item}         商品简称 (如 马甲、95号车用汽油)
        {route}        铁路路线 (如 A站→B站)
        {passenger}    乘客姓名 (如 张三)
        {sheet_no}     第几张
        {total:.2f}    金额保留2位小数
        {total}        金额原始值
        {invoice_no}   发票号码
        {inv_tail}     发票号码后6位
    """
    source_label = record.get('source_label', '')
    item_label = record.get('item_label', '')
    if source_label:
        if item_label and item_label in source_label:
            item_label = source_label
        elif item_label and source_label not in item_label:
            item_label = f"{source_label}-{item_label}"
        elif not item_label:
            item_label = source_label

    name = template
    name = name.replace('{cat_no}', record['cat_no'])
    name = name.replace('{invoice_date}', record.get('invoice_date', ''))
    name = name.replace('{date_short}', record.get('date_short', ''))
    name = name.replace('{category}', record['category'])
    name = name.replace('{item}', item_label)
    name = name.replace('{route}', record.get('route', ''))
    name = name.replace('{passenger}', record.get('passenger', ''))
    name = name.replace('{sheet_no}', str(record['sheet_no']))
    name = name.replace('{total:.2f}', f"{record['total']:.2f}")
    name = name.replace('{total}', str(record['total']))
    name = name.replace('{invoice_no}', record.get('invoice_no', ''))
    inv_tail = record['invoice_no'][-6:] if record['invoice_no'] else 'xxxxxx'
    name = name.replace('{inv_tail}', inv_tail)
    # 清理空占位符导致的双短线
    name = re.sub(r'-{2,}', '-', name)
    name = re.sub(r'^[-_]+|[-_]+(?=\.)', '', name)
    return name


def rename_files(sorted_data, source_dir, dest_dir, dry_run=False):
    """重命名 PDF 文件并从源目录移动到目标目录。"""
    os.makedirs(dest_dir, exist_ok=True)
    renamed = 0
    for r in sorted_data:
        new_path = os.path.join(dest_dir, r['new_name'])

        # 文件可能已在 dest_dir 或 source_dir
        old_path = os.path.join(source_dir, r['original_name'])
        if not os.path.exists(old_path):
            old_path = os.path.join(dest_dir, r['original_name'])

        if old_path == new_path:
            continue
        if not os.path.exists(old_path):
            print(f"  SKIP (不存在): {r['original_name']}")
            continue
        if os.path.exists(new_path):
            # 自动追加编号以区分同名文件
            base, ext = os.path.splitext(new_path)
            counter = 2
            while os.path.exists(new_path):
                new_path = f"{base}-{counter}{ext}"
                counter += 1
            r['new_name'] = os.path.basename(new_path)
        if dry_run:
            print(f"  [DRY RUN] {r['original_name']} → {r['new_name']}")
        else:
            try:
                os.rename(old_path, new_path)
                print(f"  RENAMED: {r['original_name']} → {r['new_name']}")
            except PermissionError:
                print(f"  LOCKED (文件被占用): {r['original_name']}")
        renamed += 1
    return renamed


# ---- 主提取流程 ----

def extract_all(pdf_dir, categories, patterns, naming_template, source_dir=None, templates=None):
    """
    提取目录下所有 PDF 发票数据。

    参数:
        pdf_dir: PDF 发票输出目录（重命名后存放位置）
        categories: {'display_order': [...], 'keywords': {...}}
        patterns: 正则字典 (from config_fixed.yaml extraction_patterns)
        naming_template: 命名模板字符串
        source_dir: 原始 PDF 所在目录，默认与 pdf_dir 相同

    返回:
        sorted_data: 按品类排序的结构化数据列表
    """
    if source_dir is None:
        source_dir = pdf_dir

    display_order = categories['display_order']
    keywords = categories['keywords']

    # 扫描源目录（根目录）和目标目录（PDF发票/），去重
    seen = set()
    files = []
    for scan_dir in (source_dir, pdf_dir):
        if not os.path.exists(scan_dir):
            continue
        for f in os.listdir(scan_dir):
            if f.lower().endswith('.pdf') and f not in seen:
                files.append((scan_dir, f))
                seen.add(f)
    files.sort(key=lambda x: x[1])

    if not files:
        print(f"WARNING: 在 {source_dir} 和 {pdf_dir} 中均未找到 PDF 文件")
        return []

    all_data = []
    seen_invoice_nos = {}  # 发票号 → 首次出现的 original_name
    for scan_dir, f in files:
        filepath = os.path.join(scan_dir, f)
        pdf_data = extract_pdf_data(filepath, patterns, templates)
        file_data = parse_filename(f, keywords)
        record = {
            'original_name': f,
            **file_data,
            **pdf_data,
        }
        # 发票号去重（发票号为空不参与，如扫描件）
        inv_no = record.get('invoice_no', '')
        if inv_no:
            if inv_no in seen_invoice_nos:
                record['_duplicate_of'] = seen_invoice_nos[inv_no]
            else:
                seen_invoice_nos[inv_no] = f
        # 金额校验：税前 + 税额 ≈ 价税合计
        ap = record.get('amount_pretax', 0) or 0
        tx = record.get('tax', 0) or 0
        tt = record.get('total', 0) or 0
        if ap > 0 and tt > 0:
            if abs(ap + tx - tt) >= 0.01:
                record['_amount_mismatch'] = True
                record['_expected_total'] = round(ap + tx, 2)
        all_data.append(record)

    # 按品类分组排序
    groups = {}
    for r in all_data:
        cat = r['category']
        if cat not in groups:
            groups[cat] = []
        groups[cat].append(r)

    for cat in groups:
        groups[cat].sort(key=lambda x: (x['seller'], x['sheet_no']))

    sorted_data = []
    cat_idx = 0
    for cat in display_order:
        if cat in groups:
            cat_idx += 1
            for r in groups[cat]:
                r['cat_no'] = f"{cat_idx:02d}"
                r['new_name'] = generate_new_name(r, naming_template)
                sorted_data.append(r)

    # 处理 display_order 中未列出但在 keywords 中匹配到的品类
    for cat in groups:
        if cat not in display_order:
            cat_idx += 1
            for r in groups[cat]:
                r['cat_no'] = f"{cat_idx:02d}"
                r['new_name'] = generate_new_name(r, naming_template)
                sorted_data.append(r)

    # 打印摘要
    _print_summary(sorted_data, display_order)

    # 发票号去重告警
    _print_duplicate_warnings(sorted_data)

    # 金额校验告警
    _print_amount_mismatch_warnings(sorted_data)

    return sorted_data


def _print_summary(sorted_data, display_order):
    """打印提取结果和重命名映射。"""
    print("=" * 110)
    header = f"{'No.':<4} {'Category':<14} {'Sht':<4} {'Total':>10} {'Invoice No':>22} {'Date':>12} {'Seller'}"
    print(header)
    print("-" * 110)
    for r in sorted_data:
        print(f"{r['cat_no']:<4} {r['category']:<14} {r['sheet_no']:<4} "
              f"{r['total']:>9.2f}  {r['invoice_no']:<22} {r['invoice_date']:<12} {r['seller']}")

    print("\n" + "=" * 110)
    print("RENAME MAP:")
    print("-" * 110)
    for r in sorted_data:
        print(f"  {r['original_name']}")
        print(f"  -> {r['new_name']}")
        print()

    print("=" * 110)
    print("AMOUNT VERIFICATION:")
    print("-" * 110)
    for cat in display_order:
        items = [r for r in sorted_data if r['category'] == cat]
        if len(items) > 1:
            total = sum(r['total'] for r in items)
            parts = ' + '.join(['{:.2f}'.format(r['total']) for r in items])
            print(f"  {cat}: {parts} = {total:.2f}")

    total_all = sum(r['total'] for r in sorted_data)
    print(f"\n  GRAND TOTAL: {total_all:.2f}")


def _print_duplicate_warnings(sorted_data):
    """输出重复发票号告警。"""
    # 按发票号聚合所有出现的文件
    by_inv_no = {}
    for r in sorted_data:
        inv_no = r.get('invoice_no', '')
        if not inv_no:
            continue
        by_inv_no.setdefault(inv_no, []).append(r['original_name'])

    dups = {k: v for k, v in by_inv_no.items() if len(v) > 1}
    if not dups:
        return

    print("\n" + "=" * 110)
    print(f"DUPLICATE WARNINGS ({len(dups)})")
    print("-" * 110)
    for inv_no, names in dups.items():
        print(f"  发票号 {inv_no} 出现 {len(names)} 次:")
        for i, name in enumerate(names):
            tag = "首次" if i == 0 else "重复"
            print(f"    - {name} ({tag})")


def _print_amount_mismatch_warnings(sorted_data):
    """输出金额校验不一致告警。"""
    mismatches = [r for r in sorted_data if r.get('_amount_mismatch')]
    if not mismatches:
        return

    print("\n" + "=" * 110)
    print(f"AMOUNT MISMATCH WARNINGS ({len(mismatches)})")
    print("-" * 110)
    for r in mismatches:
        print(f"  {r['original_name']}")
        print(f"    提取金额: 税前 {r.get('amount_pretax', 0):.2f} + 税 {r.get('tax', 0):.2f} "
              f"= {r.get('_expected_total', 0):.2f}  ≠  价税合计 {r.get('total', 0):.2f}")
        print(f"    发票号: {r.get('invoice_no', '')}")


# ---- 独立运行 ----

def _load_global_categories(toolkit_dir):
    """加载全局品类库。"""
    global_path = os.path.join(toolkit_dir, 'config_categories.yaml')
    if os.path.exists(global_path):
        with open(global_path, 'r', encoding='utf-8') as f:
            return yaml.safe_load(f) or {}
    return {'display_order': [], 'keywords': {}}


def _merge_categories(global_cats, project_cats):
    """合并品类：全局为基础，项目覆盖。品类名自身也作为关键词。"""
    merged_keywords = dict(global_cats.get('keywords', {}))
    merged_order = list(global_cats.get('display_order', []))

    if project_cats:
        merged_keywords.update(project_cats.get('keywords', {}))
        if project_cats.get('display_order'):
            merged_order = list(project_cats['display_order'])

    # 品类名自身也作为关键词
    for cat in merged_order:
        if cat not in merged_keywords:
            merged_keywords[cat] = cat

    used_cats = set(merged_order)
    for cat in merged_keywords.values():
        if cat not in used_cats:
            merged_order.append(cat)
            used_cats.add(cat)
    return {'display_order': merged_order, 'keywords': merged_keywords}


def main():
    """从项目目录独立运行，读取 project_config.yaml + config_fixed.yaml。"""
    sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8')
    import argparse
    parser = argparse.ArgumentParser(description='PDF 发票数据提取')
    parser.add_argument('project_dir', nargs='?', default='.',
                        help='项目目录（包含 project_config.yaml）')
    parser.add_argument('--output', '-o', default=None,
                        help='输出 JSON 路径（默认写到项目目录）')
    args = parser.parse_args()

    project_dir = os.path.abspath(args.project_dir)
    # 依次搜索根目录和子目录
    config_candidates = [
        os.path.join(project_dir, 'project_config.yaml'),
        os.path.join(project_dir, '项目配置', 'project_config.yaml'),
        os.path.join(project_dir, 'config', 'project_config.yaml'),
    ]
    project_config_path = None
    for p in config_candidates:
        if os.path.exists(p):
            project_config_path = p
            break

    if not project_config_path:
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

    # 合并全局品类库
    global_cats = _load_global_categories(toolkit_dir)
    project_cats = project_cfg.get('categories', {})
    project_cfg['categories'] = _merge_categories(global_cats, project_cats)

    pdf_dir = os.path.join(project_dir, project_cfg.get('paths', {}).get('pdf_dir', './PDF发票'))

    sorted_data = extract_all(
        pdf_dir=pdf_dir,
        categories=project_cfg['categories'],
        patterns=fixed_cfg['extraction_patterns'],
        naming_template=fixed_cfg['naming']['template'],
        source_dir=project_dir
    )

    # 重命名并移动到 PDF发票/
    rename_files(sorted_data, source_dir=project_dir, dest_dir=pdf_dir)

    output_path = args.output or os.path.join(project_dir, '项目配置', '_extracted_data.json')
    os.makedirs(os.path.dirname(output_path), exist_ok=True)
    with open(output_path, 'w', encoding='utf-8') as f:
        json.dump(sorted_data, f, ensure_ascii=False, indent=2)
    print(f"\nData saved to: {output_path}")


if __name__ == '__main__':
    main()
