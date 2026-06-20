# -*- coding: utf-8 -*-
"""发票整理统一入口 — 一键完成 PDF 提取 + Excel 生成。

用法:
    python main.py [PROJECT_DIR] [OPTIONS]

    PROJECT_DIR: 项目目录（包含 PDF发票/），默认当前目录

选项:
    --name NAME          项目名称（如 "五矿运动会"）
    --department DEPT    报销部门（默认: 办公室）
    --categories LIST    品类列表，逗号分隔（如 "乒乓球,羽毛球,篮球"）
    --extract-only       仅提取 PDF 数据，不生成 Excel
    --generate-only      仅从 JSON 生成 Excel
    --dry-run            预览不写文件
    --output-xlsx PATH   Excel 输出路径

方式一（推荐）— 无配置文件：
    python ~/.claude/tools/invoice-toolkit/main.py . --name "党建活动" --categories "乒乓球,羽毛球,篮球"

方式二 — 有 project_config.yaml：
    python ~/.claude/tools/invoice-toolkit/main.py .
"""

import os
import sys
import io
import json
import argparse
import yaml

TOOLKIT_DIR = os.path.dirname(os.path.abspath(__file__))
FIXED_CONFIG = os.path.join(TOOLKIT_DIR, 'config_fixed.yaml')
GLOBAL_CATEGORIES = os.path.join(TOOLKIT_DIR, 'config_categories.yaml')
TEMPLATES_DIR = os.path.join(TOOLKIT_DIR, 'templates')

if TOOLKIT_DIR not in sys.path:
    sys.path.insert(0, TOOLKIT_DIR)

import extract
import generate


def build_project_cfg_from_args(args):
    """从命令行参数构建 project_cfg。"""
    cats = [c.strip() for c in args.categories.split(',') if c.strip()]
    return {
        'project': {
            'name': args.name or '发票报销',
            'department': args.department or '办公室',
        },
        'paths': {
            'pdf_dir': args.pdf_dir or './PDF发票',
            'output_excel': args.output_xlsx or './Excel汇总/发票汇总.xlsx',
        },
        'categories': {
            'display_order': cats,
            'keywords': {c: c for c in cats},
        }
    }


def find_project_config(project_dir):
    """查找 project_config.yaml，依次搜索根目录和常见子目录。"""
    candidates = [
        os.path.join(project_dir, 'project_config.yaml'),
        os.path.join(project_dir, '项目配置', 'project_config.yaml'),
        os.path.join(project_dir, 'config', 'project_config.yaml'),
    ]
    for p in candidates:
        if os.path.exists(p):
            return p
    return candidates[0]  # 默认返回根目录路径


def find_data_json(project_dir):
    """查找 _extracted_data.json，依次搜索常见子目录和根目录。"""
    candidates = [
        os.path.join(project_dir, '项目配置', '_extracted_data.json'),
        os.path.join(project_dir, '_extracted_data.json'),
    ]
    for p in candidates:
        if os.path.exists(p):
            return p
    return candidates[0]  # 默认返回项目配置/ 路径


def make_output_filename(sorted_data):
    """根据发票日期范围生成文件名：260429-260602发票汇总.xlsx"""
    dates = [r['date_short'] for r in sorted_data if r.get('date_short')]
    if dates:
        return f"{min(dates)}-{max(dates)}发票汇总.xlsx"
    return "发票汇总.xlsx"


def load_global_categories():
    """加载全局品类库。"""
    if not os.path.exists(GLOBAL_CATEGORIES):
        return {'display_order': [], 'keywords': {}}
    with open(GLOBAL_CATEGORIES, 'r', encoding='utf-8') as f:
        return yaml.safe_load(f) or {}


def merge_categories(global_cats, project_cats):
    """合并品类配置：全局为基础，项目关键词和显示顺序覆盖全局。"""
    merged_keywords = dict(global_cats.get('keywords', {}))
    merged_order = list(global_cats.get('display_order', []))

    if project_cats:
        merged_keywords.update(project_cats.get('keywords', {}))
        if project_cats.get('display_order'):
            merged_order = list(project_cats['display_order'])

    # 品类名自身也作为关键词（处理已重命名文件的再识别）
    for cat in merged_order:
        if cat not in merged_keywords:
            merged_keywords[cat] = cat

    # 确保所有关键词映射到的品类都在 display_order 中
    used_cats = set(merged_order)
    for cat in merged_keywords.values():
        if cat not in used_cats:
            merged_order.append(cat)
            used_cats.add(cat)

    return {'display_order': merged_order, 'keywords': merged_keywords}


def load_configs(project_dir, args):
    """加载配置。全局品类 + 项目配置合并，CLI 参数可覆盖。"""
    project_config_path = find_project_config(project_dir)

    if not os.path.exists(FIXED_CONFIG):
        print(f"ERROR: 固定配置文件不存在: {FIXED_CONFIG}")
        sys.exit(1)

    with open(FIXED_CONFIG, 'r', encoding='utf-8') as f:
        fixed_cfg = yaml.safe_load(f)

    # 加载全局品类库
    global_cats = load_global_categories()

    if os.path.exists(project_config_path):
        with open(project_config_path, 'r', encoding='utf-8') as f:
            project_cfg = yaml.safe_load(f)
        # CLI 参数覆盖 yaml
        if args.name:
            project_cfg.setdefault('project', {})['name'] = args.name
        if args.department:
            project_cfg.setdefault('project', {})['department'] = args.department
        if args.pdf_dir:
            project_cfg.setdefault('paths', {})['pdf_dir'] = args.pdf_dir
        if args.output_xlsx:
            project_cfg.setdefault('paths', {})['output_excel'] = args.output_xlsx

        # 合并品类配置
        project_cats = project_cfg.get('categories', {})
        project_cfg['categories'] = merge_categories(global_cats, project_cats)

    elif args.categories:
        project_cfg = build_project_cfg_from_args(args)
        # 合并：全局关键词垫底，CLI 指定的品类为显示顺序
        merged = merge_categories(global_cats, project_cfg.get('categories', {}))
        project_cfg['categories'] = merged
    else:
        print("ERROR: 未找到 project_config.yaml，请使用 --categories 指定品类。")
        print("\n示例:")
        print('  python main.py . --name "党建活动" --categories "乒乓球,羽毛球,篮球"')
        print("\n或创建 project_config.yaml（运行 --help 查看模板）。")
        sys.exit(1)

    return fixed_cfg, project_cfg


def main():
    parser = argparse.ArgumentParser(
        description='发票整理工具 — 一键完成 PDF 提取 + Excel 生成',
        formatter_class=argparse.RawDescriptionHelpFormatter,
    )
    parser.add_argument('project_dir', nargs='?', default='.',
                        help='项目目录，默认当前目录')
    parser.add_argument('--name', default=None, help='项目名称')
    parser.add_argument('--department', default=None, help='报销部门（默认: 办公室）')
    parser.add_argument('--categories', default=None,
                        help='品类列表，逗号分隔（如 "乒乓球,羽毛球,篮球"）')
    parser.add_argument('--pdf-dir', default=None, help='PDF 目录（默认: ./PDF发票）')
    parser.add_argument('--extract-only', action='store_true', help='仅提取 PDF')
    parser.add_argument('--generate-only', action='store_true', help='仅生成 Excel')
    parser.add_argument('--dry-run', action='store_true', help='预览不写文件')
    parser.add_argument('--no-rename', action='store_true', help='跳过文件重命名')
    parser.add_argument('--output-json', default=None, help='JSON 输出路径')
    parser.add_argument('--output-xlsx', default=None, help='Excel 输出路径')

    args = parser.parse_args()
    project_dir = os.path.abspath(args.project_dir)

    print(f"项目目录: {project_dir}")
    print(f"工具包: {TOOLKIT_DIR}\n")

    fixed_cfg, project_cfg = load_configs(project_dir, args)

    project_name = project_cfg.get('project', {}).get('name', '发票报销')
    department = project_cfg.get('project', {}).get('department', '办公室')
    reimburser = project_cfg.get('project', {}).get('reimburser', '')
    paths = project_cfg.get('paths', {})
    pdf_dir = os.path.join(project_dir, paths.get('pdf_dir', './PDF发票'))

    if not args.generate_only:
        print("=" * 60)
        print(f"步骤 1/2: 提取 PDF 发票数据 → {project_name}")
        print("=" * 60)

        # 从项目根目录读取原始 PDF，输出到 pdf_dir
        if not os.path.exists(project_dir):
            print(f"ERROR: 项目目录不存在: {project_dir}")
            sys.exit(1)

        sorted_data = extract.extract_all(
            pdf_dir=pdf_dir,
            categories=project_cfg['categories'],
            patterns=fixed_cfg['extraction_patterns'],
            naming_template=fixed_cfg['naming']['template'],
            source_dir=project_dir,
            templates=extract.load_templates(TEMPLATES_DIR)
        )

        if not sorted_data:
            print("ERROR: 无有效发票数据")
            sys.exit(1)

        json_path = args.output_json or os.path.join(project_dir, '项目配置', '_extracted_data.json')
        if not args.dry_run:
            os.makedirs(os.path.dirname(json_path), exist_ok=True)
            with open(json_path, 'w', encoding='utf-8') as f:
                json.dump(sorted_data, f, ensure_ascii=False, indent=2)
            print(f"\nJSON saved: {json_path}")
        else:
            print(f"\n[DRY RUN] Would save JSON to: {json_path}")

        # ---- 重命名 PDF 文件 ----
        if not args.no_rename:
            print(f"\n{'=' * 60}")
            print("步骤 1.5/2: 重命名 PDF 文件")
            print("=" * 60)
            extract.rename_files(sorted_data, source_dir=project_dir, dest_dir=pdf_dir, dry_run=args.dry_run)

        if args.extract_only:
            print("\n完成。（仅提取模式）")
            return
    else:
        json_path = args.output_json or find_data_json(project_dir)
        if not os.path.exists(json_path):
            print(f"ERROR: 数据文件不存在: {json_path}")
            sys.exit(1)
        with open(json_path, 'r', encoding='utf-8') as f:
            sorted_data = json.load(f)
        print(f"从 {json_path} 读取 {len(sorted_data)} 条记录\n")

    print("=" * 60)
    print(f"步骤 2/2: 生成 Excel 报表 → {project_name}")
    print("=" * 60)

    if args.output_xlsx:
        output_rel = args.output_xlsx
    else:
        output_rel = f"./Excel汇总/{make_output_filename(sorted_data)}"
    output_path = os.path.join(project_dir, output_rel)

    if args.dry_run:
        print(f"[DRY RUN] Would generate: {output_path}")
        cats = len(set(r['category'] for r in sorted_data))
        print(f"[DRY RUN] {len(sorted_data)}张发票, {cats}个品类, "
              f"合计 {sum(r['total'] for r in sorted_data):.2f}元")
    else:
        generate.generate_excel(sorted_data, fixed_cfg, output_path, department, reimburser)

    print("\n全部完成！")


if __name__ == '__main__':
    sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8')
    main()
