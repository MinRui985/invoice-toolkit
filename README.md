# invoice-toolkit

> 通用发票整理工具 — 从 PDF 电子发票提取数据，按标准命名规则重命名文件，生成格式化 Excel 报销单（3 个 Sheet）。

[![Python](https://img.shields.io/badge/python-3.7+-blue.svg)](https://www.python.org/)
[![License](https://img.shields.io/badge/license-MIT-green.svg)](LICENSE)

## 功能特性

- **PDF 数据提取**：发票号、开票日期、销售方、商品名、数量、单价、金额、开票人等
- **标准化重命名**：按 `{品类序号}-{日期}-{品类}-{路线}-{乘客}-{商品}-{金额}元.pdf` 模板统一命名
- **Excel 报销单**：自动生成 3 个 Sheet
  - 费用报销审批单（一张发票一行，便于逐张核对）
  - 逐张明细（含查验链接列）
  - 按品类汇总
- **AI 智能用途提取**：Claude 语义理解，从文件名推断业务用途
- **日期格式标准化**：支持 `06.11` / `06-11` / `0611` / `6.13` 等 10 种写法，统一为 `MM.DD`
- **发票号去重 + 金额校验**：提取阶段自动告警，防止重复报销和数据错位
- **YAML 模板系统**（invoice2data 风格）：按发票类型分模板，便于扩展新票种
- **查验链接**：Excel 中可点击跳转国税局 / 12306 查验页面

## 快速开始

### 1. 安装依赖

```bash
pip install pdfplumber openpyxl PyYAML
```

要求 Python 3.7+。

### 2. 安装工具

把 `tools/` 目录复制到固定位置：

```bash
# 推荐位置
mkdir -p ~/.agents/tools
cp -r tools ~/.agents/tools/invoice-toolkit
```

Windows 下 `~` 表示 `C:\Users\<你的用户名>`。

### 3. 准备项目目录

```text
我的报销项目/
├── *.pdf                  # 原始 PDF 发票放这里
└── 项目配置/
    └── project_config.yaml  # 项目配置（首次需要创建）
```

`project_config.yaml` 示例：

```yaml
project:
  name: "XX项目报销"
  department: "办公室"
  reimburser: "张三"   # 必填，写入审批单签名栏

paths:
  pdf_dir: "./PDF发票"

categories:
  display_order:
    - 加油
    - 服装
    - 高铁票
    - 制作物料
  keywords:
    马甲: 服装
    席卡: 制作物料
```

### 4. 运行

```bash
cd 我的报销项目

# 完整处理（提取 + 重命名 + 生成 Excel）
python ~/.agents/tools/invoice-toolkit/main.py .

# 仅重新生成 Excel（手动改 JSON 后）
python ~/.agents/tools/invoice-toolkit/main.py . --generate-only

# 预览不写文件
python ~/.agents/tools/invoice-toolkit/main.py . --dry-run
```

运行后生成：

```text
我的报销项目/
├── PDF发票/               # 标准化命名的 PDF
├── 项目配置/
│   └── _extracted_data.json
└── Excel汇总/
    └── YYMMDD-YYMMDD发票汇总.xlsx
```

## Claude Code 集成（可选）

如果你用 [Claude Code](https://claude.com/claude-code)，把 `SKILL.md` 和 `发票整理技术文档.md` 放到 skills 目录：

```bash
mkdir -p ~/.claude/skills/invoice-toolkit
cp SKILL.md 发票整理技术文档.md ~/.claude/skills/invoice-toolkit/
```

之后在任意项目目录下对 Claude 说"发票整理"，它会自动执行完整工作流。

> ⚠️ 安装后请编辑 `SKILL.md`，确认其中所有 `~/.agents/tools/invoice-toolkit/` 路径指向你实际的安装位置。

## CLI 参数

| 参数 | 作用 |
|---|---|
| `PROJECT_DIR` | 项目目录，默认当前目录 |
| `--name NAME` | 项目名称 |
| `--department DEPT` | 报销部门，默认办公室 |
| `--categories LIST` | 品类列表，逗号分隔 |
| `--pdf-dir PATH` | PDF 目录，默认 `./PDF发票` |
| `--extract-only` | 仅提取 PDF，不生成 Excel |
| `--generate-only` | 仅从 JSON 生成 Excel |
| `--dry-run` | 预览不写文件 |
| `--no-rename` | 跳过文件重命名 |
| `--output-json PATH` | JSON 输出路径 |
| `--output-xlsx PATH` | Excel 输出路径 |

## 扩展新发票类型

在 `tools/templates/` 目录新建 YAML 模板，无需改代码：

```yaml
# templates/didi_itinerary.yaml
name: 滴滴行程单
issuer_keywords: ["滴滴出行", "行程单"]   # 全部命中才使用本模板
priority: 30                              # 数字越大越优先
fields:
  invoice_no:
    regex: '发票号码[：:]?\s*(\d+)'
  total:
    regex: '金额[：:]?\s*[¥￥]?\s*([\d.]+)'
```

工具启动时自动加载所有模板。详见技术文档「5.1.1 模板化提取机制」。

## 项目结构

```text
invoice-toolkit/
├── README.md                   # 本文件
├── LICENSE                     # MIT 许可证
├── SKILL.md                    # Claude Code skill 描述
├── 发票整理技术文档.md          # 完整技术文档
└── tools/                      # 工具代码
    ├── main.py                 # 统一入口
    ├── extract.py              # PDF 提取 + 文件名解析 + 模板系统
    ├── generate.py             # Excel 生成
    ├── config_fixed.yaml       # 默认正则、命名模板、Excel 样式
    ├── config_categories.yaml  # 全局品类库
    └── templates/              # 发票类型模板
        ├── full_electronic_general.yaml   # 数电普票/专票
        └── railway_ticket.yaml            # 铁路电子客票
```

## 支持的发票类型

| 类型 | 模板 | 说明 |
|---|---|---|
| 数电普票 / 专票 | `full_electronic_general.yaml` | 全电发票、传统增值税电子普票/专票 |
| 铁路电子客票 | `railway_ticket.yaml` | 高铁票、火车票 |

扩展其他类型（滴滴行程单、住宿发票、国际小票等）只需在 `templates/` 加 YAML。

## 技术文档

完整字段说明、正则规则、模板结构、Excel 样式规范、金额校验逻辑等见 [发票整理技术文档.md](发票整理技术文档.md)。

## 常见问题

| 问题 | 解决 |
|---|---|
| 金额为 0 | 扫描件/图片 PDF 无法提取，需电子版 PDF |
| 品类识别错误 | 在 `project_config.yaml` 添加 keywords 映射 |
| 手动修正被覆盖 | 修正后只用 `--generate-only`，不要重跑完整流程 |
| 新发票类型字段提取错 | 在 `templates/` 新建 YAML 模板 |
| `DUPLICATE WARNINGS` 告警 | 同一发票号出现多次，检查 JSON `_duplicate_of` 字段定位 |
| `AMOUNT MISMATCH WARNINGS` 告警 | 税前+税额 ≠ 价税合计，检查 PDF 提取是否错位 |

详见技术文档第 14 节。

## 依赖

- Python 3.7+
- [pdfplumber](https://github.com/jsvine/pdfplumber) — PDF 文本提取
- [openpyxl](https://openpyxl.readthedocs.io/) — Excel 文件生成
- [PyYAML](https://pyyaml.org/) — YAML 配置解析

## 版本

当前版本 **v2.1.0**。变更历史见技术文档第 16 节。

## 许可证

[MIT](LICENSE)
