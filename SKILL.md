---
name: invoice-toolkit
version: 2.1.0
description: >-
  通用发票整理工具 — 适用于任意项目，从 PDF 电子发票提取数据，
  按标准命名规则重命名文件，生成格式化 Excel 报销单（3个Sheet）。
  支持 AI 智能识别文件名中的用途描述，日期格式自动标准化为 MM.DD。
  v2.1：发票号去重 + 金额校验告警，invoice2data 风格 YAML 模板系统，Excel 查验链接列。
dependencies:
  python: ">=3.7"
  packages: [pdfplumber, openpyxl, PyYAML]
triggers:
  - 发票整理
  - 发票汇总
  - 报销单
  - 电子发票
  - PDF发票
  - 整理发票
---

# 发票整理工具包 (invoice-toolkit) v2.1.0

## 触发机制

当用户说「发票整理」「发票汇总」「报销单」「电子发票」「PDF发票」「整理发票」中任意关键词时，Claude 应**自动执行以下工作流**，而非只告诉用户怎么操作。

## 工具路径

```
~/.agents/tools/invoice-toolkit/
  main.py                  # 统一入口
  extract.py              # PDF 提取 + 文件名解析 + 模板系统
  generate.py             # Excel 生成模块（3 Sheet）
  config_fixed.yaml       # 锁定配置（默认正则、命名模板、Excel 样式）
  config_categories.yaml  # 全局品类库（跨项目关键词→品类映射）
  templates/              # 发票类型模板（invoice2data 风格，v2.1+）
    full_electronic_general.yaml   # 数电普票/专票
    railway_ticket.yaml            # 铁路电子客票
```

> `~` 表示用户主目录。Windows 下为 `C:\Users\<你的用户名>`，macOS/Linux 下为 `/home/<你的用户名>` 或 `/Users/<你的用户名>`。

## 技术文档

完整技术文档位于本 skill 目录下：

```
~/.claude/skills/invoice-toolkit/发票整理技术文档.md
```

> ⚠️ **源文档原则**：此文件为技术文档的**唯一源**。后续更新一律先改此文件，再按需同步到具体项目目录。项目目录的副本仅作该项目本地参考，不得作为更新起点。

---

## 三种执行场景

### 场景 A：新项目（无 project_config.yaml）

1. **扫描 PDF 文件名**，提取关键词，推断可能的品类
2. **询问用户**：
   - 项目名称？（如"XX项目报销"）
   - 报销部门？（默认"办公室"）
   - **报销人？**（**必填项** — 签名栏默认留空，因此每次必须明确告知，不得擅自臆造；用户未提供时主动追问，不得跳过）
   - 品类列表？（从文件名中智能推荐）
3. **创建 `项目配置/project_config.yaml`**，写入用户确认的配置
4. **运行**：`python ~/.agents/tools/invoice-toolkit/main.py .`
5. **汇报结果**：PDF 归档数、Excel 路径、金额合计

### 场景 B：已有项目（project_config.yaml 存在）

1. 把新增 PDF 放入项目根目录（或 PDF发票/ 目录）
2. **直接运行**：`python ~/.agents/tools/invoice-toolkit/main.py .`
3. 工具自动扫描根目录+PDF发票/，增量处理

> ⚠️ **增量处理注意**：完整流程（不带 `--generate-only`）会重新提取所有 PDF 并**覆盖** `_extracted_data.json`，导致此前手动修正的 `purpose`/`remark`/`date_short`/`new_name` 丢失。如需保留手动修正，推荐：
> - 新增发票：先备份 JSON，跑完整流程后合并手动修正项，再 `--generate-only`
> - 仅调整用途：直接用**场景 C**，避免完整重跑

### 场景 C：AI 智能用途提取（仅重生成 Excel）

当审批单中的「用途」列是自动生成的 `MM.DD-品类名`（fallback）或为空，需要更精准的业务描述时，使用 AI 增强：

1. Claude 读取 `项目配置/_extracted_data.json`，查看每张发票的 `original_name`、`category`、`item_label`、`seller`
2. Claude 用语义理解分析每个原始文件名（或上下文字段），提取其中的业务用途描述：
   - 识别核心活动/事件（如「行业会议」「团建活动」「XX项目」）
   - 识别具体物品或服务（如「席卡」「加油」「工作证」）
   - 组合为简洁中文短语（如「行业会议14张席卡」「公司用车加油发票」）
3. Claude 将 `purpose` 字段更新为完整 `MM.DD-用途内容` 格式写入 JSON（**包含日期前缀**，日期取自 `date_short`）
4. 运行 `python ~/.agents/tools/invoice-toolkit/main.py . --generate-only` 重新生成 Excel
5. 原有 PDF 和提取数据不变，仅 Excel 中的用途描述更精准

> **何时触发场景 C**：用户说「帮我优化下用途列」「用途不太对，帮我重新识别下」等场景。
>
> **标准命名文件处理**：如 `01-260507-加油-95号车用汽油-300.00元.pdf` 这类已重命名文件，`purpose` 字段为空，AI 需结合 `item_label`/`seller`/`category` 推断用途，并写入 `MM.DD-用途内容` 完整格式（如 `05.07-公司用车加油发票`）。

---

## AI 用途提取指南

### 从文件名提取用途的规则

原始文件名结构通常为：`日期 活动名称/项目名称 物品名称 -金额元.pdf`

**提取优先级：**
1. 项目/活动名称（如「XX项目」「行业会议」）— 帮助报销人定位业务
2. 具体物品/服务（如「定制马甲」「席卡」「加油」）— 说明报销内容
3. 组合格式：`项目名称 + 物品/服务`

**示例：**

| 原始文件名 | AI 提取的用途 |
|---|---|
| `26.04.29 XX项目定制马甲-310元.pdf` | `04.29-XX项目定制马甲` |
| `06.13 行业会议14张席卡 -56元.pdf` | `06.13-行业会议14张席卡` |
| `260530 公司用车加油发票300元.pdf` | `05.30-公司用车加油发票` |
| `26.06.02 制作物料塑料铅封50元.pdf` | `06.02-制作物料塑料铅封` |

**注意事项：**
- 日期前缀（`MM.DD` 部分）由 extract.py 自动处理，Claude 只需关注用途内容
- 标准命名文件（如 `01-260507-加油-95号车用汽油-300.00元.pdf`）没有原始用途信息，Claude 可根据 `item_label`、`seller`、`category` 推断
- 同批次多张发票用途应保持描述风格一致

---

## 日期格式规范

原始 PDF 文件名开头的日期支持以下格式，**全部自动标准化为 `MM.DD`**（月日两位零填充，点分隔）：

| 格式 | 示例 | 识别为 |
|---|---|---|
| `YYYY.MM.DD` | `2026.06.13` | `06.13` |
| `YY.MM.DD` | `26.06.13` | `06.13` |
| `YYYY-MM-DD` | `2026-06-13` | `06.13` |
| `YY-MM-DD` | `26-06-13` | `06.13` |
| `YYMMDD` | `260613` | `06.13` |
| `MMDD` | `0613` | `06.13` |
| `MM.DD` | `06.13` | `06.13` |
| `M.D` | `6.13` | `06.13` |
| `MM-DD` | `06-13` | `06.13` |
| `M-D` | `6-13` | `06.13` |

> 文件名中的日期是**付款日期/业务发生日**，可能不同于发票上的开票日期。

---

## 用途格式标准

审批单「用途」列统一格式：

```
MM.DD-用途内容
```

- 月日两位零填充，以 `.` 分隔
- 日期与用途内容以 `-` 连接
- 示例：`06.11-行业会议席卡`、`05.23-公司用车加油发票`

---

## 项目目录结构

```
项目目录/
├── *.pdf                  ← 原始 PDF 放这里（处理后移入 PDF发票/）
├── PDF发票/               ← 标准化命名的 PDF
├── 项目配置/
│   ├── project_config.yaml
│   └── _extracted_data.json
└── Excel汇总/
    └── YYMMDD-YYMMDD发票汇总.xlsx   ← 自动按日期范围命名
```

---

## project_config.yaml 模板

```yaml
project:
  name: "项目名称"
  department: "办公室"
  reimburser: "报销人姓名"

paths:
  pdf_dir: "./PDF发票"

categories:
  display_order:
    - 品类1
    - 品类2
  keywords:
    文件名中的词: 品类名
```

- `display_order` — 决定品类在报表中的排列顺序和编号（`01`、`02`…）
- `keywords` — 文件名中的词与品类名不一致时才需要（如 `红双喜: 乒乓球`）
- `reimburser` — 写入费用报销审批单签名栏。**默认空字符串**（签名栏留空），因此每次整理发票时必须向用户确认报销人姓名；用户未明确告知时主动追问，不得擅自填入或留空生成 Excel

---

## 标准命名规则

```
{cat_no}-{date_short}-{category}-{route}-{passenger}-{item}-{total:.2f}元.pdf
```

| 占位符 | 示例 | 说明 |
|---|---|---|
| `cat_no` | `01` | 品类序号 |
| `date_short` | `260615` | 文件名日期 YYMMDD（付款日期） |
| `category` | `制作物料` | 标准品类名 |
| `route` | `A站→B站` | 高铁票路线，普通发票为空 |
| `passenger` | `张三` | 高铁票乘客，普通发票为空 |
| `item` | `席卡-图文制作项` | 来源标签+商品名 |
| `total` | `56.00` | 价税合计 |

示例：
- `01-260507-加油-95号车用汽油-300.00元.pdf`
- `03-260429-高铁票-A站→B站-张三-533.00元.pdf`
- `04-260512-制作物料-标识牌铭牌-180.00元.pdf`

---

## Excel 输出（3 Sheet）

| Sheet | 内容 | 行逻辑 |
|---|---|---|
| 费用报销审批单 | 用途、金额、备注、发票文件名 | **一张发票一行**，便于逐张核对 |
| 逐张明细 | 完整提取字段 + 用途/备注 | 每张发票一行，含合计行 |
| 按品类汇总 | 按品类聚合统计 | 每品类一行，含总计行 |

审批单底部含中文大写金额和签名栏，配色为深蓝白金风（微软雅黑、`#1E3A5F` 深蓝底白字表头）。

---

## 全局品类库

工具包自带 `config_categories.yaml`，内置跨项目通用映射（关键词→品类）。常见品类：

| 品类 | 典型关键词 |
|---|---|
| 加油 | 加油、汽油、柴油、充电 |
| 服装 | 马甲、T恤、衬衫、工作服、制服、帽子、手套 |
| 高铁票 | 高铁票、火车票、动车；另含常见站点城市名（北京、南京、上海、苏州、杭州、广州、深圳、武汉、成都、重庆、天津、西安） |
| 制作物料 | 封条、标识牌、铭牌、标牌、展板、横幅、条幅、海报、易拉宝、宣传册、名片、工作证、胸牌、旗帜、锦旗、奖牌、奖杯、证书、门牌、宣传单、折页、喷绘、写真、KT板、PVC板、亚克力 |
| 办公用品 | 文具、打印纸、硒鼓、墨盒、笔记本、笔、文件夹、档案盒 |
| 运动用球 | 乒乓球、羽毛球、篮球、足球、排球、网球 |
| 球类器材 | 乒乓球拍、羽毛球拍、网球拍、球网、乒乓球台 |
| 厨房家电 | 烧水壶、电炖锅、电煮锅、电水壶、电饭煲、微波炉、烤箱、豆浆机、榨汁机 |
| 衡器 | 体重秤、电子秤、体脂秤、厨房秤 |
| 保健电器 | 按摩仪、按摩器、足浴盆、理疗仪 |
| 食品饮料 | 食品、饮料、水、水果、糕点、茶叶、零食、矿泉水 |
| 住宿 | 住宿、酒店、宾馆、民宿 |
| 交通 | 出租车、打车、滴滴、地铁、公交、网约车 |

> 完整最新列表见 `~/.agents/tools/invoice-toolkit/config_categories.yaml`。项目级 `project_config.yaml` 的 `keywords` 优先级高于全局。

---

## CLI 参数速查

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

常用组合：
```bash
python main.py .                                    # 完整处理
python main.py . --generate-only                    # 仅重生成 Excel（手动改 JSON 后）
python main.py . --extract-only --no-rename         # 仅提取 JSON，不重命名
python main.py . --dry-run                          # 预览不写文件
python main.py . --name "项目" --categories "品类1,品类2"  # 无配置直接跑
python main.py . --generate-only --dry-run          # 预览从 JSON 生成结果
```

> ⚠️ **报销人不在 CLI 参数中**：`reimburser` 只能通过 `project_config.yaml` 设置，无 `--reimburser` 参数。每次新项目必须在询问用户后写入 yaml。

---

## 常见问题排查

| 问题 | 原因 | 解决 |
|---|---|---|
| 品类识别错误 | 文件名中无匹配关键词 | 在 project_config.yaml 添加 keywords |
| 用途是 `MM.DD-品类名` 但不够具体 | 文件名无日期前缀 | 使用**场景 C**让 AI 智能提取 |
| 商品名被截断/泛化 | PDF 商品名是「图文制作」等 | 从原始文件名提取 source_label 拼接 |
| 金额为 0 | 扫描件/图片 PDF | 无法提取文字，需电子版 PDF |
| 文件被占用报错 | PDF 阅读器打开中 | 关闭文件后重跑 |
| 行高不够/发票号被截断 | 内容多于一屏 | 行高已按内容自动计算，上限 220px |
| 同名文件冲突 | 相同内容不同号码 | 自动追加 `-2`、`-3` 后缀 |
| 手动修正被覆盖 | 重跑完整流程覆盖 JSON | 修正后只用 `--generate-only` |
| `DUPLICATE WARNINGS` 告警 | 同一发票号出现多次 | 检查 JSON `_duplicate_of` 字段定位重复文件，按需删除 |
| `AMOUNT MISMATCH WARNINGS` 告警 | 税前+税额 ≠ 价税合计 | 检查 PDF 提取是否错位（表格列偏移），手动修正 JSON 后 `--generate-only` |
| 新发票类型字段提取错 | 无对应模板，回退到通用正则 | 在 `templates/` 新建 YAML 模板，填 `issuer_keywords` 和 `fields` |

---

## 依赖

- Python 3.7+
- pdfplumber、openpyxl、PyYAML

安装：`pip install pdfplumber openpyxl PyYAML`
