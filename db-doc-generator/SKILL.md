---
name: db-doc-generator
description: 数据库表结构文档自动生成器，支持 Oracle、MySQL、PostgreSQL、SQLite。连接数据库提取元数据，对比旧文档（如有），生成格式化的 Excel 表结构文档（每表一个 Sheet，表目录含超链接跳转，新增表/字段蓝色标注，唯一索引绿色背景）。内置 4 种 Excel 模板风格可供选择。支持变更检测和飞书在线文档定时同步（Excel 风格表格，可读性好）。当用户提到以下意图时触发：整理/生成/更新数据库表结构文档、数据库文档化、对比旧文档生成新文档、连接数据库生成表结构说明、Oracle/MySQL/PostgreSQL/SQLite 表结构文档、数据库变更检测、同步表结构到飞书。
agent_created: true
---

# 数据库表结构文档生成器

## 用途

连接 Oracle / MySQL / PostgreSQL / SQLite 数据库，提取全量表结构元数据，与旧文档（可选）对比合并业务注释，生成格式化的 Excel 表结构文档。

## 支持的数据库

| 数据库 | Python 驱动 | 默认端口 | 连接字符串格式 |
|--------|------------|---------|--------------|
| Oracle | `oracledb` | 1521 | `oracle://user/pass@host:port/service` |
| MySQL | `pymysql` | 3306 | `mysql://user/pass@host:port/dbname` |
| PostgreSQL | `psycopg2` | 5432 | `postgresql://user/pass@host:port/dbname` |
| SQLite | `sqlite3`（内置） | — | `sqlite:///path/to/file.db` |

## Excel 模板风格

内置 4 种模板，通过 `--template` 参数选择。模板以独立 JSON 文件存放在 `resources/templates/` 目录下，**新增模板只需放入一个 `.json` 文件即可，无需改代码**。

| 参数值 | 名称 | 风格特点 | 适用场景 |
|--------|------|---------|---------|
| `classic` | 经典商务蓝 | 深蓝表头(#4472C4)、浅蓝标题、浅绿信息行、浅黄描述行 | 企业内部文档、正式交付（默认） |
| `minimal` | 极简线条 | 白底灰线、无重色块、微软雅黑、灰色表头 | 现代简约风格、技术团队内部 |
| `dark` | 深灰紧凑 | 深灰表头(#212529)、紧凑列宽、9号字、白色文字 | 表数量多、需一屏看更多内容 |
| `fresh` | 清新绿白 | 绿色表头(#2E7D32)、浅绿/浅青底色、微软雅黑 | 互联网团队、轻松阅读氛围 |

```bash
# 使用极简线条模板
python scripts/generate_doc.py --conn "mysql://user/pass@host:3306/db" -o 输出.xlsx --template minimal

# 使用清新绿白模板
python scripts/generate_doc.py --conn "sqlite:///D:/data.db" -o 输出.xlsx --template fresh

# 使用深灰紧凑模板
python scripts/generate_doc.py -m meta.json -o 输出.xlsx --template dark

# 列出所有可用模板
python scripts/generate_doc.py --list-templates
```

> 不传 `--template` 时默认使用 `classic`（经典商务蓝）。

### 自定义模板

模板文件存放在 `resources/templates/` 目录，每个 `.json` 文件即一个模板。新增模板步骤：

1. 复制 `resources/templates/_example.json` 为新文件（如 `my_company.json`）
2. 修改其中的颜色、字体、列宽等配置
3. 使用 `--template my_company` 即可

**模板 JSON 字段说明：**

| 字段 | 类型 | 说明 |
|------|------|------|
| `name` | string | 模板显示名称 |
| `font_name` | string | 字体名称（宋体/微软雅黑/等线等） |
| `title_size` | int | 标题字号 |
| `title_bold` | bool | 标题是否加粗 |
| `title_color` | string | 标题字体颜色（6位HEX，不含#） |
| `title_fill` | string | 标题行背景色 |
| `info_fill` / `info_color` | string | 表信息行背景色/字体色 |
| `desc_fill` / `desc_color` | string | 描述行背景色/字体色 |
| `header_fill` / `header_color` | string | 列头背景色/字体色 |
| `header_bold` | bool | 列头是否加粗 |
| `body_size` | int | 正文字号 |
| `body_new_color` | string | 新增表/字段标注色 |
| `body_changed_color` | string | 类型变更标注色 |
| `unique_fill` | string | 唯一索引列背景色 |
| `toc_link_color` | string | 目录超链接颜色 |
| `toc_new_color` | string | 目录新增表字体色 |
| `section_fill` | string | 已有表分组标题背景色 |
| `new_section_fill` | string | 新增表分组标题背景色 |
| `section_color` | string | 分组标题字体色 |
| `border_style` | string | 边框样式（thin/medium/dotted/dashed） |
| `border_color` | string | 边框颜色 |
| `col_widths` | object | 表Sheet各列宽度 {A: 6, B: 28, ...} |
| `toc_col_widths` | object | 目录Sheet各列宽度 |
| `title_row_height` | int | 标题行高 |
| `info_row_height` | int | 信息行高 |
| `desc_row_height` | int | 描述行高 |

## 核心流程

1. **连接数据库** — 提取表、字段、主键、外键、索引、注释
2. **解析旧文档**（可选） — 读取旧的 Excel 表结构文档，提取中文名称、业务分类、自定义注释
3. **差异对比** — 识别新增表/字段、类型变更
4. **生成文档** — 输出格式化的 Excel（可选 4 种模板风格）

## 使用方法

### 有旧文档时（增量更新）

传入旧文档路径，脚本自动合并业务注释、对比差异、蓝色标注新增：

```bash
python scripts/generate_doc.py \
    --conn "oracle://user/pass@host:1521/service_name" \
    -d 旧文档.xls \
    -o 输出文档.xlsx
```

### 无旧文档时（全新生成）

**不传 `-d` 参数**，所有表正常字体输出，不做"新增"标注：

```bash
python scripts/generate_doc.py \
    --conn "mysql://user/pass@host:3306/dbname" \
    -o 输出文档.xlsx
```

### 各数据库连接示例

```bash
# Oracle
python scripts/generate_doc.py --conn "oracle://scott/tiger@192.168.1.1:1521/ORCL" -o 输出.xlsx

# MySQL
python scripts/generate_doc.py --conn "mysql://root/pass@192.168.1.1:3306/mydb" -o 输出.xlsx

# PostgreSQL
python scripts/generate_doc.py --conn "postgresql://postgres/pass@192.168.1.1:5432/mydb" -o 输出.xlsx

# SQLite
python scripts/generate_doc.py --conn "sqlite:///D:/data/myapp.db" -o 输出.xlsx
```

### 分步指定连接参数

```bash
python scripts/generate_doc.py \
    --db-type mysql -u root -p pass -H 192.168.1.1 -P 3306 -D mydb \
    -o 输出文档.xlsx
```

### 从已有 JSON 生成（跳过连库）

```bash
python scripts/generate_doc.py -m db_metadata.json -d old_data.json -o 输出.xlsx
```

### 首次生成后的增量更新

后续数据库有变更时，重新运行同一命令即可：
- 新增表自动标记为蓝色并入"未分类"
- 新增字段自动蓝色标注
- 旧文档中的业务注释始终保留

## 向用户收集信息

触发此 skill 时，需要向用户收集以下信息：

1. **数据库类型** — Oracle / MySQL / PostgreSQL / SQLite（用户通常会说明，如果不确定需要询问）
2. **数据库连接** — 支持以下格式：
   - 带类型前缀：`oracle://user/pass@host:port/service`、`mysql://...`、`postgresql://...`、`sqlite:///path`
   - 不带前缀（默认Oracle）：`user/pass@host:port/service`
   - 或分别提供：用户名、密码、主机、端口、数据库名/服务名
   - ⚠️ 密码会在本地脚本中使用，不会持久化存储
3. **旧文档路径**（可选） — 有旧文档时提供完整路径（支持 `.xls` 格式）。**无旧文档时直接跳过**，脚本会全新生成，所有表用正常字体（不标蓝色"新增"）。
4. **输出路径** — 默认为当前目录下的 `表结构文档.xlsx`
5. **模板风格**（可选） — 4 种可选：`classic`(经典商务蓝)、`minimal`(极简线条)、`dark`(深灰紧凑)、`fresh`(清新绿白)。默认 `classic`。无旧文档时建议询问用户选择哪个模板；有旧文档时默认用 `classic` 保持兼容。
6. **Schema**（仅 PostgreSQL） — 默认 `public`，如有自定义 schema 需要告知

## 环境依赖

需要 Python 环境已安装以下包：

```bash
pip install openpyxl xlrd        # 必需：Excel 读写
pip install oracledb              # Oracle
pip install pymysql               # MySQL
pip install psycopg2-binary       # PostgreSQL
# SQLite 无需额外安装（Python 内置）
```

## 文档格式说明

生成的 Excel 包含：

- **表目录 Sheet**：所有表的汇总清单，含业务模块分组、超链接跳转
  - 已有表按业务模块分组排前面
  - 新增表统一放"未分类"组
  - 分组标题行颜色随模板变化
  
- **每表一个独立 Sheet**：
  - 格式：标题行（建表索引）→ 表信息 → 描述 → 数据组成 → 列头 → 字段数据
  - 新增表/字段：模板对应的标注色（classic=深蓝#1F4E79, minimal=蓝#0D6EFD, dark=青#0DCAF0, fresh=蓝#1565C0）
  - 类型变更的字段：橙色标注类型列
  - 唯一索引列（非主键）：模板对应的浅色背景
  - 旧文档中的中文名称、注释、索引 SQL 自动合并
  - 第一行高度固定（随模板调整）

## 脚本说明

| 脚本 | 用途 |
|------|------|
| `scripts/generate_doc.py` | **主入口**：一键完成元数据提取 + Excel 文档生成 |
| `scripts/extract_metadata.py` | 单独从数据库提取元数据到 JSON（支持4种数据库） |
| `scripts/parse_old_doc.py` | 单独解析旧 Excel 文档到 JSON |
| `scripts/detect_changes.py` | 变更检测：对比当前元数据与基线，输出结构化差异报告 |
| `scripts/sync_sheet_to_feishu.py` | **飞书电子表格同步**（推荐）：每张表一个 Sheet，Excel 风格，带目录超链接 |
| `scripts/sync_doc_to_feishu.py` | 飞书在线文档同步（旧版）：以表格形式写入飞书文档 |
| `scripts/sync_to_feishu.py` | 飞书多维表格同步（旧版）：将元数据/变更同步到飞书多维表格 Base |
| `resources/templates/*.json` | Excel 模板配置文件（4种内置 + 1个示例） |

## 变更检测与飞书同步

### 变更检测（detect_changes.py）

检测数据库表结构相对于基线的变化，输出结构化差异报告。

```bash
# 连库检测（从配置文件读取连接信息）
python scripts/detect_changes.py --config sync_config.json --output diff.json

# 连库检测 + 更新基线
python scripts/detect_changes.py --conn "oracle://user/pass@host:1521/service" \
    --baseline baseline.json --output diff.json --update-baseline

# 使用已有元数据JSON（离线模式）
python scripts/detect_changes.py --metadata current.json \
    --baseline baseline.json --output diff.json --update-baseline
```

差异报告格式：
```json
{
  "sync_date": "2026-07-04T10:00:00",
  "has_changes": true,
  "summary": {
    "new_tables": 5, "deleted_tables": 0, "modified_tables": 12,
    "new_columns": 23, "deleted_columns": 2, "modified_columns": 8,
    "index_changes": 4, "comment_changes": 3
  },
  "changes": {
    "new_tables": {...},
    "deleted_tables": [...],
    "modified_tables": {...}
  }
}
```

### 飞书电子表格同步（sync_sheet_to_feishu.py）⭐ 推荐

将数据库表结构同步到飞书电子表格，**每张表一个独立 Sheet**，完全复刻 Excel 模板格式，可读性最佳。

**电子表格结构：**
- **目录 Sheet**：所有表的汇总清单，"表名称"列显示中文名（带超链接跳转到对应 Sheet），"表描述"列显示英文名，含字段数
- **每张表一个 Sheet**：
  - Sheet 标签使用**中文表名**（优先取 `table_comment`，为空时回退到英文 `table_name`）
  - 第1行：标题"数据库表结构定义"（蓝底 D9E1F2，18px 加粗居中，合并 A1:G1）
  - 第2行：表名称 + 业务模块 + 日期（绿底 E2EFDA，13px 加粗）
  - 第3行：表用途及描述标题（绿底，加粗，合并）
  - 第4行：描述文本 + 唯一索引列信息（黄底 FFF2CC，合并）
  - 第5行：旧文档日期（黄底，灰色斜体，合并）
  - 第6行：数据组成信息（灰蓝底 D6DCE4，加粗，合并）
  - 第7行：字段表头（深蓝底 4472C4，白字加粗居中）
  - 第8行起：字段数据（13px 左对齐，细边框）
  - 冻结前7行，列宽已调整

**Sheet 标题规则：**
- 优先使用 `table_comment`（中文表名/注释）
- `table_comment` 为空时回退到 `table_name`
- 自动清理非法字符（`\ / : * ? " < > | [ ]` 等）
- 重复名称自动加 `_1`、`_2` 后缀
- 超长名称自动截断到 31 字符（Excel/Feishu Sheet 名长度限制）
- 目录超链接自动指向对应中文 Sheet

**技术要点：**
- 使用 `lark-cli sheets +sheet-create` 创建 Sheet（带标题，省去重命名步骤）
- 使用 `lark-cli sheets +batch-update` 将 cells-set + merges + freeze + resize 合并为一次 API 调用
- 每张表仅需 2 次 API 调用（创建 Sheet + 批量写入）
- **多电子表格拆分**：飞书单个电子表格 Sheet 数上限约 250，脚本每 200 张表自动创建新电子表格（标题递增）
  - `+workbook-create` 返回格式：`data.spreadsheet.spreadsheet_token` 和 `data.spreadsheet.url`
  - 进度文件 `sync_progress.json` 中 `spreadsheets` 数组记录所有电子表格信息
- 支持断点续传（sync_progress.json 记录已完成表和多电子表格状态）
- 大表（>500KB payload）自动拆分为 cells-set + formatting 两步
- 目录 Sheet 使用 rich_text 超链接（`#'SheetName'!A1` 格式）实现跨 Sheet 跳转

**性能与注意事项：**
- 实测约 1613 张表需 30-40 分钟完成（每张表 2 次 lark-cli 调用，瓶颈在 Node.js 进程启动开销）
- Python subprocess 调用 lark-cli 必须使用 `shell=True`，否则 `@filepath` 参数不生效
- 后台运行时设置 `PYTHONUNBUFFERED=1` 环境变量，确保 Python 输出不被 tee 缓冲
- Windows 路径在 lark-cli `@` 参数中用相对路径更稳定

```bash
# 初始全量同步（创建新电子表格）
python scripts/sync_sheet_to_feishu.py --config sync_config.json \
    --metadata baseline_metadata.json --initial

# 断点续传（中断后继续）
python scripts/sync_sheet_to_feishu.py --config sync_config.json \
    --metadata baseline_metadata.json --resume

# 重建（创建新电子表格，覆盖旧进度）
python scripts/sync_sheet_to_feishu.py --config sync_config.json \
    --metadata current_metadata.json --rebuild

# 测试模式（仅处理前 N 张表）
python scripts/sync_sheet_to_feishu.py --config sync_config.json \
    --metadata baseline_metadata.json --initial --test 3
```

### 飞书在线文档同步（sync_doc_to_feishu.py）旧版

> 此为旧版方案，使用飞书在线文档（Docx）格式。推荐使用上方的 `sync_sheet_to_feishu.py` 电子表格方案。

### 飞书多维表格同步（sync_to_feishu.py）旧版

> 此为旧版方案，使用飞书多维表格（Base）格式。推荐使用上方的 `sync_sheet_to_feishu.py` 电子表格方案。

将数据库表结构同步到飞书多维表格，支持初始全量和增量同步。

**飞书 Base 结构（3 个数据表）：**
- **表结构总览**：每张表一行，含表名、描述、字段数、索引数、主键、状态
- **字段明细**：每个字段一行，含表名、字段名、类型、长度、可空、默认值、注释、主键、唯一索引、状态
- **变更日志**：每次变更一行，含日期、表名、变更类型、字段名、变更前后、详情

```bash
# 初始全量同步
python scripts/sync_to_feishu.py --config sync_config.json \
    --metadata baseline_metadata.json --initial

# 增量同步（基于差异报告）
python scripts/sync_to_feishu.py --config sync_config.json \
    --diff last_diff.json --incremental --update-baseline
```

### sync_config.json 配置文件

```json
{
  "database": {
    "type": "oracle",
    "connection": "oracle://user/pass@host:1521/service",
    "description": "数据库描述"
  },
  "feishu": {
    "sheet_url": "https://xxx.feishu.cn/sheets/xxx（sync_sheet_to_feishu.py 使用）",
    "doc_token": "飞书文档 Token（sync_doc_to_feishu.py 旧版使用）",
    "doc_url": "https://xxx.feishu.cn/docx/xxx",
    "base_token": "飞书 Base Token（sync_to_feishu.py 旧版使用）",
    "base_url": "https://xxx.feishu.cn/base/xxx",
    "table_ids": {
      "overview": "tblXXX",
      "columns": "tblXXX",
      "changelog": "tblXXX"
    }
  },
  "paths": {
    "baseline": "/path/to/baseline_metadata.json",
    "diff_output": "/path/to/last_diff.json",
    "current_metadata": "/path/to/current_metadata.json",
    "log_dir": "/path/to/sync_logs"
  },
  "sync_settings": {
    "template": "classic",
    "batch_size": 200,
    "max_retries": 3,
    "retry_delay_seconds": 5
  }
}
```

### 定时自动化同步

通过 WorkBuddy 自动化任务实现每天定时检测+同步：

1. **detect_changes.py** 连库提取元数据 → 对比基线 → 输出差异报告（不更新基线）
2. 如有变更 → **sync_sheet_to_feishu.py --rebuild** 创建新电子表格（每张表一个 Sheet + 目录） → 成功后更新基线
3. 如无变更 → 直接结束
4. 失败时不更新基线，下次运行自动重试

**关键设计：基线只在同步成功后才更新**，确保变更不会因同步失败而丢失。

**自动化任务配置示例（WorkBuddy automation_update）：**
- 名称：数据库表结构同步到飞书电子表格
- 频率：`FREQ=DAILY;BYHOUR=2;BYMINUTE=0`（每天凌晨 2:00）
- 工作目录：项目根目录
- Prompt 示例：运行 detect_changes.py 检测变更，如有变更则运行 sync_sheet_to_feishu.py --rebuild 创建新电子表格，成功后更新基线

### 前置依赖

飞书同步需要：
- lark-cli 已安装并登录（`lark-cli auth login --as user`）
- 飞书文档权限（docs 域授权）
- Python 环境有对应数据库驱动

## 常见问题

**Q: 数据库连不上？**
A: 检查网络、防火墙、数据库服务状态。可先单独运行 `extract_metadata.py` 测试连通性。确认 Python 驱动已安装（`pip install oracledb/pymysql/psycopg2-binary`）。

**Q: 旧文档格式不匹配？**
A: 目前仅支持标准格式（表目录 + 每表一个 Sheet，8 列结构）。如果格式不同，需要先手动调整或联系修改脚本。

**Q: 生成速度？**
A: 约 1600 张表/30 秒，主要耗时在 Excel 写入。

**Q: Sheet 标签名太长被截断？**
A: Excel Sheet 名限 31 字符。脚本会自动截断并追加表名作为后缀以避免冲突。

**Q: 连接字符串怎么写？**
A: 推荐使用带类型前缀的格式：`数据库类型://用户名/密码@主机:端口/库名`。例如 `mysql://root/123456@localhost:3306/testdb`。SQLite 用文件路径：`sqlite:///D:/data/app.db`。
