# 市场分析自动生成

这个项目用于从数据库获取电力现货市场原始数据，并自动生成市场分析表。默认流程是“数据库取数 → 合并原始数据 → 原始数据通表检验 → 生成市场分析表 → 市场分析表通表检验 → 清理过程文件”。手动提供原始数据 Excel 仍然兼容，但不作为推荐路径。

## 目录结构

```text
.
├── .env.example
├── README.md
└── 分析表自动处理/
    ├── SKILL.md
    ├── references/
    │   ├── data_structure.md
    │   └── format_requirements.md
    └── scripts/
        ├── generate_market_analysis.py
        ├── fetch_market_disclosure_sheet.py
        ├── fetch_weather_sheet.py
        ├── fetch_rollmatch_deal_sheet.py
        ├── fetch_clear_price_sheet.py
        ├── fetch_daily_price_analysis_sheet.py
        ├── combine_database_raw_sheets.py
        ├── run_database_pipeline.py
        ├── cleanup_process_files.py
        ├── compare_database_raw_to_original.py
        ├── validate_raw_workbook.py
        ├── validate_market_analysis_workbook.py
        └── probe_database_sources.py
```

`数据表/` 是运行时输出目录，由脚本自动创建，不需要提交到 Git。

## 推荐流程

数据库连接和可调整日期范围写在 `.env` 中。`.env` 已加入 `.gitignore`，不要提交到版本库。首次使用时可从 `.env.example` 复制一份：

```bash
cp .env.example .env
```

Windows PowerShell 可使用：

```powershell
Copy-Item .env.example .env
```

安装依赖：

```bash
python3 -m pip install openpyxl pymysql
```

Windows PowerShell 如使用 Python Launcher：

```powershell
py -3 -m pip install openpyxl pymysql
```

一键执行完整自动化流程：

```bash
python3 分析表自动处理/scripts/run_database_pipeline.py
```

生成指定 D 日的分析表：

```bash
python3 分析表自动处理/scripts/run_database_pipeline.py --date 2026-06-23
```

Windows PowerShell 如使用 Python Launcher：

```powershell
py -3 分析表自动处理/scripts/run_database_pipeline.py
py -3 分析表自动处理/scripts/run_database_pipeline.py --date 2026-06-23
```

该脚本会依次完成：数据库取数 → 合并原始数据 → 第一层原始数据通表检验 → 生成市场分析表 → 第二层市场分析表通表检验 → 清理 5 个单独取数过程表。最终保留带日期后缀的合并原始数据表和市场分析表。

如需分步执行，可按下面命令操作。

1. 生成数据库过程表：

```bash
python3 分析表自动处理/scripts/fetch_market_disclosure_sheet.py
python3 分析表自动处理/scripts/fetch_weather_sheet.py
python3 分析表自动处理/scripts/fetch_rollmatch_deal_sheet.py
python3 分析表自动处理/scripts/fetch_clear_price_sheet.py
python3 分析表自动处理/scripts/fetch_daily_price_analysis_sheet.py
```

2. 合并为原始数据工作簿：

```bash
python3 分析表自动处理/scripts/combine_database_raw_sheets.py
```

合并文件会按 D 日自动添加日期后缀，例如：

```text
数据表/数据库获取_原始数据合并_6.23.xlsx
```

3. 第一层校验：自动生成原始数据表后做通表检验：

```bash
python3 分析表自动处理/scripts/validate_raw_workbook.py
```

4. 生成市场分析表：

```bash
python3 分析表自动处理/scripts/generate_market_analysis.py
```

不传参数时，脚本会自动查找最新的 `数据库获取_原始数据合并_*.xlsx`，并生成对应日期后缀的市场分析表，例如：

```text
数据表/市场分析表6.23.xlsx
```

5. 第二层校验：生成市场分析表后做通表检验：

```bash
python3 分析表自动处理/scripts/validate_market_analysis_workbook.py
```

6. 清理过程文件：

```bash
python3 分析表自动处理/scripts/cleanup_process_files.py
```

## 手动原始数据兼容路径

如需使用已有原始数据文件，文件必须是 `.xlsx`，并包含这些工作表：

- `分时市场披露`
- `天气`
- `滚搓市场成交均价`
- `出清价格`
- `分日价格分析`（用于分日分析；若缺失，生成脚本会跳过该分析表）

常见文件放在 `数据表/` 目录，例如：

```text
数据表/原始数据6.23.xlsx
```

然后直接执行生成和第二层校验：

```bash
python3 分析表自动处理/scripts/generate_market_analysis.py 数据表/原始数据6.23.xlsx 数据表/市场分析表6.23.xlsx
python3 分析表自动处理/scripts/validate_market_analysis_workbook.py 数据表/市场分析表6.23.xlsx
```

## 从数据库获取原始数据

目前已实现：

- `分时市场披露`
- `天气`
- `滚搓市场成交均价`
- `出清价格`
- `分日价格分析`

```bash
python3 分析表自动处理/scripts/fetch_market_disclosure_sheet.py
python3 分析表自动处理/scripts/fetch_weather_sheet.py
python3 分析表自动处理/scripts/fetch_rollmatch_deal_sheet.py
python3 分析表自动处理/scripts/fetch_clear_price_sheet.py
python3 分析表自动处理/scripts/fetch_daily_price_analysis_sheet.py
```

如需把数据库过程表临时合并成一个原始数据工作簿，或与既有原始文件对比：

```bash
python3 分析表自动处理/scripts/combine_database_raw_sheets.py
python3 分析表自动处理/scripts/compare_database_raw_to_original.py
```

第一层通表检验使用：

```bash
python3 分析表自动处理/scripts/validate_raw_workbook.py
```

默认输出：

```text
数据表/数据库获取_分时市场披露.xlsx
数据表/数据库获取_天气.xlsx
数据表/数据库获取_滚搓市场成交均价.xlsx
数据表/数据库获取_出清价格.xlsx
数据表/数据库获取_分日价格分析.xlsx
```

这些 `数据库获取_*` 文件是过程输出，用于临时核对或拼装原始数据，默认不作为项目保留文件。

可在 `.env` 中调整日期范围：

```text
MARKET_DISCLOSURE_DATE_RANGES=YYYY-01-01:YYYY-01-31,YYYY-04-01:D+1
WEATHER_DATE_RANGES=YYYY-01-01:YYYY-01-31,YYYY-04-01:D+5
ROLLMATCH_DATE_RANGES=YYYY-01-01:YYYY-01-31,YYYY-04-01:LATEST
CLEAR_DAYAHEAD_DATE_RANGES=YYYY-01-01:YYYY-01-31,YYYY-04-01:D
CLEAR_REALTIME_DATE_RANGES=YYYY-01-01:YYYY-01-31,YYYY-04-01:D-2
DAILY_PRICE_DATE_RANGES=YYYY-01-01:D+1
# RAW_DATA_D=YYYY-MM-DD
```

复制 `.env.example` 后，需要把 `YYYY` 替换为目标分析年份，例如分析 2026 年数据时替换为 `2026`。`RAW_DATA_D` 是可选项，未设置时默认使用运行当天作为 D 日；如需复现指定日期，可在 `.env` 中取消注释并设置为 `YYYY-MM-DD`。一键脚本也支持临时指定 D 日：

```bash
python3 分析表自动处理/scripts/run_database_pipeline.py --date 2026-06-23
```

D 日优先级为：命令行 `--date` > `.env` 中的 `RAW_DATA_D` > 运行当天。`--date` 只影响本次运行，不会修改 `.env`。`D+1`、`D+5` 会基于 D 日计算，`LATEST` 会读取对应数据库中的最新日期。分时市场披露、天气、滚搓市场成交均价、出清价格和分日价格分析可以使用不同截止日期。分时类 96 点数据会按每 4 点算术均值转换为 24 点；出清价格会按每 4 点的 `SUM(price*energy)/SUM(energy)` 转换为 24 点。

天气 sheet 使用 `db_multi_weather.weather_feature_ec_app`，筛选 `province_id=12`、`is_recent=1`，并按 `weather_name` 获取风速、光照、温度、降水。天气库中的 `00:00:00` 会映射到输出表的 `时间=1`。

滚搓市场成交均价使用 `db_trade.t_pub_rollmatch_deal_total`，筛选 `province_id=9`，注意这里和其他 sheet 的 `province_id=12` 不同。

出清价格使用 `db_ah.t_public_clear_elec_amt_price`，通过 `type=日前` 和 `type=实时` 区分两列价格。日前价格截止到 `D`，实时价格截止到 `D-2`，96 点数据先按每 4 点的 `SUM(price*energy)/SUM(energy)` 转换为 24 点。

分日价格分析复用前面各 sheet 的来源表，按 `DAILY_PRICE_DATE_RANGES` 输出日均值。日前价格先加权转换为 24 点，再对 24 点做算术平均；日前竞价空间、日前开机容量、负载率计算会先计算各基础字段日均值，再用日均值套公式，不是先算小时值再平均。

如果使用 Codex，可以直接描述需求，例如：

```text
使用skill，针对原始数据6.23，生成市场分析表6.23，放在原始数据同目录下
```

## 输出内容

生成的市场分析表会包含：

- `滚搓-实时价差分析`
- `边界&天气对比`
- `分时边界条件分析`
- `天气分析`
- `分日价格分析`
- 4 张原始数据副本：`分时市场披露`、`天气`、`滚搓市场成交均价`、`出清价格`

输出文件示例：

```text
数据表/市场分析表6.23.xlsx
```

## 主要规则

- 滚搓市场均价按 `(标的日期, 时段)` 聚合，使用 `成交量 × 加权均价` 计算加权平均。
- `滚搓-实时价差分析` 中，各指标块按自身数据源最大日期独立截断。
- `滚搓交易机会` 按日前价格最大日期截断。
- `实时价差` 按实时价格最大日期截断。
- `天气分析` 的块顺序为：温度、风速、光照、降水。
- 光照仅对均值大于 10 的时段行添加色阶。
- 日前光伏出力预测仅对均值大于 50 的时段行添加色阶。
- 降水不使用色阶，数值大于 1 的单元格直接标红。

更完整的规则见：

- `分析表自动处理/SKILL.md`
- `分析表自动处理/references/format_requirements.md`
- `分析表自动处理/references/data_structure.md`

## 两层通表检验

必须执行两层校验：

1. 原始数据通表检验：数据库过程表合并后，检查 sheet、表头、重复主键、空行和缺失值摘要。
2. 市场分析表通表检验：生成市场分析表后，检查 sheet、空表、冻结窗格和公式错误。

天气数据如果存在未来时段缺失，输出表中对应单元格会留空，这是原始数据质量提示；是否接受需结合业务日期判断。

## Windows 迁移说明

项目脚本使用 `pathlib.Path` 定位项目根目录和 `数据表/`，不依赖 macOS 绝对路径；`.env` 读取时使用 UTF-8；Excel 文件通过 `openpyxl` 生成，中文 sheet 名和列名可以正常写入 `.xlsx`。

需要注意：

- Windows 上建议使用 Python 3.11+，并安装 `openpyxl`、`pymysql`。
- `宋体` 是 Windows 常见字体，生成的 Excel 在 Windows 上通常比 macOS 更稳定；如果目标机器没有宋体，Excel 会自动字体替换，不影响数据生成。
- 命令行建议用 PowerShell，并确认终端编码支持中文路径；若遇到中文路径问题，可把项目放在英文路径目录下运行。
- `.env.example` 中的 `YYYY` 必须先替换为目标分析年份，否则日期解析会失败。
- Git 已配置 `.gitattributes`，Python/Markdown 文件保持 LF 换行；Windows 上 Python 可以正常运行 LF 文件。

## 维护说明

如果需要调整市场分析表规则，优先修改：

```text
分析表自动处理/scripts/generate_market_analysis.py
```

同时同步更新：

```text
分析表自动处理/SKILL.md
分析表自动处理/references/format_requirements.md
分析表自动处理/references/data_structure.md
```

这样脚本行为和 skill 文档会保持一致。

如果需要调整数据库取数规则，优先修改对应的 `fetch_*.py` 脚本，并同步更新本 README 和 `分析表自动处理/SKILL.md`。

## Git 上传方案

上传代码时只提交项目脚本、skill、说明文档和 `.env.example`。不要提交 `.env`、`数据表/`、缓存文件或本地过程输出。

建议步骤：

```bash
git init
git add README.md .gitignore .env.example 分析表自动处理
git status --short
git commit -m "Initial market analysis generator"
git branch -M main
git remote add origin <你的git地址>
git push -u origin main
```
