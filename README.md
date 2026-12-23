# Excel 列提取工具（excel-column-extractor）

[![Tests](https://github.com/15268527087/Excel-/actions/workflows/tests.yml/badge.svg)](https://github.com/15268527087/Excel-/actions/workflows/tests.yml)
[![Release](https://img.shields.io/github/v/release/15268527087/Excel-)](https://github.com/15268527087/Excel-/releases)
[![License: MIT](https://img.shields.io/badge/license-MIT-blue.svg)](<LICENSE>)

> **当前状态**：v0.3.0 已实现，112 项自动化测试通过。  
> **实现环境**：Python 3.12.14 / Python 3.12.16（Conda）/ 3.14.6；`openpyxl 3.1.5`、`python-calamine 0.11.0`、`pyxlsb 1.0.10`、`odfpy 1.4.1`、`xlwt 1.3.0`。  
> **项目定位**：离线完成 Excel/CSV 列提取，支持命令行和 tkinter 图形界面；源文件只读。

v0.3.0 新增：

- 输入支持 `.xlsm`、`.xlsb`、`.ods`；
- 支持自动寻找表头、多行表头和合并表头，并由用户选择是否启用；
- 输出新增 `.xls`、`.ods`；
- 支持多工作表合并/拆分切换；
- 支持 CSV 输入/输出编码、分隔符覆盖和固定宽度 TXT；
- 支持保留单元格样式、列宽、行高和公式文本；
- GUI 支持自定义输出文件名、按工作表分别选择列、表头选项和高级选项；
- 增加批量性能基准脚本；
- 增加 Conda 环境安装方式，依赖全部来自 conda-forge。

## 1. 功能概览

- 输入：`.xlsx`、`.xlsm`、`.xlsb`、`.xls`、`.ods`、`.csv`。
- 输出：`.xlsx`、`.xls`、`.ods`、`.csv`、`.txt`。
- 默认提取所有表头非空的列；支持按列名或 `#N` 列号提取。
- 支持自动检测表头、指定多行表头、填充合并表头。
- `--all-sheets` 配合 `--sheet-output` 可合并为一个文件或拆分为每表一个文件。
- 图形界面支持文件选择、工作表多选、按表设置列、格式/模式选择、后台提取和日志。
- 源文件只读；默认拒绝覆盖已有输出，`--force` 才允许覆盖。
- 中文路径、中文表头、中文工作表名可用。

## 2. 安装

要求：

- Python 3.11 或更高版本（`python-calamine 0.11` 要求 Python 3.11+）；
- `openpyxl`、`python-calamine`、`pyxlsb`、`odfpy`、`xlwt`；
- 图形界面需要 `tkinter`（Windows 自带 Python 通常已包含；部分 Linux 发行版需要安装系统包）。

### 2.1 方式一：使用 venv

在项目根目录打开 PowerShell：

```powershell
python -m venv .venv
.\.venv\Scripts\Activate.ps1
python -m pip install -e .
excel-extract --help
excel-extract-gui
```

如果 PowerShell 阻止执行激活脚本，可以直接调用虚拟环境中的可执行文件：

```powershell
.\.venv\Scripts\python.exe -m pip install -e .
.\.venv\Scripts\excel-extract.exe --help
.\.venv\Scripts\excel-extract-gui.exe
```

只安装依赖、不注册命令行入口时：

```powershell
python -m pip install -r requirements.txt
$env:PYTHONPATH = "src"
python -m excel_column_extractor --help
python -m excel_column_extractor.gui
```

### 2.2 方式二：使用 Conda

项目提供 [environment.yml](<environment.yml>)，全部运行时依赖都来自 conda-forge。已使用 Conda 26.5.3 + Python 3.12.16 实际创建环境、安装并验证。

在项目根目录打开 PowerShell：

```powershell
# 创建独立环境（依赖由 conda-forge 安装）
conda env create -f environment.yml --solver=classic

# 激活环境
conda activate excel-extract

# 依赖已经安装，这里只安装本项目本身
python -m pip install -e . --no-deps --no-build-isolation
```

如果当前 conda 的默认求解器（libmamba）报 `PackagesNotFoundError: python-calamine`，请保留 `--solver=classic`；本机 Conda 26.5.3 的 libmamba 曾错误报告该包不可用，而 classic 求解器可以正常解析。

不想使用 [environment.yml](<environment.yml>) 时，也可以手动创建等价环境：

```powershell
conda create -n excel-extract --solver=classic -c conda-forge --override-channels `
  python=3.12 openpyxl=3.1.5 python-calamine=0.11.0 pyxlsb=1.0.10 `
  odfpy=1.4.1 xlwt=1.3.0 pip setuptools tk -y
conda activate excel-extract
python -m pip install -e . --no-deps --no-build-isolation
```

说明：

- `environment.yml` 已包含 `tk`，图形界面所需 `tkinter` 随 Conda Python 提供。
- 如果 `conda activate` 提示尚未初始化，可先执行 `conda init powershell` 并重新打开 PowerShell；或者不使用激活，直接使用 `conda run -n excel-extract excel-extract --help`。
- 非交互式运行/验证：

```powershell
conda run -n excel-extract python -m unittest discover -s tests -t .
conda run -n excel-extract excel-extract --version
conda run -n excel-extract excel-extract-gui
```

- 删除环境：`conda env remove -n excel-extract -y`。
- Conda 环境的实际验证结果见下文“环境验证记录”。

> 如果当前 Python 尚未安装项目依赖，直接运行可能提示 `No module named 'openpyxl'` 或 `No module named 'python_calamine'`；请先执行上面的任一安装步骤。已在 venv 和 Conda 环境中验证实际安装、命令入口和 GUI 入口。

### 2.3 依赖说明

| 依赖 | 用途 |
| --- | --- |
| `openpyxl` | 输出 `.xlsx`、读取/写入样式和公式 |
| `python-calamine` | 读取 `.xlsx`、`.xlsm`、`.xlsb`、`.xls`、`.ods` |
| `pyxlsb` | 补充提取 `.xlsb` 合并单元格信息 |
| `odfpy` | 提取 ODS 合并单元格信息、写出 `.ods` |
| `xlwt` | 写出旧版 `.xls` |

v0.3.0 已不再依赖 `xlrd`；`.xls` 改由 `python-calamine` 读取。

### 2.4 环境验证记录

| 环境 | 结果 |
| --- | --- |
| Python 3.12.14 + 上述依赖 | 112 项自动化测试通过 |
| Conda 26.5.3 + Python 3.12.16（依赖全部来自 conda-forge） | 112 项自动化测试通过 |
| Python 3.14.6 + 上述依赖 | 112 项自动化测试通过 |
| 源码语法编译（`compileall`） | 通过 |
| tkinter 窗口创建和后台提取测试 | 通过 |
| Conda 环境真实业务文件提取（自动表头、样式/公式保留） | 通过 |

## 3. 命令行使用

### 3.1 常用示例

```powershell
# 默认：提取所有表头非空的列，输出 xlsx
excel-extract 员工表.xlsx

# 按列名提取
excel-extract 员工表.xlsx --columns 姓名 部门 --output 结果.xlsx

# 列名和列号混用
excel-extract 员工表.xlsx --columns 姓名 '#3' --output 结果.xlsx

# 自动寻找表头，并只导出 CSV
excel-extract 员工表.xlsx --auto-header --format csv --output 结果.csv

# 两行合并表头：自动定位、展平列名并填充合并单元格
excel-extract 合并表头.xlsx --auto-header --header-rows 2 --fill-merged-headers --output 结果.xlsx

# 手动指定表头行和多行表头
excel-extract 多行表头.xlsx --header-row 2 --header-rows 3 --fill-merged-headers

# 读取 xlsm / xlsb / ods
excel-extract 旧工作簿.xlsb --auto-header --header-rows 2 --fill-merged-headers --list-columns
excel-extract 带宏.xlsm --sheet 汇总 --output 结果.xlsx
excel-extract 数据.ods --sheet 员工 --output 结果.xlsx

# 表格类格式默认合并多工作表；按工作表拆分
excel-extract 多表.xlsx --all-sheets --format xlsx --output 汇总结果.xlsx
excel-extract 多表.xlsx --all-sheets --sheet-output separate --format xlsx --output 导出目录

# CSV/TXT 多工作表：默认拆分；合并时增加“工作表”来源列
excel-extract 多表.xlsx --all-sheets --format csv --output 导出目录
excel-extract 多表.xlsx --all-sheets --sheet-output merge --format csv --output 合并.csv

# 包含隐藏工作表
excel-extract 多表.xlsx --all-sheets --include-hidden --format xlsx --output 全部.xlsx

# 导出旧版 xls 或 ODS
excel-extract 员工表.xlsx --format xls --output 结果.xls
excel-extract 员工表.xlsx --format ods --output 结果.ods

# CSV/TXT 编码、分隔符和固定宽度
excel-extract 员工表.xlsx --format csv --output-encoding gb18030 --output-delimiter semicolon
excel-extract 员工表.xlsx --format txt --fixed-width --output 结果.txt
excel-extract 数据.csv --csv-encoding cp1252 --csv-delimiter pipe --output 结果.xlsx

# 保留单元格样式和公式文本
excel-extract 样式表.xlsx --preserve-styles --keep-formulas --output 结果.xlsx

# 覆盖已有结果
excel-extract 员工表.xlsx --output 结果.xlsx --force
```

在 Windows PowerShell 中，`#` 开头的参数必须加引号；上文的 `'#3'` 可以直接复制使用。

### 3.2 参数说明

| 参数 | 必填 | 说明 |
| --- | --- | --- |
| `input` | 是 | 输入的 `.xlsx`、`.xlsm`、`.xlsb`、`.xls`、`.ods` 或 `.csv` |
| `-c` / `--columns` | 否 | 列名或 `#N` 列号；省略时提取所有具名列 |
| `-s` / `--sheet` | 否 | 工作表名称，不区分大小写 |
| `--sheet-index` | 否 | 从 1 开始的工作表序号 |
| `--all-sheets` | 否 | 处理所有可见工作表 |
| `--include-hidden` | 否 | 与 `--all-sheets` 配合处理隐藏工作表 |
| `-r` / `--header-row` | 否 | 表头起始行号，默认 1；与 `--auto-header` 互斥 |
| `--auto-header` | 否 | 自动寻找表头起始行（启发式） |
| `--header-rows` | 否 | 表头占用行数，默认 1 |
| `--fill-merged-headers` | 否 | 将合并表头内容填充到覆盖的列 |
| `--header-separator` | 否 | 多行表头拼接分隔符，默认 `" / "` |
| `-f` / `--format` | 否 | 输出格式：`xlsx`、`xls`、`ods`、`csv`、`txt` |
| `--sheet-output` | 否 | 多工作表输出方式：`auto`、`merge`、`separate` |
| `-o` / `--output` | 否 | 输出文件或拆分时的输出目录 |
| `--csv-encoding` | 否 | CSV 输入编码；默认自动识别 |
| `--csv-delimiter` | 否 | CSV 输入分隔符：auto/comma/semicolon/tab/pipe 或单字符 |
| `--output-encoding` | 否 | CSV/TXT 输出编码，默认 `utf-8-sig` |
| `--output-delimiter` | 否 | CSV/TXT 输出分隔符 |
| `--fixed-width` | 否 | TXT 使用固定宽度列对齐 |
| `--preserve-styles` | 否 | 保留单元格样式、列宽和行高 |
| `--keep-formulas` | 否 | 保留公式文本，而不是公式缓存结果 |
| `--list-columns` | 否 | 查看列号和列名，不生成文件 |
| `--force` | 否 | 覆盖已有输出文件 |
| `--version` / `--help` | 否 | 版本和帮助 |

`--columns` 会把后面直到下一个选项之前的连续参数都当作列选择器。`--list-columns` 不能与 `--columns`、`--output`、`--force` 或 `--format` 同时使用。

### 3.3 输出格式与默认路径

- 没有指定 `--format` 和 `--output`：默认输出 `.xlsx`。
- 只指定 `--output`：按 `.xlsx`、`.xls`、`.ods`、`.csv`、`.txt` 后缀推断。
- `--format` 与输出后缀不一致时会报错。
- 未指定 `--output` 时写入源文件同目录。
- `.xlsm` 和 `.xlsb` 目前只作为输入格式，不支持导出。
- `.xlsm` 的 VBA 宏不会被执行，也不会在新输出中保留；`.xlsb` 只读提取数据。
- `.xls` 写出受旧格式限制：最多 65536 行、256 列。
- 输出路径不能与源文件相同；目标已存在时必须加 `--force`。

### 3.4 多工作表合并/拆分

`--sheet-output`：

- `auto`（默认）：表格类格式 `xlsx`、`xls`、`ods` 合并成一个工作簿；`csv`、`txt` 每个工作表输出一个文件。
- `merge`：所有成功的工作表写入一个文件。
  - `xlsx` / `xls` / `ods`：一个工作簿，保留各工作表。
  - `csv` / `txt`：合并为一个文本文件，自动在第一列增加来源工作表列，默认名为“工作表”；如果所选表头已使用该名称，会自动改用其他不冲突的名称。要求所有成功工作表的所选表头一致。
- `separate`：每个成功的工作表输出一个独立文件；多文件时 `--output` 必须是目录。

批量输出时：

- 单表仍按单文件处理。
- 没有非空表头的空表默认跳过；显式列选择缺失或歧义时该表失败。
- 部分失败时成功输出仍会保留，退出码为 1。
- 拆分文件名通常为 `<输入文件名>_<工作表名>_columns.<扩展名>`；工作表名中的非法字符会替换，重名追加序号。
- 目标已存在且未加 `--force` 时，批次不会写出任何结果。
- 表格工作簿输出（xlsx/xls/ods）合并时不需要额外的来源列；CSV/TXT 合并时才增加。

### 3.5 表头规则

- 默认：第 1 行是单行表头。
- `--auto-header`：在前 30 行中按启发式规则寻找表头，结合 `--header-rows` 判断多行表头。
- 自动检测是启发式的；如果标题行、说明行或数据恰好相似，请改用 `--header-row` 精确指定。
- 自动评分会综合非空覆盖、字符串/数值比例、唯一性、长文本惩罚和候选块内的合并结构；它不会把含大段问答文本或数值序号的数据行优先当作表头。
- `--header-rows N`：从表头起始行开始连续使用 N 行。
- `--fill-merged-headers`：把合并单元格的值填充到其覆盖的其他表头单元格；不启用时，只有左上角单元格有值。
- 多行表头会按 `--header-separator` 拼接为单行列名，例如 `基本信息 / 姓名`。
- 同一列在连续表头行中重复的值只保留一次。
- 不支持自动清理空表头列；空表头列可以用 `#N` 指定，但默认不会包含。

## 4. 图形界面

![图形界面](<docs/gui.png>)

安装后运行：

```powershell
excel-extract-gui
```

或：

```powershell
python -m excel_column_extractor.gui
```

Windows 用户也可以直接双击项目根目录的 [start_gui.bat](<start_gui.bat>)。启动器会依次尝试：

1. 项目 `.venv`；
2. 名为 `excel-extract` 的 Conda 环境；
3. 当前 `PATH` 中的 `pythonw` 或 `python`。

可用以下命令检查会使用哪个 Python（不打开窗口）：

```powershell
start_gui.bat --check
```

也可以通过环境变量 `EXCEL_EXTRACT_GUI_PYTHON` 指定 Python 路径。

主要操作：

1. 选择 `.xlsx`、`.xlsm`、`.xlsb`、`.xls`、`.ods` 或 `.csv`。
2. 多选工作表；勾选“包含隐藏工作表”可显示隐藏表。
3. 在列列表中勾选需要提取的列；不选列时提取全部具名列。
4. 可选择自动检测表头、指定表头行数、是否填充合并表头。
5. 选择输出格式、多表输出方式、输出目录和可选输出文件名。
6. 使用“按工作表设置列...”为某张表单独指定列；单独设置优先于主界面的共用列。
7. 使用“高级选项...”设置 CSV 编码/分隔符、输出编码/分隔符、固定宽度 TXT、保留样式、保留公式和表头分隔符。
8. 点击“开始提取”；后台线程执行，日志区显示每张表的结果和输出路径。

说明：

- 输出文件名在“生成一个文件”模式下可用；多表拆分模式下会自动禁用，使用默认的逐表文件名。
- 单独按表设置列时使用列号（`#N`）记录，不受列名重复影响。
- 多工作表共用列选择时按列名应用；若各表表头不一致，缺失列会导致相应工作表失败。
- 高级选项中的样式/公式保留仅适用于 `.xlsx`/`.xlsm` 输入和 `.xlsx` 输出。

## 5. 输入格式

| 格式 | 读取方式 | 行为 |
| --- | --- | --- |
| `.xlsx` | `python-calamine` | 读取值和隐藏状态；标题、日期、布尔、数字按值处理 |
| `.xlsm` | `python-calamine` | 与 `.xlsx` 相同；不执行宏，输出时不会保留 VBA |
| `.xlsb` | `python-calamine` + `pyxlsb` | 读取值、隐藏状态和合并区域；不导出 `.xlsb` |
| `.xls` | `python-calamine` | 读取旧版 BIFF 文件；日期/布尔/数字按值处理 |
| `.ods` | `python-calamine` + ODS XML 元数据 | 读取值、隐藏状态和合并区域；可导出 `.ods` |
| `.csv` | 标准库 `csv` | 自动识别常见编码和分隔符；所有值按文本读取 |

补充规则：

- `.xlsx` / `.xlsm` / `.xlsb` / `.xls` / `.ods` 的公式读取缓存结果；不重算公式。
- 日期统一转换为 `datetime`；整数型数值转换为 `int`。
- 隐藏行和隐藏列不会自动排除。
- `.xlsm` 中的 VBA 宏不会执行；`.xlsb` 中的 VBA/宏工作表不参与数据提取。
- 加密、密码保护的文件不支持。
- CSV 默认自动识别 UTF-8/UTF-8 BOM/GB18030/UTF-16 BOM，以及逗号、分号、制表符、`|`；可用 `--csv-encoding`、`--csv-delimiter` 覆盖。
- CSV 没有类型信息，数字和日期等会以文本保存。

## 6. 输出格式

| 格式 | 说明 |
| --- | --- |
| `.xlsx` | openpyxl 输出；不保留样式时只写值，保留样式时复制单元格样式/列宽/行高 |
| `.xls` | xlwt 输出；旧格式，最多 65536 行、256 列；保留日期和布尔值 |
| `.ods` | odfpy 输出；支持多个工作表；样式不保留 |
| `.csv` | UTF-8 BOM（可改编码），默认逗号，按 CSV 规则加引号 |
| `.txt` | 默认制表符分隔；`--fixed-width` 时为固定宽度对齐文本 |

- CSV/TXT 的编码和分隔符可覆盖；`--output-delimiter` 支持 `comma`、`semicolon`、`tab`、`pipe` 或单字符。
- `--fixed-width` 仅适用于 TXT；制表符/换行会以 `\t`/`\n` 可见转义，中文按显示宽度对齐。
- 日期、数字、布尔值导出为文本时使用 Python 字符串形式（例如 `2024-01-02 03:04:05`、`True`）。
- 输出先写同目录临时文件，完整写入后才替换目标。
- 源文件始终只读。

### 6.1 保留样式和公式

`--preserve-styles`、`--keep-formulas` 是专用 xlsx 写出模式：

- 仅支持 `.xlsx` / `.xlsm` 输入、`.xlsx` 输出；其他组合会报错。
- 会容忍源工作簿中常见的空 `<fill/>` 等非标准样式节点（在工作副本上修正，不修改源文件）；仍无法解析的样式表会给出明确错误，此时可改用普通只读提取。
- 保留字体、填充、边框、对齐、数字格式、保护、列宽和行高。
- `--keep-formulas` 保留公式文本，不重新计算；列被重排或删除后，公式引用可能需要用户在 Excel 中修正。
- 多行表头会展平为一行；样式从表头块的最后一行单元格复制。
- 不保留图片、图表、批注、超链接、条件格式、数据验证、合并区域和宏；`.xlsm` 宏不会写入新文件。
- 如果不开启样式模式，输出仍是只含值的轻量工作簿。

## 7. 测试与性能

运行全部测试：

```powershell
python -m unittest discover -s tests -t . -v
```

112 项测试覆盖：

- 列选择、自动表头、纵向合并表头与长文本数据行区分、多行/合并表头、标题行跳过；
- `.xlsx` 单表、空行、隐藏行列、公式缓存；
- `.xlsm` / `.xlsb` / `.xls` / `.ods` 输入及隐藏表、合并区域；
- `.csv` 编码/分隔符识别与覆盖；
- `.xlsx`、`.xls`、`.ods`、`.csv`、`.txt` 输出；
- 输出编码/分隔符、固定宽度 TXT；
- 多工作表合并/拆分、CSV/TXT 来源列合并；
- 样式/公式保留模式、空 `<fill/>` 样式节点兼容；
- GUI 加载、表头选项、按表列选择、自定义输出名、后台提取。

### 7.1 基准测试

脚本位于 [scripts/benchmark.py](<scripts/benchmark.py>)。在本机 Python 3.12 环境中的代表性结果：

| 场景 | 生成输入 | 提取输出 |
| --- | --- | --- |
| 100,000 行 × 20 列，1 个 xlsx 文件 | 24.44 秒 | 4.43 秒 |
| 20,000 行 × 10 列，2 个 xlsx 文件 | 约 5.2 秒 | 合计 0.96 秒 |

以上耗时依赖磁盘、CPU 和单元格内容类型，仅作量级参考。读取侧采用 `python-calamine`，输出侧采用写只读 `openpyxl`，以降低大表格的读取和写入开销。

运行示例：

```powershell
python scripts/benchmark.py --files 1 --rows 100000 --columns 20 --format csv
```

测试和基准工作簿均由本机生成，未使用 Microsoft Excel 图形界面进行人工视觉验收；仍建议用一份真实业务文件做最终验收。开发期间另用一份约 58MB 的真实业务工作簿做过只读回归：其 4 个工作表的自动表头起始行均定位到第 1 行，首个工作表的两行合并表头成功提取 105 行数据，样式模式也能处理其中的非标准空 `<fill/>` 节点。该文件未提交到仓库，未纳入测试夹具，也未修改。

### 7.2 持续集成

仓库包含 [.github/workflows/tests.yml](<.github/workflows/tests.yml>)，在以下时机自动运行：

- push 到 `main`；
- 推送 `v*` 标签；
- Pull Request；
- GitHub Actions 页面手动触发（`workflow_dispatch`）。

测试矩阵为 Windows / Ubuntu × Python 3.11 / 3.12 / 3.14。每份任务执行：

1. 检出代码；
2. 安装对应 Python 和依赖；
3. `python -m pip check`；
4. `python -m unittest discover -s tests -t . -v`；
5. `python -m compileall -q src tests`；
6. Windows 下运行 `start_gui.bat --check` 验证启动器。

Linux 无图形环境或缺少 `tkinter` 时，GUI 冒烟测试会自动跳过；其余测试仍执行。

## 8. 项目结构

```text
.
├── README.md
├── pyproject.toml
├── requirements.txt
├── environment.yml              Conda 环境和 conda-forge 依赖
├── LICENSE                      MIT 许可证
├── start_gui.bat                Windows 图形界面启动器
├── .gitignore
├── .gitattributes
├── .github/
│   └── workflows/
│       └── tests.yml            GitHub Actions 测试矩阵
├── docs/
│   └── gui.png                  图形界面截图
├── scripts/
│   └── benchmark.py             批量性能基准
├── src/
│   └── excel_column_extractor/
│       ├── __init__.py          版本号
│       ├── __main__.py          python -m 入口
│       ├── cli.py               命令行参数、格式推断、结果输出
│       ├── gui.py               tkinter 图形界面
│       ├── errors.py            面向用户的错误类型
│       ├── sources.py           xlsx/xlsm/xlsb/xls/ods/csv 输入适配
│       ├── header.py            自动表头、多行/合并表头展平
│       ├── extractor.py         列选择规则、行过滤
│       ├── output.py            xlsx/xls/ods/csv/txt 实际写入
│       ├── rich_output.py       保留样式/公式的 xlsx 写出
│       └── service.py           批量计划、路径、临时文件、合并/拆分
└── tests/
    ├── helpers.py               测试用工作簿、CSV、公式缓存和读取辅助
    ├── test_columns.py          列规则单元测试
    ├── test_extraction.py       xlsx 单表端到端测试
    ├── test_formats.py          CSV 输入/输出、TXT、编码测试
    ├── test_batch.py            多工作表批量测试
    ├── test_headers.py          自动/多行/合并表头测试
    ├── test_new_formats.py      xlsm/xlsb/ods 输入测试
    ├── test_output_modes.py     xls/ods 输出、合并/拆分、编码测试
    ├── test_preserve_modes.py   样式/公式保留模式测试
    ├── test_cli.py              参数、错误路径和模块入口测试
    ├── test_gui.py              tkinter 界面测试
    └── fixtures/
        ├── legacy.xls           旧版 .xls 测试样本
        ├── merged_header.xlsm   xlsm 样本
        ├── merged_header.xlsb   xlsb 样本
        ├── merged_header.xls    xls 样本
        └── merged_header.ods    ODS 样本
```

入口点（安装后）：

- `excel-extract`：命令行工具。
- `excel-extract-gui`：图形界面。
- `python -m excel_column_extractor`：命令行模块入口。
- `python -m excel_column_extractor.gui`：图形界面模块入口。

## 9. 需求与可行性回顾

### 9.1 v0.3.0 扩展完成情况

| 需求 | 实现 |
| --- | --- |
| `.xlsm` / `.xlsb` / `.ods` 支持 | 均为输入格式；`.ods` 也支持写入。`.xlsm`/`.xlsb` 输出未提供 |
| 自动寻找表头 | `--auto-header`，使用前 30 行启发式评分；可用 `--header-row` 手动覆盖 |
| 多行表头 | `--header-rows`，按分隔符拼接为单行列名 |
| 合并表头 | `--fill-merged-headers`；读取 xlsx/xlsm/xls 的合并范围，xlsb 用 BIFF12 记录解析，ODS 用 XML 元数据解析 |
| GUI 自定义输出文件名 | 支持单文件输出模式；拆分模式下禁用 |
| GUI 按工作表选列 | “按工作表设置列...” 对话框；独立设置优先于共用列 |
| CSV 编码/分隔符覆盖 | 输入和输出均支持 CLI 参数；GUI 高级选项也可设置 |
| 固定宽度 TXT | `--fixed-width`，按中英文显示宽度自动对齐 |
| 多表合并/拆分切换 | `--sheet-output auto/merge/separate`；支持 xlsx/xls/ods 工作簿和 CSV/TXT 文本 |
| 旧 `.xls` 输出或更多旧格式 | 支持 `.xls` 输出（xlwt），并新增 xlsm/xlsb/ods 输入与 ODS 输出 |
| 保留样式/公式 | `--preserve-styles` / `--keep-formulas`，支持 xlsx/xlsm 输入到 xlsx 输出 |
| 大批量性能 | `scripts/benchmark.py`，采用 calamine 读取 + 写只读结果；有基准结果 |

### 9.2 可行性判断

全部扩展目标均可实现；关键取舍：

- 输入层统一使用 `python-calamine`，同时支持隐藏表、日期/布尔类型和大多数合并区域；`.xlsb` 和 ODS 的合并区域由辅助解析补齐。
- `.xls` 写库 `xlwt` 能力有限，因此 `.xls` 输出有 65536 行/256 列限制且不保留样式。
- `.xlsb` 缺少成熟的 Python 写库，当前只支持输入。
- `.xlsm` 数据可读，但宏兼容性和 VBA 保留属于独立的工作簿打包问题；当前输出 xlsx，不执行也不保留宏。
- 自动表头检测是启发式的，复杂表头允许手动指定起始行；合并填充只对源文件确实存在合并区域的情况生效。
- 样式保留是“值单元格样式”模式，不等同于完整工作簿复制；图表、图片、合并区域等不保留。

## 10. 已知限制与后续方向

### 10.1 当前限制

- `.xlsm` / `.xlsb` 只支持输入；不能导出这两种格式。
- `.xls` 和 `.ods` 输出不保留样式。
- 自动表头识别是启发式，不保证所有标题/注释/表头混排的表格都能正确判断。
- 不支持多行表头自动判断的完全语义理解，仅按评分寻找起始行；建议复杂表格显式指定。
- `.xls` 输出最多 65536 行、256 列。
- 样式模式仅支持 xlsx/xlsm → xlsx，且不保留图片、图表、批注、超链接、条件格式、数据验证、合并区域和宏。
- 公式文本模式不重算、不自动修正被删除列导致的引用错误。
- 加密工作簿、多 CSV 合并和客户复杂的自定义导出模板仍不在范围内。
- CSV/TXT 合并要求所有成功工作表表头一致；不一致时会失败。

### 10.2 后续可选方向

- `.xlsm` 宏保留、`.xlsb` 输出（可能需要 LibreOffice 或其他转换器）；
- 更复杂的表头语义识别和表头/数据预览；
- ODS 输出样式、更多旧格式；
- 按表头模板配置文件、批量文件队列和并行处理；
- 固定宽度列宽手动覆盖。

## 11. 当前状态

- [x] `.xlsx` / `.xlsm` / `.xlsb` / `.xls` / `.ods` / `.csv` 输入
- [x] `.xlsx` / `.xls` / `.ods` / `.csv` / `.txt` 输出
- [x] 自动表头、多行表头、合并表头
- [x] 多工作表合并/拆分
- [x] CSV/TXT 编码、分隔符和固定宽度
- [x] 样式/公式保留模式
- [x] GUI：自定义输出名、按表列选择、高级选项
- [x] 性能基准脚本
- [x] 自动化测试（112 项）
- [x] Conda 环境安装（environment.yml，依赖来自 conda-forge）
- [x] Windows 图形界面启动器（start_gui.bat）
- [x] README 与 GUI 截图
- [ ] 真实业务 Excel 文件人工验收

**版本记录**：

- `0.1.0`：`.xlsx` 单表提取、命令行和基础测试。
- `0.2.0`：GUI、CSV/TXT 导出、多工作表批量、`.xls` 和 `.csv` 输入。
- `0.3.0`：`.xlsm`/`.xlsb`/`.ods` 输入、自动/多行/合并表头、合并/拆分切换、`.xls`/`.ods` 输出、编码与固定宽度参数、样式/公式保留模式、性能基准、Conda 环境安装方式。

## 12. 许可证

本项目采用 [MIT 许可证](<LICENSE>)。
