# 技术参考

[English](TECHNICAL.md) | 中文

用户指南：[README](../README.zh.md)

- 插件：`dsh-excel-schema`
- 版本：`0.6.0`
- 契约版本：`2`
- 工具：`extract_schema`
- 验证环境：DSH `0.2.2-rc.5`（Electron 44 / Node 24.21）、macOS arm64、Python 3.10.5、pandas 2.3.2

本文覆盖契约、算法、性能、安全边界与发布流程。安装与日常使用见[用户指南](../README.zh.md)。

## 目录

1. 功能与定位
2. 快速开始
3. 工作原理
4. 接口参考
5. 成本模型
6. 性能特征
7. 安全与隐私
8. 兼容性
9. 配置与部署
10. 故障排查
11. 设计决策
12. 已知限制
13. 开发与测试
14. 路线图
15. 术语表
16. 许可证

---

## 1. 功能与定位

### 1.1 功能

`extract_schema` 接受一个 Excel 工作簿路径，在本地读取并剖析，返回一份**数据画像**（模式推断 + 描述性统计，JSON）：

- 每个 sheet 的名称、表头行号与置信度、数据行数；
- 每列的列名、类型（整数/浮点/日期/时间/布尔/文本/空/混合）、日期格式、数值范围、
  缺失率、基数、文本形状；
- 可直接传给 pandas 的读取参数：`sheet`、`header`、`engine`、`dtypes`、`parse_dates`；
- 文件级元数据：basename、扩展名、字节数、SHA-256。

**不输出数据单元格值。** 唯一的单元格内容输出是表头文本，因为它是结构本身。插件会在本地读取数据来计算描述性统计，但返回值里没有任何数据记录。

### 1.2 工作方式：插件运行，结果交给 LLM，再开发

```
工作簿（本地）
   │  插件运行一次（extract_schema）
   ▼
数据画像（运行结果）—— 不含任何数据记录
   │  交给 LLM
   ▼
LLM 按需求规划并编写分析代码
   │  在本地执行
   ▼
分析结果 / 数据产物
```

插件负责“把结构变成 LLM 可用的输入”，LLM 负责“按需求开发”，你负责“在本地运行代码”。
三者之间的会话规则见 3.6；普通用户只需要发路径 + 需求（见文首）。

### 1.3 多 sheet 与复杂工作簿

多 sheet 不是附加功能，而是默认路径：**一次调用解析全部 sheet，每个 sheet 独立判定表头、
独立给出读取参数**。

一个真实的 4-sheet 工作簿（员工 / 部门 / 说明 / 空表，共 127 行数据）返回的契约是 2,538 字节：

| sheet | 表头行 | 数据行 | 列 |
|---|---:|---:|---|
| 员工 | 2 | 120 | 姓名、部门ID、月薪、入职日期 |
| 部门 | 1 | 5 | 部门ID、部门名、负责人 |
| 说明 | 1（low） | 2 | 填报说明 |
| 空表 | — | 0 | 无（`EMPTY_SHEET`） |

返回结构（节选）：

```json
{
  "ok": true,
  "sheet_count": 4,
  "guidance": "This contract is authoritative for this workbook in this session. ...",
  "sheets": [
    {
      "name": "员工",
      "header": { "row": 2, "confidence": "high", "candidates": [] },
      "read": { "sheet": "员工", "header": 1, "engine": "openpyxl",
                "dtypes": { "姓名": "string", "部门ID": "string", "月薪": "Int64" },
                "parse_dates": ["入职日期"] },
      "rows": { "data": 120, "scanned": 120, "sampled": false },
      "columns": [
        { "name": "姓名", "type": "text", "semantic": "person" },
        { "name": "部门ID", "type": "text" },
        { "name": "月薪", "type": "integer", "range": { "min": 8000, "max": 60000 } },
        { "name": "入职日期", "type": "date", "format": "yyyy-MM-dd" }
      ]
    },
    {
      "name": "部门",
      "header": { "row": 1, "confidence": "high" },
      "read": { "sheet": "部门", "header": 0, "engine": "openpyxl" }
    },
    {
      "name": "说明",
      "header": { "row": 1, "confidence": "low",
                  "candidates": [{ "row": 2, "score": 1.0 }, { "row": 3, "score": 1.0 }] }
    },
    { "name": "空表", "header": { "row": null, "confidence": "none" },
      "rows": { "data": 0 }, "columns": [], "warnings": ["EMPTY_SHEET"] }
  ]
}
```

关键点：

- 不同 sheet 的表头可以不在同一行（员工在第 2 行、部门在第 1 行），插件分别给出 `read.header`；
- 空表不会让整个解析失败，而是作为一个带 `warnings` 的条目返回；
- 低置信 sheet 会带候选表头行，LLM 可以据此决定是否用 `header_row` 重新解析；
- 需要时传 `sheet_name` 只解析一个 sheet；默认解析全部，`--max-sheets` 控制上限；
- 每个 sheet 的 `read` 可直接传给 pandas，LLM 据此写多表关联（如 `员工.部门ID` 对 `部门.部门ID`）。

### 1.4 优势

| 优势 | 说明 |
|---|---|
| **多 sheet 一次解析** | 每个 sheet 独立表头、读取参数、列类型；空表与低置信表显式标记 |
| **零数据单元格值** | 没有样例、没有脱敏值、没有前 N 行；模型看不到任何一条记录 |
| **表头自动定位** | 标题行、说明行、空行、合并单元格；给出置信度与候选行 |
| **读取参数可直接执行** | `read` 字段交给 pandas 即可复现结构，生成代码无需试错 |
| **规模无关** | 输出只随列数与 sheet 数增长；解析流式，内存与行数基本无关 |
| **确定且可审计** | 同一文件字节级一致；附 SHA-256，确认分析的就是这份文件 |
| **失败可诊断** | 结构化错误码 + hint；解释器按候选链回退，用户无需装 Python |
| **会话内复用** | 一次解析后结构已在上下文，同一工作簿不再重复读取 |
| **零运行时 npm 依赖** | Node 侧只用内置模块；不依赖 dsh-tools，插件安装后即可加载 |

### 1.5 输出边界

契约只返回结构与描述性统计，不返回数据值。边界来自三个约束：

**数据体量。** 5000 行 × 12 列的工作簿转成 CSV 是 501,890 字符（估算约 19.3 万 token）；
本工具输出 2,470 字节（估算约 637 token）。行数增加时，前者线性增长，后者不变。

**敏感信息。** 姓名、身份证号、手机号、地址、银行卡号不进入模型上下文与会话日志。

**可审计。** 契约确定、代码可复跑；文件带 SHA-256，便于确认“分析的就是这份文件”。

### 1.6 非目标

- 读取、统计或导出数据行；
- 代替模型进行分析或生成结论；
- 将 Excel 转成 CSV/JSON 等数据格式；
- 校验数据质量（缺失率与基数只作为结构提示）；
- 支持 `.csv`、数据库或其他数据源。

---

## 2. 快速开始

### 2.1 前置条件

| 依赖 | 版本要求 | 说明 |
|---|---|---|
| DSH | 0.2.2-rc.5（0.2.x） | `engines.dsh: >=0.2.2-rc.5 <0.3.0` |
| Node | 24.x | 构建用；发布产物 `lib/index.js` 不依赖类型剥离（DSH Desktop 自带 Electron 44 / Node 24.21） |
| Python | ≥ 3.10 | 脚本使用 `str \| None`、`tuple[...]` 语法 |
| pandas | ≥ 2 | `.xls` 读取与类型辅助 |
| openpyxl | ≥ 3 | `.xlsx / .xlsm / .xltx / .xltm`（流式读取） |
| xlrd | 2.x | 仅 `.xls`；未在本机用样本验证 |

DSH 自带 Python 3.12 与 pandas/openpyxl（位于 `$DSH_HOME/dsh-runtimes/.../dependencies/python/`），
插件会**优先使用自带解释器**，普通用户无需自行安装 Python。需要指定其他解释器时设置
`DSH_PYTHON`。

### 2.2 安装：profile patch（开发者/调试）

在 `~/.dsh/profiles/<profile>/cordis.patch.yml` 追加：

```yaml
- insert:
    - id: excel-schema
      name: '/absolute/path/to/dsh-excel-schema/lib/index.js'
```

### 2.3 安装：bundle（普通用户，推荐）

`package.json` 已声明 `dsh.bundle.patch`，包内 `cordis.patch.yml` 以包名插入：

```yaml
- insert:
    - id: excel-schema
      name: 'dsh-excel-schema'
```

发布后：**Plugins → Add plugin** 输入包名 `dsh-excel-schema`，或运行 `dsh plugin add dsh-excel-schema`。本地开发：选择本目录，或调用 `plugin_manager` 的 `install_bundle`。GitHub 仓库、Git URL 或 tarball 也可以用 `dsh plugin --profile <profile> add <spec>` 安装，例如 `github:innocabroad/dsh-excel-schema`；装完在 Plugins 里确认已启用。
安装后 `dsh-excel-schema` 会作为 profile bundle 出现在 Plugins 中，可启用、禁用、移除。

默认只注册 `extract_schema`，**不改变任何 Agent 的工具集**；需要严格隔离时再启用 9.5 的可选预设。

两种方式不要同时保留同 `id` 的条目。

### 2.4 生效方式

安装后通常直接可用；如果 `extract_schema` 没有出现在工具列表里，再重启 DSH Desktop。加载成功后，源码变更由 HMR 热重载；但**加载阶段失败过的 entry 没有可重载的运行时**，修复后的首次生效仍需重启。

### 2.5 首次调用

```json
{ "file_path": "/data/员工花名册.xlsx" }
```

返回示例（节选）：

```json
{
  "ok": true,
  "contract_version": 2,
  "file": { "basename": "员工花名册.xlsx", "size_bytes": 434870, "sha256": "e0e2…" },
  "sheets": [{
    "name": "员工花名册",
    "header": { "row": 2, "confidence": "high", "candidates": [] },
    "read": {
      "sheet": "员工花名册", "header": 1, "engine": "openpyxl",
      "dtypes": { "序号": "Int64", "姓名": "string", "月薪": "Int64" },
      "parse_dates": ["入职日期"]
    },
    "rows": { "data": 5000, "scanned": 500, "sampled": true },
    "columns": [
      { "index": 1, "name": "序号", "type": "integer", "range": { "min": 1, "max": 5000 }, "null_ratio": 0.0, "distinct": 500 },
      { "index": 2, "name": "姓名", "type": "text", "semantic": "person", "shape": { "min_length": 2, "max_length": 2, "classes": ["cjk"] }, "null_ratio": 0.0, "distinct": 266 }
    ]
  }]
}
```

---

## 3. 工作原理

### 3.1 执行流程

```
Agent
  │  extract_schema({ file_path, sheet_name?, header_row? })
  ▼
DSH Host 进程
  │  apply() 注册的 execute()
  │  execFile('python3', [extract_schema.py, ...], { timeout: 300s, signal })
  ▼
Python 子进程（流式）
  │  openpyxl read_only 逐行解析（.xls 走 pandas）
  │  表头识别 → 逐行计数 → 采样推断类型 → 组装契约
  ▼
stdout（单行 JSON 字符串）
  │  output.schema = { type: "string" }
  ▼
render() → [{ type: "text", text: <JSON> }]
  ▼
Agent 上下文（只有结构，没有数据值）
```

工作簿内容只在 Python 子进程内存在；Host 与 Agent 只接触 stdout 上的契约 JSON。

### 3.2 表头识别

对每个 sheet，扫描前 10 行为候选，按下式评分：

```
score = 非空单元格数 × 文本占比
文本占比 = 非"纯数字"单元格数 / 非空单元格数
```

其中"纯数字"判定会先去掉 `.`、`-`、`/`、`:`，因此日期与小数视为数字。叠加惩罚：

| 特征 | 扣分 |
|---|---:|
| 18 位身份证号 | −5 |
| 11 位、以 1 开头的手机号 | −5 |
| 长度 > 6 且含"省/市/区/路/号"的地址 | −2 |
| 纯 ASCII 且长度 ≤ 3、且不含表头词 | −1 |

再叠加 48 个内置表头词（`姓名`、`日期`、`部门`、`金额` 等）。取最高分所在行为表头：

- `high`：最高分行含表头词且得分 ≥ 3；若该行位于第 3 行之后且前面存在其他表头词候选，降为 `low`；
- `low`：其余情况，返回最多 3 个候选行；
- `manual`：调用方显式传入 `header_row`。

`header_row` 会做范围校验：小于 1 或超过实际行数时返回 `HEADER_OUT_OF_RANGE`，不会静默取到数据行。

### 3.3 模式推断与描述性统计

默认在表头之后采样前 **500 行**（`--sample-rows` 可调）做类型推断；传 `full_scan: true` 时改为基于整列，规则：

| 类型 | 判定 |
|---|---|
| `integer` / `float` | 采样值均为数字（布尔除外） |
| `date` / `datetime` | 日期、时间对象，或全部匹配日期字符串模式（`yyyy-MM-dd`、`yyyy/M/d`、`yyyy年M月d日` 及带时间变体） |
| `boolean` | 采样值均为布尔 |
| `text` | 其余；若全部是数字字符串（含千分位），附加 `hint: "numeric_string"` |
| `empty` | 采样内没有任何非空值 |
| `mixed` | 多种不兼容类型 |

- **数值范围 `range`**：基于**整列**全部数字计算，保留两位有效数字（避免暴露精确值）；
- **`null_ratio` 与 `distinct`**：默认基于采样行；`rows.sampled: true` 表示总体多于采样。传 `full_scan: true` 时按整列统计，基数默认上限 50,000（超出时 `distinct_capped: true`）；
- **`shape`**（文本列）：采样内的长度范围与字符类别（`cjk` / `latin` / `digit` / `space` / `punct`）；
- **`semantic`**：由列名关键词推断（`phone`、`id`、`email`、`person`、`address`、`money`、`date`、`status`、`org`），仅作提示。

### 3.4 读取契约

`read` 字段可直接传给 pandas：

```python
read = sheet["read"]
df = pd.read_excel(
    path,
    sheet_name=read["sheet"],
    header=read["header"],          # 0-based
    engine=read["engine"],          # openpyxl / xlrd
    dtype=read.get("dtypes"),       # Int64 / Float64 / string
    parse_dates=read.get("parse_dates"),
)
```

存在重复列名或"数据列多于表头列"时，`dtypes` 与 `parse_dates` 会被省略，并给出
`DUPLICATE_COLUMN_NAMES` / `EXTRA_COLUMNS_WITHOUT_HEADER` 警告——此时 pandas 生成的列名与契约
不一致，不能直接复用读取参数。

### 3.5 数据边界

| 数据 | 是否进入输出 |
|---|---|
| 数据单元格值 | 否 |
| 表头文本 | 是（结构必需） |
| 文件完整路径 | 否，只输出 basename |
| SHA-256 / 字节数 | 是 |
| 行数 / 列数 | 是 |
| 数值范围（两位有效数字） | 是 |
| 缺失率 / 基数 / 字符类别 | 是（描述性统计） |

插件会在本地读取原始数据来计算上面的统计；这张表说的是“是否进入输出”，不是“是否读取”。

### 3.6 会话内复用（行为约束）

一次 `extract_schema` 调用之后，结构已经在该会话的上下文中。会话规则：

- 不要再次用 `read`、`bash`、`office_convert` 读取、转换或打印**同一工作簿**；
- 不要用 `head()`、`print(df)` 去“确认”列名——契约已经给了列名与类型；
- 契约不足时（列名含糊、缺业务含义），**问用户**，不要读数据；
- 只有两种情况需要再次解析：目标文件发生变化，或要解析另一个 sheet/表头；
- 开发工具（`bash`、`read`、`edit`）仍可用于**代码文件**，只是不要用来读那张工作簿。

规则通过四处传递：全局系统提示（`excel-data-profile`）、工具描述、返回值的 `guidance` 字段、本节文档。这不是权限隔离，而是行为
约束：只要会话仍保留 `bash`/`read`，Agent 理论上能再读一次。需要物理隔离时使用 9.5 的可选严格预设。

---

## 4. 接口参考

### 4.1 工具定义

| 项 | 值 |
|---|---|
| `name` | `extract_schema` |
| `description` | 读取 Excel 工作簿（可含多个 sheet），在本地生成数据画像（模式推断 + 描述性统计）：表头位置、每列类型/格式/数值范围/缺失率/基数、读取参数（sheet/header/engine/dtypes/parse_dates）与行数。返回值不含任何数据记录（表头文本除外）；本地读取仅用于计算统计。调用一次后本会话已包含该工作簿的数据画像，AI 不要再次读取、转换或打印同一工作簿。 |
| `output.schema` | `{ "type": "string" }` |
| `render` | `[{ type: "text", text: <value> }]` |
| 执行方式 | `execFile('python3', ...)`，超时 300 s，支持取消信号 |

### 4.2 参数

| 参数 | 类型 | 必填 | 说明 |
|---|---|:---:|---|
| `file_path` | string | 是 | Excel 工作簿的绝对路径；支持 `.xlsx`、`.xlsm`、`.xltx`、`.xltm`、`.xls` |
| `sheet_name` | string | 否 | 只解析指定 sheet；不传则解析全部 |
| `header_row` | number | 否 | 表头行号，**1-based**；不传则自动检测 |
| `full_scan` | boolean | 否 | 按整列统计缺失率与基数；更准确，但更慢 |

### 4.3 返回契约（v2）

顶层：

| 字段 | 类型 | 说明 |
|---|---|---|
| `ok` | boolean | 成功为 `true` |
| `contract_version` | number | 当前为 `2` |
| `guidance` | string | 会话内复用提示：契约已是该工作簿的权威结构，不要再读同一文件 |
| `file` | object | `basename`、`extension`、`size_bytes`、`sha256` |
| `sheet_count` | number | 工作簿内 sheet 总数 |
| `sheets` | array | 解析结果（受 `--max-sheets` 限制） |
| `warnings` | array | 顶层警告，如 `SHEETS_TRUNCATED` |

`sheets[]`：

| 字段 | 类型 | 说明 |
|---|---|---|
| `name` | string | sheet 名 |
| `header` | object | `row`（1-based，空表为 `null`）、`confidence`（`high`/`low`/`manual`/`none`）、`candidates`（低置信时最多 3 个） |
| `read` | object | `sheet`、`header`（0-based）、`engine`，以及可选 `dtypes`、`parse_dates` |
| `rows` | object | `data`（数据行数）、`scanned`（采样行数）、`sampled`（是否只扫描了部分行） |
| `columns` | array | 列描述 |
| `warnings` | array | `SAMPLED`、`LOW_CONFIDENCE`、`NO_DATA_ROWS`、`EMPTY_SHEET`、`DUPLICATE_COLUMN_NAMES`、`EXTRA_COLUMNS_WITHOUT_HEADER` |

`columns[]`：

| 字段 | 类型 | 出现条件 | 说明 |
|---|---|---|---|
| `index` | number | 总是 | 1-based 列号 |
| `name` | string | 总是 | 列名；空表头补 `Column_N`；重复名加 `__2` |
| `type` | string | 总是 | `integer / float / date / datetime / boolean / text / empty / mixed` |
| `semantic` | string | 命中关键词 | 列含义提示 |
| `format` | string | 日期/时间列 | 如 `yyyy-MM-dd`、`yyyy-MM-dd HH:mm:ss` |
| `hint` | string | 文本列 | 目前仅 `numeric_string`（需转换后再计算） |
| `range` | object | 数值列 | `{ "min", "max" }`，两位有效数字，基于整列 |
| `shape` | object | 文本列 | `{ "min_length", "max_length", "classes" }` |
| `null_ratio` | number | 总是 | 采样内缺失率 |
| `distinct` | number | 总是 | 基数；默认采样内，`full_scan` 时为整列（受上限约束） |
| `distinct_capped` | boolean | 全列基数超过上限 | 基数被截断，值为 `--max-distinct` |

### 4.4 错误契约

脚本失败时向 stdout 输出单行 JSON 并以退出码 `2` 结束：

```json
{ "ok": false, "contract_version": 2, "error": { "code": "SHEET_NOT_FOUND", "message": "…", "hint": "…" } }
```

工具层优先透传该 JSON；不会抛出 `Command failed`。只有取消时向上抛出。

| 错误码 | 场景 | 建议 |
|---|---|---|
| `FILE_NOT_FOUND` | 路径不存在 | 核对路径或向用户确认 |
| `UNSUPPORTED_FORMAT` | 扩展名不支持 | 列出支持格式，要求转换 |
| `FILE_TOO_LARGE` | 超过 `--max-bytes`（默认 512 MB） | 拆分或提高上限 |
| `CORRUPT_FILE` | 无法解析 | 用 Excel 重新导出 |
| `SHEET_NOT_FOUND` | `sheet_name` 不匹配 | hint 中列出可用 sheet |
| `HEADER_OUT_OF_RANGE` | 表头行号越界或小于 1 | 省略 `header_row` 或改用合法行号 |
| `MISSING_DEPENDENCY` | 缺少 Python 依赖 | 安装 pandas / openpyxl（`.xls` 另需 xlrd） |
| `TIMEOUT` | 超过 300 s | 拆分文件或提高超时 |
| `TOOL_FAILED` | 其他执行失败 | 检查运行环境 |

### 4.5 确定性

同一文件、同一插件版本、同一配置，输出字节级一致：不输出时间戳，采样固定为前 N 行，
列顺序固定，JSON 键顺序固定。

---

## 5. 成本模型

### 5.1 输出规模

```
bytes ≈ 固定开销（约 1.3–1.5 KB）+ 列数 × 90 B
token ≈ 固定开销（约 370）+ 列数 × 22        （估算值）
```

固定开销主要来自 `sha256`、`read`、`dtypes` 与 sheet 元数据。行数只影响 `rows.data` 的位数。

### 5.2 实测输出

| 输入 | 字节数 | 估算 tokens |
|---|---:|---:|
| 5000 行 × 12 列，1 sheet | 2,470 | 637 |
| 1000 行 × 30 列，1 sheet | 4,102 | 1,040 |
| 3 sheet（300 + 1 + 空） | 1,968 | 502 |
| 空工作簿 | 447 | 112 |

> 估算方法：中文字符按 1 token/字，其他字符按 4 字符/token 折算。不是分词器精确值。

### 5.3 与整表读取的对比

| 方式 | 规模 | 估算 tokens | 是否含数据值 |
|---|---:|---:|---|
| 整表 CSV（5000 × 12） | 501,890 字符 | 192,798 | 是 |
| 前 100 行 CSV | 9,579 字符 | 3,754 | 是 |
| `df.head(5)` | 517 字符 | 220 | **是（5 行真实值）** |
| **本工具（12 列）** | **2,470 字节** | **637** | **否** |

相对整表约 1/300；相对 `head(5)` 成本更高，但**没有任何数据值**，且一次给出类型与读取参数。

### 5.4 适用边界

适合：需要先了解表结构、再生成清洗/统计/导出代码的场景；数据敏感、不能把样例交给模型的场景。

不适合：需要逐行数据才能完成的任务（清洗、聚合、导出）。此时仍需另有受控的数据读取步骤。

---

## 6. 性能特征

在本机（Python 3.10.5 / pandas 2.3.2）测得：

| 输入 | 耗时 | 峰值 RSS |
|---|---:|---:|
| 5000 行 × 12 列 | 0.70 s | 47 MB |
| 100,000 行 × 12 列 | 16.9 s | 57.5 MB |

- 解析按行流式进行，内存与行数基本无关；100k 行只比 5k 行多约 10 MB；
- 耗时主要来自 openpyxl 的 XML 解析（约 6,000 行/秒），百万行量级约 2.5–3 分钟，接近 300 s 超时；
- 需要处理百万行文件时，应拆分文件、提高超时，或替换为更快的解析引擎（如 calamine）。

工具层使用异步 `execFile`，不会阻塞 Host 事件循环；支持取消信号与 300 s 超时。

---

## 7. 安全与隐私

### 7.1 保证

- **返回值不含数据单元格值**：没有样例、没有脱敏值、没有前 N 行；
- **本地读取**：原始数据只在本地 Python 子进程里读取和统计；离开进程的是画像；
- **不输出完整路径**：只输出 basename；
- **数值范围两位有效数字**：如 `33327` → `33000`；
- **不上传、不联网**：解析在本地 Python 子进程完成；
- **可审计**：输出 SHA-256，保证"分析的是这份文件"。

### 7.2 仍然输出的信息

| 信息 | 风险 | 说明 |
|---|---|---|
| 表头文本 | 表头可能含敏感字段名 | 结构必需；如需可加表头脱敏 |
| 行数 / 列数 | 规模信息 | 低风险 |
| 数值范围 | 可推断大致量级 | 已限制两位有效数字 |
| 基数 / 缺失率 | 聚合信息 | 样本内统计 |
| basename | 可能含项目名 | 可配置截断或改名 |

### 7.3 残留风险

- 表头本身可能是敏感内容（如以人名作列名）；
- 极端情况下，范围 + 基数 + 缺失率可反推出部分分布特征；
- 插件在 Host 进程内以宿主用户权限调用 python3，不经过会话文件沙箱；`file_path` 未做目录白名单；
- 表头文本原样返回，存在提示词注入面。

建议：以最小权限用户运行 DSH；对不可信文件先隔离审查；需要更强约束时增加允许目录白名单。

---

## 8. 兼容性

### 8.1 版本矩阵

| 组件 | 验证版本 | 要求 |
|---|---|---|
| DSH | 0.2.2-rc.5 | 0.2.x；`engines.dsh: >=0.2.2-rc.5 <0.3.0` |
| Node | 24.21（Electron 44） | 24.x；发布产物为 `lib/index.js` |
| Python | 3.10.5 | ≥ 3.10 |
| pandas | 2.3.2 | ≥ 2 |
| openpyxl | 3.1.5 | ≥ 3 |

### 8.2 解释器解析

工具按以下顺序选择解释器，遇到 `ENOENT` 或脚本返回 `MISSING_DEPENDENCY` 时自动尝试下一个：

1. `DSH_PYTHON` 环境变量（显式覆盖）；
2. `$DSH_HOME/dsh-runtimes/*/dependencies/python/bin/python3`（DSH 自带；优先
   `dsh-primary-runtime`）；
3. PATH 上的 `python3`、`python`。

因此普通 DSH 用户不需要安装 Python；macOS 自带的 `/usr/bin/python3` 为 3.9 且没有
openpyxl，会被自动跳过。只有全部候选都失败时才返回 `MISSING_DEPENDENCY`。

### 8.3 文件格式

| 格式 | 支持 | 读取方式 |
|---|:---:|---|
| `.xlsx` / `.xlsm` / `.xltx` / `.xltm` | 是 | openpyxl 流式 |
| `.xls` | 是（需 xlrd） | pandas 整表载入 |
| `.csv` | 否 | — |

加密工作簿、宏执行、外部链接刷新均不支持。

### 8.4 平台

已在 macOS arm64 验证。Linux / Windows 未验证。

---

## 9. 配置与部署

### 9.1 profile patch

```yaml
- insert:
    - id: excel-schema
      name: '/absolute/path/to/dsh-excel-schema/lib/index.js'
```

### 9.2 bundle

包内 `cordis.patch.yml` 只插入 Host 工具 `excel-schema`。严格隔离预设是可选文件
`presets/strict.patch.yml`，不会被默认安装。

### 9.3 脚本参数

供 CLI 调试或未来暴露为工具配置：

| 参数 | 默认 | 说明 |
|---|---:|---|
| `--sample-rows` | 500 | 类型推断采样行数 |
| `--full-scan` | 关 | 按整列统计缺失率与基数 |
| `--max-distinct` | 50000 | 全列基数上限，超出标记 `distinct_capped` |
| `--max-bytes` | 536870912 | 文件大小上限（512 MB） |
| `--max-sheets` | 50 | 最大解析 sheet 数，超出给 `SHEETS_TRUNCATED` |

### 9.4 分发注意

- 发布产物是 `lib/index.js`（`pnpm build` 生成），`main` 指向它，`files` 只带 `lib` 与运行所需文件；
- 本地目录安装会链接 checkout；发布 tarball 或 npm 包前先 `pnpm build`，否则 `lib` 是旧的；
- Node 侧没有运行时 npm 依赖（只用内置模块），安装后不需要额外的 pnpm 安装；
- 建议补充 locale 与图标，Plugins 页面可显示标题与图标（当前回退到包名）。

### 9.5 可选严格预设（默认不安装）

默认安装只注册工具，**不改动任何 Agent 的工具集**。需要“物理上读不到数据文件”的会话时，
把 `presets/strict.patch.yml` 合并进 profile patch（或作为独立 bundle 安装），新会话中选择
**Excel Contract** 预设。

该预设保留：

| 保留 | 用途 |
|---|---|
| `extract_schema` | 读取工作簿结构（本插件） |
| `write` | 只写不读，用于保存分析代码 |
| `ask_user_question` | 列名含义不清时询问用户 |
| compaction | 长会话上下文管理 |

并移除 `bash`、`read`、`edit`、`grep`、`glob`、`read_image`、`office_*`、`web_*`、
`subagent`、`workflow`、`plugin_manager`。代价是失去“跑代码 / 读现有代码 / 调试”的开发闭环，
所以它只适合敏感数据加人工执行代码的场景；日常开发用默认安装即可。

注意：

- 预设只对新会话生效，已有会话保持启动时的组合；
- `write` 不能读，但可以覆盖文件；
- 默认安装不会出现这个预设，也不会影响其他功能。

### 9.6 发布

1. `pnpm build`，确认 `lib/index.js` 是最新的；
2. `npm pack --dry-run` 检查 tarball 内容；
3. `npm login --registry=https://registry.npmjs.org`，再 `npm publish`（`publishConfig` 已指向
   npmjs；CNPM/npmmirror 镜像不能发布包）；确认 registry 的 `dist-tags.latest` 与 tarball 可用；
4. GitHub：建仓、添加 topic `dsh-plugin`、打 tag、建 Release（可附 `npm pack` 的 `.tgz`）；
5. 向 `awesome-dsh-plugin/awesome-dsh-plugin` 提 PR，新增
   `data/plugins/<owner>__<repo>.yml`，`category: tools`；
6. 合并后 DSHMarket 与站点自动收录（通常一天内）。

发布前补齐 `repository` / `homepage` / `bugs` 字段；当前 `license` 为 MIT。

---

## 10. 故障排查

| 现象 | 原因 | 处理 |
|---|---|---|
| 工具列表无 `extract_schema` | `apply` 抛错，entry 为 `inactive` | 查看 Host 日志；确认参数 schema 合法；重启 |
| `unsupported JSON schema` | 参数写了 `required: false` | 可选参数省略 `required` |
| `MISSING_DEPENDENCY` | 所有候选解释器都缺 pandas/openpyxl | 设置 `DSH_PYTHON` 指向带依赖的解释器 |
| `SHEET_NOT_FOUND` | `sheet_name` 不匹配 | 不传 `sheet_name` 获取全部 |
| `HEADER_OUT_OF_RANGE` | 行号越界或 < 1 | 省略 `header_row` |
| 所有列 `empty` | 只有表头，或公式无缓存 | 确认数据行存在 |
| 读取参数缺失 | 重复列名或数据列多于表头 | 看 `warnings`，手工处理列名 |
| `TIMEOUT` | 文件过大 | 拆分文件或提高超时 |
| 选择了 Excel Contract 仍能看到 bash/read | 预设未启用：未合并 `presets/strict.patch.yml`，或当前是旧会话 | 启用可选预设后新建会话 |

---

## 11. 设计决策

**D1：零单元格值，而不是脱敏样例。**
脱敏值仍携带信息（后四位、域名、长度），且容易被误当作可信内容。去掉样例后，隐私边界
从"脱敏规则是否完备"变成"结构里没有值"。代价是列含义只能靠表头与类型推断。

**D2：流式 openpyxl，而不是 pandas 整表载入。**
内存与行数脱钩（100k 行 57 MB），适合大文件；代价是解析速度受 openpyxl 限制。

**D3：输出 `read` 读取参数。**
只给结构，模型仍要猜 `header` 与 dtype；把可执行参数一起给出，才能"一次写对"。

**D4：数值范围基于整列，统计基于采样。**
范围直接影响类型选择，必须准确；缺失率与基数只需量级，采样即可，且避免全列集合的内存开销。

**D5：启发式表头，而不是要求用户指定。**
真实表格普遍有标题行与合并单元格；规则确定、可解释，低置信时给候选行交回模型。

**D6：错误以 JSON 返回，而不是抛异常。**
模型可以读取 `code` 与 `hint` 自行修正，而不是面对 `Command failed` 猜测。

**D7：解释器按候选链回退。**
不同机器的 Python 安装差异很大；DSH 自带运行时是唯一可依赖的基线。先试自带解释器，再试
PATH，只有全部失败才报错，用户无需手动配置。

---

## 12. 已知限制

| 编号 | 限制 | 影响 | 缓解 |
|---:|---|---|---|
| L1 | 默认类型基于前 500 行采样 | 后部出现新类型时误判 | 增大 `--sample-rows` 或传 `full_scan` |
| L2 | 默认缺失率/基数是采样值；`full_scan` 时按整列，基数上限 50,000 | 默认与全表有偏差 | 看 `rows.sampled`；需要精确值传 `full_scan` |
| L3 | openpyxl 解析约 6,000 行/秒 | 百万行接近 300 s 超时 | 拆分文件 / 更快的引擎 |
| L4 | `.xls` 整表载入 | 大 `.xls` 内存高 | 转成 `.xlsx` |
| L5 | 公式单元格取缓存值 | 未计算的文件公式列为 `empty` | 用 Excel 打开并保存 |
| L6 | 重复列名 / 多出的数据列 | `read.dtypes` 被省略 | 看 warnings，手工处理 |
| L7 | 合并单元格只保留左上值 | 部分列名为 `Column_N` | 展开合并区域 |
| L8 | 隐藏行列 / 工作表未特殊处理 | 正常读取 | 增加忽略选项 |
| L9 | 不支持 `.csv` | 数据源受限 | 单独实现 CSV 读取 |
| L10 | 表头文本原样输出 | 提示词注入面 | 接入侧净化 |
| L11 | `file_path` 未限制目录 | 可读取任意可读文件 | 增加白名单 |
| L12 | 无缓存 | 重复解析 | 按 sha256 + mtime 缓存 |
| L13 | 未提供 locale/icon | Plugins 页面显示包名 | 补充资源 |

---

## 13. 开发与测试

### 13.1 结构

构建：`pnpm build`（`tsc`）生成 `lib/index.js`；`main` 指向它，`src/index.ts` 是源码。

```
dsh-excel-schema/
├── package.json
├── cordis.patch.yml
├── src/
│   └── index.ts              # 源码：工具注册、异步执行、错误透传
├── lib/
│   └── index.js              # 构建产物（发布用）
└── scripts/
    └── extract_schema.py     # 流式解析、表头、类型、契约
```

### 13.2 本地验证

```bash
pnpm build
python3 scripts/extract_schema.py /path/to/book.xlsx
python3 scripts/extract_schema.py /path/to/book.xlsx Sheet1 2
python3 scripts/extract_schema.py /path/to/book.xlsx --sample-rows 2000
```

验证读取契约：

```python
import json, subprocess, pandas as pd
d = json.loads(subprocess.check_output(["python3", "scripts/extract_schema.py", "book.xlsx"]))
read = d["sheets"][0]["read"]
df = pd.read_excel("book.xlsx", sheet_name=read["sheet"], header=read["header"],
                   engine=read["engine"], dtype=read.get("dtypes"),
                   parse_dates=read.get("parse_dates"))
assert len(df) == d["sheets"][0]["rows"]["data"]
```

验证插件注册（DSH 自带运行时）：

```bash
ELECTRON_RUN_AS_NODE=1 \
"/Applications/DeepSeek Harness.app/Contents/MacOS/DeepSeek Harness" -e "
const path=require('node:path'),url=require('node:url');
const base=process.env.DSH_INSTALL_DIR+'/..';
(async()=>{
  const host=await import(url.pathToFileURL(path.join(base,'dsh-tools','lib','index.js')).href);
  const plugin=await import(url.pathToFileURL(process.cwd()+'/lib/index.js').href);
  let def; plugin.apply({tools:{register:d=>{def=d;return ()=>{}}}});
  const fake={layers:{effect:(_c,fn)=>{fn({tools:{insert:()=>{}}});return ()=>{}}},ctx:{}};
  host.ToolsService.prototype.register.call(fake,def);
  console.log('register ok:', def.name);
})();
"
```

### 13.3 测试矩阵

| 用例 | 期望 |
|---|---|
| 标题行 + 表头在第 2 行 | `header.row=2`、`high` |
| 无标题行 | `header.row=1` |
| 双层/合并表头 | 跳过标题行，识别真实表头 |
| 只有表头 | `rows.data=0`、类型 `empty` |
| 多 sheet | 每 sheet 独立契约 |
| 空 sheet | `EMPTY_SHEET`，`columns=[]` |
| 真日期单元格 | `date` + 格式 |
| 日期字符串 `2015-10-02` | `date` + `yyyy-MM-dd` |
| 数值列 | `integer`/`float` + 整列范围 |
| 数字字符串（含千分位） | `text` + `hint=numeric_string` |
| 手机号/身份证/邮箱 | 类型 `text`，`semantic` 正确，输出无值 |
| 读取契约直接喂 pandas | 行数、列名、dtype 一致 |
| 同文件连续两次调用 | 输出字节级一致 |
| 文件不存在 / sheet 不存在 / 行号越界 | 对应错误码，退出码 2 |
| 100k 行 | 内存 < 100 MB |
| `DSH_PYTHON` 指向缺依赖的解释器 | 自动回退到自带解释器并成功 |

---

## 14. 路线图

**P0**

- 缓存：按 `sha256 + mtime` 复用结果；
- 将 `--sample-rows`、白名单目录暴露为工具配置。

**P1**

- 更快解析引擎（calamine / duckdb）以覆盖百万行；
- `.csv` 支持（编码与分隔符探测）；
- 合并单元格展开，改进双层表头。

**P2**

- locale 与图标，完善 Plugins 页面；
- 输出代码骨架（pandas 读取 + DDL）；
- MCP 封装，跨客户端复用。

---

## 15. 术语表

| 术语 | 含义 |
|---|---|
| 数据画像（data profile） | 模式推断与描述性统计的集合：表头、类型、格式、范围、缺失率、基数、读取参数、行数 |
| 读取契约（read） | 可直接传给 pandas 的参数：sheet、header、engine、dtypes、parse_dates |
| 采样（sample） | 表头之后的前 N 行，用于类型推断与描述性统计 |
| 语义提示（semantic） | 由列名推断的列含义，非严格类型 |
| 形状（shape） | 文本列的长度范围与字符类别 |
| 确定性输出 | 同输入同版本输出字节级一致 |

---

## 16. 许可证

MIT，见 [LICENSE](LICENSE)。
