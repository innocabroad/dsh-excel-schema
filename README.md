# dsh-excel-schema

English | [中文](README.zh.md)

## A workbook you would rather not upload

You have an Excel file (employees, customers, finance) and want AI to write analysis code without
uploading the data. That is what this plugin does:

1. Send the file path to the AI.
2. The plugin reads it on your machine and gives the AI only the **structure**: sheets, column names,
   types, row counts.
3. The AI writes analysis code from that structure.
4. The code reads the original file on your machine — DSH ships Python, so nothing to install.
5. The result is computed locally; the AI never sees a single row.

**The AI cannot see:** names, ID numbers, phone numbers, salaries, any record.
**The AI can see:** column names, types, header positions, row counts, the read recipe, and aggregate
statistics such as numeric ranges, null ratios, and distinct counts.

This is not “upload a masked sample”: **no data row is sent at all**, only structure. That is enough
for the AI to write correct code, and nothing leaks.

### You only do two things

1. **Install once**: Plugins → Add plugin → select this directory.
2. **Each time**: send “file path + the result you want”, for example:

```
/data/employees.xlsx, median salary by department
```

The code runs on your machine; DSH ships Python, so there is nothing else to install.

**If you are a user, you can stop here.** Below is the technical reference: contract fields,
algorithms, performance, security boundaries, and publishing.

---

## Technical reference

Excel structure-contract extractor — a DeepSeek Harness (DSH) Host plugin.

- Plugin name: `dsh-excel-schema`
- Version: `0.4.0`
- Contract version: `2`
- Tool: `extract_schema`
- Verified on: DSH `0.2.2-rc.5` (Electron 44 / Node 24.21), macOS arm64, Python 3.10.5, pandas 2.3.2

It turns an Excel workbook into a **structure contract** that code can be written against: header
positions, column types, date formats, numeric ranges, a read recipe, and row counts.
**It never emits data cell values** (header text excepted).

Working protocol: **give a path → parse once (all sheets by default) → the structure enters the
session → write code against the contract → run it locally.** A workbook is parsed once per session;
after that it is not read, converted, or printed again.

---

## Contents

1. Function and positioning
2. Quick start
3. How it works
4. Interface reference
5. Cost model
6. Performance
7. Security and privacy
8. Compatibility
9. Configuration and deployment
10. Troubleshooting
11. Design decisions
12. Known limitations
13. Development and testing
14. Roadmap
15. Glossary
16. License

---

## 1. Function and positioning

### 1.1 What it does

`extract_schema` takes the path of an Excel workbook, parses it locally, and returns a **structure
contract** (JSON):

- per sheet: name, header row and confidence, data row count;
- per column: name, type (integer/float/date/datetime/boolean/text/empty/mixed), date format,
  numeric range, null ratio, distinct count, text shape;
- a pandas-ready read recipe: `sheet`, `header`, `engine`, `dtypes`, `parse_dates`;
- file metadata: basename, extension, size, SHA-256.

**No data cell values are emitted.** The only cell content in the output is header text, because that
is the structure itself.

### 1.2 How it works: the plugin runs, the result goes to the LLM, then development

```
Workbook (local)
   │  plugin runs once (extract_schema)
   ▼
Structure contract (the run result) — not a single data row
   │  handed to the LLM
   ▼
LLM plans and writes analysis code for the requirement
   │  executed locally
   ▼
Analysis result / data product
```

The plugin turns structure into an input the LLM can use; the LLM develops against the requirement;
you run the code locally. The session rules are in 3.6. For end users, the only input is a path and a
goal (see the opening section).

### 1.3 Multiple sheets and complex workbooks

Multiple sheets are the default path, not an add-on: **one call parses every sheet, and each sheet
gets its own header detection and read recipe.**

A real 4-sheet workbook (Employees / Departments / Notes / Empty, 127 data rows in total) produced a
2,538-byte contract:

| Sheet | Header row | Data rows | Columns |
|---|---:|---:|---|
| Employees | 2 | 120 | name, department ID, salary, hire date |
| Departments | 1 | 5 | department ID, department name, manager |
| Notes | 1 (low) | 2 | notes |
| Empty | — | 0 | none (`EMPTY_SHEET`) |

Trimmed output:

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

Key points:

- headers can sit on different rows per sheet (Employees row 2, Departments row 1); each sheet gets
  its own `read.header`;
- an empty sheet does not fail the parse; it comes back with a `warnings` entry;
- low-confidence sheets include candidate header rows, so the LLM can re-parse with `header_row`;
- pass `sheet_name` to parse one sheet; by default all sheets are parsed, with `--max-sheets` as a cap;
- each sheet's `read` recipe can be passed straight to pandas, which is what makes multi-table joins
  (e.g. Employees.department ID ↔ Departments.department ID) writable without trial and error.

### 1.4 Advantages

| Advantage | Detail |
|---|---|
| **One parse for all sheets** | Per-sheet header, read recipe, and column types; empty and low-confidence sheets are marked explicitly |
| **Zero data cell values** | No samples, no masked values, no first-N rows; the model never sees a record |
| **Automatic header location** | Title rows, note rows, blank rows, merged cells; confidence plus candidate rows |
| **Executable read recipe** | `read` goes straight into pandas; generated code needs no trial and error |
| **Scale-independent** | Output grows with columns and sheets, not rows; streaming parse keeps memory flat |
| **Deterministic and auditable** | Byte-identical output for the same file; SHA-256 identifies the analyzed file |
| **Diagnosable failures** | Structured error codes plus hints; interpreter falls back through a candidate chain |
| **Session reuse** | After one parse the structure is in context; the same workbook is not read again |
| **No runtime npm dependencies** | The Node side uses built-ins only; no dsh-tools import, so it loads right after install |

### 1.5 Output boundary

The contract returns structure and aggregate statistics, never data values. The boundary follows from
three constraints:

**Volume.** A 5,000 × 12 workbook is 501,890 characters as CSV (≈193k tokens by the estimate below);
this tool returns 2,470 bytes (≈637 tokens). As rows grow, the former grows linearly and the latter
does not.

**Sensitive data.** Names, ID numbers, phone numbers, addresses, and bank cards do not enter the model
context or session logs.

**Auditability.** The contract is deterministic and code can be re-run; the SHA-256 makes “this is the
file that was analyzed” checkable.

### 1.6 Non-goals

- reading, aggregating, or exporting data rows;
- replacing the model’s analysis or producing conclusions;
- converting Excel to CSV/JSON or other data formats;
- validating data quality (null ratio and distinct count are structure hints only);
- supporting `.csv`, databases, or other sources.

---

## 2. Quick start

### 2.1 Prerequisites

| Dependency | Requirement | Notes |
|---|---|---|
| DSH | 0.2.2-rc.5 (0.2.x) | `engines.dsh: >=0.2.2-rc.5 <0.3.0` |
| Node | 24.x | Build only; the published `lib/index.js` does not rely on type stripping (DSH Desktop bundles Electron 44 / Node 24.21) |
| Python | ≥ 3.10 | The script uses `str \| None` and `tuple[...]` syntax |
| pandas | ≥ 2 | `.xls` reading and type helpers |
| openpyxl | ≥ 3 | `.xlsx / .xlsm / .xltx / .xltm` (streaming) |
| xlrd | 2.x | `.xls` only; not verified here with a sample |

DSH ships Python 3.12 with pandas/openpyxl under
`$DSH_HOME/dsh-runtimes/.../dependencies/python/`. The plugin **prefers that bundled interpreter**, so
users normally do not install Python. Set `DSH_PYTHON` to force a specific interpreter.

### 2.2 Install: profile patch (developers/debugging)

Append to `~/.dsh/profiles/<profile>/cordis.patch.yml`:

```yaml
- insert:
    - id: excel-schema
      name: '/absolute/path/to/dsh-excel-schema/lib/index.js'
```

### 2.3 Install: bundle (end users, recommended)

`package.json` declares `dsh.bundle.patch`; the bundled `cordis.patch.yml` inserts by package name:

```yaml
- insert:
    - id: excel-schema
      name: 'dsh-excel-schema'
```

Use **Plugins → Add plugin** and select this directory, or call `plugin_manager`'s `install_bundle`.
After installation `dsh-excel-schema` appears in Plugins as a profile bundle and can be enabled,
disabled, or removed.

Only `extract_schema` is registered by default; **no Agent's toolset changes**. Enable the optional
strict preset in 9.5 when hard isolation is needed.

Do not keep two entries with the same `id` at once.

### 2.4 Activation

The first install requires a DSH Desktop restart. After a successful load, source changes hot-reload
through HMR; however an entry that **failed during load has no runtime to reload**, so the first
activation after a fix still needs a restart.

### 2.5 First call

```json
{ "file_path": "/data/employees.xlsx" }
```

Trimmed response:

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

## 3. How it works

### 3.1 Execution flow

```
Agent
  │  extract_schema({ file_path, sheet_name?, header_row? })
  ▼
DSH Host process
  │  execute() registered by apply()
  │  execFile('python3', [extract_schema.py, ...], { timeout: 300s, signal })
  ▼
Python child process (streaming)
  │  openpyxl read_only row by row (.xls goes through pandas)
  │  header detection → row counting → sample-based types → contract
  ▼
stdout (one-line JSON string)
  │  output.schema = { type: "string" }
  ▼
render() → [{ type: "text", text: <JSON> }]
  ▼
Agent context (structure only, no data values)
```

The workbook exists only inside the Python child process; the Host and the Agent only see the contract
on stdout.

### 3.2 Header detection

For each sheet, the first 10 rows are candidates, scored as:

```
score = non-empty cell count × text ratio
text ratio = cells that are not purely numeric / non-empty cells
```

“Purely numeric” strips `.`, `-`, `/`, and `:` first, so dates and decimals count as numeric. Penalties:

| Feature | Penalty |
|---|---:|
| 18-digit ID number | −5 |
| 11-digit phone number starting with 1 | −5 |
| Address longer than 6 characters containing 省/市/区/路/号 | −2 |
| Pure ASCII, length ≤ 3, no header term | −1 |

The score also checks 48 built-in header terms (姓名, 日期, 部门, 金额, …). The highest-scoring row
becomes the header:

- `high`: the row contains a header term and scores ≥ 3; if it lies after row 3 and an earlier header
  term candidate exists, it drops to `low`;
- `low`: anything else, returning up to 3 candidate rows;
- `manual`: the caller passed `header_row`.

`header_row` is range-checked: below 1 or beyond the actual row count returns
`HEADER_OUT_OF_RANGE` instead of silently landing on a data row.

### 3.3 Types and statistics

The first **500 data rows** after the header (configurable with `--sample-rows`) drive type inference:

| Type | Rule |
|---|---|
| `integer` / `float` | all sampled values numeric (booleans excluded) |
| `date` / `datetime` | date/time objects, or all values match a date-string pattern (`yyyy-MM-dd`, `yyyy/M/d`, `yyyy年M月d日`, and timed variants) |
| `boolean` | all sampled values boolean |
| `text` | everything else; if all values are numeric strings (thousands separators allowed), adds `hint: "numeric_string"` |
| `empty` | no non-null value in the sample |
| `mixed` | incompatible types |

- **`range`** is computed over the **entire column** of numeric values, rounded to two significant
  digits so exact values are not exposed;
- **`null_ratio` and `distinct`** are sample-based; `rows.sampled: true` means the sheet has more rows
  than the sample;
- **`shape`** (text columns): length range and character classes (`cjk` / `latin` / `digit` /
  `space` / `punct`) within the sample;
- **`semantic`** is inferred from column-name keywords (`phone`, `id`, `email`, `person`, `address`,
  `money`, `date`, `status`, `org`) and is only a hint.

### 3.4 Read recipe

`read` can go straight into pandas:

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

If column names repeat, or data columns outnumber header columns, `dtypes` and `parse_dates` are
omitted and a `DUPLICATE_COLUMN_NAMES` / `EXTRA_COLUMNS_WITHOUT_HEADER` warning is emitted — pandas
would generate different names, so the recipe must not be reused verbatim.

### 3.5 Data boundary

| Data | In the output? |
|---|---|
| Data cell values | No |
| Header text | Yes (required structure) |
| Full file path | No, basename only |
| SHA-256 / size | Yes |
| Row / column counts | Yes |
| Numeric range (two significant digits) | Yes |
| Null ratio / distinct count / character classes | Yes (aggregates) |

### 3.6 Session reuse (behavioral constraint)

After one `extract_schema` call, the structure is already in the session context. Session rules:

- do not use `read`, `bash`, or `office_convert` to read, convert, or print **the same workbook**
  again;
- do not use `head()` or `print(df)` to “confirm” column names — the contract already provides names
  and types;
- if the contract is insufficient (ambiguous names, missing business meaning), **ask the user** instead
  of reading data;
- re-parse only when the target file changed, or when a different sheet/header is needed;
- development tools (`bash`, `read`, `edit`) remain available for **code files**; just not for that
  workbook.

The rule is carried in three places: the tool description, the `guidance` field in every response, and
this section. It is a behavioral constraint, not an isolation boundary: as long as the session keeps
`bash`/`read`, the Agent could technically read the file again. For hard isolation use the optional
strict preset in 9.5.

---

## 4. Interface reference

### 4.1 Tool definition

| Item | Value |
|---|---|
| `name` | `extract_schema` |
| `description` | Reads an Excel workbook (multiple sheets allowed, each with its own header and read recipe) and returns a structure contract: header positions, per-column type/format/numeric range/null ratio/distinct count, read recipe (sheet/header/engine/dtypes/parse_dates), and data row counts. Emits no data cell values (header text only). After one call the session already has the workbook structure; do not read, convert, or print the same workbook again. |
| `output.schema` | `{ "type": "string" }` |
| `render` | `[{ "type": "text", "text": "<value>" }]` |
| Execution | `execFile('python3', ...)`, 300 s timeout, cancellation signal supported |

### 4.2 Parameters

| Parameter | Type | Required | Description |
|---|---|:---:|---|
| `file_path` | string | Yes | Absolute path to the workbook; supports `.xlsx`, `.xlsm`, `.xltx`, `.xltm`, `.xls` |
| `sheet_name` | string | No | Parse only this sheet; omitted parses all |
| `header_row` | number | No | Header row number, **1-based**; omitted detects it |

### 4.3 Response contract (v2)

Top level:

| Field | Type | Description |
|---|---|---|
| `ok` | boolean | `true` on success |
| `contract_version` | number | Currently `2` |
| `guidance` | string | Session-reuse hint: this contract is authoritative; do not read the file again |
| `file` | object | `basename`, `extension`, `size_bytes`, `sha256` |
| `sheet_count` | number | Total sheets in the workbook |
| `sheets` | array | Parse results (capped by `--max-sheets`) |
| `warnings` | array | Top-level warnings such as `SHEETS_TRUNCATED` |

`sheets[]`:

| Field | Type | Description |
|---|---|---|
| `name` | string | Sheet name |
| `header` | object | `row` (1-based; `null` for an empty sheet), `confidence` (`high`/`low`/`manual`/`none`), `candidates` (up to 3 when low) |
| `read` | object | `sheet`, `header` (0-based), `engine`, plus optional `dtypes`, `parse_dates` |
| `rows` | object | `data` (data rows), `scanned` (sampled rows), `sampled` (whether only part was scanned) |
| `columns` | array | Column descriptions |
| `warnings` | array | `SAMPLED`, `LOW_CONFIDENCE`, `NO_DATA_ROWS`, `EMPTY_SHEET`, `DUPLICATE_COLUMN_NAMES`, `EXTRA_COLUMNS_WITHOUT_HEADER` |

`columns[]`:

| Field | Type | When | Description |
|---|---|---|---|
| `index` | number | Always | 1-based column index |
| `name` | string | Always | Column name; empty headers become `Column_N`; duplicates get `__2` |
| `type` | string | Always | `integer / float / date / datetime / boolean / text / empty / mixed` |
| `semantic` | string | Keyword match | Column-meaning hint |
| `format` | string | Date/time columns | e.g. `yyyy-MM-dd`, `yyyy-MM-dd HH:mm:ss` |
| `hint` | string | Text columns | Currently only `numeric_string` (convert before computing) |
| `range` | object | Numeric columns | `{ "min", "max" }`, two significant digits, whole column |
| `shape` | object | Text columns | `{ "min_length", "max_length", "classes" }` |
| `null_ratio` | number | Always | Null ratio within the sample |
| `distinct` | number | Always | Distinct count within the sample |

### 4.4 Error contract

On failure the script prints one-line JSON to stdout and exits with code `2`:

```json
{ "ok": false, "contract_version": 2, "error": { "code": "SHEET_NOT_FOUND", "message": "…", "hint": "…" } }
```

The tool layer passes that JSON through; it does not throw `Command failed`. Only cancellation is
rethrown.

| Code | Scenario | Suggested action |
|---|---|---|
| `FILE_NOT_FOUND` | Path does not exist | Check the path or ask the user |
| `UNSUPPORTED_FORMAT` | Unsupported extension | List supported formats and ask for a conversion |
| `FILE_TOO_LARGE` | Above `--max-bytes` (default 512 MB) | Split the file or raise the limit |
| `CORRUPT_FILE` | Cannot parse | Re-export from Excel |
| `SHEET_NOT_FOUND` | `sheet_name` mismatch | The hint lists available sheets |
| `HEADER_OUT_OF_RANGE` | Header row out of range or < 1 | Omit `header_row` or pass a valid row |
| `MISSING_DEPENDENCY` | Missing Python packages | Install pandas / openpyxl (xlrd for `.xls`) |
| `TIMEOUT` | Over 300 s | Split the file or raise the timeout |
| `TOOL_FAILED` | Other execution failure | Check the runtime environment |

### 4.5 Determinism

Same file, same plugin version, same configuration → byte-identical output: no timestamps, a fixed
first-N-rows sample, fixed column order, fixed JSON key order.

---

## 5. Cost model

### 5.1 Output size

```
bytes ≈ fixed overhead (about 1.3–1.5 KB) + columns × 90 B
tokens ≈ fixed overhead (about 370) + columns × 22      (estimate)
```

Fixed overhead comes mainly from `sha256`, `read`, `dtypes`, and sheet metadata. Row count only
affects the digits of `rows.data`.

### 5.2 Measured output

| Input | Bytes | Estimated tokens |
|---|---:|---:|
| 5,000 rows × 12 columns, 1 sheet | 2,470 | 637 |
| 1,000 rows × 30 columns, 1 sheet | 4,102 | 1,040 |
| 3 sheets (300 + 1 + empty) | 1,968 | 502 |
| Empty workbook | 447 | 112 |

> Estimate: CJK characters count as 1 token each, other characters as 4 chars/token. Not a tokenizer
> exact value.

### 5.3 Compared with reading the whole table

| Approach | Size | Estimated tokens | Contains data values |
|---|---:|---:|---|
| Whole table as CSV (5,000 × 12) | 501,890 chars | 192,798 | Yes |
| First 100 rows as CSV | 9,579 chars | 3,754 | Yes |
| `df.head(5)` | 517 chars | 220 | **Yes (5 real rows)** |
| **This tool (12 columns)** | **2,470 bytes** | **637** | **No** |

About 1/300 of the whole table; more expensive than `head(5)`, but with **zero data values** and a
type/read recipe in one shot.

### 5.4 When it fits

Fits: understanding structure before generating cleaning, aggregation, or export code; sensitive data
that must not be sampled into a model.

Does not fit: tasks that need row-level data (cleaning, aggregation, export). Those still need a
controlled data-reading step.

---

## 6. Performance

Measured on this machine (Python 3.10.5 / pandas 2.3.2):

| Input | Time | Peak RSS |
|---|---:|---:|
| 5,000 rows × 12 columns | 0.70 s | 47 MB |
| 100,000 rows × 12 columns | 16.9 s | 57.5 MB |

- Parsing is row-streaming, so memory is nearly independent of row count; 100k rows use only ~10 MB
  more than 5k;
- The cost is openpyxl XML parsing (about 6,000 rows/s); a million rows takes roughly 2.5–3 minutes,
  close to the 300 s timeout;
- For million-row files, split the workbook, raise the timeout, or switch to a faster engine
  (e.g. calamine).

The tool uses asynchronous `execFile`, so it does not block the Host event loop; it supports
cancellation and a 300 s timeout.

---

## 7. Security and privacy

### 7.1 Guarantees

- **No data cell values**: no samples, no masked values, no first-N rows;
- **No full path**: basename only;
- **Numeric ranges at two significant digits**: e.g. `33327` → `33000`;
- **No upload, no network**: parsing happens in a local Python child process;
- **Auditable**: SHA-256 identifies the analyzed file.

### 7.2 Information that is still emitted

| Information | Risk | Notes |
|---|---|---|
| Header text | May contain sensitive field names | Required structure; header redaction can be added |
| Row / column counts | Scale information | Low risk |
| Numeric ranges | Approximate magnitude can be inferred | Limited to two significant digits |
| Distinct count / null ratio | Aggregate information | Sample-based |
| Basename | May contain a project name | Can be truncated or renamed |

### 7.3 Residual risks

- Headers themselves may be sensitive (e.g. a person’s name as a column);
- In extreme cases, range + distinct count + null ratio can reveal part of a distribution;
- The plugin calls python3 with the host user’s permissions from inside the Host process, bypassing
  the session file sandbox; `file_path` has no directory allowlist;
- Header text is returned verbatim, which is a prompt-injection surface.

Recommendations: run DSH as a least-privilege user; isolate untrusted files first; add an allowlist
for directories when stronger constraints are needed.

---

## 8. Compatibility

### 8.1 Version matrix

| Component | Verified | Requirement |
|---|---|---|
| DSH | 0.2.2-rc.5 | 0.2.x; `engines.dsh: >=0.2.2-rc.5 <0.3.0` |
| Node | 24.21 (Electron 44) | 24.x; published artifact is `lib/index.js` |
| Python | 3.10.5 | ≥ 3.10 |
| pandas | 2.3.2 | ≥ 2 |
| openpyxl | 3.1.5 | ≥ 3 |

### 8.2 Interpreter resolution

The tool selects an interpreter in this order, trying the next on `ENOENT` or a script-reported
`MISSING_DEPENDENCY`:

1. the `DSH_PYTHON` environment variable (explicit override);
2. `$DSH_HOME/dsh-runtimes/*/dependencies/python/bin/python3` (bundled with DSH;
   `dsh-primary-runtime` preferred);
3. `python3`, `python` on PATH.

So ordinary DSH users do not install Python; macOS’s `/usr/bin/python3` is 3.9 and lacks openpyxl, so
it is skipped automatically. `MISSING_DEPENDENCY` is returned only when every candidate fails.

### 8.3 File formats

| Format | Support | Reader |
|---|:---:|---|
| `.xlsx` / `.xlsm` / `.xltx` / `.xltm` | Yes | openpyxl, streaming |
| `.xls` | Yes (needs xlrd) | pandas, whole sheet in memory |
| `.csv` | No | — |

Encrypted workbooks, macro execution, and external-link refresh are not supported.

### 8.4 Platforms

Verified on macOS arm64. Linux / Windows untested.

---

## 9. Configuration and deployment

### 9.1 Profile patch

```yaml
- insert:
    - id: excel-schema
      name: '/absolute/path/to/dsh-excel-schema/lib/index.js'
```

### 9.2 Bundle

The bundled `cordis.patch.yml` inserts only the Host tool `excel-schema`. The strict-isolation preset
is an optional file, `presets/strict.patch.yml`, and is not installed by default.

### 9.3 Script flags

For CLI debugging or future exposure as tool configuration:

| Flag | Default | Description |
|---|---:|---|
| `--sample-rows` | 500 | Rows used for type inference |
| `--max-bytes` | 536870912 | File size limit (512 MB) |
| `--max-sheets` | 50 | Maximum sheets parsed; excess yields `SHEETS_TRUNCATED` |

### 9.4 Distribution notes

- The published artifact is `lib/index.js` (`pnpm build`), `main` points to it, and `files` ships only
  `lib` plus runtime files;
- Local directory installs link the checkout; run `pnpm build` before publishing a tarball or npm
  package, otherwise `lib` is stale;
- There are no runtime npm dependencies on the Node side (built-ins only), so no extra pnpm install is
  needed after installation;
- Locale files and an icon are recommended so the Plugins page shows a title and icon (currently it
  falls back to the package name).

### 9.5 Optional strict preset (not installed by default)

The default install registers the tool only and **does not change any Agent’s toolset**. When a
session must be physically unable to read data files, merge `presets/strict.patch.yml` into the
profile patch (or install it as its own bundle) and select the **Excel Contract** preset for new
sessions.

That preset keeps:

| Kept | Purpose |
|---|---|
| `extract_schema` | Read workbook structure (this plugin) |
| `write` | Write-only; save analysis code |
| `ask_user_question` | Ask the user when column meaning is unclear |
| compaction | Long-session context management |

It removes `bash`, `read`, `edit`, `grep`, `glob`, `read_image`, `office_*`, `web_*`, `subagent`,
`workflow`, and `plugin_manager`. The cost is losing the run/read/debug loop, so it suits sensitive
data plus human execution only; everyday development uses the default install.

Notes:

- the preset applies to new sessions; existing sessions keep their startup composition;
- `write` cannot read, but it can overwrite files;
- the default install never creates this preset and does not affect other features.

### 9.6 Publishing

1. `pnpm build` and confirm `lib/index.js` is current;
2. `npm pack --dry-run` to inspect the tarball;
3. `npm login --registry=https://registry.npmjs.org` then `npm publish --access public`
   (`publishConfig` targets npmjs; the CNPM/npmmirror default registry cannot publish packages);
   verify the registry’s `dist-tags.latest` and that the tarball downloads;
4. GitHub: create the repository, add the `dsh-plugin` topic, tag, and create a Release (optionally
   attach the `npm pack` `.tgz`);
5. Open a PR to `awesome-dsh-plugin/awesome-dsh-plugin` adding
   `data/plugins/<owner>__<repo>.yml` with `category: tools`;
6. After the merge, DSHMarket and the site ingest it automatically (usually within a day).

Fill in `repository` / `homepage` / `bugs` before publishing; the current `license` is MIT.

---

## 10. Troubleshooting

| Symptom | Cause | Fix |
|---|---|---|
| `extract_schema` missing from tools | `apply` threw; entry is `inactive` | Check Host logs; validate the parameter schema; restart |
| `unsupported JSON schema` | A parameter used `required: false` | Omit `required` for optional parameters |
| `MISSING_DEPENDENCY` | Every interpreter candidate lacks pandas/openpyxl | Set `DSH_PYTHON` to an interpreter with them |
| `SHEET_NOT_FOUND` | `sheet_name` mismatch | Omit `sheet_name` to list all |
| `HEADER_OUT_OF_RANGE` | Row out of range or < 1 | Omit `header_row` |
| All columns `empty` | Header only, or formulas without cached values | Confirm data rows exist |
| Missing read recipe fields | Duplicate names or extra data columns | Read `warnings`; handle names manually |
| `TIMEOUT` | File too large | Split it or raise the timeout |
| Excel Contract still shows bash/read | Preset not enabled (strict patch not merged) or old session | Enable the optional preset and start a new session |

---

## 11. Design decisions

**D1: Zero cell values instead of masked samples.**
Masked values still leak information (last four digits, domains, lengths) and can be mistaken for
trusted content. Removing samples changes the boundary from “is the redaction complete?” to “the
structure contains no values.” The cost is that column meaning relies on headers and type inference.

**D2: Streaming openpyxl instead of loading the whole sheet with pandas.**
Memory decouples from row count (57 MB at 100k rows), which suits large files; the cost is
openpyxl’s parsing speed.

**D3: Emit a `read` recipe.**
Structure alone still forces the model to guess `header` and dtypes; executable parameters are what
make “write it right the first time” possible.

**D4: Numeric ranges over the whole column, statistics over the sample.**
Range directly influences type choice, so it must be accurate; null ratio and distinct count only need
magnitude, so sampling avoids full-column set memory.

**D5: Heuristic header detection instead of requiring the user to specify.**
Real tables commonly have title rows and merged cells; deterministic rules are explainable, and
low-confidence candidates are handed back to the model.

**D6: Errors as JSON instead of exceptions.**
The model can read `code` and `hint` and correct itself instead of guessing at `Command failed`.

**D7: Interpreter fallback chain.**
Python installations differ wildly across machines; the DSH bundled runtime is the only dependable
baseline. Try it first, then PATH, and fail only when all candidates fail — no manual configuration.

---

## 12. Known limitations

| # | Limitation | Impact | Mitigation |
|---:|---|---|---|
| L1 | Types come from the first 500 rows | New types later in the column are misjudged | Increase `--sample-rows` or add `full_scan` |
| L2 | `null_ratio` / `distinct` are sample-based | Deviation from the full table | Check `rows.sampled`; compute exactly separately |
| L3 | openpyxl parses about 6,000 rows/s | A million rows approaches the 300 s timeout | Split the file / faster engine |
| L4 | `.xls` loads the whole sheet | Large `.xls` uses much memory | Convert to `.xlsx` |
| L5 | Formula cells use cached values | Uncalculated files show `empty` | Open and save in Excel |
| L6 | Duplicate names / extra data columns | `read.dtypes` is omitted | Read warnings and handle names manually |
| L7 | Merged cells keep only the top-left value | Some names become `Column_N` | Expand merged ranges |
| L8 | Hidden rows/columns/sheets are not special-cased | They are read normally | Add an ignore option |
| L9 | No `.csv` support | Limited sources | Implement a CSV reader separately |
| L10 | Header text is emitted verbatim | Prompt-injection surface | Sanitize at the integration side |
| L11 | `file_path` has no directory allowlist | Any readable file can be opened | Add an allowlist |
| L12 | No cache | Repeated parses | Cache by sha256 + mtime |
| L13 | No locale/icon | Plugins shows the package name | Add resources |

---

## 13. Development and testing

### 13.1 Layout

Build: `pnpm build` (`tsc`) produces `lib/index.js`; `main` points to it, and `src/index.ts` is the
source.

```
dsh-excel-schema/
├── package.json
├── cordis.patch.yml
├── src/
│   └── index.ts              # source: tool registration, async execution, error passthrough
├── lib/
│   └── index.js              # build artifact (published)
└── scripts/
    └── extract_schema.py     # streaming parse, headers, types, contract
```

### 13.2 Local verification

```bash
pnpm build
python3 scripts/extract_schema.py /path/to/book.xlsx
python3 scripts/extract_schema.py /path/to/book.xlsx Sheet1 2
python3 scripts/extract_schema.py /path/to/book.xlsx --sample-rows 2000
```

Verify the read recipe:

```python
import json, subprocess, pandas as pd
d = json.loads(subprocess.check_output(["python3", "scripts/extract_schema.py", "book.xlsx"]))
read = d["sheets"][0]["read"]
df = pd.read_excel("book.xlsx", sheet_name=read["sheet"], header=read["header"],
                   engine=read["engine"], dtype=read.get("dtypes"),
                   parse_dates=read.get("parse_dates"))
assert len(df) == d["sheets"][0]["rows"]["data"]
```

Verify registration with the DSH runtime:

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

### 13.3 Test matrix

| Case | Expected |
|---|---|
| Title row + header on row 2 | `header.row=2`, `high` |
| No title row | `header.row=1` |
| Double/merged header | Skip the title row and find the real header |
| Header only | `rows.data=0`, type `empty` |
| Multiple sheets | Independent contract per sheet |
| Empty sheet | `EMPTY_SHEET`, `columns=[]` |
| Real date cells | `date` + format |
| Date strings `2015-10-02` | `date` + `yyyy-MM-dd` |
| Numeric column | `integer`/`float` + whole-column range |
| Numeric strings (thousands separators) | `text` + `hint=numeric_string` |
| Phone / ID / email | Type `text`, correct `semantic`, no values emitted |
| Read recipe fed to pandas | Same rows, names, and dtypes |
| Two consecutive calls on the same file | Byte-identical output |
| Missing file / sheet / header out of range | Matching error code, exit 2 |
| 100k rows | Memory < 100 MB |
| `DSH_PYTHON` points at an interpreter lacking dependencies | Falls back to the bundled interpreter and succeeds |

---

## 14. Roadmap

**P0**

- Cache results by `sha256 + mtime`;
- Expose `--sample-rows` and an allowlisted directory as tool configuration.

**P1**

- `full_scan` option: whole-column `null_ratio` and `distinct`;
- Faster parsing engine (calamine / duckdb) for million-row files;
- `.csv` support (encoding and delimiter detection);
- Expand merged cells and improve double-row headers.

**P2**

- Locale files and an icon for the Plugins page;
- Output code skeletons (pandas reader + DDL);
- MCP wrapper for reuse across clients.

---

## 15. Glossary

| Term | Meaning |
|---|---|
| Structure contract | The set of header, type, format, read recipe, and row-count descriptions |
| Read recipe (`read`) | pandas-ready parameters: sheet, header, engine, dtypes, parse_dates |
| Sample | The first N rows after the header, used for type inference and aggregate statistics |
| Semantic hint | Column meaning inferred from the name; not a strict type |
| Shape | Length range and character classes of a text column |
| Deterministic output | Byte-identical output for the same input and version |

---

## 16. License

MIT. See [LICENSE](LICENSE).
