# dsh-excel-schema

English | [中文](README.zh.md)

## What this plugin does

This plugin reads an Excel workbook locally and produces a **data profile** for the AI.

The profile has two parts:

1. **Schema inference**: sheets, header rows, column names, data types;
2. **Descriptive statistics**: numeric ranges, missing rates, cardinality (distinct counts), text lengths and character classes.

The plugin reads the raw data to compute those statistics, but it **does not send any data record to the AI**. The AI receives the profile, not the rows.

The AI writes processing code from the profile and your requirements; the code reads the original file locally. Sensitive data therefore does not need to be uploaded.

Descriptive statistics use the first 500 rows by default; `full_scan: true` uses the whole column (slower). With a full scan, cardinality is capped at 50,000 and marked `distinct_capped`.

## Why it exists

Excel workbooks often contain names, ID numbers, phone numbers, and salaries — data that should not be uploaded to an AI. Describing the columns and structure by hand is tedious, especially with many columns, many sheets, and repeated files.

This plugin automates that step: one call returns a data profile, the AI writes code from it, and the data stays local.

## Install

### 1. Plugin library (after publication, recommended)

In Plugins → Add plugin, enter the package name `dsh-excel-schema`.

> It is not on npm or in the catalog yet, so Discover cannot find it until it is
> published and listed.

### 2. GitHub repository (works now)

```bash
dsh plugin --profile desktop add github:innocabroad/dsh-excel-schema
```

If that form is rejected, use the full Git URL:

```bash
dsh plugin --profile desktop add git+https://github.com/innocabroad/dsh-excel-schema.git
```

After installation, open Plugins and confirm `dsh-excel-schema` is enabled; enable it
or restart DSH if it is not.

### 3. Local directory (development)

```bash
git clone https://github.com/innocabroad/dsh-excel-schema.git
dsh plugin --profile desktop add ./dsh-excel-schema
```

You can also use Plugins → Add plugin and select the directory.

> `desktop` is the default profile name in DSH Desktop; substitute your profile
> name if you use another one.

## Use

Send the file path and the requirement in a message, for example:

```
/data/employees.xlsx, median salary by department
```

The AI calls `extract_schema` to get the data profile, then writes the processing
code. The code runs locally; DSH Desktop ships Python, so no extra installation is
needed.

If the AI does not call the plugin, remind it: "Use extract_schema to look at the structure first."

## What it does not do

- it does not send data rows to the AI; statistics are computed locally;
- it does not produce conclusions directly, only processing code;
- it does not support `.csv`, only Excel workbooks;
- it is not intended for million-row files: parsing runs at about 6,000 rows/s.

## More

- [Technical reference (English)](docs/TECHNICAL.md)
- [技术参考（中文）](docs/TECHNICAL.zh.md)

The full profile fields, header-detection rules, performance data, security boundaries, and publishing steps are there.

## License

MIT.
