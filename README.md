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

## How to make the AI call it

After installation the plugin registers a global rule with the agent: for an Excel workbook, call `extract_schema` first and do not read or print data rows. In normal use you can simply state the request; you do not have to name the tool every time.

If the AI still reads the file directly, use the wording below:

**One file:**

> Use extract_schema to profile /data/employees.xlsx. Do not open or print data rows with pandas or bash. Write Python code that computes median salary by department; I will run it locally.

**A folder:**

> For every .xlsx under /data/reports/, call extract_schema to build a data profile. Do not read or print any data row. Write the analysis code from the profiles.

**If the AI still reads the file**, add:

> Do not open the file contents; use only the profile returned by extract_schema.

**Under the strict preset** (no `glob`, so it cannot list a directory), provide the paths:

> Call extract_schema for each of these files: /data/reports/a.xlsx, /data/reports/b.xlsx. Do not read or print data rows. Write the analysis code from the profiles.

The code runs locally; DSH Desktop ships Python, so no extra installation is needed.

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
