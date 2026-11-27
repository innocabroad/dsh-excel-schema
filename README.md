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

## How to use it

1. Install: in Plugins → Add plugin, enter the package name `dsh-excel-schema` (once published), or run `dsh plugin add dsh-excel-schema`. For local development, select the plugin directory instead. It is usable right after installation; restart DSH only if the tool does not appear.
2. After that, provide the file path and the requirement in a message, for example:

```
/data/employees.xlsx, median salary by department
```

The AI calls `extract_schema` to get the data profile, then writes the processing code. The code runs locally; DSH Desktop ships Python, so no extra installation is needed.

If the AI does not call the plugin, remind it: "Use extract_schema to look at the structure first."

> Until the plugin is published to npm and listed in the catalog, Discover will not find it. That is expected; it appears after publication and listing.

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
