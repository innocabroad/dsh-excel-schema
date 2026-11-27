# dsh-excel-schema

English | [中文](README.zh.md)

## What this plugin is for

This plugin extracts the structure of an Excel workbook — sheets, column names, data types, header positions, row counts, and the parameters required to read it — and passes that information to the AI.

It does not read or return the workbook's data. Given that structure and your requirements, the AI writes the code that processes or analyzes the workbook. The code runs locally against the original file. Sensitive data therefore does not need to be uploaded, and the AI can still produce executable code.

Besides structure, the plugin returns descriptive statistics: numeric ranges are computed over the whole column and rounded to two significant digits; null ratios and distinct counts are computed from a sample (the first 500 rows by default); text columns also get a length range and character classes. None of these contains an individual record. By default these are sample-based; pass `full_scan: true` for whole-column statistics (slower).

## Why it exists

Excel workbooks often contain names, ID numbers, phone numbers, and salaries — data that should not be uploaded to an AI. Describing the columns and structure by hand is tedious, especially with many columns, many sheets, and repeated files.

This plugin automates that step: one call returns the complete structure, the AI writes code from it, and the data stays local.

## How to use it

1. Install once: Plugins → Add plugin → select this directory.
2. After that, provide the file path and the requirement in a message, for example:

```
/data/employees.xlsx, median salary by department
```

The AI calls `extract_schema`, receives the structure, and writes the processing code. The code runs locally; DSH Desktop ships Python, so no extra installation is needed.

If the AI does not call the plugin, remind it: "Use extract_schema to look at the structure first."

## What it does not do

- it does not read or return data rows;
- it does not produce conclusions directly, only processing code;
- it does not support `.csv`, only Excel workbooks;
- it is not intended for million-row files: parsing runs at about 6,000 rows/s.

## More

- [Technical reference (English)](docs/TECHNICAL.md)
- [技术参考（中文）](docs/TECHNICAL.zh.md)

The full contract, header-detection rules, performance data, security boundaries, and publishing steps are there.

## License

MIT.
