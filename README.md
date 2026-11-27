# dsh-excel-schema

English | [中文](README.zh.md)

**Let AI write the code, not read your data.**

You have an employee, customer, or finance workbook. You want AI to write the analysis code, but you
do not want to upload the data. This plugin does exactly that.

## What it does

The plugin reads the workbook on your machine and gives the AI only the structure:

- sheets, column names, types, header positions, row counts;
- a pandas-ready read recipe;
- aggregate statistics (numeric ranges, null ratios, distinct counts).

**The AI cannot see** names, ID numbers, phone numbers, salaries, or any record.
**The AI can see** column names, types, header positions, row counts, the read recipe, and the
aggregates above.

No data rows, no samples, no masked values.

## Use it

1. **Install once**: Plugins → Add plugin → select this directory.
2. **Each time**: send a message with the path and the result you want:

```
/data/employees.xlsx, median salary by department
```

The AI calls `extract_schema`, receives the structure, and writes the analysis code. You run it on
your machine; DSH ships Python, so there is nothing else to install.

If the AI does not call the plugin, remind it: “Use extract_schema to inspect the structure first.”

## Requirements

- DSH 0.2.x (verified on 0.2.2-rc.5);
- Excel workbooks: `.xlsx`, `.xlsm`, `.xltx`, `.xltm`, `.xls`;
- Python: bundled with DSH Desktop; no setup.

## What it is not

- not a data reader: it never returns data rows;
- not an analysis engine: the code is written by AI/you and runs locally;
- not for `.csv`; Excel workbooks only;
- not for million-row files: parsing is roughly 6,000 rows/s.

## Details

- [Technical reference (English)](docs/TECHNICAL.md)
- [技术参考（中文）](docs/TECHNICAL.zh.md)

Contract fields, header algorithm, cost, performance, security, the optional strict preset, and
publishing live there.

## License

MIT. See [LICENSE](LICENSE).
