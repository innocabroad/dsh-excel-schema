# dsh-excel-schema

English | [中文](README.zh.md)

**You don't want to hand your spreadsheet to an AI. You just want the code that processes it.**

That's what this plugin is for.

## What happens

You tell the AI where the file is and what you want, for example:

> /data/employees.xlsx — median salary by department.

The AI calls this plugin first. The plugin opens the workbook on your machine and tells the AI what
the table looks like:

- how many sheets there are, and which row each header sits on;
- each column's name and type (number, date, text, ...);
- how many rows it has;
- the read parameters that fit the file;
- rough numeric ranges, null ratios, and how many distinct values there are.

That's it. No rows are sent, not even one sample.

So the AI knows "salary" is a numeric column and "department" is text, but it does not know who any
individual row belongs to or what they earn.

## Then what

The AI writes Python code from that. The code runs on your machine and reads the file where it lives.

DSH Desktop ships Python, so there is nothing to install. The result stays local too.

## What you do

1. Install once: Plugins → Add plugin → pick this folder.
2. After that: send "file path + what you want".

If the AI does not catch on, nudge it: "Use extract_schema to look at the structure first."

## When not to use it

- You want the AI to read the data and give you a conclusion — it cannot see the data;
- the file is CSV — Excel only for now;
- the sheet has millions of rows — parsing gets slow.

## More

- [Technical reference](docs/TECHNICAL.md)
- [技术参考](docs/TECHNICAL.zh.md)

## License

MIT.
