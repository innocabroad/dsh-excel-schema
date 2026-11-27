# dsh-excel-schema

[English](README.md) | 中文

## 这个插件是做什么的

这个插件在本地读取 Excel 工作簿，生成一份**数据画像**，交给 AI。

数据画像包括两部分：

1. **模式推断**：sheet、表头行、列名、数据类型；
2. **描述性统计**：数值范围、缺失率、基数（不同值的个数）、文本长度与字符类型。

插件会读取原始数据来计算这些统计，但**不会把任何一条数据记录发给 AI**。AI 拿到的是画像，不是数据行。

AI 根据画像和你的需求编写处理代码；代码在本地读取原文件运行。因此，敏感数据不需要上传给 AI。

描述性统计默认使用表头后的前 500 行；传 `full_scan: true` 时按整列计算（更慢）。整列统计时，基数上限为 50,000，超过会标记 `distinct_capped`。

## 为什么需要它

Excel 表格中常包含姓名、身份证号、手机号、金额等敏感字段，通常不适合直接上传给 AI。手工向 AI 描述列名和结构又很繁琐，尤其是列数多、sheet 多、需要重复处理同类文件时。

这个插件把这一步自动化：一次调用得到数据画像，AI 据此编写代码，数据始终保留在本地。

## 安装

### 1. 插件库（发布后，推荐）

在 Plugins → Add plugin 里输入包名 `dsh-excel-schema`，安装即可。

> 现在还没发布到 npm、也没被插件库收录，所以还搜不到；发布并收录后才会出现。

### 2. GitHub 仓库（现在就能用）

```bash
dsh plugin --profile desktop add github:innocabroad/dsh-excel-schema
```

如果这条不接受，用完整的 Git 地址：

```bash
dsh plugin --profile desktop add git+https://github.com/innocabroad/dsh-excel-schema.git
```

装完打开 Plugins，确认 `dsh-excel-schema` 已启用；没有就启用一下，或重启 DSH。

### 3. 本地目录（开发）

```bash
git clone https://github.com/innocabroad/dsh-excel-schema.git
dsh plugin --profile desktop add ./dsh-excel-schema
```

也可以 Plugins → Add plugin → 选择这个目录。

> `desktop` 是 DSH Desktop 默认的 profile 名；用其他 profile 时换成对应名字。

## 怎么让 AI 调用

装好插件后，它会向 Agent 注册一条全局规则：遇到 Excel 工作簿时，先调用 `extract_schema`，不要读取或打印数据行。所以通常你直接说需求就行，不必每次点名。

如果 AI 还是直接读了文件，再用下面的说法点名：

**单个文件：**

> 用 extract_schema 读取 /data/员工花名册.xlsx 的数据画像；不要用 pandas 或 bash 打开或打印数据行；按部门统计月薪中位数，写 Python 代码，我在本地运行。

**一个文件夹：**

> 对 /data/报表/ 下的每个 .xlsx 调用 extract_schema，生成数据画像；不要读取或打印任何数据行；基于画像写分析代码。

**如果 AI 还是直接读了文件**，补一句：

> 不要打开文件内容，只用 extract_schema 返回的画像。

**严格预设下**（没有 `glob`，列不出目录），把路径直接列出来：

> 对以下文件逐个调用 extract_schema：/data/报表/a.xlsx、/data/报表/b.xlsx；不要读取或打印数据行；基于画像写分析代码。

代码在本地运行；DSH Desktop 自带 Python，无需额外安装。

## 它不做什么

- 不把数据行发给 AI；统计在本地计算；
- 不直接给出分析结论，只生成处理代码；
- 不支持 `.csv`，只处理 Excel 工作簿；
- 不适合百万行级文件，解析速度约为 6,000 行/秒。

## 了解更多

- [技术文档（中文）](docs/TECHNICAL.zh.md)
- [Technical reference (English)](docs/TECHNICAL.md)

包含完整的画像字段、表头识别规则、性能数据、安全边界与发布流程。

## 许可证

MIT。
