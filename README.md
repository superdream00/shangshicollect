# shangshicollect

上市公司财报数据采集工具 — 从年度报告PDF中批量提取财务数据，写入Excel并美化。

## 功能

从上市公司年度报告PDF中自动提取以下6项财务数据：

| 字段 | 说明 |
|------|------|
| 2025年净利润（亿） | 归属于上市公司股东的净利润 |
| 净利润增速（%） | 同比增长率 |
| 25年研发经费（亿元） | 研发投入金额 |
| 研发人员数量 | 研发人员总数 |
| 25年新增研发人员 | 相比上年新增人数 |
| 研发费用占营收比例（%） | 研发投入占营业收入比例 |

## 安装

```bash
pip install -r requirements.txt
```

## 使用方法

```bash
# 完整流程：提取数据 + 扫描缺失公司 + 美化Excel
python shangshicollect.py --excel "数据.xlsx" --pdf-dir "./pdfs" --output "结果.xlsx"

# 仅提取已有公司的数据
python shangshicollect.py --excel "数据.xlsx" --pdf-dir "./pdfs" --extract-only

# 扫描未收录公司（研发人员>=300）
python shangshicollect.py --excel "数据.xlsx" --pdf-dir "./pdfs" --scan-missing --min-rd 300

# 仅美化Excel
python shangshicollect.py --beautify "结果.xlsx"
```

## 参数说明

| 参数 | 必填 | 说明 |
|------|------|------|
| `--excel` | 是 | 输入Excel文件路径 |
| `--pdf-dir` | 是 | 年报PDF所在目录（含 `annual_reports_index.csv`） |
| `--output` | 否 | 输出文件路径（默认：原文件名_补充版.xlsx） |
| `--extract-only` | 否 | 仅提取数据，不扫描缺失公司 |
| `--scan-missing` | 否 | 扫描index中未收录的公司 |
| `--min-rd` | 否 | 扫描时的最低研发人员数（默认300） |
| `--beautify` | 否 | 仅美化指定Excel文件 |
| `--cache-dir` | 否 | 缓存目录（默认与excel同目录） |

## 索引文件格式

`annual_reports_index.csv` 需包含以下列：

```csv
company_name,security_code,exchange,industry,report_title,pdf_url,publish_date,market_cap,acquisition_timestamp,local_file_path
北方华创,002371,SZ,半导体设备,...,2025-04-25,2000亿,2025-05-01,northern.pdf
```

## 特性

- **多策略匹配**：叙述文本 + 表格格式 + 单位自动检测
- **模糊匹配**：精确 → 子串 → 去后缀，三级公司名匹配
- **异常清洗**：基于市值比例自动过滤单位换算错误
- **断点续传**：JSON缓存，中断后可继续
- **Excel美化**：表头底纹、隔行变色、自动换行、冻结首行

## License

MIT
