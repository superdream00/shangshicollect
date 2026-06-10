---
name: shangshicollect
description: 从上市公司年报PDF中批量提取财务数据（净利润、研发投入、研发人员等），写入Excel并美化
---

# 上市公司财报数据采集工具

## 功能

从上市公司年度报告PDF中自动提取以下财务数据：

| 字段 | 说明 |
|------|------|
| 2025年净利润（亿） | 归属于上市公司股东的净利润 |
| 净利润增速（%） | 同比增长率 |
| 25年研发经费（亿元） | 研发投入金额 |
| 研发人员数量 | 研发人员总数 |
| 25年新增研发人员 | 相比上年新增人数 |
| 研发费用占营收比例（%） | 研发投入占营业收入比例 |

## 使用方法

### 前置条件

1. Python 3.8+
2. 依赖包：`pip install pandas openpyxl PyPDF2`
3. 年报PDF文件目录，含 `annual_reports_index.csv` 索引文件
4. 待补充的Excel文件（需含 `完整数据` sheet，且有 `公司名字` 列）

### 运行

```bash
# 完整流程：提取数据 + 补充缺失公司 + 美化Excel
python shangshicollect.py --excel "path/to/input.xlsx" --pdf-dir "path/to/pdfs" --output "path/to/output.xlsx"

# 仅提取已有公司的数据
python shangshicollect.py --excel "path/to/input.xlsx" --pdf-dir "path/to/pdfs" --output "path/to/output.xlsx" --extract-only

# 仅扫描缺失公司（研发人员>=300）
python shangshicollect.py --excel "path/to/input.xlsx" --pdf-dir "path/to/pdfs" --output "path/to/output.xlsx" --scan-missing --min-rd 300

# 仅美化已有Excel
python shangshicollect.py --beautify "path/to/excel.xlsx"
```

### 参数说明

| 参数 | 必填 | 说明 |
|------|------|------|
| `--excel` | 是 | 输入Excel文件路径 |
| `--pdf-dir` | 是 | 年报PDF所在目录（含index CSV） |
| `--output` | 否 | 输出文件路径（默认：原文件名_补充版.xlsx） |
| `--extract-only` | 否 | 仅提取数据，不扫描缺失公司 |
| `--scan-missing` | 否 | 扫描index中未收录的公司 |
| `--min-rd` | 否 | 扫描时的最低研发人员数（默认300） |
| `--beautify` | 否 | 仅美化指定Excel文件 |
| `--cache-dir` | 否 | 缓存目录（默认与excel同目录） |

### 索引文件格式

`annual_reports_index.csv` 需包含以下列：

```csv
company_name,security_code,exchange,industry,report_title,pdf_url,publish_date,market_cap,acquisition_timestamp,local_file_path
北方华创,002371,SZ,半导体设备,...,2025-04-25,2000亿,2025-05-01,northern_chuangchuang.pdf
```

关键列：
- `company_name`：公司名称（用于匹配）
- `local_file_path`：PDF文件相对于 `--pdf-dir` 的路径
- `market_cap`：市值（亿，用于异常值清洗）
- `industry`：行业（写入Excel）

## 处理流程

1. **加载Excel** → 读取公司名单
2. **匹配PDF** → 通过公司名称模糊匹配index中的PDF文件
3. **提取数据** → 用PyPDF2解析PDF，正则匹配财务数据
4. **异常清洗** → 基于市值比例过滤单位换算错误
5. **扫描缺失** → 遍历index中未收录公司，筛选研发人员≥N
6. **写入Excel** → 添加新列，保留原有sheet
7. **美化格式** → 表头底纹、自动换行、冻结首行

## 异常值处理规则

- 研发投入 > 5000亿 → 置空
- 研发投入 > 市值 × 5 → 置空
- 净利润绝对值 > 5000亿 → 置空
- 净利润绝对值 > 市值 × 10 → 置空
- 研发费用占营收比例 > 50% → 重新提取（可能匹配错误）

## 缓存机制

所有提取结果缓存在JSON文件中，支持断点续传：
- `extraction_cache.json`：主数据提取缓存
- `rd_ratio_cache.json`：研发费用占比缓存
- `new_rd_companies.json`：新增公司扫描缓存

重复运行时自动跳过已处理的公司。

## 注意事项

- PDF必须是文字型（非扫描图片），否则无法提取
- 不同年报的表格格式差异较大，采用多策略匹配
- 处理500+PDF约需10-30分钟，取决于PDF大小和页数
- Windows环境下需设置 `PYTHONIOENCODING=utf-8`
