# Excel & Data Automation Toolkit

三个可以直接用的小工具，解决自由职业单里最常见的三类表格活：

| 工具 | 解决什么问题 | 用法 |
| --- | --- | --- |
| `clean_csv.py` | 脏 CSV（空格、重复行、空行、`$1,250.00`、三种日期格式、列名乱）→ 带表头样式、冻结首行、自动筛选、日期格式正确的 `.xlsx` | `python clean_csv.py data.csv -o clean.xlsx --report report.txt` |
| `excel_audit.py` | 体检客户的旧表格：`#REF!`/`#DIV/0!` 等错误值、引用已删除工作表、整列引用、合并单元格、隐藏行列、表头空缺、数据区空行、公式列里混了手填数字 → Markdown 报告 | `python excel_audit.py book.xlsx -o report.md` |
| `make_broken_sample.py` | 生成带上述毛病的示例文件，方便演示 / 回归测试 | `python make_broken_sample.py` |

## 实测输出（都在 `sample/` 目录里）

* `sales_messy.csv` → `sales_cleaned.xlsx`：7 列 / 8 行输入，清掉 2 空行 + 1 重复行，保留 6 行；日期全部变成真正的 Excel 日期，金额/数量变数字，SKU 保持文本（不会把 `A-100` 算成 `-100`）。
* `audit_report.md`：对 `broken_book.xlsx` 报出 8 项问题（表格里逐条列了单元格坐标）。

## 依赖

```bash
python3 -m venv .venv && .venv/bin/pip install openpyxl
```

## 可以承接的服务

* CSV / 导出报表 / 各种系统导出的 Excel 清理、去重、合并、格式统一
* 表格体检 + 修复报告（为什么公式报错、为什么筛选乱了）
* 公式修复（VLOOKUP/XLOOKUP/SUMIFS/IFERROR、跨表汇总）
* 多表合并、按月分表、数据透视表模板
* 固定流程的表格自动化脚本（每周输入新文件，一键出成品）

联系方式：GitHub 仓库 issue 或私信。
