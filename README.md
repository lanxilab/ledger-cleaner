# ledger-cleaner

Clean up messy Excel ledgers: merge several files into one table, normalise dates and amounts, drop duplicate rows, and get a monthly summary.

Built because merging five store spreadsheets with different headers is a whole afternoon of copy-paste and it still comes out wrong.

## What it handles

- Several `.xlsx` files in one folder, or a list of files
- Header names that differ between files: `date` / `Date` / `date ` / `发生日期` all map to the same column
- Dates written as `2026-11-03`, `2026/11/3`, `2026.11.5`, `2026年12月1日`, `11/9`, or as Excel serial numbers
- Amounts as `1,200.00`, `¥1200`, `1200元`, or plain numbers
- Duplicate rows across files
- Missing amounts, derived from quantity x unit price when both exist

## Output

One workbook with three sheets:

1. `details` - every row merged, dates and amounts normalised, source file recorded
2. `monthly` - order count and amount per month, with a total row
3. `issues` - rows missing a date, duplicates removed, total rows read

## Usage

```
python ledger_cleaner.py <folder-or-files...> --out=result.xlsx
```

## Header aliases

| Canonical | Also accepted |
| --- | --- |
| date | date, time, 日期, 发生日期, 单据日期 |
| order_no | no, order, 单号, 单据号, 订单号 |
| item | name, 品名, 名称, 商品, 货物名称 |
| spec | model, 规格, 型号, 规格型号 |
| qty | qty, 数量, 件数 |
| unit_price | price, 单价, 价格 |
| amount | amount, 金额, 总额, 合计金额, 价税合计 |
| supplier | 供应商, 单位, 客户, 往来单位 |
| note | remark, 备注, 说明 |

## Limits

- Reads `.xlsx` / `.xlsm` only, not legacy `.xls`
- Header must be within the first 8 rows of a sheet, otherwise the sheet is skipped
- No cross-file joins beyond the merge

## Requirements

Python 3.9+ and `openpyxl`.
