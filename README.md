# Finance Agent Skills

[中文说明](#中文说明) · [English](#english) · [MIT](LICENSE)

## 中文说明

用一张月度汇总表回答三个问题。利润变了多少？哪些项目影响最大？哪些费用值得回查？

首个技能 [月度利润复核](skills/monthly-profit-review/SKILL.md) 在本机运行。下载后可在浏览器打开 [示例报告](examples/demo.html)，或使用 [模拟门店数据](examples/demo.csv) 重现计算。

## 示例结果

模拟门店二月比一月多卖了 12,000 元，利润却从 28,000 元降至 26,500 元。采购成本和推广费分别增加 7,000 元和 5,000 元，抵消销售增长。新增展位费 2,000 元，配送费节省 500 元，合计减利 1,500 元。

## 开始使用

在项目根目录执行，推荐 Python 3.10 及以上。仅处理 CSV 时无需安装第三方库。读取 Excel 和运行完整测试前先安装依赖。

```powershell
python -m pip install -r requirements.txt
python -B skills/monthly-profit-review/scripts/review.py examples/demo.csv review.html
python -B -m unittest discover -s tests -v
```

输出文件已存在时请换一个新文件名。若希望 Codex 使用本地技能，可在本项目中指明读取 `skills/monthly-profit-review/SKILL.md`，并提供输入文件与报告保存路径。

## 数据约定

| 列 | 示例 | 要求 |
|---|---|---|
| 月份 | 2026-02 | 恰好两个相邻月，Excel 按文本填写 |
| 类别 | 费用 | 收入、成本、费用 |
| 项目 | 推广费 | 同月同类唯一，两月项目匹配 |
| 金额 | 1250.25 | 单一币种，单位元，最多两位小数 |

CSV 使用 UTF-8。Excel 使用名为「经营明细」的工作表，表头按上述顺序，须提供数值。请勿同时录入合计和明细。收入、成本和费用日常发生额均填正数，冲回可填负数。首次发生的项目经核实后在上月填 0。

按收入减成本减费用计算表内利润。以分为单位运算。费用增加至少 1,000 元且增幅不低于 20% 时提示，零基数和负基数单独处理。提示供复核使用，具体原因需结合业务单据判断。

## 数据边界

仓库只提供虚构示例。实际数据和报告可放在本地 `private/` 下，不要将其提交。提交前请检查暂存区，避免上传原始账表、生成报告或凭据。

## English

**Why did profit fall when sales grew?** The first skill, [Monthly Profit Review](skills/monthly-profit-review/SKILL.md), reconciles two adjacent months of revenue, costs and expenses. Run it locally with Python or point Codex at the skill file. The input schema and HTML report are in Chinese.

In the [fictional store example](examples/demo.csv), sales rose by 12,000. Purchases rose by 7,000 and promotion by 5,000, absorbing the entire increase. A new booth fee of 2,000 and delivery savings of 500 explain the remaining **1,500 decline in profit**, from 28,000 to 26,500.

### Quick start

Use Python 3.10 or newer from the repository root. CSV processing uses only the standard library.

```sh
python -B skills/monthly-profit-review/scripts/review.py examples/demo.csv review.html
```

Open `review.html` in your browser. Use a different filename for each run. You can also download the [sample HTML](examples/demo.html) and open it locally.

For Excel input and the test suite, run these commands.

```sh
python -m pip install -r requirements.txt
python -B -m unittest discover -s tests -v
```

### Input and interpretation

Use a UTF-8 CSV or an XLSX worksheet named `经营明细`. Use exactly these columns in order.

| Header | Meaning | Example |
|---|---|---|
| 月份 | Month stored as text | 2026-02 |
| 类别 | Revenue, cost or expense | 收入 / 成本 / 费用 |
| 项目 | Item name | 推广费 |
| 金额 | Amount in one currency, up to two decimal places | 13000.00 |

Supply matching items in both months, one row per month, category and item. Use positive amounts for regular entries and negative amounts for reversals. Exclude totals and formulas. Only enter zero after confirming there was no activity.

Profit here equals revenue less costs and expenses in the input. The report flags expense increases of at least 1,000 and at least 20%, with separate handling for zero or negative prior values. These flags help prioritize review. Check supporting records before drawing conclusions.

### Privacy and contributions

The Python script runs locally. Reports include input values. Keep real data and generated reports out of Git and use synthetic examples in issues or pull requests. Include the expected result and a regression test when proposing a calculation change.

## License

[MIT](LICENSE) · Copyright © 2026 haofengim
