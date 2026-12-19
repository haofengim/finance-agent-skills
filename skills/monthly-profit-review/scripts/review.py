"""Offline two-period P&L reconciliation. Monetary calculations use integer cents."""
import argparse
import csv
from decimal import Decimal
from html import escape
from pathlib import Path
import re

HEADER = ["月份", "类别", "项目", "金额"]
SIGN = {"收入": 1, "成本": -1, "费用": -1}


def rows(path):
    if path.suffix.lower() == ".csv":
        with path.open(encoding="utf-8-sig", newline="") as f:
            yield from csv.reader(f, strict=True)
    elif path.suffix.lower() == ".xlsx":
        from openpyxl import load_workbook
        book = load_workbook(path, read_only=True, data_only=False)
        try:
            if "经营明细" not in book.sheetnames:
                raise ValueError("缺少工作表「经营明细」")
            for i, row in enumerate(book["经营明细"].iter_rows(), 1):
                if any(c.data_type in ("f", "e") for c in row):
                    raise ValueError(f"第 {i} 行含公式或错误值，请先核对并导出数值")
                yield [c.value for c in row]
        finally:
            book.close()
    else:
        raise ValueError("仅支持 CSV 或 XLSX")


def parse(data):
    periods = {}
    for i, raw in enumerate(data, 1):
        fields = ["" if v is None else str(v).strip() for v in raw]
        if i == 1:
            if fields != HEADER:
                raise ValueError("请按顺序使用表头 " + "、".join(HEADER))
            continue
        if not any(fields):
            continue
        if len(fields) != 4 or not all(fields):
            raise ValueError(f"第 {i} 行必须填写四列")
        month, kind, item, value = fields
        if not re.fullmatch(r"[1-9]\d{3}-(0[1-9]|1[0-2])", month) or kind not in SIGN:
            raise ValueError(f"第 {i} 行月份或类别无效")
        if not re.fullmatch(r"-?(?:\d{1,16}|\d{1,3}(?:,\d{3}){1,4})(?:\.\d{1,2})?", value):
            raise ValueError(f"第 {i} 行金额格式错误，请按元填写，最多两位小数")
        bucket = periods.setdefault(month, {})
        if (kind, item) in bucket:
            raise ValueError(f"第 {i} 行同月同类项目重复，请先汇总")
        bucket[kind, item] = int(Decimal(value.replace(",", "")) * 100)
    if len(periods) != 2:
        raise ValueError("需要恰好两个月的数据")
    first, last = sorted(periods)
    y, m = map(int, first.split("-"))
    if last != f"{y + (m == 12):04}-{m % 12 + 1:02}":
        raise ValueError("两个月份不相邻")
    if periods[first].keys() != periods[last].keys():
        raise ValueError("两月项目不一致，请检查漏报。确认无发生额后再补 0")
    return first, last, periods[first], periods[last]


def analyze(data):
    first, last, a, b = parse(data)
    def profit(period):
        return sum(SIGN[kind] * v for (kind, _), v in period.items())
    lines = []
    for key, previous in a.items():
        kind, item = key
        now = b[key]
        change = now - previous
        flag = ""
        if kind == "费用" and change >= 100_000:
            if previous == 0:
                flag = "新增费用"
            elif previous < 0:
                flag = "上月为负，核对冲回"
            elif change * 100 >= previous * 20:
                flag = "增幅达 20%"
        lines.append((kind, item, previous, now, change * SIGN[kind], flag))
    lines.sort(key=lambda row: -abs(row[4]))
    return first, last, profit(a), profit(b), lines


def money(cents, plus=False):
    sign = "-" if cents < 0 else "+" if plus and cents else ""
    return f"{sign}{abs(cents)//100:,}.{abs(cents)%100:02}"


def render(data):
    first, last, a, b, lines = analyze(data)
    if sum(row[4] for row in lines) != b - a:
        raise ArithmeticError("利润变化未勾稽")
    maximum = max(abs(row[4]) for row in lines) or 1
    details = []
    for kind, item, prev, now, effect, flag in lines:
        color = "gain" if effect >= 0 else "loss"
        width = abs(effect) * 100 / maximum
        details.append(f"""<tr><td>{kind} · {escape(item)}</td><td>{money(prev)}</td>
<td>{money(now)}</td><td class="{color}">{money(effect, True)}
<div style="width:{width:.2f}%"></div></td><td>{flag or '—'}</td></tr>""")
    flagged = sum(bool(row[5]) for row in lines)
    return f"""<!doctype html><html lang="zh-CN"><meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1"><title>月度利润复核 · {last}</title>
<style>
body{{background:#f3f6fa;color:#192b43;font:16px/1.65 system-ui;margin:5vw auto;padding:0 4vw;max-width:980px}}
header,section{{padding:24px;border-radius:16px}}header{{background:#142e49;color:white}}
h1{{font-size:26px;margin:6px 0}}strong{{font-size:32px}}small{{color:#bce6ef;letter-spacing:1px}}
section{{background:white;overflow:auto;margin-top:18px}}table{{width:100%;border-collapse:collapse;white-space:nowrap;font-variant-numeric:tabular-nums}}
th,td{{text-align:right;padding:12px;border-bottom:1px solid #e3eaf2}}th:first-child,td:first-child{{text-align:left}}
th,footer{{color:#50647c;font-size:14px}}footer{{margin-top:16px}}.gain{{color:#007764}}.loss{{color:#b34521}}
td div{{height:3px;margin-left:auto;background:currentColor}}td:last-child{{color:#975415}}
</style><header><small>FINANCE AGENT SKILLS　/　{first} → {last}</small>
<h1>月度利润复核</h1>本月利润　<strong>{money(b)}</strong> 元<br>
上月 {money(a)} 元　·　环比变化 {money(b-a, True)} 元</header>
<section><b>利润影响明细</b>　按影响绝对额排序　·　{flagged} 项费用待核查
<table><thead><tr><th>类别与项目</th><th>上月</th><th>本月</th><th>利润影响</th><th>核查提示</th></tr></thead>
<tbody>{''.join(details)}</tbody></table>
<p>各项影响合计 {money(b-a, True)} 元，与两月利润差额一致。</p></section>
<footer>按输入数据计算，利润＝收入－成本－费用。正数影响表示增利，负数表示减利。<br>
费用增加至少 1,000 元且增幅达到 20% 时提示核查。上月为零或负数时单独提示。阈值仅供筛查。</footer></html>"""


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("input", type=Path)
    parser.add_argument("output", type=Path)
    args = parser.parse_args()
    try:
        if args.output.suffix.lower() != ".html":
            raise ValueError("输出文件需使用 .html 后缀")
        result = render(rows(args.input))
        with args.output.open("x", encoding="utf-8") as f:
            f.write(result)
        print(args.output.resolve())
    except (ValueError, OSError, csv.Error, ImportError) as exc:
        parser.error(str(exc))
