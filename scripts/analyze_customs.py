#!/usr/bin/env python3
"""按商品和贸易伙伴分析海关分月明细或整段汇总 CSV。"""

import argparse
import csv
import json
import os
import tempfile
from collections import defaultdict
from decimal import Decimal, getcontext
from pathlib import Path

if __package__:
    from .customs_input import configure_console, csv_path, format_month, parse_month, read_exports
else:
    from customs_input import configure_console, csv_path, format_month, parse_month, read_exports


getcontext().prec = 50
ZERO = Decimal(0)
WEIGHT_UNITS = {"千克", "公斤", "克", "吨", "kg", "g", "t"}


def change(current, previous, field):
    if current["missing_months"] or previous["missing_months"]:
        return None
    now, before = current[field], previous[field]
    if now is None or before is None or before <= 0:
        return None
    if field in {"quantity", "unit_amount"} and current["quantity_unit"] != previous["quantity_unit"]:
        return None
    return round((now / before - 1) * 100, 2)


def sign(rate):
    shown = round(rate, 1)
    return (shown > 0) - (shown < 0)


def possible_reasons(quantity_direction, unit_direction, unit):
    if unit_direction == 0:
        if quantity_direction == 0:
            return []
        order = "增加" if quantity_direction > 0 else "减少"
        timing = "集中在这期发货" if quantity_direction > 0 else "推迟到后一期发货"
        return [
            [f"订单量{order}", f"订单笔数或每笔订货量可能{order}。"],
            ["发货时间变了", f"大单可能{timing}，账上数量随之变化。"],
            ["供货来源变了", "当地买家可能调整了从中国和其他来源采购的比例。"],
        ]

    price = "上涨" if unit_direction > 0 else "下降"
    mix = "较贵规格" if unit_direction > 0 else "较便宜规格"
    reasons = [
        [f"同款成交价{price}", f"成本、竞争或报价条件变了，同规格商品的实际成交价可能{price}。"],
        ["商品搭配变了", f"同一个海关编码下，{mix}卖得更多，平均每单位金额也会变。"],
    ]
    if unit.lower() in WEIGHT_UNITS:
        weight = "轻" if unit_direction > 0 else "重"
        reasons.append([f"单件货变{weight}了", f"每件成交价可能差不多。货变{weight}后，平均每公斤金额会{price}。"])
    if unit_direction < 0:
        reasons.append(["低单价大单占比增加", "批量采购可能拿到折扣。大单占比增加会拉低平均金额。"])
    else:
        reasons.append(["高单价订单占比增加", "小批量、定制或急单的占比可能增加，推高平均金额。"])
    reasons.append(["汇率折算变了", "如果合同币种和统计币种不同，汇率变化会改变折算后的平均金额。"])
    return reasons


def reading(current, previous):
    changes = [change(current, previous, field) for field in ("amount", "quantity", "unit_amount")]
    comparable = all(rate is not None for rate in changes)
    directions = [sign(rate) for rate in changes] if comparable else None
    reasons = possible_reasons(directions[1], directions[2], current["quantity_unit"]) if comparable else []
    return {
        "amount_pct": changes[0], "quantity_pct": changes[1], "unit_pct": changes[2],
        "unit": current["quantity_unit"],
        "from_unit_amount": previous["unit_amount"] if changes[2] is not None else None,
        "to_unit_amount": current["unit_amount"] if changes[2] is not None else None,
        "directions": directions,
        "reasons": reasons,
    }


def unique_unit(rows):
    units = {r.unit for r in rows if r.unit}
    return next(iter(units)) if len(units) == 1 else None


class Calendar:
    """A period is indivisible. A year table cannot supply any single quarter."""

    def __init__(self, rows, metadata):
        self.monthly = metadata["granularity"] == "monthly"
        if self.monthly:
            self.blocks = {parse_month(m): parse_month(m) for m in metadata["uploaded_months"]}
        else:
            self.blocks = {r.month: r.end for r in rows}
        self.first = min(self.blocks)
        self.last = max(self.blocks.values())
        year = self.last // 12 - (self.last % 12 != 11)
        q = self.last - (self.last + 1) % 3 - 2
        if self.monthly:
            self.years = list(range(year - 2, year + 1))
            self.quarters = [q - 6, q - 3, q]
        else:
            self.years = [y for y in range(self.first // 12, year + 1) if self.complete(y * 12, 12)]
            self.quarters = [m for m in range(self.first - self.first % 3, q + 1, 3)
                             if self.complete(m, 3)][-3:]
        self.full_years = [y for y in self.years if self.complete(y * 12, 12)]
        self.use_three = self.monthly or self.quarters == [q - 6, q - 3, q]
        self.yoy_available = self.use_three and all(self.complete(m - 12, 3) for m in self.quarters)

    def missing(self, start, length):
        # Never prorate a block crossing either edge of the requested window.
        end = start + length
        covered = set()
        for m in range(start, end):
            if m in self.blocks and self.blocks[m] < end:
                covered.update(range(m, self.blocks[m] + 1))
        return [format_month(m) for m in range(start, end) if m not in covered]

    def complete(self, start, length):
        return not self.missing(start, length)


class Series:
    """One HS or market. Coverage is fixed before selecting any market."""

    def __init__(self, calendar, rows, product_unit):
        self.calendar = calendar
        self.index = defaultdict(list)
        for row in rows:
            self.index[row.month].append(row)
        self.unit = unique_unit(rows) or product_unit
        self.cache = {}

    def summarize(self, start, length):
        key = start, length
        if key in self.cache:
            return self.cache[key]
        end = start + length
        missing = self.calendar.missing(start, length)
        rows = [r for m in range(start, end) for r in self.index.get(m, ()) if r.end < end]
        # A complete window with no rows means zero. Keep partial sums for auditing only.
        amount = sum((r.amount for r in rows), ZERO) if rows or not missing else None
        unit = unique_unit(rows) if rows else self.unit
        quantity = None
        if unit and amount is not None and all(r.unit == unit and r.quantity is not None for r in rows):
            quantity = sum((r.quantity for r in rows), ZERO)
        price = amount / quantity if not missing and quantity and quantity > 0 and amount > 0 else None
        result = {
            "start": format_month(start), "end": format_month(end - 1), "missing_months": missing,
            "amount": amount, "quantity": quantity, "quantity_unit": unit if quantity is not None else None,
            "unit_amount": price,
        }
        self.cache[key] = result
        return result

    def comparison(self, start, length, quarterly=False):
        current = self.summarize(start, length)
        result = dict(current)
        comparisons = [("year_ago", "yoy", 12)]
        if quarterly:
            result["quarter"] = f"{start // 12}-Q{start % 12 // 3 + 1}"
            comparisons.append(("previous_quarter", "qoq", 3))
        for prefix, suffix, offset in comparisons:
            before = self.summarize(start - offset, length)
            result[prefix + "_amount"] = before["amount"]
            result[prefix + "_missing_months"] = before["missing_months"]
            for key, field in (("amount", "amount"), ("quantity", "quantity"), ("unit", "unit_amount")):
                result[f"{key}_{suffix}_pct"] = change(current, before, field)
            if suffix == "yoy":
                result["amount_diff"] = (current["amount"] - before["amount"]
                                         if not current["missing_months"] and not before["missing_months"] else None)
        return result

    def describe(self):
        c = self.calendar
        years = [self.comparison(y * 12, 12) for y in c.years]
        quarters = [self.comparison(q, 3, True) for q in c.quarters]
        periods = [] if c.monthly else [
            self.comparison(m, end - m + 1) for m, end in sorted(c.blocks.items())]
        latest = quarters[-1] if c.use_three else periods[-1]
        start = parse_month(latest["start"])
        length = parse_month(latest["end"]) - start + 1
        annual, span = None, None
        if len(c.full_years) >= 2:
            # Monthly reports compare the ends of the three-year window.
            # A period report focuses on the latest two available annual exports.
            span = [c.full_years[0 if c.monthly else -2], c.full_years[-1]]
            annual = reading(self.summarize(span[1] * 12, 12), self.summarize(span[0] * 12, 12))
        return {
            "years": years, "quarters": quarters, "periods": periods,
            "annual_reading_span": span, "yearly_direction": yearly_direction(years),
            "readings": {"annual": annual, "latest_yoy": reading(latest, self.summarize(start - 12, length))},
        }, latest


def yearly_direction(years):
    valid = [p for p in years if not p["missing_months"]]
    if len(valid) < 2:
        return "年度数据不足"
    values = [p["amount"] for p in valid]
    if len(valid) == 3:
        first, middle, last = values
        if first < middle < last:
            return "连续两年增加"
        if first > middle > last:
            return "连续两年减少"
        if first == last:
            return "首尾金额相同"
        return "期间有波动，较首年高" if last > first else "期间有波动，较首年低"
    trend = "增加" if values[-1] > values[0] else "减少" if values[-1] < values[0] else "持平"
    missing = "、".join(p["start"][:4] + "年" for p in years if p["missing_months"])
    label = f'{valid[-1]["start"][:4]}年较{valid[0]["start"][:4]}年{trend}'
    return label + (f"（缺{missing}）" if missing else "")


def market_rank_data(market, calendar):
    quarters = market["quarters"] if calendar.use_three else []
    rates = [p["amount_yoy_pct"] for p in quarters]
    reported = [p["amount"] for p in quarters if p["amount"] is not None]
    observed = sum(reported, ZERO) if reported else None
    gaps = [m for p in quarters for m in p["missing_months"]]
    prior_gaps = [m for p in quarters for m in p["year_ago_missing_months"]]
    total = observed if not gaps else None
    prior = sum((p["year_ago_amount"] for p in quarters), ZERO) if quarters and not prior_gaps else None
    diff = total - prior if total is not None and prior is not None else None
    rate = round(diff / prior * 100, 2) if diff is not None and prior > 0 else None
    acceleration = rates[2] - max(rates[:2]) if rates and None not in rates else None
    latest_amount = market["amount"] if not market["missing_months"] else None
    latest_prior = market["year_ago_amount"] if not market["year_ago_missing_months"] else None
    annual = next((y for y in reversed(market["years"]) if not y["missing_months"]), {})
    previous_year = annual.get("year_ago_amount") if not annual.get("year_ago_missing_months") else None
    note = ""
    if gaps:
        note = "缺数据，未上传 " + "、".join(gaps)
    elif prior_gaps:
        note = ("去年同期缺数据，未上传 " + "、".join(prior_gaps)
                if calendar.monthly else "缺分月/分季同期数据")
    elif any(p["year_ago_amount"] == 0 and p["amount"] > 0 for p in quarters):
        note = "去年有一季金额为零，无法算该季同比百分比"
    elif None in rates:
        note = "去年有一季金额为零或负数，无法算该季同比百分比"
    elif not quarters and annual.get("amount_yoy_pct") is None:
        note = "上年金额为零，无法算同比百分比" if previous_year == 0 else "暂无可比上年数据"
    return {
        "code": market["code"], "market": market["market"], "three_reported": observed,
        "three_amount": total, "three_previous": prior, "three_diff": diff, "three_yoy": rate,
        "quarter_yoy": rates, "latest_amount": latest_amount, "latest_previous": latest_prior,
        "latest_diff": market["amount_diff"], "latest_quantity_yoy": market["quantity_yoy_pct"],
        "latest_quantity_unit": market["quantity_unit"] if market["quantity_yoy_pct"] is not None else None,
        "annual_amount": annual.get("amount"), "annual_previous": previous_year,
        "annual_yoy": annual.get("amount_yoy_pct"), "annual_diff": annual.get("amount_diff"),
        "acceleration_pp": acceleration, "data_note": note,
        "size_rank": None, "steady_rank": None, "recent_rank": None, "annual_rank": None,
    }


def rank_markets(rows, use_three):
    field = "three_amount" if use_three else "latest_amount"
    rows.sort(key=lambda r: (r[field] is None, -(r[field] or ZERO), r["code"]))
    size = [r for r in rows if (r[field] or ZERO) > 0]
    steady = [r for r in rows if r["quarter_yoy"] and r["three_yoy"] is not None and
              all(v is not None and v > 0 for v in r["quarter_yoy"])]
    steady.sort(key=lambda r: (-r["three_yoy"], -r["three_diff"], r["code"]))
    recent = [r for r in rows if (r["acceleration_pp"] or ZERO) > 0 and r["quarter_yoy"][-1] > 0]
    recent.sort(key=lambda r: (-r["acceleration_pp"], -r["latest_diff"], r["code"]))
    annual = [r for r in rows if (r["annual_yoy"] or ZERO) > 0]
    annual.sort(key=lambda r: (-r["annual_yoy"], -r["annual_diff"], r["code"]))
    for field, ranked in [("size_rank", size), ("steady_rank", steady),
                          ("recent_rank", recent), ("annual_rank", annual)]:
        for rank, row in enumerate(ranked, start=1):
            row[field] = rank


def province_summary(rows, calendar):
    if not any(r.provinces for r in rows):
        return [], None
    windows = []
    if calendar.monthly:
        start = calendar.quarters[0]
        if calendar.complete(start, 9):
            windows.append((start, start + 8))
        windows.extend((y * 12, y * 12 + 11) for y in reversed(calendar.full_years))
        for start, length in ((calendar.quarters[1], 6), (calendar.quarters[2], 3)):
            if calendar.complete(start, length):
                windows.append((start, start + length - 1))
        # Monthly blocks are individual months. Fall back to all uploaded rows.
        windows.append((calendar.first, calendar.last))
    else:
        windows.extend(sorted(calendar.blocks.items(), reverse=True))
    for start, end in windows:
        selected = [r for r in rows if start <= r.month and r.end <= end]
        totals = defaultdict(Decimal)
        for r in selected:
            for province, amount in r.provinces.items():
                totals[province] += amount
        base = sum((r.amount for r in selected), ZERO)
        if not totals or base <= 0:
            continue
        leaders = sorted(totals.items(), key=lambda x: (-x[1], x[0]))[:5]
        return [{"province": name, "amount": value, "share_pct": round(value / base * 100, 2)}
                for name, value in leaders], f"{format_month(start)}..{format_month(end)}"
    return [], None


def analyze(trades, metadata, markets, include_monthly=False):
    calendar = Calendar(trades, metadata)
    groups = defaultdict(list)
    for row in trades:
        groups[row.hs].append(row)
    products, matched = [], set()
    for code, rows in sorted(groups.items()):
        unit = unique_unit(rows)
        series = Series(calendar, rows, unit)
        trend, _ = series.describe()
        provinces, window = province_summary(rows, calendar)
        by_market = defaultdict(list)
        for row in rows:
            by_market[row.partner].append(row)
        candidates, ranks = [], []
        for partner, subset in by_market.items():
            name = max(subset, key=lambda r: r.end).market
            identifiers = {partner, *(r.market for r in subset)}
            matched.update(markets & identifiers)
            detail, latest = Series(calendar, subset, unit).describe()
            market = {"code": partner, "market": name, **latest, **detail}
            aliases = identifiers - {partner, name}
            if aliases:
                market["aliases"] = sorted(aliases)
            candidates.append(market)
            if not markets or not markets.isdisjoint(identifiers):
                ranks.append(market_rank_data(market, calendar))
        rank_markets(ranks, calendar.use_three)
        eligible = {r["code"] for r in ranks}
        candidates.sort(key=lambda m: (m["code"] not in eligible, -(m["amount"] or ZERO), m["code"]))
        rising = [m for m in candidates if m["code"] in eligible and (m["amount_yoy_pct"] or ZERO) > 0]
        rising.sort(key=lambda m: -m["amount_diff"])
        product = {
            "hs": code, "product": max(rows, key=lambda r: r.end).product, **trend,
            "markets": candidates, "rising_markets": rising[:5], "market_ranks": ranks,
            "ranking_candidates": [],  # All ranked markets now live in markets.
            "top_provinces": provinces, "top_provinces_period": window,
        }
        if include_monthly and calendar.monthly:
            product["monthly"] = [series.summarize(m, 1) for m in range(calendar.first, calendar.last + 1)]
        products.append(product)
    return {
        **metadata, "latest_month": format_month(calendar.last), "products": products,
        "annual_reading_span": products[0]["annual_reading_span"],
        "ranking_basis": "three_quarters" if calendar.use_three else "latest_period",
        "quarter_yoy_available": calendar.yoy_available,
        "requested_markets": sorted(markets), "unmatched_markets": sorted(markets - matched),
    }


def encode_json(value):
    """Keep exact decimal literals in standard JSON, including fractional quantities."""
    if isinstance(value, Decimal):
        return str(value)
    if isinstance(value, dict):
        return "{" + ",".join(json.dumps(k, ensure_ascii=False) + ":" + encode_json(v)
                              for k, v in value.items()) + "}"
    if isinstance(value, (list, tuple)):
        return "[" + ",".join(map(encode_json, value)) + "]"
    return json.dumps(value, ensure_ascii=False, allow_nan=False)


def write_json(output, text):
    output.parent.mkdir(parents=True, exist_ok=True)
    temp = tempfile.NamedTemporaryFile(dir=output.parent, prefix=".customs-", delete=False,
                                       mode="w", encoding="utf-8", newline="\n")
    try:
        with temp:
            temp.write(text + "\n")
        os.replace(temp.name, output)
    finally:
        Path(temp.name).unlink(missing_ok=True)


def main():
    configure_console()
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("csv_files", type=csv_path, nargs="+")
    parser.add_argument("-o", "--output", type=Path, metavar="JSON文件",
                        help="直接将分析结果以 UTF-8 写入指定 JSON 文件（推荐在 Windows PowerShell 使用，避免 > 重定向编码问题）")
    parser.add_argument("--market", action="append", default=[], help="按贸易伙伴名称或代码筛选排名，可重复")
    parser.add_argument("--monthly", action="store_true", help="附每个编码的月度汇总，用于生成分月 Excel")
    parser.add_argument("--period", action="append", default=[], metavar="文件名=时间段",
                        help="指定无年月列文件的统计期，可重复，如 2025、2026-Q1、2026-01..2026-08")
    parser.add_argument("--currency", choices=["USD", "CNY"], help="指定金额列，双币种默认 USD")
    args = parser.parse_args()
    try:
        trades, metadata = read_exports(args.csv_files, args.period, args.currency)
        result = analyze(trades, metadata, {s.strip() for s in args.market}, args.monthly)
        text = encode_json(result)
    except (OSError, UnicodeError, ValueError, csv.Error) as error:
        parser.exit(2, f"海关原表校验失败：{error}\n")
    if args.output is None:
        print(text)
        return
    try:
        target = args.output.resolve()
        if any(target == source.resolve() for source in args.csv_files):
            parser.error("JSON 输出路径不能与海关原表相同。")
        write_json(args.output, text)
    except OSError as error:
        parser.exit(2, f"分析结果写入失败：{error}\n")


if __name__ == "__main__":
    main()
