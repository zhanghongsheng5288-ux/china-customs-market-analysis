"""Export a customs analysis and its market brief as an Excel workbook."""

import argparse
import json
import math
import os
import sys
import tempfile
from datetime import date
from decimal import Decimal, ROUND_HALF_UP, getcontext
from pathlib import Path
from unicodedata import east_asian_width
from urllib.parse import urlsplit

if __package__:
    from .customs_input import configure_console
else:
    from customs_input import configure_console

try:
    import xlsxwriter
except ModuleNotFoundError as error:
    if error.name != "xlsxwriter":
        raise
    sys.exit("缺少 XlsxWriter。请用当前 Python 执行 pip install -r requirements.txt。")


getcontext().prec = 50
INK = "#203547"
BLUE = "#233B50"
PALE = "#EEF5F9"
NEUTRAL = "#F5F8FA"
RATE = "+0.00%;-0.00%;0.00%"
POINTS = "+0.00;-0.00;0.00"
DECIMAL = "#,##0.00"
INTEGER = "#,##0"
UNKNOWN = "缺数据"
HEADER = dict(
    bg_color=BLUE, font_color="#FFFFFF", bold=True, align="center",
    text_wrap=True, right=1, right_color="#FFFFFF",
)


class Sheet:
    """Write cells with shared formatting and one-based report row numbers."""

    def __init__(self, workbook, formats, name, title, widths):
        self.book = workbook
        self.formats = formats
        self.widths = widths
        self.ws = workbook.add_worksheet(name)
        self.ws.hide_gridlines(2)
        self.ws.set_landscape()
        self.ws.set_margins(0.25, 0.25, 0.25, 0.25)
        self.ws.fit_to_pages(1, 0)
        self.ws.set_default_row(14)
        self.ws.set_column_pixels(0, 0, 26)
        for col, width in enumerate(widths, 1):
            self.ws.set_column_pixels(col, col, width, self.fmt())
        self.heights = {}
        self.height(2, 25)
        self.merge(2, 1, len(widths), title, bottom=1, bottom_color="#D4E0E7",
                   font_size=14, bold=True, font_color=BLUE)
        self.merge(3, 1, len(widths), name, font_color="#4B6070")

    def fmt(self, **style):
        key = tuple(sorted(style.items()))
        if key not in self.formats:
            base = dict(font_name="Arial", font_size=10, font_color=INK, valign="vcenter")
            self.formats[key] = self.book.add_format({**base, **style})
        return self.formats[key]

    def write(self, row, col, value, **style):
        if isinstance(value, str) and col > 0:
            style.setdefault("text_wrap", True)
            if style["text_wrap"]:
                self.fit(row, value, self.widths[col - 1])
        self.ws.write(row - 1, col, value, self.fmt(**style))

    def rows(self, start, rows, *, col=1, styles=None):
        styles = styles or {}
        for row, values in enumerate(rows, start):
            for pos, value in enumerate(values, col):
                self.write(row, pos, value, **styles.get(pos, {}))

    def height(self, row, height):
        if height > self.heights.get(row, 0):
            self.heights[row] = min(409, height)
            self.ws.set_row(row - 1, self.heights[row])

    @staticmethod
    def text_height(text, width, font_size=10):
        usable = max(width - 12, 10)
        lines = sum(max(1, math.ceil(sum(15 if east_asian_width(c) in "WFA" else 8 for c in line)
                                     * font_size / (10 * usable))) for line in text.split("\n"))
        return max(20, math.ceil(18 * lines * font_size / 10) + 4)

    def fit(self, row, text, width, font_size=10):
        self.height(row, self.text_height(text, width, font_size))

    def chunks(self, text, width):
        """Split unusually long notes before Excel's maximum row height."""
        while self.text_height(text, width) > 400:
            low, high = 1, len(text)
            while high - low > 1:
                mid = (low + high) // 2
                if self.text_height(text[:mid], width) <= 400:
                    low = mid
                else:
                    high = mid
            yield text[:low]
            text = text[low:]
        yield text

    def merge(self, row, start, end, text, **style):
        self.fit(row, text, sum(self.widths[start - 1:end]), style.get("font_size", 10))
        self.ws.merge_range(row - 1, start, row - 1, end, text, self.fmt(text_wrap=True, **style))

    def wrapped_row(self, row, values, min_height, *, first_style=None, fill=None):
        self.height(row, min_height)
        for col, value in enumerate(values, 1):
            style = {"bg_color": fill} if fill else {}
            if col == 1 and first_style:
                style.update(first_style)
            self.write(row, col, value, **style)

    def band(self, row, end, title, start=1):
        self.merge(row, start, end, title, bg_color=PALE, bold=True)

    def header(self, row, names):
        self.height(row, 37)
        self.rows(row, [names], styles={col: HEADER for col in range(1, len(names) + 1)})

    def example(self, row, end, text, *, shaded=True):
        self.merge(row, 1, end, text, **({"bg_color": NEUTRAL} if shaded else {}))

    def examples(self, first, end, examples):
        for row, text in enumerate(examples, first):
            self.example(row, end, text)

    def note(self, row, text):
        self.merge(row, 1, len(self.widths), text, italic=True, font_color="#4B6070")

    def warning(self, row, text):
        self.merge(row, 1, len(self.widths), text, bg_color="#FFF0CF", font_color="#8B3800", bold=True)


def numbers(code, *columns):
    return {col: dict(num_format=code, align="right") for col in columns}


def centered(*columns):
    return {col: dict(align="center") for col in columns}


def pct(value):
    return UNKNOWN if value is None else Decimal(value) / 100


def month_index(label):
    year, month = map(int, label.split("-"))
    return year * 12 + month - 1


def month_span(start, end, offset=0):
    first, last = month_index(start) + offset, month_index(end) + offset
    start_year, start_month = divmod(first, 12)
    end_year, end_month = divmod(last, 12)
    start_text = f"{start_year}年{start_month + 1}"
    if first == last:
        return f"{start_text}月"
    if start_year == end_year:
        return f"{start_text}–{end_month + 1}月"
    return f"{start_text}月–{end_year}年{end_month + 1}月"


def months(period, offset=0):
    return month_span(period["start"], period["end"], offset)


def grouped_number(value):
    rounded = Decimal(str(value)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
    return f"{rounded:,.2f}".rstrip("0").rstrip(".")


def plain_change(label, rate):
    if rate is None:
        return f"{label}的数据不足"
    if rate == 0:
        return f"{label}持平"
    direction = "少" if rate < 0 else "多"
    return f"{label}{direction} {grouped_number(abs(rate))}%"


def use_ten_thousand_tons(periods):
    weights = [p["quantity"] for p in periods if p["quantity_unit"] == "千克"
               and not p["missing_months"] and p["quantity"] is not None]
    return bool(weights and max(weights) >= 1_000_000 and min(weights) >= 100_000)


def quantity_in_table(period, convert):
    quantity, unit = period["quantity"], period["quantity_unit"]
    if quantity is None or period["missing_months"]:
        return UNKNOWN, "—"
    if unit == "千克" and convert:
        return Decimal(quantity) / 10_000_000, "万吨"
    return quantity, unit


def unit_amount_digits(value):
    return max(2, 1 - Decimal(value).adjusted()) if value > 0 else 2


def normalize_focus(focus):
    """Strip one matching wrapper, keeping inner notes and separate groups intact."""
    focus = focus.strip()
    pairs = {"(": ")", "（": "）"}
    if not focus or pairs.get(focus[0]) != focus[-1]:
        return focus
    expected = []
    for char in focus[1:-1]:
        if char in pairs:
            expected.append(pairs[char])
        elif char in pairs.values() and (not expected or expected.pop() != char):
            return focus
    return focus if expected else focus[1:-1].strip()


def validate_brief(brief):
    def string(item, key):
        return isinstance(item.get(key), str) and item[key].strip()

    if not isinstance(brief, dict) or not string(brief, "title") or not string(brief, "coverage") or (
            brief.get("direction") not in ("进口", "出口")):
        raise ValueError("需要产品名、进出口方向和贸易伙伴范围。")
    for key in ("conclusion", "overview", "scopeNote", "priceExample"):
        if key in brief and not isinstance(brief[key], str):
            raise ValueError(f"{key} 需要填写文字。")
    groups = brief.get("groups", {})
    if not isinstance(groups, dict) or not all(len(k) == 8 and k.isdigit() and string(groups, k) for k in groups):
        raise ValueError("groups 请用 8 位编码对应易读名称。")
    terms = brief.get("homeTermExamples", [])
    if not isinstance(terms, list) or not all(isinstance(t, str) for t in terms):
        raise ValueError("homeTermExamples 请填写文字列表。")
    choices = brief.get("markets")
    if not isinstance(choices, list) or len(choices) > 3:
        raise ValueError("markets 请填写列表，首页最多安排三个待核查市场。")
    for choice in choices:
        if not isinstance(choice, dict) or not all(string(choice, k) for k in ("hs", "market", "action")):
            raise ValueError("每个待核查市场请填写字符串 hs、market 和具体动作 action。")
        if not isinstance(choice.get("focus", ""), str):
            raise ValueError("focus 请填写具体产品名称。")
    sources = brief.get("sources", [])
    if not isinstance(sources, list):
        raise ValueError("sources 请填写来源列表。")
    for item in sources:
        if not isinstance(item, dict) or not all(string(item, k) for k in ("name", "url", "detail")):
            raise ValueError("每条来源需要 name、url 和 detail。")
        link = urlsplit(item["url"])
        host = (link.hostname or "").lower()
        if (link.scheme not in {"https", "http"} or not host or link.username or link.password
                or any(key in "." + host + "." for key in (".google.", ".bing.", ".baidu.", ".duckduckgo.", ".sogou.", ".yahoo."))):
            raise ValueError("来源链接请填写政府、海关或监管机构原文直链，不能用搜索跳转链接。")


class Report:
    def __init__(self, data, brief):
        self.data = data
        self.brief = brief
        validate_brief(brief)
        self.direction = brief["direction"]
        self.coverage = brief["coverage"].strip()
        if self.coverage in {"全部贸易伙伴", "全部国家和地区", "所有国家", "所有国家统计", "全球"}:
            self.coverage = "全部贸易伙伴"
        if data.get("source_direction") and data["source_direction"] != self.direction:
            raise ValueError(f'原表标注为{data["source_direction"]}，请核对报告中的进出口方向。')
        choices = brief["markets"]
        self.labels = {k: v.strip() for k, v in brief.get("groups", {}).items()}
        self.products = data["products"]
        self.period = data.get("granularity") == "period"
        self.detail_key = "periods" if self.period else "monthly"
        self.by_quarter = data.get("ranking_basis") != "latest_period"
        self.warnings = data.get("warnings", [])
        if not self.products or any(not p.get(self.detail_key) for p in self.products):
            raise ValueError("请使用 --monthly 汇总分月原表，区间表需包含分期汇总。")
        self.candidates = []
        for choice in choices:
            product = next((p for p in self.products if p["hs"] == choice["hs"]), {})
            markets = (
                product.get("markets", []) + product.get("rising_markets", [])
                + product.get("ranking_candidates", [])
            )
            market = next(
                (m for m in markets if choice["market"] in (m["market"], m["code"], *m.get("aliases", []))), None
            )
            if market is None or not choice.get("action"):
                raise ValueError(f'待核查市场没有数据或具体动作：{choice["market"]}')
            focus = normalize_focus(choice.get("focus", ""))
            self.candidates.append((product, market, focus, choice["action"]))

        self.flow = f"中国{self.direction}"
        self.currency = "美元" if data["currency"] == "USD" else "元人民币"
        periods = [p for prod in self.products for p in prod["years"] + prod["quarters"] + prod.get("periods", [])]
        periods += [
            p for _, market, _, _ in self.candidates
            for p in [market, *market.get("years", []), *market.get("quarters", [])]
        ]
        small_amount = any(
            p.get(field) and abs(p[field]) < 5000
            for p in periods for field in ("amount", "year_ago_amount", "previous_quarter_amount")
        )
        self.divisor = Decimal(1 if small_amount else 10_000)
        self.amount_unit = self.currency if small_amount else f"万{self.currency}"
        decimal_money = data["currency"] == "CNY" or any(
            p["amount"] is not None and p["amount"] % 1
            for prod in self.products for p in [*prod[self.detail_key], *prod["markets"]]
        )
        self.money = DECIMAL if decimal_money else INTEGER
        self.display_money = self.money if small_amount else "#,##0.00##"
        self.quarters = self.products[0]["quarters"]
        self.latest = self.quarters[-1] if self.by_quarter else self.products[0]["periods"][-1]
        if self.by_quarter:
            self.three = month_span(self.quarters[0]["start"], self.latest["end"])
            self.three_prior = month_span(self.quarters[0]["start"], self.latest["end"], -12)
        self.years = [p for p in self.products[0]["years"] if not p["missing_months"]]
        self.annual_basis = None
        if self.years and not self.years[-1]["year_ago_missing_months"]:
            year = int(self.years[-1]["start"][:4])
            self.annual_basis = f"{year}年比{year - 1}年"
        self.latest_text = months(self.latest)
        self.latest_prior = months(self.latest, -12)
        self.ranking_scope = "本次指定的贸易伙伴" if data.get("requested_markets") else self.coverage
        self.no_quarter_yoy = self.period and not data.get("quarter_yoy_available")
        self.province_products = [p for p in self.products if p.get("top_provinces")]

    def label(self, product):
        return self.labels.get(product["hs"], product["product"].split("；")[0].split(";")[0].strip())

    def code_label(self, product):
        return f'{self.label(product)}（{product["hs"]}）'

    def amount(self, value, gaps=None):
        return UNKNOWN if value is None or gaps else value / self.divisor

    def amount_words(self, value):
        if abs(value) < 10_000:
            return f"{grouped_number(value)} {self.currency}"
        if abs(value) < 100_000:
            return f"约 {grouped_number(Decimal(value) / 10000)} 万{self.currency}"
        sign = "-" if value < 0 else ""
        main, remainder = divmod(int((abs(Decimal(value)) / 10000).to_integral_value(rounding=ROUND_HALF_UP)), 10_000)
        if not main:
            return f"约 {sign}{remainder:,} 万{self.currency}"
        if not remainder:
            return f"约 {sign}{main:,} 亿{self.currency}"
        return f"约 {sign}{main:,} 亿 {remainder:,} 万{self.currency}"

    def amount_row(self, period):
        return [
            self.amount(period["amount"], period["missing_months"]), months(period, -12),
            self.amount(period["year_ago_amount"], period["year_ago_missing_months"]),
            pct(period["amount_yoy_pct"]), months(period, -3),
            self.amount(period["previous_quarter_amount"], period["previous_quarter_missing_months"]),
            pct(period["amount_qoq_pct"]),
        ]

    def unit_amount(self, period):
        value = period["unit_amount"]
        return (UNKNOWN, "—") if value is None else (value, f'{self.currency}/{period["quantity_unit"]}')

    def market_row(self, product, market, focus, action):
        name = market["market"]
        if focus:
            name += f"（{focus}）"
        if market["amount"] is None or market["missing_months"]:
            return name, "这期缺数据，请查「各国明细」的说明。", action
        label = self.label(product)
        if not label.endswith("大类"):
            label += "大类"
        why = f'{label}{self.direction}额{self.amount_words(market["amount"])}。'
        if market["amount_yoy_pct"] is not None:
            measure = "重量" if market["quantity_unit"] == "千克" else "数量"
            why += "\n" + plain_change(f"比{months(market, -12)}金额", market["amount_yoy_pct"])
            why += "，" + plain_change(measure, market["quantity_yoy_pct"]) + "。"
        elif market["year_ago_amount"] == 0 and not market["year_ago_missing_months"]:
            why += "去年同期金额为零，无法算同比百分比。"
        elif self.annual_basis and self.period:
            annual = market["years"][-1]
            why += "\n" + plain_change(self.annual_basis + "金额", annual["amount_yoy_pct"]) + "。"
        else:
            why += "暂无可比的去年同期数据。"
        return name, why, action

    def write(self, output):
        with xlsxwriter.Workbook(output, {
            "strings_to_formulas": False, "strings_to_urls": False, "tmpdir": str(Path(output).parent),
        }) as workbook:
            self.workbook = workbook
            self.formats = {}
            self.show_home()
            self.show_rankings()
            self.show_countries()
            self.show_trends()
            self.show_market_reading()
            self.show_sources()

    def sheet(self, name, title, widths):
        return Sheet(self.workbook, self.formats, name, title, widths)

    def province_note(self, product):
        start, end = product["top_provinces_period"].split("..")
        window = month_span(start, end)
        if not self.period and any(m["missing_months"] for m in product["monthly"]
                                   if start <= m["start"] <= end):
            window += "内已上传的月份"
        shares = "、".join(f'{v["province"]}（{v["share_pct"]:.1f}%）' for v in product["top_provinces"])
        return (f'{self.code_label(product)} · 国内主要货源省份（按 {window} 海关注册地金额占比）'
                f'{shares}。注册地可作找厂线索，实际生产地还需核实。')

    def show_home(self):
        brief = self.brief
        sheet = self.sheet("先看这里", brief["title"], [180, 360, 372])
        row = 4
        for warning in self.warnings:
            sheet.warning(row, warning)
            row += 1
        if self.period:
            sheet.example(row, 3, "温馨提示：本次原表未勾选「分月展示」，已按现有年份/区间算出大方向与国家排名；下次导表顺手勾选「分月展示」，还能看最近三个季度的同比与提速。")
            row += 1
        row = max(5, row)
        sheet.wrapped_row(row, [brief.get("conclusion") or "数据还要核查",
                                brief.get("overview") or "参考下方的核查动作。",
                                f'数据截至 {self.data["latest_month"]}'], 23,
                          first_style=dict(bg_color=PALE, bold=True))
        sheet.wrapped_row(row + 1, ["数据口径", brief.get("scopeNote") or "沿用原表的商品大类。",
                                    f"候选市场金额用 {self.latest_text}"], 21)
        sheet.example(row + 2, 3, f"来源为中国海关原表。统计的是{self.flow}，上传范围为{self.coverage}。金额按{self.currency}显示。")
        sheet.header(row + 3, ["先查哪儿", f"为什么\n{self.latest_text}的海关数据", "下一步"])
        rows = [self.market_row(*candidate) for candidate in self.candidates]
        if not rows:
            rows = [("待选市场", "尚未指定优先核查的市场。", "从「国家排名」找出几个体量大的市场，再核对同款产品。")]
        row += 4
        for i, values in enumerate(rows):
            sheet.wrapped_row(row, values, 36, first_style=dict(bold=True), fill=NEUTRAL if i % 2 else None)
            row += 1
        focused = {c[0]["hs"] for c in self.candidates}
        products = sorted(self.province_products, key=lambda p: p["hs"] not in focused)
        for product in products[:3]:
            sheet.band(row, 3, self.province_note(product))
            row += 1
        if len(products) > 3:
            sheet.note(row, "其余商品的注册地占比见「市场解读」页末，可按编码搜索。")
            row += 1
        examples = [
            "「数据口径」就是这张表算了哪些货。假设门和窗归在同一个大类，金额就把这两种货一起算。",
            "「数据截至」就是原表收录到哪月。比如写到 10 月，11 月的交易就还没算进去。",
            *(brief.get("homeTermExamples") or []),
        ]
        examples = [part for text in examples for part in sheet.chunks(text, sum(sheet.widths))]
        sheet.band(row + 1, 3, "这些词怎么读")
        sheet.examples(row + 2, 3, examples)
        sheet.note(row + 3 + len(examples), "打开「国家排名」找市场，打开「市场解读」看走势和问价例子。")

    def period_rankings(self):
        sheet = self.sheet("国家排名", f"{self.flow}市场排名", [226, 63, 150, 165, 63, 150, 131, 164, 190])
        sheet.example(5, 9, f"排名范围为{self.ranking_scope}。每个编码各排前 10，更多国家见「各国明细」。")
        sheet.example(6, 9, "「体量」看最新一期卖了多少钱。比如一个市场买了 120 万，另一个买了 90 万，前者排得更高。")
        sheet.example(7, 9, "「年度增长」只排上年金额大于零、今年有增长的市场。比如从 10 万涨到 12 万，涨幅 20%，实际多卖 2 万。")
        sheet.band(9, 4, f"体量榜 · {self.latest_text}")
        sheet.band(9, 8, f"年度增长榜 · {self.annual_basis or '暂无可比上年数据'}", start=5)
        sheet.write(9, 9, "最近提速榜", bg_color=PALE, bold=True)
        sheet.header(10, ["商品大类及编码", "名次", "国家或地区", f"{self.latest_text}\n{self.direction}额（{self.currency}）",
                          "名次", "国家或地区", "年度金额同比", f"实际增额（{self.currency}）", "需分月原表才能算季度提速"])
        row = 11
        for product in self.products:
            markets = product["market_ranks"]
            size = {m["size_rank"]: m for m in markets if m["size_rank"]}
            annual = {m["annual_rank"]: m for m in markets if m["annual_rank"]}
            for rank in range(1, min(10, max(1, len(size), len(annual))) + 1):
                big, up = size.get(rank), annual.get(rank)
                values = [self.code_label(product)]
                values += [rank, big["market"], big["latest_amount"]] if big else [None, "暂无" if rank == 1 else None, None]
                if up:
                    values += [rank, up["market"], pct(up["annual_yoy"]), up["annual_diff"]]
                elif rank == 1:
                    values += [None, "暂无正增长市场" if self.annual_basis else "暂无可比上年数据"]
                sheet.rows(row, [values], styles={**numbers(self.money, 4, 8), **numbers(RATE, 7)})
                row += 1
        sheet.ws.freeze_panes(10, 0)

    def period_countries(self):
        sheet = self.sheet("各国明细", f"{self.flow}分期市场排名明细",
                           [115, 152, 85, 166, 96, 154, 154, 148, 154, 228])
        sheet.example(5, 10, f"体量按 {self.latest_text} 排。范围为{self.ranking_scope}。年度增长按 {self.annual_basis or '可比完整年'} 算。")
        sheet.example(6, 10, "「实际增额」是这年比上年多卖的钱。比如 100 万变 110 万，多了 10 万，涨幅为 10%。")
        sheet.example(7, 10, "去年金额是零时无法算同比百分比。只有全年总数时，不能把全年金额平分给四个季度。")
        year = int(self.years[-1]["start"][:4]) if self.years else None
        current = f"{year}年" if year else "最新完整年"
        previous = f"{year - 1}年" if year else "上一年"
        headers = ["商品编码", "国家或地区", "体量名次", f"{self.latest_text}\n{self.direction}额（{self.currency}）",
                   "年度增长名次", f"{current}全年金额（{self.currency}）", f"{previous}全年金额（{self.currency}）",
                   "年度金额同比", f"年度实际增额（{self.currency}）", "数据说明"]
        rows = [[p["hs"], m["market"], m["size_rank"], m["latest_amount"], m["annual_rank"],
                 m["annual_amount"], m["annual_previous"], pct(m["annual_yoy"]), m["annual_diff"], m["data_note"]]
                for p in self.products for m in p["market_ranks"]]
        self.country_table(sheet, headers, rows, {**numbers(self.money, 4, 6, 7, 9), **numbers(RATE, 8)})

    def ranking_dates(self):
        return (
            f"三季合计用 {self.three}，同比跟 {self.three_prior} 比。"
            f"最新季用 {self.latest_text}，同比跟 {self.latest_prior} 比。排名范围为{self.ranking_scope}。"
        )

    def show_rankings(self):
        if not self.by_quarter:
            return self.period_rankings()
        sheet = self.sheet("国家排名", f"{self.flow}市场排名",
                           [50, 137, 149, 131, 50, 137, 131, 139, 50, 137, 115, 116, 124])
        sheet.example(5, 13, self.ranking_dates())
        sheet.examples(6, 13, [
            f"「体量」看三季一共{self.direction}了多少钱。比如每季 30 万、40 万、50 万，合计 120 万，按这个金额排。",
            "「连续增长」看每一季都比去年同一季多。比如依次多 5%、8%、20%，就能入榜，再按三季合起来的同比涨幅排。",
            "「最近提速」看最新一季同比上涨，涨幅还超过前两季。比如依次涨 5%、8%、20%，20% 减 8%，多 12 个百分点。这个差越大，排得越靠前。",
            "「本季增额」是实际多出来的钱。比如去年同一季 10 万，今年这季 12 万，增额就是 2 万。",
        ])
        sheet.note(10, "每榜显示前 10。打开「各国明细」看完整名次、去年金额和分季涨幅。")
        if self.no_quarter_yoy:
            sheet.warning(11, "缺分月/分季同期数据。上年只有汇总数时，无法计算对应季度同比、连续增长和最近提速。")
        three_yoy = f"三季金额同比\n比{self.three_prior}"
        headers = [
            "名次", "国家或地区", f"三季{self.direction}额（{self.currency}）\n{self.three}", three_yoy,
            "名次", "国家或地区", three_yoy, f"三季增额（{self.currency}）\n比{self.three_prior}",
            "名次", "国家或地区", f"本季金额同比\n比{self.latest_prior}",
            "多出百分点\n比前两季最高涨幅", f"本季增额（{self.currency}）\n比{self.latest_prior}",
        ]
        rankings = [
            (1, 4, "size_rank", f"体量榜 · {self.three}",
             lambda m: [m["three_amount"], pct(m["three_yoy"])]),
            (5, 8, "steady_rank", f"连续增长榜 · {self.three}",
             lambda m: [pct(m["three_yoy"]), m["three_diff"]]),
            (9, 13, "recent_rank", f"最近提速榜 · {self.latest_text}",
             lambda m: [pct(m["quarter_yoy"][2]), m["acceleration_pp"], m["latest_diff"]]),
        ]
        styles = {**numbers(self.money, 3, 8, 13), **numbers(RATE, 4, 7, 11), **numbers(POINTS, 12)}
        for row, product in enumerate(self.products):
            first = 12 + row * 15
            sheet.band(first, 13, self.code_label(product))
            for start, end, _, title, _ in rankings:
                sheet.band(first + 1, end, title, start=start)
            sheet.header(first + 2, headers)
            for start, _, rank, _, values in rankings:
                leaders = sorted(
                    (m for m in product.get("market_ranks", []) if 0 < (m[rank] or 0) <= 10),
                    key=lambda m: m[rank],
                )
                rows = [[m[rank], m["market"], *values(m)] for m in leaders]
                missing = "缺分月/分季同期数据" if rank != "size_rank" and self.no_quarter_yoy else "暂无符合条件的市场"
                sheet.rows(first + 3, rows or [[None, missing]], col=start, styles=styles)

    def country_row(self, product, market):
        note = market["data_note"]
        return [
            product["hs"], market["market"], market["size_rank"], market["steady_rank"], market["recent_rank"],
            market["three_reported"], market["three_previous"], market["three_diff"], pct(market["three_yoy"]),
            *(None if rate is None else pct(rate) for rate in market["quarter_yoy"]),
            market["latest_amount"], market["latest_previous"], market["latest_diff"],
            market["acceleration_pp"], pct(market["latest_quantity_yoy"]),
            market["latest_quantity_unit"] or "—", note,
        ]

    def show_countries(self):
        if not self.by_quarter:
            return self.period_countries()
        sheet = self.sheet("各国明细", f"{self.flow}市场排名明细",
                           [105, 137, 83, 83, 83, 175, 175, 175, 175, 151, 151, 151,
                            145, 145, 145, 145, 151, 121, 200])
        sheet.example(5, 11, self.ranking_dates() + "点表头可按编码或国家筛选。")
        sheet.examples(6, 11, [
            "「三季已见金额」只加原表查到的钱。比如九个月里缺了一个月，就加已有的八个月，体量名次留空。",
            "「三季同比」拿三季合计跟去年同一段比。比如 100 万变 120 万，实际增额是 20 万，同比多 20%。",
            "「数量同比」按同一种数量单位跟去年同一季比。比如 100 吨变 110 吨，数量同比多 10%。",
            "原表中有这个月、某国没出货，按零算。全表少一个月才算缺数据。去年同季金额为零，不能算该季同比百分比。",
            "「涨幅多出百分点」看涨幅差了多少。比如前两季最高涨 8%，这季涨 20%，就多出 12 个百分点。",
            "「Q1、Q2、Q3、Q4」是第一到第四季度。比如 2026-Q3 就是 2026 年 7–9 月。",
        ])
        headers = [
            "商品编码", "国家或地区", "体量名次", "连涨名次", "提速名次",
            f"三季已见金额（{self.currency}）\n{self.three}",
            f"去年三季金额（{self.currency}）\n{self.three_prior}",
            f"三季实际增额（{self.currency}）\n比{self.three_prior}", f"三季金额同比\n比{self.three_prior}",
            *(f'{p["quarter"]} 金额同比\n比{months(p, -12)}' for p in self.quarters),
            f"最新季金额（{self.currency}）\n{self.latest_text}",
            f"去年同季金额（{self.currency}）\n{self.latest_prior}",
            f"最新季增额（{self.currency}）\n比{self.latest_prior}", "多出百分点\n比前两季最高涨幅",
            f"最新季数量同比\n比{self.latest_prior}", "数量同比用的\n原表单位", "数据说明",
        ]
        rows = [self.country_row(p, m) for p in self.products for m in p.get("market_ranks", [])]
        styles = {
            **numbers(self.money, 6, 7, 8, 13, 14, 15), **numbers(RATE, 9, 10, 11, 12, 17),
            **numbers(POINTS, 16),
        }
        self.country_table(sheet, headers, rows, styles)

    def country_table(self, sheet, headers, rows, styles):
        if not rows:
            sheet.example(12, len(headers), "本次指定的贸易伙伴在原表中没有匹配的记录。")
            return
        for title, width in zip(headers, sheet.widths):
            sheet.fit(12, title, width - 18)
        sheet.height(12, 44)
        sheet.ws.add_table(11, 1, 11 + len(rows), len(headers), {
            "name": "CustomsCountryRankings", "style": "Table Style Light 1",
            "columns": [{"header": value, "header_format": sheet.fmt(**HEADER)} for value in headers],
        })
        sheet.rows(13, rows, styles=styles)
        sheet.ws.freeze_panes(12, 0)
        sheet.ws.repeat_rows(0, 11)

    def show_trends(self):
        sheet = self.sheet("趋势明细", f"{self.flow}趋势", [255, 192, 152, 158, 194, 127, 149, 157, 128, 145])
        sheet.example(4, 10, f"{self.flow}，按商品编码统计。汇总使用上传原表中的{self.coverage}。")
        sheet.band(5, 10, "分期走势 · 按原表起止年月" if self.period else f"年度走势 · {self.direction}额（每年 1–12 月）")
        sheet.example(6, 10, "「完整年度」就是从 1 月算到 12 月。比如手里只有 1–10 月的数据，还凑不齐一整年。")
        if self.period:
            sheet.header(7, ["商品大类及编码", "统计期", f"{self.direction}额（{self.amount_unit}）", "第一数量", "数量单位",
                             "每单位平均金额", "平均金额单位", "去年同期", "金额同比", f"实际增额（{self.amount_unit}）"])
            entries = [(prod, p) for prod in self.products for p in prod["periods"]]
            convert = use_ten_thousand_tons(p for _, p in entries)
            sheet.rows(8, [
                [self.code_label(prod), months(p), self.amount(p["amount"]), *quantity_in_table(p, convert),
                 *self.unit_amount(p), months(p, -12), pct(p["amount_yoy_pct"]), self.amount(p["amount_diff"])]
                for prod, p in entries
            ], styles={**numbers(self.display_money, 3, 10), **numbers(DECIMAL, 4),
                       **numbers("#,##0.00####", 6), **numbers(RATE, 9)})
            quarter = 9 + len(entries)
            if not self.by_quarter:
                sheet.example(quarter, 10, "表中各期按原查询范围统计。比如今年 1–8 月只能跟去年 1–8 月比，不能跟去年全年比。")
                sheet.note(quarter + 1, "未凑齐最近三个单季。最新一期的体量和可比年度的涨幅见「国家排名」。")
                return
        else:
            sheet.header(7, ["商品大类及编码",
                             *(f'{p["start"][:4]} 年全年\n（{self.amount_unit}）' for p in self.products[0]["years"]),
                             "金额年度走势"])
            sheet.rows(8, [
                [self.code_label(product), *(self.amount(p["amount"], p["missing_months"]) for p in product["years"]),
                 product["yearly_direction"]] for product in self.products
            ], styles=numbers(self.display_money, 2, 3, 4))
            quarter = 9 + len(self.products)
        sheet.example(quarter - 1, 7, f"金额要连表头一起读。比如表头写「{self.amount_unit}」，看到 120 就读成 120 {self.amount_unit}。")
        sheet.band(quarter, 9, f"最近三个完整季度的{self.direction}额 · {self.three}")
        sheet.example(quarter + 1, 9, "「季度」就是三个月。比如 7、8、9 月合起来就是第三季度。")
        compare = [
            f"本季{self.direction}额\n（{self.amount_unit}）", "同比对照期\n去年同一季",
            f"去年同季金额\n（{self.amount_unit}）", "金额同比（%）", "环比对照期\n上一季",
            f"上一季金额\n（{self.amount_unit}）", "金额环比（%）",
        ]
        styles = {**numbers(self.display_money, 3, 5, 8), **numbers(RATE, 6, 9), **centered(4, 7)}
        periods = [(product, p) for product in self.products for p in product["quarters"]]
        sheet.header(quarter + 2, ["商品大类及编码", "本季年月", *compare])
        sheet.rows(quarter + 3, [
            [self.code_label(product), months(p), *self.amount_row(p)] for product, p in periods
        ], styles=styles)
        sheet.examples(quarter + len(periods) + 3, 9, [
            "「同比」跟去年同一季比。比如去年第三季 100 万，今年第三季 120 万，同比多 20%。",
            "「环比」跟上一季比。比如上季 150 万，这季 120 万，环比少 20%。",
        ])
        volume = quarter + len(periods) + 5
        sheet.band(volume, 8, f"最近三个完整季度的{self.direction}数量 · {self.three}")
        sheet.example(volume + 1, 8, "「数量」要连着单位看。比如每件 10 千克，50 件合计 500 千克。表里看到 1 万吨，就是 10,000 吨。")
        sheet.header(volume + 2, ["商品大类及编码", "本季年月", "本季数量", "数量单位",
                                  "同比对照期", "数量同比（%）", "环比对照期", "数量环比（%）"])
        convert = use_ten_thousand_tons(p for _, p in periods)
        sheet.rows(volume + 3, [
            [self.code_label(product), months(p), *quantity_in_table(p, convert), months(p, -12),
             pct(p["quantity_yoy_pct"]), months(p, -3), pct(p["quantity_qoq_pct"])]
            for product, p in periods
        ], styles={**numbers(DECIMAL, 3), **numbers(RATE, 6, 8), **centered(4, 5, 7)})
        if not self.candidates:
            return
        candidate = volume + len(periods) + 4
        sheet.band(candidate, 9, f"候选市场{self.direction}额 · {self.latest_text}")
        sheet.example(candidate + 1, 9, "「候选市场」是值得先查的地方。比如某国的金额和数量都在涨，可以先核对同款货和实际报价。")
        sheet.header(candidate + 2, ["国家或地区", "商品大类及编码", *compare])
        sheet.rows(candidate + 3, [
            [market["market"], self.code_label(product), *self.amount_row(market)]
            for product, market, _, _ in self.candidates
        ], styles=styles)
        sheet.example(candidate + max(len(self.candidates), 1) + 3, 9,
                      "「缺数据」比如对照期缺了一个月，或对照期金额为 0，涨跌百分比就缺少可比数据。")

    def reading_line(self, item):
        changes = [plain_change("金额", item["amount_pct"]), plain_change("数量", item["quantity_pct"])]
        if item["unit_pct"] is None:
            changes.append("每单位平均金额缺少可比数据")
        else:
            previous, current = item["from_unit_amount"], item["to_unit_amount"]
            digits = unit_amount_digits(min(previous, current))
            unit = "公斤" if item["unit"] == "千克" else item["unit"]
            changes.append(
                f"每{unit}平均金额从 {previous:.{digits}f} 变为 {current:.{digits}f} {self.currency}"
                f'（{plain_change("平均金额", item["unit_pct"])}）'
            )
        return "，".join(changes) + "。"

    def market_periods(self, sheet, start, periods, *, quarterly=False, annual=False):
        headers = ["本季年月" if quarterly else "完整年度（1–12月）" if annual else "统计期",
                   f"{self.direction}额（{self.amount_unit}）", "数量", "数量单位", "每单位平均金额", "平均金额单位",
                   "同比对照期", "金额同比（%）", "数量同比（%）"]
        headers.extend(["环比对照期", "金额环比（%）", "数量环比（%）"] if quarterly else
                       [f"增额（{self.amount_unit}）", "均价同比（%）"])
        sheet.header(start, headers)
        styles = {**numbers(self.display_money, 2), **numbers(DECIMAL, 3),
                  **numbers(RATE, 8, 9, 11), **centered(4, 7)}
        styles.update({**numbers(RATE, 12), **centered(10)} if quarterly else numbers(self.display_money, 10))
        convert = use_ten_thousand_tons(periods)
        for row, p in enumerate(periods, start + 1):
            dates = f'{p["start"][:4]} 年' if annual else months(p)
            values = [
                dates, self.amount(p["amount"], p["missing_months"]),
                *quantity_in_table(p, convert), *self.unit_amount(p), months(p, -12),
                pct(p["amount_yoy_pct"]), pct(p["quantity_yoy_pct"]),
            ]
            if quarterly:
                values.extend([months(p, -3), pct(p["amount_qoq_pct"]), pct(p["quantity_qoq_pct"])])
            else:
                values.extend([self.amount(p["amount_diff"]), pct(p["unit_yoy_pct"])])
            unit_style = {}
            if p["unit_amount"] is not None:
                code = "#,##0." + "0" * unit_amount_digits(p["unit_amount"])
                unit_style = numbers(code, 5)
            sheet.rows(row, [values], styles={**styles, **unit_style})
        return start + len(periods) + 2

    def market_section(self, sheet, start, product, market, focus, _action):
        name = market["market"] + (f"（{focus}）" if focus else "")
        sheet.band(start, 12, f"{name}  {self.code_label(product)} · {self.flow}")
        row = start + 1
        if market["years"]:
            row = self.market_periods(sheet, row, market["years"], annual=True)
        if self.period:
            shown = {(p["start"], p["end"]) for p in market["years"] + market["quarters"]}
            other = [p for p in market["periods"] if (p["start"], p["end"]) not in shown]
            if other:
                row = self.market_periods(sheet, row, other)
        if market["quarters"]:
            row = self.market_periods(sheet, row, market["quarters"], quarterly=True)
        readings = []
        if market["annual_reading_span"]:
            first, last = market["annual_reading_span"]
            readings.append((f"{last} 年全年比 {first} 年全年", market["readings"]["annual"]))
        else:
            sheet.example(row, 12, "暂无可比上年数据。凑齐两个完整年度就能看年度量价变化。")
            row += 1
        if not self.period or not market["year_ago_missing_months"]:
            basis = f"{months(market)}比{months(market, -12)}"
            repeat_annual = (market["annual_reading_span"] and market["start"].endswith("-01")
                             and month_index(market["end"]) - month_index(market["start"]) == 11)
            if not repeat_annual:
                readings.append((basis, market["readings"]["latest_yoy"]))
        elif market["quarters"]:
            sheet.example(row, 12, "缺分月/分季同期数据。上年总额不能拆成上年各季金额。")
            row += 1
        reasons_by_period = {}
        for basis, item in readings:
            sheet.write(row, 1, basis, bold=True)
            sheet.merge(row, 2, 12, self.reading_line(item))
            row += 1
            reasons = tuple(tuple(pair) for pair in item["reasons"])
            if reasons:
                reasons_by_period.setdefault(reasons, []).append(basis)
        for reasons, periods in reasons_by_period.items():
            sheet.band(row, 12, f"可能原因（{'、'.join(periods)}）")
            row += 1
            for label, reason in reasons:
                sheet.write(row, 1, label)
                sheet.merge(row, 2, 12, reason)
                row += 1
        return row + 2

    def show_market_reading(self):
        sheet = self.sheet("市场解读", "金额和数量一起读",
                           [234, 146, 119, 93, 139, 116, 129, 105, 105, 129, 105, 105])
        sheet.example(4, 12, f"{self.flow}的分市场海关数据。各市场按商品编码分别计算。")
        sheet.examples(5, 12, [
            f"「每单位平均金额」用总金额除以总数量。比如 100 千克共 500 {self.currency}，平均每千克 5 {self.currency}。",
            "「可能原因」是帮你想一想。比如每件货卖同样的钱，换成更重的款，算下来每千克的钱就少了。",
            "比走势时，对齐国家、海关编码和数量单位。比如用同一类货的千克数跟千克数比。",
            "比如一季 120 件，去年同一季是 100 件，同比多 20%。上季是 150 件，环比少 20%。",
        ])
        sheet.band(9, 12, "选国家怎么用这组数")
        sheet.example(10, 12, "完整年度看大方向，最近几期看出货势头。看准一个市场，就拿同款去问价。")
        price = (self.brief.get("priceExample") or "").strip() or (
            "举例。假设送到买家指定地点每件总成本 600 元。同规格、同样交货条件下，"
            "买家肯出 750 元，可以接着谈。只肯出 580 元，这笔就不够本。"
        )
        row = 11
        for paragraph in sheet.chunks(price, sum(sheet.widths)):
            sheet.example(row, 12, paragraph, shaded=False)
            row += 1
        row += 1
        for candidate in self.candidates:
            row = self.market_section(sheet, row, *candidate)
        if not self.candidates:
            sheet.example(row, 12, "本次未指定核查市场，先从「国家排名」选出想了解的国家。")
            row += 2
        for product in self.province_products:
            sheet.band(row, 12, self.province_note(product))
            row += 1

    def show_sources(self):
        title = "分期汇总" if self.period else "月度汇总"
        sheet = self.sheet("月度与来源", f"海关{title}与出处", [145, 196, 115, 167, 160, 110, 20, 245, 466])
        partner = "货从中国发到澳大利亚" if self.direction == "出口" else "中国从澳大利亚进口一批货"
        for row, message in enumerate(self.warnings, 4):
            sheet.warning(row, message)
        first = 5 + len(self.warnings)
        sheet.examples(first, 9, [
            "「海关编码」是海关给一类货编的号码。比如两款货归在同一个编码，表里就能按这个号把它们一起加总。",
            "「第一数量」要看旁边的单位。比如数量写 100、单位写千克，意思就是 100 千克。",
            f"「贸易伙伴」是这批货对应的国家或地区。比如{partner}，澳大利亚就是贸易伙伴。",
            f"「{title}」是把同一期的记录加起来。比如同类货发了两批，一批 50 千克、一批 70 千克，合计 120 千克。",
        ])
        scope = "所有国家统计" if self.coverage == "全部贸易伙伴" else self.coverage
        sheet.band(first + 4, 6, f"{title} · {scope} · {self.flow}")
        sheet.example(first + 5, 6, "每行把原表所列国家和地区中，同一统计期、同一海关编码的记录加起来。")
        sheet.band(first + 4, 9, "政策和原表来源", start=8)
        entries = [(p["hs"], item) for p in self.products for item in p[self.detail_key]]
        source_period = month_span(min(p["start"] for _, p in entries), max(p["end"] for _, p in entries))
        head = first + 6
        sheet.write(head, 8, "海关数据范围")
        sheet.write(head, 9, f'{self.flow} · {self.coverage}\n原表起止月份 {source_period}\n'
                    f'去重、去合计、合并明细后共 {self.data["records"]:,} 条。', text_wrap=True)
        sheet.header(head, ["统计范围", "起止年月" if self.period else "数据年月", "海关编码",
                            f"{self.direction}额合计\n（{self.currency}）", "第一数量合计", "原表数量单位"])
        rows = [
            [scope, f'{p["start"]} 至 {p["end"]}' if self.period else date.fromisoformat(f'{p["start"]}-01'), hs,
             UNKNOWN if p["amount"] is None or p["missing_months"] else p["amount"],
             UNKNOWN if p["quantity"] is None or p["missing_months"] else p["quantity"], p["quantity_unit"] or "—"]
            for hs, p in entries
        ]
        quantity_code = DECIMAL if any(p["quantity"] is not None and p["quantity"] % 1 for _, p in entries) else INTEGER
        sheet.rows(head + 1, rows, styles={
            2: dict(num_format="General" if self.period else "yyyy-mm", align="left"),
            **numbers(self.money, 4), **numbers(quantity_code, 5),
        })
        sheet.ws.freeze_panes(head, 0)
        notes = self.brief.get("sources") or []
        row = head + 1
        for item in notes:
            link = sheet.fmt(font_color="#336B87", underline=1, text_wrap=True)
            sheet.fit(row, item["name"], sheet.widths[7])
            if sheet.ws.write_url(row - 1, 8, item["url"], link, item["name"]) != 0:
                raise ValueError(f'无法写入来源链接：{item["name"]}')
            for part in sheet.chunks(item["detail"], sheet.widths[8]):
                sheet.write(row, 9, part, text_wrap=True)
                row += 1
        files_row = row + 1
        sheet.write(files_row, 8, "上传文件")
        sheet.rows(files_row, [[name] for name in self.data["sources"]], col=9)


def read_json(path):
    content = path.read_bytes()
    if content.startswith((b"\xff\xfe", b"\xfe\xff")):
        text = content.decode("utf-16")
    else:
        try:
            text = content.decode("utf-8-sig")
        except UnicodeDecodeError:
            text = None
        # A BOM-less UTF-16 JSON starts with ASCII, even with leading whitespace.
        # It may decode as UTF-8 with embedded NULs, or fail on the first Chinese value.
        if b"\x00" in content[:2]:
            text = content.decode("utf-16-be" if content[0] == 0 else "utf-16-le")
        elif text is None:
            text = content.decode("gb18030")
    return json.loads(text, parse_float=Decimal)


def main():
    configure_console()
    parser = argparse.ArgumentParser(description="将海关汇总与分析说明导出为 Excel。")
    parser.add_argument("analysis", type=Path, help="海关数据汇总 JSON")
    parser.add_argument("brief", type=Path, help="市场和来源说明 JSON")
    parser.add_argument("output", type=Path, help="成品 .xlsx 文件")
    args = parser.parse_args()
    if args.output.suffix != ".xlsx":
        parser.error("成品文件名需以 .xlsx 结尾。")
    try:
        report = Report(read_json(args.analysis), read_json(args.brief))
    except (KeyError, ValueError, OSError) as error:
        parser.exit(1, f"导出失败：{error}\n")
    try:
        args.output.parent.mkdir(parents=True, exist_ok=True)
        with tempfile.NamedTemporaryFile(dir=args.output.parent, prefix=".customs-", suffix=".xlsx", delete=False) as temp:
            draft = Path(temp.name)
        try:
            report.write(draft)
            os.replace(draft, args.output)
        finally:
            draft.unlink(missing_ok=True)
    except (KeyError, ValueError, OSError, xlsxwriter.exceptions.XlsxWriterException) as error:
        if isinstance(error, PermissionError) or getattr(error, "winerror", None) == 32:
            parser.exit(1, f"导出失败：目标文件〈{args.output}〉正在被 WPS 或 Excel 打开占用（或当前目录无写入权限）。"
                           "请先关闭该表格窗口再重新生成，或换一个新文件名。\n")
        parser.exit(1, f"导出失败：{error}\n")
    print(args.output.resolve())


if __name__ == "__main__":
    main()
