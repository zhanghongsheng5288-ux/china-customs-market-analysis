"""Read GACC CSVs. Combine dimensions inside one export before comparing exports."""

import csv
import hashlib
import io
import re
import sys
from contextlib import suppress
from dataclasses import dataclass, field
from decimal import Decimal, InvalidOperation
from pathlib import Path
from typing import Optional


REQUIRED_COLUMNS = (
    "商品编码", "商品名称", "贸易伙伴编码", "贸易伙伴名称", "第一数量", "第一计量单位",
)
TOTAL_NAMES = {"合计", "总计", "全部", "世界", "全球"}
MISSING = {"", "-", "—", "?", "--"}


def configure_console():
    for stream in (sys.stdout, sys.stderr):
        if hasattr(stream, "reconfigure"):
            with suppress(OSError, ValueError):
                stream.reconfigure(encoding="utf-8", errors="replace")


def csv_path(value):
    # Accept PowerShell-style relative paths even when replaying a command on macOS.
    return Path(str(value).replace("\\", "/"))


@dataclass
class Trade:
    month: int  # Inclusive start, in months since year zero.
    end: int
    hs: str
    product: str
    partner: str
    market: str
    amount: Decimal
    quantity: Optional[Decimal]
    unit: str
    provinces: dict = field(default_factory=dict)

    def add_detail(self, amount, quantity, unit, province):
        self.amount += amount
        if unit != self.unit:
            self.unit = ""
        if not self.unit or self.quantity is None or quantity is None:
            self.quantity = None
        else:
            self.quantity += quantity
        if province and province not in MISSING:
            self.provinces[province] = self.provinces.get(province, Decimal(0)) + amount


def parse_number(value):
    if "," in value and not re.fullmatch(r"[+-]?\d{1,3}(?:,\d{3})+(?:\.\d+)?", value):
        raise ValueError(f"无效的千位分隔格式 {value!r}")
    try:
        number = Decimal(value.replace(",", ""))
    except InvalidOperation as error:
        raise ValueError(f"无效的金额或数量 {value!r}") from error
    if not number.is_finite():
        raise ValueError(f"无效的金额或数量 {value!r}")
    return number


def parse_month(value):
    # Excel and WPS sometimes save a month as a date on the first of the month.
    match = re.fullmatch(
        r"(\d{4})(?:(\d{2})|年(\d{1,2})月|(?P<sep>[./-])(\d{1,2})(?:(?P=sep)0?1)?)",
        value.strip(),
    )
    if match:
        month = int(match[2] or match[3] or match[5])
        if 1 <= month <= 12:
            return int(match[1]) * 12 + month - 1
    raise ValueError(f"{value!r} 不是有效的数据年月，请用 202601 或 2026-01 这样的月份")


def format_month(month):
    return f"{month // 12:04d}-{month % 12 + 1:02d}"


def _quarter(year, quarter):
    start = year * 12 + (quarter - 1) * 3
    return start, start + 2


def parse_period(value):
    """Parse an explicit --period value as inclusive start and end months."""
    if re.fullmatch(r"\d{4}", value):
        return int(value) * 12, int(value) * 12 + 11
    quarter = re.fullmatch(r"(\d{4})-?[Qq]([1-4])", value)
    if quarter:
        return _quarter(int(quarter[1]), int(quarter[2]))
    if re.fullmatch(r"\d{4}-\d{1,2}(?:\.\.\d{4}-\d{1,2})?", value):
        start, _, end = value.partition("..")
        first, last = parse_month(start), parse_month(end or start)
        if first <= last:
            return first, last
    raise ValueError(f"时间段 {value!r} 无效，请按起止顺序填 2025、2026-01..2026-08、2026-Q1 或 2026-05")


def filename_period(path):
    """Infer only a recognizable date. Do not extract years from a commodity code."""
    # Mask HS codes before removing spaces so "76101000 202501" stays separated.
    stem = re.sub(r"(?<!\d)\d{8}(?!\d)", "_", path.stem)
    text = re.sub(r"\s+", "", stem)
    ym = r"(?:19|20)\d{2}(?:年\d{1,2}月|[.-]\d{1,2}|\d{2})"
    ranges = re.findall(rf"(?<!\d)({ym})(?:\.\.|[-–—~～至到])({ym})(?!\d)", text)
    if ranges:
        if len(ranges) != 1:
            return None
        try:
            start, end = map(parse_month, ranges[0])
        except ValueError:
            return None
        return (start, end) if start <= end else None

    year_pattern = r"(?<!\d)((?:19|20)\d{2}|[23]\d)(?!\d)"
    years = list(re.finditer(year_pattern, text))
    if len(years) != 1:
        return None
    match = years[0]
    year = int(match[1])
    if year < 100:
        year += 2000
    suffix = text[match.end():]
    quarter = re.match(r"(?:年?第?([一二三四1-4])季度|[年-]?[Qq]([1-4])(?!\d))", suffix)
    if quarter:
        token = quarter[1] or quarter[2]
        q = int(token) if token.isdigit() else "一二三四".index(token) + 1
        return _quarter(year, q)
    span = re.match(r"年(\d{1,2})月?[-–—~至到](\d{1,2})月份?", suffix)
    if span:
        return parse_period(f"{year}-{span[1]}..{year}-{span[2]}")
    single = re.fullmatch(r"年(\d{1,2})月份?|-(\d{1,2})", suffix)
    if single:
        return parse_period(f"{year}-{single[1] or single[2]}")
    if re.match(r"年?全年", suffix) or suffix in {"年", "年度"} or (not suffix and len(match[1]) == 4):
        return parse_period(str(year))
    return None


def _period_options(paths, options):
    mapping = {}
    for option in options:
        key, sep, value = option.rpartition("=")
        if not sep or not key.strip():
            raise ValueError('请用 --period "文件名.csv=2025" 指定统计时间')
        target = csv_path(key.strip())
        if key.strip() == target.name:
            matches = {p for p in paths if p.name == target.name}
        else:
            resolved = target.resolve()
            matches = {p for p in paths if p.resolve() == resolved}
        if len(matches) != 1:
            raise ValueError(f"--period 中的 {key} 未匹配到唯一的原表，请核对后使用输入文件的路径")
        path = matches.pop()
        period = parse_period(value.strip())
        if path in mapping and mapping[path] != period:
            raise ValueError(f"{path.name} 指定了两个不同的时间段，请核对 --period")
        mapping[path] = period
    return mapping


def _check_period(path, assigned, previous):
    period = assigned.get(path) or filename_period(path)
    if period is None:
        raise ValueError(
            f"原表〈{path.name}〉未勾选「分月展示」（无“数据年月”列），且从文件名看不出统计时间。"
            f'请直接询问学员这张表查询的起止年月，并用 --period "{path.name}=2025"'
            "（或 2026-01..2026-08 / 2026-Q1）传入即可继续分析，无需让学员回海关网重新下载。"
        )
    for other, source in previous.items():
        if period != other and max(period[0], other[0]) <= min(period[1], other[1]):
            raise ValueError(
                f"检测到时间范围重叠的文件（{source.name} 与 {path.name}），请只保留其中一套避免重复累加"
            )
    previous[period] = path
    return period


def _directions(text):
    return set(re.findall("进口|出口", text.replace("进出口", "")))


def _check_direction(directions, name):
    if len(directions) > 1:
        raise ValueError(f"发现进口和出口两种方向（涉及 {name}），请将进口和出口原表分开分析")


def _amount_column(name, fields, requested, warnings):
    columns = {}
    for label in fields:
        match = re.fullmatch(r"(?:(?:进出口|进口|出口)?金额)?[（(]?(美元|人民币元?)[）)]?", label)
        if not match:
            continue
        code = "USD" if match[1] == "美元" else "CNY"
        if code in columns:
            raise ValueError(f"{name} 有多个 {code} 金额列，请核对保留哪一列")
        columns[code] = label
    if not columns:
        raise ValueError(f"{name} 缺少金额列（需包含“美元”或“人民币”列）")
    selected = requested or ("USD" if "USD" in columns else "CNY")
    if selected not in columns:
        raise ValueError(f"{name} 没有指定的 {selected} 金额列，请核对 --currency 和原表币种")
    if len(columns) > 1:
        choice = "按指定币种取" if requested else "默认取"
        warnings.append(f"{name} 同时含美元和人民币两列，{choice}{columns[selected]}（{selected}）。可用 --currency USD 或 CNY 切换。")
    return selected, columns[selected]


def _reader(raw, name):
    if raw.startswith((b"\xff\xfe", b"\xfe\xff")):
        decoded = raw.decode("utf-16")
    else:
        try:
            decoded = raw.decode("utf-8-sig")
        except UnicodeDecodeError:
            decoded = raw.decode("gb18030")
    reader = csv.DictReader(io.StringIO(decoded, newline=""), strict=True)
    reader.fieldnames = [n.strip() for n in reader.fieldnames or []]
    fields = [n for n in reader.fieldnames if n]
    if len(set(fields)) != len(fields):
        raise ValueError(f"{name} 有重复表头，请保留每一列的原始名称")
    missing = [n for n in REQUIRED_COLUMNS if n not in fields]
    if missing:
        raise ValueError(f"{name} 缺少字段：{', '.join(missing)}")
    return reader


def _aggregate(reader, name, period, amount_column, directions, warnings, months):
    groups = {}
    count = totals = padded = 0
    direction_columns = {"进出口", "贸易方向"}.intersection(reader.fieldnames)
    for row in reader:
        count += 1
        try:
            extras = [*(row.get(None) or []), row.get("") or ""]
            if any(v.strip() for v in extras) or any(k and row[k] is None for k in reader.fieldnames):
                raise ValueError("字段数与表头不一致")
            for column in direction_columns:
                directions.update(_directions(row[column]))
            _check_direction(directions, name)
            market = row["贸易伙伴名称"].strip()
            if market in TOTAL_NAMES:
                totals += 1
                continue
            hs = row["商品编码"].strip()
            if re.fullmatch(r"\d{7}", hs):
                hs = "0" + hs
                padded += 1
            partner = row["贸易伙伴编码"].strip()
            if not re.fullmatch(r"\d{8}", hs) or not partner or not market:
                raise ValueError("需要 8 位商品编码和贸易伙伴明细")
            if period is None:
                start = end = parse_month(row["数据年月"])
                months.add(start)
            else:
                start, end = period
            raw_quantity = row["第一数量"].strip()
            quantity = None if raw_quantity in MISSING else parse_number(raw_quantity)
            unit = row["第一计量单位"].strip()
            if unit in MISSING:
                unit = ""
            province = row.get("注册地名称", "").strip() or row.get("收发货人注册地", "").strip()
            key = (start, end, hs, partner)
            if key not in groups:
                groups[key] = Trade(start, end, hs, row["商品名称"].strip(), partner, market,
                                    Decimal(0), Decimal(0), unit)
            groups[key].add_detail(parse_number(row[amount_column].strip()), quantity, unit, province)
        except ValueError as error:
            raise ValueError(f"{name} 第 {reader.line_num} 行：{error}") from error
    if count >= 10000:
        warnings.append(
            f"截断预警！{name} 有 {count:,} 行数据，达到海关网页单次 10,000 行上限，"
            "可能被截断。请按年或按季拆开重导核对，确认完整后再看排名和涨幅。"
        )
    if padded:
        warnings.append(f"{name} 有 {padded} 行商品编码仅 7 位，已自动补前导零恢复为 8 位，请对照原表核实。")
    return groups, count - totals, totals


def _unique_sources(paths, directions):
    # Identify duplicates and validate the mode before interpreting any dates.
    # A copy with no dates in its filename can use the dated original's period.
    sources = {}
    mode = None
    for path in paths:
        directions.update(_directions(path.name))
        _check_direction(directions, path.name)
        raw = path.read_bytes()
        digest = hashlib.sha256(raw).digest()
        if digest in sources:
            sources[digest][0].append(path)
            continue
        reader = _reader(raw, path.name)
        this_mode = "monthly" if "数据年月" in reader.fieldnames else "period"
        if mode and mode != this_mode:
            raise ValueError("不能混传分月原表与没有“数据年月”列的区间汇总表，请分开分析或统一导出方式")
        mode = this_mode
        for label in reader.fieldnames:
            if "金额" in label:
                directions.update(_directions(label))
        _check_direction(directions, path.name)
        sources[digest] = ([path], reader)
    return mode, sources.values()


def read_exports(paths, periods=(), currency=None):
    """Return distinct (period, HS, partner) records and upload metadata."""
    paths = [Path(p) for p in paths]
    assigned = _period_options(paths, periods)
    directions = set()
    mode, sources = _unique_sources(paths, directions)
    trades, origins, ranges = {}, {}, {}
    months, warnings = set(), []
    selected = None
    raw_count = totals = duplicate_files = duplicates = 0
    for copies, reader in sources:
        path = copies[0]
        if mode == "period" and len(copies) > 1:
            path = next((p for p in copies if p in assigned), None)
            if path is None:
                path = next((p for p in copies if filename_period(p)), copies[0])
        code, column = _amount_column(path.name, reader.fieldnames, currency, warnings)
        if selected and selected != code:
            raise ValueError("发现混合币种，请将人民币和美元原表分开分析")
        selected = code
        period = _check_period(path, assigned, ranges) if mode == "period" else None
        groups, count, skipped = _aggregate(reader, path.name, period, column, directions, warnings, months)
        raw_count += count
        totals += skipped
        duplicate_files += len(copies) - 1
        duplicates += count * (len(copies) - 1)
        for key, trade in groups.items():
            existing = trades.get(key)
            if existing is None:
                trades[key], origins[key] = trade, path
                continue
            if (existing.amount, existing.quantity, existing.unit) != (trade.amount, trade.quantity, trade.unit):
                first = origins[key]
                left, right = (first.name, path.name) if first.name != path.name else (first, path)
                when = format_month(trade.month)
                if trade.end != trade.month:
                    when += " 至 " + format_month(trade.end)
                raise ValueError(
                    f"{left} 与 {right} 在 {when}、商品编码 {trade.hs}、{trade.market}（{trade.partner}）"
                    "的金额、数量或单位不一致，请核对是否混传了不同筛选口径或重叠时间段的表。"
                )
            duplicates += 1
            if not existing.provinces and trade.provinces:
                existing.provinces = trade.provinces
    if not trades:
        raise ValueError("没有可分析的商品和贸易伙伴明细")
    return list(trades.values()), {
        "granularity": mode, "currency": selected, "source_direction": next(iter(directions), None),
        "records": len(trades), "raw_records": raw_count, "skipped_totals": totals,
        "duplicate_files": duplicate_files, "duplicate_records": duplicates,
        "sources": [path.name for path in paths], "warnings": warnings,
        "uploaded_months": [format_month(month) for month in sorted(months)],
    }
