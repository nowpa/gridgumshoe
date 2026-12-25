#!/usr/bin/env python3
"""GridGumshoe — spreadsheet health checks with zero dependencies.

Reads .csv, .xlsx and .xlsm files (Python standard library only) and reports:
formula errors, broken and circular references, external workbook
links, totals that do not add up, magic numbers hard-coded inside
formulas, hidden rows/columns/sheets, and numbers stored as text.

Exit code is 1 when findings at or above --fail-on severity exist
(default: warning), 0 when clean, 2 on usage / unreadable input.
"""
from __future__ import annotations

import argparse
import codecs
import csv
import io
import json
import math
import re
import signal
import sys
import time
import unicodedata
import zipfile
from dataclasses import dataclass, field
from pathlib import Path
from xml.etree import ElementTree

__version__ = "0.1.0"

ERROR_TOKENS = ("#DIV/0!", "#VALUE!", "#REF!", "#NAME?", "#NUM!",
                "#N/A", "#NULL!", "#GETTING_DATA", "#SPILL!",
                "#CALC!", "#FIELD!", "#BLOCKED!", "#CONNECT!",
                "#BUSY!", "#PYTHON!", "#UNKNOWN!",
                # Localised CSV exports (fr/de/es/pt/it/nl):
                "#VALEUR!", "#NOM?", "#RÉF!", "#WERT!", "#BEZUG!",
                "#VALOR!", "#NOMBRE?", "#¡DIV/0!", "#NOME?",
                "#VALORE!", "#WAARDE!", "#NAAM?", "#VERW!")
# Real sheets rarely label a total with the bare word "Total":
# "Total:", "Total Amount", "Grand Total ($)" and "Amount Total"
# are at least as common, and missing the label means a wrong
# total checks clean. Keep the match label-shaped (optional
# amount/sum/value suffix, optional parenthetical, optional
# colon) so prose like "Total items shipped yesterday" in a
# notes column is not mistaken for a total row.
TOTAL_LABEL = re.compile(
    r"^(?:(?:grand|net|gross|invoice|order)[\s-]*)?"
    r"(?:sub[\s-]*)?totals?"
    r"(?:\s+(?:amount|sum|value|cost|price|due|payable|"
    r"amount\s+due|USD|EUR|GBP|JPY|TWD|CNY|HKD|AUD|CAD|CHF|"
    r"NTD|RMB))?"
    r"(?:\s+(?:USD|EUR|GBP|JPY|TWD|CNY|HKD|AUD|CAD|CHF|"
    r"NTD|RMB|due))?"
    r"(?:\s+(?:ex-tax|ex tax))?"
    r"(?:\s+(?:incl\.?|excl\.?|including|excluding)\s+"
    r"(?:tax|vat|gst|pst|hst|qst|shipping|discount|payment|returns|allowance)"
    r"(?:\s+and\s+(?:tax|vat|gst|pst|hst|qst|shipping|"
    r"discount))?)?"
    r"(?:\s*\([^)]*\))?\s*[:：]?\s*$"
    r"|^(?:amount\s+total|line\s+total|extended\s+price|"
    r"amount\s+due|balance\s+due|net\s+payable|sum)"
    r"(?:\s+(?:amount|sum|value|cost|price|due|payable))?"
    r"(?:\s*\([^)]*\))?\s*[:：]?\s*$"
    # Chinese labels must be the whole label (optionally with
    # 金額/數/值, a parenthetical, or a colon): 小計畫 (a small
    # plan) and 合計方式說明 (how the total is computed) are prose.
    # 總金額/總額 and simplified 总计/总金额/合计/小计 are equally
    # common in real exports.
    r"|^(?:淨)?(?:合計|總計|小計|总计|合计|小计)(?:金額|金额|數|数|值)?"
    r"(?:\s*(?:\([^)]*\)|（[^）]*）))?\s*[:：]?\s*$"
    r"|^(?:總金額|总金额|總額|总额)"
    r"(?:\s*(?:\([^)]*\)|（[^）]*）))?\s*[:：]?\s*$"
    r"|^(?:합계|총계|소계|총액|합계금액|총금액|총합계|소계금액|합계액|"
    r"합계\s*금액|소계\s*금액|총\s*금액)"
    r"(?:\s*(?:\([^)]*\)|（[^）]*）))?\s*[:：]?\s*$"
    # 應付金額/實領薪資/金額合計 are sums (net of the deduction
    # rows above them); 期末餘額/closing balance is not -- it
    # needs an opening balance this checker cannot see, so it
    # stays a disclosed non-label. Every branch is anchored:
    # 應付金額說明 is prose, not a total row.
    r"|^(?:合計金額|總計金額|小計金額|應付總額|含稅總計|含税总计|"
    r"稅後總計|含稅金額|未稅總計|未稅金額|不含稅總計|稅前總計|應付金額|實領薪資|金額合計|應付總計|毛利額|毛利|營業毛利|"
    r"應付總金額|營收總計|訂單總額|應收總額|實付金額|淨額|"
    r"銷售總額|收入總計|支出總計|期末庫存|結存|總和|加總|共計|合共|彙總|本期合計|年度總計|金額總計|應繳金額|總價|訂單合計|商品小計|本月總計|總收入|應收金額)"
    r"(?:\s*(?:\([^)]*\)|（[^）]*）))?\s*[:：]?\s*$"
    r"|^(?:total\s+revenue|net\s+pay|amount\s+payable|balance|"
    r"ending(?:\s+balance)?|closing\s+balance|"
    r"net\s+(?:sales|revenue|income|profit)|淨利|淨收入|"
    r"gross\s+(?:sales|revenue|pay|profit|income)|"
    r"ending\s+inventory)"
    r"(?:\s*\([^)]*\))?\s*[:：]?\s*$"
    r"|^(?:Gesamt(?:betrag|summe)?|Totale|Итого|รวม(?:ทั้งสิ้น)?)"
    r"(?:\s*\([^)]*\))?\s*[:：]?\s*$"
    r"(?:\s*\([^)]*\))?\s*[:：]?\s*$"
    r"|^(?:総計|総額|小計)(?:\s*\([^)]*\))?\s*[:：]?\s*$",
    re.IGNORECASE)
# One subtractive vocabulary, shared by the column (summary
# block) and row (header) checks: a word that deducts in one
# orientation must deduct in the other. Word-bounded so
# "discounted price" (a positive price) and "return rate" do
# not deduct. Contextual words (withholding, salary insurance,
# withdrawals, stock-out) only deduct when the total is a net
# figure or a gross/subtotal row anchors the block -- in an
# expense list 所得稅 is an expense that adds.
# Positive allowances (pay components) add; a bare/sales
# allowance deducts. Return shipping is a cost that adds,
# unlike returns of goods. Both flips live here so column
# and row orientations cannot drift apart.
_POSITIVE_ALLOWANCE = re.compile(
    r"(?:transportation|transport|car|travel|housing|meal|rent|"
    r"commuting|fuel|phone|internet|childcare|education|clothing|"
    r"uniform|overtime|shift|night|on-?call|performance|hazard|"
    r"standby|attendance|seniority)\s+allowance|交通津貼|車輛津貼|住房津貼|"
    r"餐費津貼|租金津貼|通勤津貼", re.IGNORECASE)
_RETURN_COST = re.compile(
    r"return(?:s|ed)?\s+(?:shipping|freight|postage|delivery|"
    r"handling|fee)|退貨運費|退回運費", re.IGNORECASE)
_SUBTRACTIVE = re.compile(
    r"discount(?!ed| price)|withholding|income tax|deductions?|"
    r"retention|holdback|payments?(?! method)|gift cards?|"
    r"gift cards? redeemed|store credit applied|"
    r"deduct(?:ion|ed)?|markdowns?|shrinkage|"
    r"rebate|allowance|coupons?|vouchers?|promo(?!tional)|"
    r"chargebacks?|refunds?(?!able)|"
    r"returns?\b(?! rate| department| dept| policy)|"
    r"credit notes?|credits?(?! card)\b|less:|minus|cashback|"
    r"折扣|預扣|扣繳|扣款|減項|扣除|扣減|貸方|折讓|優惠券|優惠(?!價|价)|"
    r"退款|退貨|銷貨退回|提款|出庫|領料|勞保|健保|所得稅|回扣|耗損|盤虧|"
    r"withdrawals?|outbound", re.IGNORECASE)
# One rate vocabulary for amount/percent/rate shapes in both
# orientations: a word that signs a percent row signs a rate
# column and an amount column identically.
_RATE_WORDS = re.compile(
    r"tax|vat|gst|pst|hst|qst|surcharge|discount|withholding|"
    r"coupon|voucher|promo(?!tional)|shipping|delivery|handling|"
    r"service|tip|gratuity|commission|rebate|refund|allowance|"
    r"cashback|savings|fee|returns?|credits?|deductions?|"
    r"chargebacks?|markdowns?|shrinkage|interest|markup|levy|duty|"
    r"contingency|apr|royalt(?:y|ies)|growth|margin|yield|cogs|"
    r"retention|holdback|opex|depreciation|amortization|"
    r"payments?|gift cards?|sg&a|g&a|"
    r"cost of (?:goods|sales|revenue)|operating expenses?|"
    r"稅|税|折扣|優惠|佣金|回扣|預扣|扣繳|退款|扣款|折讓|耗損|盤虧|"
    r"運費|手續費|附加", re.IGNORECASE)
_TAX_LIKE = re.compile(
    r"tax|vat|gst|pst|hst|qst|稅|税", re.IGNORECASE)
_EXCL_TAX = re.compile(
    r"excl\.?|excluding|ex-tax|ex tax|未稅|不含稅|稅前",
    re.IGNORECASE)


def _excluded_component(total_text, component_text):
    """Total excl. X: component X is shown but not composed.
    X may be tax/VAT/GST (any tax-like row), shipping or
    discount. Chinese 未稅/稅前 excludes tax rows."""
    if re.search(r"ex-tax|ex tax", total_text, re.I):
        return bool(_TAX_LIKE.search(component_text))
    m = re.search(
        r"(?:excl\.?|excluding)\s+"
        r"((?:tax|vat|gst|pst|hst|qst|shipping|discount|payment|returns|allowance)"
        r"(?:\s+and\s+(?:tax|vat|gst|pst|hst|qst|shipping|"
        r"discount))*)",
        total_text, re.I)
    if m:
        words = re.findall(
            r"tax|vat|gst|pst|hst|qst|shipping|discount|payment|returns|allowance",
            m.group(1).casefold())
        for word in words:
            if word in ("tax", "vat", "gst", "pst", "hst", "qst"):
                if _TAX_LIKE.search(component_text):
                    return True
            elif word in component_text.casefold():
                return True
        return False
    if re.search(r"未稅|不含稅|稅前", total_text):
        return bool(_TAX_LIKE.search(component_text))
    return False
_RATE_LABEL = re.compile(
    r"%|\brate\b|稅率|税率|折扣率|折讓率|優惠率|退款率|扣款率|"
    r"利率|費率|回扣率|佣金率", re.IGNORECASE)
# Salary-only deductions: bare tax/insurance/pension deduct from
# gross pay to net pay, but add in an expense list and (sales tax)
# in an invoice summary. They need a salary context, not merely
# a net/subtotal anchor.
_SALARY_DEDUCTION = re.compile(
    r"\btax\b|insurance|pension|401\s*\(k\)|403\s*\(b\)|"
    r"retirement|union dues|garnishment|medicare|"
    r"social security|\bfica\b|社保|公積金|公积金|"
    r"退休金|勞保費|健保費", re.IGNORECASE)
_SALARY_CONTEXT = re.compile(
    r"net\s+pay|(?:gross|base|basic)\s+(?:salary|pay)|"
    r"實領|應發薪資|應發工資|基本薪資|底薪", re.IGNORECASE)
_NET_LABEL = re.compile(
    r"net|payable|實領|應付|balance|餘額|庫存|stock|inventory",
    re.IGNORECASE)


def _is_subtractive(text, contextual_ok=True, salary_ok=False):
    """Shared direction vocabulary. Bare credit/withholding/
    提款/所得稅 deduct without an anchor: requiring a net/gross
    anchor made the no-anchor case bless the added-up cheat.
    Positive allowances and return-shipping costs add."""
    if not text:
        return False
    if re.search(r"credits?\s+earned|earned\s+credits?|"
                 r"points?\s+earned", text, re.I):
        return False  # loyalty credits earned add; applied deduct
    if re.search(r"shrinkage|盤虧", text, re.I) and \
            not contextual_ok:
        # Shrinkage deducts from a balance/inventory, but as an
        # expense line (Rent + Inventory shrinkage = Total) it
        # adds like every other expense.
        rest = re.sub(r"shrinkage|inventory|盤虧", "", text,
                      flags=re.I)
        return bool(_SUBTRACTIVE.search(rest))
    if _POSITIVE_ALLOWANCE.search(text) or _RETURN_COST.search(text):
        # A second, genuinely subtractive word still deducts.
        rest = _RETURN_COST.sub("", _POSITIVE_ALLOWANCE.sub("", text))
        return bool(_SUBTRACTIVE.search(
            re.sub(r"allowance|returns?", "", rest, flags=re.I)))
    if salary_ok and re.search(r"allowance|津貼", text, re.I) \
            and not re.search(r"sales|trade", text, re.I):
        return False  # pay-component allowance adds to gross pay
    if salary_ok and _SALARY_DEDUCTION.search(text):
        return True
    return bool(_SUBTRACTIVE.search(text))


def _rate_sign(text, salary_ok=False, inventory_ctx=False,
               total_text=""):
    """+1/-1/0 direction of a percent/rate component, shared
    by column percent rows and row rate columns."""
    if not text:
        return 0
    if inventory_ctx and re.search(
            r"returns?\b|退貨入庫|銷貨退回入庫", text, re.I) \
            and not _RETURN_COST.search(text) \
            and not re.search(r"purchase returns?|進貨退回",
                              text, re.I):
        return 1  # returned goods go back into stock
    if re.search(r"gross profit|毛利", total_text, re.I) and \
            re.search(r"cogs|cost of (?:goods|sales|revenue)|"
                      r"銷貨成本|營業成本", text, re.I):
        return -1
    if re.search(r"net (?:income|profit)|淨利|淨收入",
                 total_text, re.I) and re.search(
            r"operating expenses?|expenses?|cogs|opex|sg&a|g&a|"
            r"depreciation|amortization|royalt(?:y|ies)|"
            r"cost of (?:goods|sales|revenue)|營業費用|費用|"
            r"銷貨成本", text, re.I):
        return -1
    if _is_subtractive(text, True, salary_ok):
        return -1
    if _RATE_WORDS.search(text):
        return 1
    return 0


def _fmt(value):
    """Message numbers without %g rounding two different
    amounts to the same string (2e+06 vs 2e+06)."""
    text = f"{value:.10g}"
    return text


CELL_REF = re.compile(r"\$?([A-Z]{1,3})\$?(\d+)", re.IGNORECASE)
RANGE_REF = re.compile(
    r"(?:'[^']+'|[A-Za-z0-9_]+)?!?\$?([A-Z]{1,3})\$?(\d+)"
    r"(?::\$?([A-Z]{1,3})\$?(\d+))?")
AGGREGATE = re.compile(
    r"\b(SUM|AVERAGE|COUNT|MIN|MAX)\s*\(\s*"
    r"(\$?[A-Z]{1,3}\$?\d+(?::\$?[A-Z]{1,3}\$?\d+)?)\s*\)",
    re.IGNORECASE)


def col_to_num(letters: str) -> int:
    n = 0
    for ch in letters.upper():
        n = n * 26 + (ord(ch) - 64)
    return n


def num_to_col(n: int) -> str:
    out = ""
    while n:
        n, r = divmod(n - 1, 26)
        out = chr(65 + r) + out
    return out


def coord(row: int, col: int) -> str:
    return f"{num_to_col(col)}{row}"


_CURRENCY = (r"(?:NT\$|HK\$|US\$|AU\$|A\$|CA\$|R\$|[$\u20ac\u00a3\u00a5"
             r"\uffe5\u20b9\u20a9\u20bd\u20ba]|USD|EUR|GBP|JPY|TWD|CNY|"
             r"HKD|AUD|CAD|CHF|PLN|SGD|NZD|SEK|NOK|DKK|ZAR|INR|KRW|NTD|RMB|MXN|BRL|"
             r"THB|MYR|IDR|PHP|VND|AED|SAR|ILS|TRY|RUB|UAH|CZK|HUF|"
             r"ISK|RON|BGN|z\u0142|K\u010d|Ft|kr|"
             r"\u5143|\u5713|\u5186|\uc6d0)")
_CURRENCY_PREFIX = re.compile(r"^" + _CURRENCY + r"\s*", re.IGNORECASE)
_CURRENCY_SUFFIX = re.compile(r"\s*" + _CURRENCY + r"$", re.IGNORECASE)


_UNIT_SUFFIX = re.compile(
    r"\s*(?:kg|g|mg|km|m|cm|mm|mi|ft|in|lb|oz|L|ml|pcs?|units?|"
    r"items?|boxes|個|个|件|箱|台|臺|人|次|份|本|張|张|小時|小时|"
    r"分鐘|分钟|天|元|圓|円|塊|块)$", re.IGNORECASE)

_CN_DIGITS = {"零": 0, "〇": 0, "一": 1, "二": 2, "兩": 2, "两": 2,
              "三": 3, "四": 4, "五": 5, "六": 6, "七": 7, "八": 8,
              "九": 9, "壹": 1, "貳": 2, "參": 3, "肆": 4, "伍": 5,
              "陸": 6, "柒": 7, "捌": 8, "玖": 9}
_CN_UNITS = {"十": 10, "拾": 10, "百": 100, "佰": 100, "千": 1000,
             "仟": 1000, "萬": 10000, "万": 10000, "億": 100000000,
             "亿": 100000000}


def _chinese_number(s: str) -> float | None:
    """一千二百 / 三萬五千 amounts, whole-string only, with grammar.

    Malformed sequences (一二三四十, 十十, 一百百, 一萬萬) are
    rejected, not guessed. Abbreviated forms follow convention:
    二百五 = 250, 三萬五 = 35000, 一千二 = 1200 (a final digit
    after 百/千/萬 implies the next lower unit). Prose that
    merely contains a numeral (一個人) is not a number."""
    t = s.strip()
    t = t.replace("廿", "二十").replace("念", "二十") \
        .replace("卅", "三十").replace("卌", "四十")
    negative = False
    if t.startswith(("負", "负")):
        negative, t = True, t[1:]
    if t.startswith("-"):
        negative, t = True, t[1:]
    if t.startswith(("(", "（")) and t.endswith((")", "）")):
        negative, t = True, t[1:-1]
    percent = False
    if t.startswith("百分之"):
        percent, t = True, t[3:]
    frac_money = re.fullmatch(
        r"(.+?)(?:元|圓|円|塊錢|块钱|塊|块)"
        r"(?:([一二三四五六七八九壹貳參肆伍陸柒捌玖\d])角)?"
        r"(?:([一二三四五六七八九壹貳參肆伍陸柒捌玖\d])分)?", t)
    if frac_money and (frac_money.group(2) or frac_money.group(3)):
        base = _chinese_number(frac_money.group(1) + "元")
        if base is not None:
            def _d(ch):
                return _CN_DIGITS.get(ch, int(ch) if ch.isdigit()
                                       else 0)
            return base + (_d(frac_money.group(2)) / 10
                           if frac_money.group(2) else 0) \
                + (_d(frac_money.group(3)) / 100
                   if frac_money.group(3) else 0)
    t = re.sub(r"\s*(?:元整|圓整|元|圓|円|塊錢|块钱|塊|块|整)$", "", t)
    if not t or any(ch not in _CN_DIGITS and ch not in _CN_UNITS
                    and ch not in "點点兆" for ch in t):
        return None
    if "點" in t or "点" in t:
        whole, _, frac = t.replace("点", "點").partition("點")
        if not frac or any(ch not in _CN_DIGITS for ch in frac):
            return None
        if whole in _CN_UNITS:
            base = float(_CN_UNITS[whole])
        elif whole in _CN_DIGITS:
            base = float(_CN_DIGITS[whole])
        else:
            base = _chinese_number(whole) if whole else 0.0
        if base is None:
            return None
        digits = "".join(str(_CN_DIGITS[ch]) for ch in frac)
        result = base + float("0." + digits)
        return (-result if negative else result) / (100 if percent else 1)
    if len(t) < 2 and not percent:
        return None
    units = dict(_CN_UNITS)
    units["兆"] = 10 ** 12
    total, section = 0.0, 0.0
    pending = None          # digit awaiting a unit
    last_unit = None        # last small unit in this section
    last_big = None         # last 萬/億/兆 multiplier
    seen_unit = False
    zero_placeholder = False
    for ch in t:
        if ch in _CN_DIGITS:
            if pending is not None and pending != 0:
                return None  # 一二三: digits need units between
            if pending == 0:
                if zero_placeholder:
                    return None  # 一百零零五
                zero_placeholder = True  # 一百零五 = 105
            pending = _CN_DIGITS[ch]
            continue
        unit = units[ch]
        seen_unit = True
        if unit >= 10000:
            if last_big is not None and unit >= last_big:
                return None  # 一萬萬 / ascending big units
            if pending == 0 and section == 0:
                return None  # 零萬 is malformed, not 10000
            if pending is not None and section == 0 and last_unit is None:
                section = pending
            elif pending is not None:
                # 三萬五 handled after loop; digit before 萬 here
                # belongs to the section (一千萬: section=1000).
                section += pending
            if section == 0:
                section = 1
            total += section * unit
            section, pending, last_unit = 0.0, None, None
            last_big = unit
        else:
            if last_unit is not None and unit >= last_unit:
                return None  # 十十 / 一百百 / ascending small units
            digit = pending if pending is not None else 1
            if pending is None and last_unit is not None:
                return None
            section += digit * unit
            pending, last_unit = None, unit
            zero_placeholder = False
    if pending is not None:
        if percent and not seen_unit:
            section += pending
        elif zero_placeholder:
            section += pending
        elif last_unit is not None and last_unit > 10:
            # Abbreviated: 二百五 = 250, 一千二 = 1200.
            section += pending * (last_unit // 10)
        elif last_big is not None and section == 0:
            # Abbreviated: 三萬五 = 35000.
            section += pending * (last_big // 10)
        elif seen_unit:
            section += pending
        else:
            return None
    if not seen_unit and not percent:
        return None
    result = total + section
    return (-result if negative else result) / (100 if percent else 1)

def parse_number(value, decimal_comma: bool = False) -> float | None:
    """Return float for numeric cells / numeric-looking strings, else None.

    Money as people actually write it must count: "$1,200",
    "NT$1,200", "1,200 USD", accounting negatives "(1,200)" and
    trailing-minus "1,200-" are numbers in every spreadsheet, and
    treating them as text makes a wrong labelled total check
    clean because none of its inputs were recognised.
    """
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        return float(value) if math.isfinite(value) else None
    if not isinstance(value, str):
        return None
    s = value.strip()
    # Full-width digits/punctuation from CJK input methods.
    s = unicodedata.normalize("NFKC", s)
    s = s.translate({0x660 + i: str(i) for i in range(10)})
    s = s.translate({0xFF10 + i: str(i) for i in range(10)} | {
        0xFF0C: ",", 0xFF0E: ".", 0xFF04: "$", 0xFF05: "%",
        0xFF08: "(", 0xFF09: ")", 0x2212: "-", 0x2010: "-",
        0x00A0: " "})
    # Footnote markers on an amount ("1,200*", "300†") are
    # annotation, not part of the value; dropping the amount
    # entirely makes a wrong total check clean.
    s = s.translate({0x041E: "0", 0x043E: "0"})  # Cyrillic О as 0
    if re.fullmatch(r"[\d,]+[Oo][\dOo,]*", s):
        s = s.translate({ord("O"): "0", ord("o"): "0"})
    s = re.sub(r"(?<=[\d%)])\s*[*†‡§#]+$", "", s).strip()
    korean = re.fullmatch(r"([+-]?[\d,]+(?:\.\d+)?)\s*(만|억)\s*원?", s)
    if korean:
        return float(korean.group(1).replace(",", "")) * (
            10000 if korean.group(2) == "만" else 100000000)
    korean2 = re.fullmatch(
        r"([\d,]+(?:\.\d+)?)만\s*([\d,]+)천\s*원?", s)
    if korean2:
        return float(korean2.group(1).replace(",", "")) * 10000 \
            + float(korean2.group(2).replace(",", "")) * 1000
    money_suffix = re.fullmatch(
        r"[$€£¥￥]?\s*([+-]?[\d,]+(?:\.\d+)?)\s*([KMBkmb])", s)
    if money_suffix and any(
            ch in s for ch in "$€£¥"):
        return float(money_suffix.group(1).replace(",", "")) * {
            "K": 1000, "M": 1000000, "B": 1000000000}[
            money_suffix.group(2).upper()]
    arabic_unit = re.fullmatch(
        r"([+-]?[\d,]+(?:\.\d+)?)\s*(千|萬|万|億|亿|兆)\s*"
        r"(?:元|圓|円)?\s*(?:整)?", s)
    if arabic_unit:
        return float(arabic_unit.group(1).replace(",", "")) * {
            "千": 1000, "萬": 10000, "万": 10000,
            "億": 100000000, "亿": 100000000,
            "兆": 10 ** 12}[arabic_unit.group(2)]
    chinese_text = re.sub(
        r"^(?:NT\$|HK\$|US\$|[$€£¥￥]|新台幣|新臺幣|台幣|臺幣|"
        r"人民幣|美元|歐元|日圓|日元|港幣|英鎊|韓元)\s*", "", s)
    if chinese_text.endswith(("萬", "万", "億", "亿")) and not any(
            u in chinese_text[:-1] for u in "萬万億亿兆"):
        base = _chinese_number(chinese_text[:-1])
        if base is not None:
            return base * (10000 if chinese_text[-1] in "萬万"
                           else 100000000)
    percent_arabic = re.fullmatch(
        r"(?:百分之|千分之|萬分之|万分之)(.+)", chinese_text)
    if percent_arabic:
        denom = {"百": 100.0, "千": 1000.0, "萬": 10000.0,
                 "万": 10000.0}[chinese_text[0]]
        rest = percent_arabic.group(1)
        value = parse_number(rest)
        if value is None and len(rest) == 1:
            value = float(_CN_DIGITS.get(
                rest, _CN_UNITS.get(rest, 0))) or None
        if value is None:
            value = _chinese_number(rest)
        return value / denom if value is not None else None
    # Arabic digits with Chinese units in sequence:
    # 1億2千萬, 3萬5千2百, 12萬3千456, 2千5百, 新台幣…元整.
    # Units must descend; a trailing bare number is the ones
    # place. 千萬/百萬 are compound units (1億2千萬).
    comp_text = re.sub(
        r"\s*(?:元整|圓整|元|圓|円|塊錢|块钱|塊|块|整)$", "",
        chinese_text)
    if re.fullmatch(
            r"[+-]?[\d,]+(?:\.\d+)?(?:兆|億|亿|千萬|千万|百萬|百万|"
            r"萬|万|千|百|十)"
            r"(?:[\d,]+(?:\.\d+)?(?:千萬|千万|百萬|百万|萬|万|千|百|十)?)*",
            comp_text):
        unit_values = {"兆": 10 ** 12, "億": 10 ** 8, "亿": 10 ** 8,
                       "千萬": 10 ** 7, "千万": 10 ** 7,
                       "百萬": 10 ** 6, "百万": 10 ** 6,
                       "萬": 10 ** 4, "万": 10 ** 4, "千": 1000,
                       "百": 100, "十": 10}
        parts = re.findall(
            r"([+-]?[\d,]+(?:\.\d+)?)"
            r"(兆|億|亿|千萬|千万|百萬|百万|萬|万|千|百|十)?",
            comp_text)
        total, last_unit, valid = 0.0, None, True
        for num, unit in parts:
            if not num:
                continue
            value = float(num.replace(",", ""))
            mult = unit_values.get(unit, 1)
            if unit and last_unit is not None and mult >= last_unit:
                valid = False
                break
            if not unit and last_unit is not None and \
                    value >= last_unit:
                valid = False  # 3萬50000 is not a compound amount
                break
            total += value * mult
            if unit:
                last_unit = mult
        if valid:
            return total
    # 1,200元整 / NT$12,000元整: strip the formal suffix and
    # let the generic money parser below finish.
    if re.search(r"(?:元整|圓整)$", s):
        stripped = re.sub(r"(?:元整|圓整)$", "", s)
        value = parse_number(stripped, decimal_comma)
        if value is not None:
            return value
    chinese_text = re.sub(
        r"(?:美元|歐元|日圓|日元|港幣|英鎊|韓元|新台幣|新臺幣|"
        r"台幣|臺幣|人民幣)$", "", chinese_text)
    if re.search(r"[\u4e00-\u9fff]", chinese_text):
        chinese_text = re.sub(
            r"(?i)\s*(?:CR|DR)\.?$", "", chinese_text)
    chinese = _chinese_number(chinese_text)
    if chinese is not None:
        if re.search(r"(?i)CR\.?$", s):
            chinese = -abs(chinese)
        return chinese
    if not s or "_" in s:
        return None  # 1_200 is an identifier, not a number here
    frac = re.fullmatch(r"([+-]?\d+)\s+(\d+)/(\d+)|([+-]?\d+)/(\d+)", s)
    if frac:
        if frac.group(3):
            whole, num, den = (int(frac.group(1)), int(frac.group(2)),
                               int(frac.group(3)))
            return whole + (num / den if whole >= 0 else -num / den) \
                if den else None
        return int(frac.group(4)) / int(frac.group(5)) \
            if int(frac.group(5)) else None
    negative = False
    credit = False
    percent = False
    had_currency = False
    # Peel wrappers in any order: -$, $-, ($1,200), 1,200-, 12.5%.
    for _ in range(6):
        if had_currency and s in ("-", "—", "–"):
            return 0.0  # accounting zero: "$-" is zero, not missing
        if s.startswith("(") and s.endswith(")") and any(
                ch.isdigit() for ch in s):
            negative = True
            s = s[1:-1].strip()
        elif s.endswith("%"):
            percent = True
            s = s[:-1].strip()
        elif s.startswith("%") and any(ch.isdigit() for ch in s):
            # Turkish style writes the percent sign first: %12,5.
            percent = True
            s = s[1:].strip()
        elif s.endswith("-") and len(s) > 1 and any(
                ch.isdigit() for ch in s):
            negative = True
            s = s[:-1].strip()
        elif s.startswith("+"):
            s = s[1:].strip()
        elif s.startswith("-"):
            negative = not negative
            s = s[1:].strip()
        elif _CURRENCY_PREFIX.match(s):
            had_currency = True
            s = _CURRENCY_PREFIX.sub("", s, count=1).strip()
        elif _CURRENCY_SUFFIX.search(s) and any(
                ch.isdigit() for ch in s):
            had_currency = True
            s = _CURRENCY_SUFFIX.sub("", s, count=1).strip()
        elif re.search(r"(?i)\s+(?:CR|DR)\.?$", s) and any(
                ch.isdigit() for ch in s):
            # Ledger convention: CR is a credit (negative in a
            # debit-positive column) regardless of any other sign
            # marker, so -1,200 CR and (1,200 CR) are -1200,
            # never double-negated to +1200. A separator is
            # required: 1200CR reads as an identifier.
            if re.search(r"(?i)CR\.?$", s):
                negative = True
                credit = True
            s = re.sub(r"(?i)\s+(?:CR|DR)\.?$", "", s).strip()
        elif re.match(r"(?i)(?:CR|DR)\s+", s) and any(
                ch.isdigit() for ch in s):
            if s[:2].upper() == "CR":
                negative = True
                credit = True
            s = s[2:].strip()
        elif _UNIT_SUFFIX.search(s) and any(
                ch.isdigit() for ch in s):
            s = _UNIT_SUFFIX.sub("", s, count=1).strip()
        else:
            break
    if had_currency and s in ("-", "—", "–"):
        return 0.0  # accounting zero: "$-" is zero, not missing
    # Space/apostrophe thousands grouping: 1 200.50, 1'200.50.
    if re.fullmatch(r"\d{1,3}(?:[ \u00a0\u202f']\d{3})+"
                    r"(?:[.,]\d+)?", s):
        s = re.sub(r"[ \u00a0\u202f']", "", s)
    if decimal_comma and ("," in s or "." in s):
        # ';'-delimited files come from locales where the comma is
        # the decimal mark and '.' groups thousands: 1.200,50 is
        # 1200.50, not 1.20050. Only rewrite when a comma is
        # present; a bare 1.200 stays 1.2 (ambiguous).
        if re.fullmatch(r"\d{1,3}(\.\d{3})+,\d+|\d+,\d+", s):
            s = s.replace(".", "").replace(",", ".")
        elif re.fullmatch(r"\d{1,3}(\.\d{3})+", s):
            # In a ';' (decimal-comma) file '.' groups thousands,
            # so a bare 1.200 is 1200, not 1.2.
            s = s.replace(".", "")
        else:
            s = s.replace(",", "")
    else:
        s = s.replace(",", "")
    try:
        number = float(s)
    except ValueError:
        return None
    # 'nan'/'inf' in a CSV are text, not numbers: letting them
    # into a sum poisons the verdict ("add up to nan") or, for
    # inf == inf, manufactures a clean report.
    if not math.isfinite(number):
        return None
    if negative:
        number = -number
    return number / 100.0 if percent else number


_CURRENCY_ALIASES = {
    "$": "USD", "US$": "USD", "NT$": "TWD", "NTD": "TWD",
    "HK$": "HKD", "AU$": "AUD", "CA$": "CAD", "R$": "BRL",
    "€": "EUR", "£": "GBP", "¥": "¥", "￥": "¥",
    "₹": "INR", "₩": "KRW", "₽": "RUB", "₺": "TRY",
    "RMB": "CNY", "元": "CNY", "圓": "TWD", "円": "JPY",
    "원": "KRW", "ZŁ": "PLN", "KČ": "CZK", "FT": "HUF",
    "KR": "SEK",
}


_KNOWN_CURRENCIES = {
    "USD", "EUR", "GBP", "JPY", "TWD", "CNY", "HKD", "AUD", "CAD",
    "CHF", "PLN", "SGD", "NZD", "SEK", "NOK", "DKK", "ZAR", "INR",
    "KRW", "THB", "MYR", "IDR", "PHP", "VND", "AED", "SAR", "ILS",
    "TRY", "RUB", "UAH", "CZK", "HUF", "ISK", "RON", "BGN", "BRL",
    "MXN",
}


def normalize_currency(marker: str) -> str:
    """$/USD and NT$/NTD/TWD are one currency, not a mix."""
    key = marker.strip().upper()
    return _CURRENCY_ALIASES.get(key, key)


def currency_of(value) -> str | None:
    """Currency marker in a money string, for mixed-currency checks."""
    if not isinstance(value, str):
        return None
    text = value.strip()
    chinese = re.match(
        r"^(?:新台幣|新臺幣|台幣|臺幣|人民幣|美元|歐元|日圓|日元|"
        r"港幣|英鎊|韓元)", text.lstrip("+-("))
    if chinese:
        return {"新台幣": "TWD", "新臺幣": "TWD", "台幣": "TWD",
                "臺幣": "TWD", "人民幣": "CNY", "美元": "USD",
                "歐元": "EUR", "日圓": "JPY", "日元": "JPY",
                "港幣": "HKD", "英鎊": "GBP",
                "韓元": "KRW"}[chinese.group(0)]
    match = _CURRENCY_PREFIX.match(text.lstrip("+-(")) or \
        _CURRENCY_SUFFIX.search(text)
    return normalize_currency(match.group(0)) if match else None


# Cyrillic/Greek look-alikes that make "Total" invisible to a
# plain regex while looking identical to a human reader.
_HOMOGLYPHS = str.maketrans({
    "А": "A", "В": "B", "С": "C", "Е": "E", "Н": "H", "К": "K",
    "М": "M", "О": "O", "Р": "P", "Т": "T", "Х": "X",
    "а": "a", "с": "c", "е": "e", "о": "o", "р": "p", "х": "x",
    "у": "y", "і": "i", "ј": "j", "ѕ": "s", "т": "t", "к": "k",
    "м": "m", "н": "h", "в": "b", "г": "r", "д": "d", "з": "3",
    "п": "n", "л": "n", "ф": "o",
    "Α": "A", "Β": "B", "Ε": "E", "Η": "H", "Ι": "I", "Κ": "K",
    "Μ": "M", "Ν": "N", "Ο": "O", "Ρ": "P", "Τ": "T", "Χ": "X",
    "ο": "o", "ν": "v", "ρ": "p", "τ": "t", "χ": "x", "υ": "u",
    "η": "n", "μ": "u", "α": "a", "ε": "e", "ι": "i", "κ": "k",
})


def normalize_label(text: str) -> str:
    """NFKC + zero-width strip + homoglyph fold for label matching.

    Full-width Ｔｏｔａｌ, a zero-width space inside Total, or a
    Cyrillic Т all read as "Total" to a person; the checker must
    read them the same way or a wrong total checks clean."""
    folded = unicodedata.normalize("NFKC", text)
    folded = re.sub(
        r"[\u200b-\u200f\u202a-\u202e\u2060-\u2064\ufe00-\ufe0f"
        r"\ufeff\u00ad\u034f\u2066-\u2069]", "", folded)
    folded = folded.translate(_HOMOGLYPHS).replace("ſ", "s")
    if re.fullmatch(r"[Tt]otaI", folded.strip()):
        folded = "Total"
    return folded.strip()


def is_total_label(text) -> bool:
    if not isinstance(text, str):
        return False
    label = normalize_label(text)
    label = label.replace("（", "(").replace("）", ")")
    label = re.sub(r"\s*\[([^\]]+)\]\s*$", r" (\1)", label)
    if TOTAL_LABEL.match(label):
        return True
    stripped = re.sub(r"\.$", "", label)
    if len(stripped) >= 2 and stripped[0] in "【[（(" \
            and stripped[-1] in "】]）)":
        stripped = stripped[1:-1].strip()
    return bool(TOTAL_LABEL.match(stripped))

@dataclass
class Cell:
    row: int
    col: int
    value: object = None          # cached / literal value
    formula: str | None = None    # without leading '='
    is_text: bool = False         # stored as text in the file
    decimal_comma: bool = False   # ';' CSV: 1.200,50 means 1200.50
    is_error: bool = False        # xlsx t="e": a real error value
    hidden_format: bool = False   # number format ;;; hides display
    format_currency: str | None = None  # currency from xlsx numFmt
    is_date_format: bool = False  # xlsx date/time number format
    is_percent_format: bool = False  # xlsx 0.00% number format
    is_array: bool = False        # <f t="array">
    is_data_table: bool = False   # <f t="dataTable">
    merged_bounds: tuple | None = None
    legacy_prefix: bool = False  # CSV +A1/@SUM spelling

    @property
    def ref(self) -> str:
        return coord(self.row, self.col)

    @property
    def number(self) -> float | None:
        return parse_number(self.value, self.decimal_comma)


@dataclass
class Sheet:
    name: str
    cells: dict[tuple[int, int], Cell] = field(default_factory=dict)
    hidden_rows: set[int] = field(default_factory=set)
    hidden_cols: set[int] = field(default_factory=set)
    all_text: bool = False  # CSV: every cell is text by construction
    decimal_comma: bool = False
    hidden: bool = False  # worksheet state hidden/veryHidden
    defined_names: dict = field(default_factory=dict)
    tables: dict = field(default_factory=dict)
    unread_parts: list = field(default_factory=list)
    has_active_filter: bool = False
    filtered_rows: set[int] = field(default_factory=set)
    ragged_rows: list = field(default_factory=list)
    full_calc_on_load: bool = False
    workbook_sheets: set = field(default_factory=set)
    date1904: bool = False  # workbookPr date1904: serials +1462

    def add(self, cell: Cell) -> None:
        self.cells[(cell.row, cell.col)] = cell

    def get(self, row: int, col: int) -> Cell | None:
        return self.cells.get((row, col))

    @property
    def max_row(self) -> int:
        return max((r for r, _ in self.cells), default=0)

    @property
    def max_col(self) -> int:
        return max((c for _, c in self.cells), default=0)


@dataclass
class Finding:
    severity: str   # "error" | "warning"
    code: str
    sheet: str
    cell: str
    message: str

    def as_dict(self) -> dict:
        return {"severity": self.severity, "code": self.code,
                "sheet": self.sheet, "cell": self.cell,
                "message": self.message}


# ---------------------------------------------------------------- loading

# Resource caps: a checker pointed at an untrusted file must not
# be a decompression bomb or an OOM with exit 1. Over-cap input
# is unreadable (exit 2), never silently truncated to "clean".
MAX_INPUT_BYTES = 256 * 1024 * 1024
MAX_UNCOMPRESSED_BYTES = 256 * 1024 * 1024
MAX_CELLS = 2_000_000
MAX_ZIP_ENTRIES = 10_000
MAX_SHEETS = 1024
MAX_DEFINED_NAMES = 100_000
MAX_FORMULA_CHARS = 8192  # Excel's own formula length limit
TIME_BUDGET_SECONDS = 55

_DEADLINE = None


def _check_deadline():
    """55s budget for load + check; over-budget exits 2 via the
    ValueError path in main, never a partial clean."""
    if _DEADLINE is not None and time.monotonic() > _DEADLINE:
        raise ValueError(
            "checking exceeded the 55s time budget; "
            "refusing to report a partial clean")

def _decode_csv(raw: bytes) -> str:
    # Excel "Unicode Text" export is UTF-16 with a BOM; decoding it
    # as Big5/latin-1 yields mojibake with no recognisable totals,
    # i.e. a false "clean" report on a file never actually read.
    for bom, encoding in ((codecs.BOM_UTF32_LE, "utf-32"),
                          (codecs.BOM_UTF32_BE, "utf-32"),
                          (codecs.BOM_UTF16_LE, "utf-16"),
                          (codecs.BOM_UTF16_BE, "utf-16")):
        if raw.startswith(bom):
            return raw.decode(encoding)
    try:
        return raw.decode("utf-8-sig")
    except UnicodeDecodeError:
        pass
    # Legacy East-Asian Excel writes Big5/CP950 (zh-TW), GB18030
    # (zh-CN), Shift_JIS (ja) or EUC-KR (ko). Decoding GB18030
    # bytes as CP950 "succeeds" into mojibake with no recognisable
    # total label -- a false clean. Score every candidate that
    # decodes and keep the most plausible reading.
    def score(text: str) -> float:
        text = text[:200_000]  # sample; scoring is per-character
        labels = sum(text.count(w) for w in (
            "總計", "合計", "小計", "总计", "合计", "小计",
            "합계", "총계", "소계", "Total", "total"))
        cjk = sum(1 for ch in text if "\u2e80" <= ch <= "\ud7ff"
                  or "\uf900" <= ch <= "\ufaff")
        kana_hangul = sum(1 for ch in text
                          if "\u3040" <= ch <= "\u30ff"
                          or "\uac00" <= ch <= "\ud7a3")
        bad = sum(1 for ch in text if ch in "�\ufffd"
                  or unicodedata.category(ch) in ("Co", "Cn"))
        mojibake = sum(text.count(w) for w in ("Ã", "Â", "â€", "æ", "ç"))
        return labels * 100 + cjk + kana_hangul * 2 - bad * 50 \
            - mojibake * 5

    best = None
    for encoding in ("cp950", "gb18030", "shift_jis", "euc_kr",
                     "cp1252"):
        try:
            text = raw.decode(encoding)
        except (UnicodeDecodeError, LookupError):
            continue
        key = score(text)
        if best is None or key > best[0]:
            best = (key, text)
    if best is not None:
        return best[1]
    return raw.decode("latin-1")  # never fails; last resort


def _csv_delimiter(text: str) -> str:
    """Sniff by actually parsing with each candidate delimiter.

    Counting raw characters lets semicolons inside a note column
    hijack a comma file and breaks on quoted fields spanning
    lines; parsing respects quotes. Score: rows sharing the
    modal width (>1), then modal width, then comma-first
    priority on ties."""
    best, best_key = ",", None
    for priority, delim in enumerate((",", "\t", "|", ";")):
        try:
            rows = list(csv.reader(
                io.StringIO(text[:200_000], newline=""),
                delimiter=delim))[:50]
        except csv.Error:
            continue
        widths = [len(row) for row in rows
                  if any(field.strip() for field in row)]
        if not widths:
            continue
        mode = max(set(widths), key=widths.count)
        if mode < 2:
            continue
        hits = widths.count(mode)
        if hits < max(1, len(widths) // 2):
            continue
        key = (hits, mode, -priority)
        if best_key is None or key > best_key:
            best, best_key = delim, key
    return best

def load_csv(path: Path) -> list[Sheet]:
    if path.stat().st_size > MAX_INPUT_BYTES:
        raise ValueError(
            f"file is over the {MAX_INPUT_BYTES // (1024 * 1024)} MiB "
            "input cap; refusing to check a truncated reading")
    raw_bytes = path.read_bytes()
    # A renamed .xlsx/.xls read as text is mojibake that checks
    # "clean" without a single cell being understood. Fail loudly.
    if raw_bytes.startswith(b"PK\x03\x04"):
        raise ValueError("this is a zip-based spreadsheet (.xlsx) "
                         "with a .csv name; rename it to .xlsx")
    if raw_bytes.startswith(b"\xd0\xcf\x11\xe0"):
        raise ValueError("this is a legacy .xls spreadsheet with a "
                         ".csv name; .xls is not supported, save as "
                         ".xlsx or .csv")
    if b"\x00" in raw_bytes and not raw_bytes.startswith(
            (codecs.BOM_UTF16_LE, codecs.BOM_UTF16_BE,
             codecs.BOM_UTF32_LE, codecs.BOM_UTF32_BE)):
        raise ValueError("file contains NUL bytes; it is not a "
                         "text CSV (binary or corrupt export?)")
    text = _decode_csv(raw_bytes)
    # Excel "sep=;" directive line names the delimiter.
    sep_match = re.match(r"\ufeff?\s*sep\s*=\s*(.)\s*\r?\n",
                         text, re.IGNORECASE)
    if sep_match:
        delimiter = sep_match.group(1)
        text = text[sep_match.end():]
    else:
        delimiter = _csv_delimiter(text)
    # Decimal commas also appear in tab/pipe files from European
    # Excel: 1.200,50 with no dot-decimal numbers anywhere.
    decimal_comma = delimiter == ";" or (
        delimiter in ("\t", "|")
        and re.search(r"\d,\d{1,2}(?!\d)", text)
        and not re.search(r"\d\.\d{1,2}(?!\d)", text))
    sheet = Sheet(path.stem, all_text=True,
                  decimal_comma=bool(decimal_comma))
    # A cell holding a JSON blob or long note easily exceeds the csv
    # module's 128 KiB default field limit; that is a legal file,
    # not a reason to refuse the whole check.
    limit = sys.maxsize
    while True:
        try:
            csv.field_size_limit(limit)
            break
        except OverflowError:  # 32-bit / Windows C long
            limit //= 10
    # StringIO, not splitlines: a quoted field may contain
    # newlines or Unicode line separators that must survive.
    reader_kwargs = {}
    if '\\"' in text and '""' not in text:
        reader_kwargs["escapechar"] = "\\"
    rows = csv.reader(io.StringIO(text, newline=""),
                      delimiter=delimiter, strict=True,
                      **reader_kwargs)  # unclosed quotes are corrupt
    widths = []
    for r, row in enumerate(rows, start=1):
        if r % 4096 == 0:
            _check_deadline()
        if len(row) > MAX_CELLS or \
                len(sheet.cells) + len(row) > MAX_CELLS:
            raise ValueError(
                f"more than {MAX_CELLS} cells; over the resource cap")
        widths.append((r, len(row),
                       any(parse_number(f, sheet.decimal_comma)
                           is not None or f.startswith("=")
                           for f in row),
                       bool(row) and row[-1] == ""))
        for c, raw in enumerate(row, start=1):
            if raw == "":
                continue
            stripped = raw.lstrip(" \t")
            if stripped.startswith("="):
                sheet.add(Cell(r, c, formula=stripped[1:]))
            elif re.match(r"\+[A-Za-z$]", stripped) or \
                    re.match(r"@[A-Za-z]", stripped):
                # Legacy Lotus/Excel formula spellings +A1, @SUM.
                sheet.add(Cell(r, c, formula=stripped[1:],
                               legacy_prefix=True))
            else:
                sheet.add(Cell(r, c, value=raw, is_text=True,
                               decimal_comma=sheet.decimal_comma))
    # Ragged rows: a missing/extra field shifts amounts into the
    # wrong column silently. Title rows (first row, one field)
    # and blank rows are exempt.
    multi = [w for _r, w, _n, _t in widths if w >= 2]
    if multi:
        modal = max(set(multi), key=multi.count)
        sheet.ragged_rows = [
            r for r, w, has_number, trailing_empty in widths
            if r > 1 and has_number and w >= 1
            and w != modal
            and not (w == modal + 1 and trailing_empty)]
    return [sheet]


def _xml_fromstring(raw: bytes):
    # DOCTYPE/ENTITY declarations are an entity-expansion
    # vector and never legitimate in OOXML parts.
    if b"<!DOCTYPE" in raw or b"<!ENTITY" in raw or \
            b"<\x00!\x00D\x00O\x00C\x00T\x00Y\x00P\x00E\x00" in raw or \
            b"\x00<\x00!\x00D\x00O\x00C\x00T\x00Y\x00P\x00E" in raw or \
            b"<\x00!\x00E\x00N\x00T\x00I\x00T\x00Y\x00" in raw or \
            b"\x00<\x00!\x00E\x00N\x00T\x00I\x00T\x00Y" in raw:
        raise ValueError(
            "workbook XML contains a DOCTYPE/ENTITY "
            "declaration; refusing to parse it")
    return ElementTree.fromstring(raw)


def _local(tag: str) -> str:
    return tag.rsplit("}", 1)[-1]


def _children(elem, name: str):
    return [e for e in elem if _local(e.tag) == name]


def _find(elem, name: str):
    for e in elem.iter():
        if _local(e.tag) == name:
            return e
    return None



def _scrub_strings(formula: str) -> str:
    """Blank out "..." string literals (with "" escapes).

    Text a formula merely displays -- ="see #REF! /0" -- is not a
    broken reference or a division, and SUM(...) inside a string
    must not be re-evaluated against the cached value.
    """
    return re.sub(r'"(?:[^"]|"")*"', '""', formula)


_REF_TOKEN = re.compile(
    r"(?<![A-Za-z0-9_!.\'])"
    r"(?:\$?([A-Z]{1,3})\$?(\d+)(?::\$?([A-Z]{1,3})\$?(\d+))?"
    r"|\$?([A-Z]{1,3}):\$?([A-Z]{1,3})"
    r"|\$?(\d+):\$?(\d+))(?![A-Za-z0-9_(])",
    re.IGNORECASE)


def _ref_bounds(match) -> tuple[int, int, int, int]:
    """(row_lo, row_hi, col_lo, col_hi) for a _REF_TOKEN match."""
    g = match.groups()
    if g[0]:  # cell or cell:cell
        c1, r1 = col_to_num(g[0]), int(g[1])
        c2 = col_to_num(g[2]) if g[2] else c1
        r2 = int(g[3]) if g[3] else r1
    elif g[4]:  # whole column A:A
        c1, c2 = col_to_num(g[4]), col_to_num(g[5])
        r1, r2 = 1, 1048576
    else:  # whole row 1:1
        r1, r2 = int(g[6]), int(g[7])
        c1, c2 = 1, 16384
    return min(r1, r2), max(r1, r2), min(c1, c2), max(c1, c2)


def _translate_formula(formula: str, d_row: int, d_col: int) -> str:
    """Shift relative references, as Excel does for shared formulas."""
    def shift(match):
        text = match.group(0)
        if ":" in text and not any(ch.isdigit() for ch in text):
            def col_shift(m):
                dollar, letters = m.groups()
                col = col_to_num(letters) if dollar else \
                    col_to_num(letters) + d_col
                return f"{dollar}{num_to_col(col)}" if col >= 1 else "#REF!"
            return re.sub(r"(\$?)([A-Z]{1,3})", col_shift, text,
                          flags=re.IGNORECASE)
        if re.fullmatch(r"\$?\d+:\$?\d+", text):
            def row_shift(m):
                dollar, row = m.groups()
                new = int(row) if dollar else int(row) + d_row
                return f"{dollar}{new}" if new >= 1 else "#REF!"
            return re.sub(r"(\$?)(\d+)", row_shift, text)
        def one(m):
            col_dollar, letters, row_dollar, row = m.groups()
            col = col_to_num(letters)
            if not col_dollar:
                col += d_col
            new_row = int(row) if row_dollar else int(row) + d_row
            if col < 1 or new_row < 1:
                return "#REF!"
            return f"{col_dollar}{num_to_col(col)}{row_dollar}{new_row}"
        return re.sub(r"(\$?)([A-Z]{1,3})(\$?)(\d+)", one, text,
                      flags=re.IGNORECASE)
    scrubbed_parts = re.split(r'("(?:[^"]|"")*")', formula)
    for i, part in enumerate(scrubbed_parts):
        if i % 2 == 0:
            # Qualified refs (Data!A1) shift their relative parts
            # in shared formulas just like unqualified ones.
            part = re.sub(
                r"((?:'(?:[^']|'')+'|[^\s!(),;+\-*/^&=<>%]+)!)"
                r"(\$?[A-Za-z]{1,3}\$?\d+"
                r"(?::\$?[A-Za-z]{1,3}\$?\d+)?)",
                lambda m: m.group(1) + shift(
                    _REF_TOKEN.match(m.group(2))), part)
            scrubbed_parts[i] = _REF_TOKEN.sub(shift, part)
    return "".join(scrubbed_parts)



def _sheet_tables(zf, names, sheet_part):
    """Excel tables on one sheet: name -> (bounds, [column names],
    totals_row_count). Structured references like Table1[Amount]
    in aggregates resolve through this instead of checking clean
    because the argument was not a plain range."""
    tables = {}
    has_filter = False
    rels_part = (sheet_part.rsplit("/", 1)[0] + "/_rels/"
                 + sheet_part.rsplit("/", 1)[1] + ".rels")
    targets = []
    if rels_part in names:
        rel_root = _xml_fromstring(zf.read(rels_part))
        for rel in rel_root:
            target = rel.get("Target", "")
            if "tables/" in target:
                part = target.lstrip("/")
                if not part.startswith("xl/"):
                    part = "xl/" + part.replace("../", "")
                targets.append(part)
    for part in targets:
        if part not in names:
            raise ValueError(
                f"table part {part} is referenced but missing "
                "from the file; the workbook is corrupt")
        root = _xml_fromstring(zf.read(part))
        # A table's own autoFilter hides rows exactly like a
        # worksheet autoFilter; SUBTOTAL excludes them.
        for elem in root.iter():
            if _local(elem.tag) == "autoFilter" and any(
                    _local(c.tag) == "filterColumn"
                    and len(list(c)) > 0 for c in elem):
                has_filter = True
        ref = root.get("ref", "")
        m = _REF_TOKEN.fullmatch(ref)
        if not m:
            raise ValueError(
                f"table part {part} has an unreadable ref "
                f"{ref!r}; the workbook is corrupt")
        columns = []
        cols_elem = _find(root, "tableColumns")
        if cols_elem is not None:
            columns = [c.get("name", "")
                       for c in _children(cols_elem, "tableColumn")]
        _entry = (_ref_bounds(m), columns,
                  int(root.get("totalsRowCount", 0) or 0))
        for key in {root.get("name"), root.get("displayName")}:
            if key:
                if key.casefold() in tables and \
                        tables[key.casefold()] != _entry:
                    raise ValueError(
                        f"duplicate table name {key!r}; "
                        "the workbook is corrupt")
                tables[key.casefold()] = _entry
    return tables, has_filter


def _cf_hides(ranges, row, col, number) -> bool:
    for (r_lo, r_hi, c_lo, c_hi), operator, threshold in ranges:
        if not (r_lo <= row <= r_hi and c_lo <= col <= c_hi):
            continue
        if operator is None or threshold is None:
            return True
        if number is None:
            continue
        if operator in ("between", "notBetween") and \
                isinstance(threshold, tuple):
            inside = threshold[0] <= number <= threshold[1]
            if inside if operator == "between" else not inside:
                return True
            continue
        ops = {"greaterThan": number > threshold,
               "greaterThanOrEqual": number >= threshold,
               "lessThan": number < threshold,
               "lessThanOrEqual": number <= threshold,
               "equal": number == threshold,
               "notEqual": number != threshold}
        if ops.get(operator):
            return True
    return False


def _format_hides(code: str) -> bool:
    """;;; variants and [White] formats hide the displayed value."""
    if not code:
        return False
    sections = code.split(";")
    if re.search(r"\[\s*white\s*\]", code, re.IGNORECASE):
        # [White]0.00 renders white on (usually) white, but
        # [White]0;[Black]-0 shows negatives: only a format
        # whose every section is white/empty hides the value.
        return all(
            re.search(r"\[\s*white\s*\]", sec, re.IGNORECASE)
            or not re.sub(r'"[^"]*"', "", sec).strip(" \t")
            for sec in sections)
    if len(sections) >= 3 and all(
            not re.sub(r'"[^"]*"', "", sec).strip(" \t")
            for sec in sections):
        return True
    return bool(re.fullmatch(r"[;\s]+", code)) and ";" in code


def _format_currency(code: str) -> str | None:
    """Currency named by a number format: "$"#,##0, [$$-409], €."""
    if not code:
        return None
    bracket = re.search(r"\[\$([^\]-]+)(?:-[^\]]*)?\]", code)
    if bracket:
        return normalize_currency("$" + bracket.group(1)
                                  if bracket.group(1) in ("NT", "HK", "US")
                                  else bracket.group(1))
    quoted = re.search(r'"([^"]+)"', code)
    for text in ([quoted.group(1)] if quoted else []) + [code]:
        match = _CURRENCY_PREFIX.match(text.strip()) or \
            _CURRENCY_SUFFIX.search(text.strip())
        if match and re.search(r"[#0]", code):
            return normalize_currency(match.group(0))
        for symbol in ("€", "£", "¥", "￥", "₹", "₩", "$"):
            if symbol in text and re.search(r"[#0]", code):
                return normalize_currency(symbol)
    return None


def _format_is_date(code: str) -> bool:
    if not code:
        return False
    cleaned = re.sub(r'"[^"]*"|\[[^\]]*\]', "", code).lower()
    if re.search(r"yyyy|yy|dd|d/m|m/d|yyyy|mmm", cleaned):
        return True
    return bool(re.search(r"\bh+\s*:\s*m|\bm+\s*:\s*s", cleaned))


def load_xlsx(path: Path) -> list[Sheet]:
    if path.stat().st_size > MAX_INPUT_BYTES:
        raise ValueError(
            f"file is over the {MAX_INPUT_BYTES // (1024 * 1024)} MiB "
            "input cap; refusing to check a truncated reading")
    try:
        # Closed explicitly: on Windows an open zip locks the file
        # and callers cannot delete or replace it afterwards.
        with zipfile.ZipFile(path) as zf:
            return _load_xlsx(zf, path)
    except zipfile.BadZipFile as exc:
        raise ValueError(f"not a valid .xlsx file: {path}") from exc


def _load_xlsx(zf, path: Path) -> list[Sheet]:
    infos = zf.infolist()
    if len(infos) > MAX_ZIP_ENTRIES:
        raise ValueError("workbook has too many parts; over the "
                         "resource cap")
    if sum(i.file_size for i in infos) > MAX_UNCOMPRESSED_BYTES:
        raise ValueError(
            "workbook decompresses past the "
            f"{MAX_UNCOMPRESSED_BYTES // (1024 * 1024)} MiB cap; "
            "refusing a possible zip bomb")
    if len(zf.namelist()) != len(set(zf.namelist())):
        raise ValueError(
            "workbook zip contains duplicate part names; "
            "the file is corrupt")
    names = set(zf.namelist())
    # Parts whose contents this checker does not read. Their mere
    # presence must not check silently clean: pivot caches hold
    # values, macros can compute, dormant external links point
    # elsewhere, drawing text boxes can carry numbers.
    unread = []
    for prefix, label in (
            ("xl/pivotCache/", "pivot cache"),
            ("xl/vbaProject.bin", "VBA macros (never executed)"),
            ("xl/externalLinks/", "external-link part"),
            ("xl/drawings/", "drawing/text-box part"),
            ("xl/charts/", "chart part"),
            ("xl/comments", "comments part"),
            ("xl/pivotTables/", "pivot table part"),
            ("customXml/", "custom XML part"),
            ("xl/embeddings/", "embedded OLE object"),
            ("xl/connections.xml", "external connections part"),
            ("xl/threadedComments/", "threaded comments part"),
            ("xl/slicers/", "slicer part"),
            ("xl/timelines/", "timeline part"),
            ("xl/queryTables/", "query table part"),
            ("xl/persons/", "persons part"),
            ("xl/model/", "data model part"),
            ("xl/macrosheets/", "macro sheet part"),
            ("xl/chartsheets/", "chart sheet part"),
            ("xl/activeX/", "ActiveX part"),
            ("xl/slicerCaches/", "slicer cache part"),
            ("xl/richData/", "rich data part"),
            ("xl/metadata.xml", "metadata part"),
            ("customUI/", "custom UI part"),
            ("xl/webextensions/", "web extension part")):
        if any(n.startswith(prefix) for n in names):
            unread.append(label)

    def _rich_text(elem):
        parts = []
        for child in elem:
            if _local(child.tag) == "rPh":
                continue  # phonetic guide, not the value
            if _local(child.tag) == "t":
                parts.append(child.text or "")
            else:
                parts.append(_rich_text(child))
        return "".join(parts)
    shared: list[str] = []
    if "xl/sharedStrings.xml" in names:
        root = _xml_fromstring(zf.read("xl/sharedStrings.xml"))
        for si in _children(root, "si"):
            shared.append(_rich_text(si))

    # sheet name -> worksheet part, via workbook.xml + rels
    wb = _xml_fromstring(zf.read("xl/workbook.xml"))
    rels = {}
    if "xl/_rels/workbook.xml.rels" in names:
        rel_root = _xml_fromstring(
            zf.read("xl/_rels/workbook.xml.rels"))
        for rel in rel_root:
            rels[rel.get("Id")] = rel.get("Target", "")
    sheets_meta = []
    for sh in wb.iter():
        if _local(sh.tag) != "sheet":
            continue
        rid = next((v for k, v in sh.attrib.items()
                    if _local(k) == "id"), None)
        target = rels.get(rid, "")
        part = target.lstrip("/")
        if not part.startswith("xl/"):
            part = "xl/" + part
        sheets_meta.append((sh.get("name", "Sheet"), part,
                            sh.get("state", "visible")))
    if len(sheets_meta) > MAX_SHEETS:
        raise ValueError(
            f"more than {MAX_SHEETS} worksheets; over the "
            "resource cap")

    # Defined names: a localSheetId name belongs to one sheet and
    # shadows the global name there. Merging them all globally
    # leaks another sheet's broken/external name into this one
    # (false alarm) and can hide this sheet's own (false clean).
    global_names: dict = {}
    local_names: dict[int, dict] = {}
    for dn in wb.iter():
        if _local(dn.tag) == "definedName" and dn.get("name") and dn.text:
            key = dn.get("name").casefold()
            local = dn.get("localSheetId")
            if local is not None and local.lstrip("-").isdigit():
                local_names.setdefault(int(local), {})[key] = \
                    dn.text.strip()
            else:
                global_names[key] = dn.text.strip()
    if len(global_names) + sum(
            len(v) for v in local_names.values()) \
            > MAX_DEFINED_NAMES:
        raise ValueError(
            f"more than {MAX_DEFINED_NAMES} defined names; "
            "over the resource cap")
    # Style semantics: ;;; / [White] formats and white-on-white
    # fonts hide a value that still feeds totals; currency and
    # date formats change what a bare serial number means.
    hidden_format_styles = set()
    style_currency: dict[int, str] = {}
    style_is_date: set[int] = set()
    style_is_percent: set[int] = set()
    dxf_hidden: set[int] = set()
    if "xl/styles.xml" in names:
        styles = _xml_fromstring(zf.read("xl/styles.xml"))
        formats = {}
        for nf in styles.iter():
            if _local(nf.tag) == "numFmt":
                formats[nf.get("numFmtId")] = nf.get("formatCode", "")
        fonts = _find(styles, "fonts")
        white_fonts = set()
        if fonts is not None:
            for i, font in enumerate(_children(fonts, "font")):
                for color in font.iter():
                    if _local(color.tag) == "color":
                        rgb = (color.get("rgb") or "").upper()
                        if rgb.endswith("FFFFFF") and len(rgb) >= 6:
                            white_fonts.add(i)
                        if color.get("indexed") == "9":
                            white_fonts.add(i)
                        if color.get("theme") == "0":
                            try:
                                tint = float(
                                    color.get("tint") or 0)
                            except ValueError:
                                tint = 0.0
                            if tint >= -0.05:
                                white_fonts.add(i)
        fills = _find(styles, "fills")
        dark_fills = set()
        if fills is not None:
            for i, fill in enumerate(_children(fills, "fill")):
                for color in fill.iter():
                    if _local(color.tag) in ("fgColor", "bgColor"):
                        rgb = (color.get("rgb") or "").upper()
                        if len(rgb) == 8 and rgb != "FFFFFFFF":
                            try:
                                r, g, b = (int(rgb[2:4], 16),
                                           int(rgb[4:6], 16),
                                           int(rgb[6:8], 16))
                            except ValueError:
                                continue
                            if r + g + b < 384:  # dark enough for white text
                                dark_fills.add(i)
        date_builtin = set(range(14, 23)) | set(range(27, 37)) | \
            {45, 46, 47, 50, 57}
        currency_builtin = {44: "USD"}  # accounting; symbol varies
        xfs = _find(styles, "cellXfs")
        if xfs is not None:
            for i, xf in enumerate(_children(xfs, "xf")):
                fmt_id = xf.get("numFmtId", "")
                code = formats.get(fmt_id, "")
                if _format_hides(code):
                    hidden_format_styles.add(i)
                font_id = xf.get("fontId", "")
                fill_id = xf.get("fillId", "")
                if font_id.isdigit() and int(font_id) in white_fonts \
                        and not (fill_id.isdigit()
                                 and int(fill_id) in dark_fills):
                    hidden_format_styles.add(i)
                cur = _format_currency(code)
                if cur:
                    style_currency[i] = cur
                elif fmt_id.isdigit() and int(fmt_id) in currency_builtin:
                    pass  # symbol unknown; do not invent a currency
                if (fmt_id.isdigit() and int(fmt_id) in date_builtin) \
                        or _format_is_date(code):
                    style_is_date.add(i)
                if (fmt_id.isdigit() and int(fmt_id) in (9, 10)) \
                        or "%" in re.sub(r'"[^"]*"', "", code):
                    style_is_percent.add(i)
        dxfs = _find(styles, "dxfs")
        if dxfs is not None:
            for i, dxf in enumerate(_children(dxfs, "dxf")):
                # Only a white *font* (or hiding numFmt) hides a
                # value; a white fill or border does not. White
                # on a dark dxf fill is visible, not hidden.
                dxf_dark = False
                for fill in _children(dxf, "fill"):
                    for elem in fill.iter():
                        if _local(elem.tag) in ("fgColor",
                                                "bgColor"):
                            rgb = (elem.get("rgb") or "").upper()
                            if len(rgb) == 8:
                                try:
                                    if sum(int(rgb[j:j + 2], 16)
                                           for j in (2, 4, 6)) < 384:
                                        dxf_dark = True
                                except ValueError:
                                    pass
                for font in _children(dxf, "font"):
                    for elem in font.iter():
                        if _local(elem.tag) == "color" \
                                and not dxf_dark:
                            rgb = (elem.get("rgb") or "").upper()
                            if (rgb.endswith("FFFFFF")
                                    and len(rgb) >= 6) \
                                    or elem.get("indexed") == "9" \
                                    or elem.get("theme") == "0":
                                dxf_hidden.add(i)
                for elem in dxf.iter():
                    if _local(elem.tag) == "numFmt" and _format_hides(
                            elem.get("formatCode", "")):
                        dxf_hidden.add(i)
    full_calc = any(
        _local(elem.tag) == "calcPr"
        and elem.get("fullCalcOnLoad") in ("1", "true")
        for elem in wb.iter())
    date1904 = any(
        _local(elem.tag) == "workbookPr"
        and elem.get("date1904") in ("1", "true")
        for elem in wb.iter())
    sheets = []
    total_cells = 0
    for sheet_index, (name, part, state) in enumerate(sheets_meta):
        _check_deadline()
        if part not in names:
            # A workbook that lists a sheet whose part is missing
            # was not fully read; never report it clean.
            raise ValueError(
                f"worksheet '{name}' is listed in the workbook but "
                f"its part {part} is missing from the file")
        sheet = Sheet(
            name, hidden=state in ("hidden", "veryHidden"),
            defined_names={**global_names,
                           **local_names.get(sheet_index, {})})
        sheet.full_calc_on_load = full_calc
        sheet.date1904 = date1904
        if sheet_index == 0:
            sheet.unread_parts = list(unread)
        sheet.tables, _table_filter = _sheet_tables(
            zf, names, part)
        if _table_filter:
            sheet.has_active_filter = True
        rels_part = (part.rsplit("/", 1)[0] + "/_rels/"
                     + part.rsplit("/", 1)[1] + ".rels")
        if rels_part in names:
            rel_root = _xml_fromstring(zf.read(rels_part))
            if any("hyperlink" in (rel.get("Type") or "")
                   and rel.get("TargetMode") == "External"
                   for rel in rel_root):
                sheet.unread_parts.append(
                    "external hyperlink relationship")
        root = _xml_fromstring(zf.read(part))
        _sheet_rel_ids = set()
        if rels_part in names:
            _sheet_rel_ids = {
                rel.get("Id") for rel in
                _xml_fromstring(zf.read(rels_part))}
        _wb_names_hl = {n.casefold()
                        for n, _p, _st in sheets_meta}
        for elem in root.iter():
            if _local(elem.tag) != "hyperlink":
                continue
            rid = next((v for k, v in elem.attrib.items()
                        if _local(k) == "id"), None)
            location = elem.get("location") or ""
            bad_hl = False
            if rid and rid not in _sheet_rel_ids:
                bad_hl = True
            if location:
                if "#REF" in location.upper() or re.search(
                        r"://|\\\\|\.(?:xlsx|xlsm|xlsb|csv)\b",
                        location, re.I):
                    bad_hl = True
                else:
                    qm = re.match(
                        r"(?:'((?:[^']|'')+)'|([^\s!]+))!",
                        location.lstrip("#"))
                    if qm and (qm.group(1) or qm.group(2)
                               ).replace("''", "'").casefold() \
                            not in _wb_names_hl:
                        bad_hl = True
            if bad_hl and "broken hyperlink" not in \
                    sheet.unread_parts:
                sheet.unread_parts.append("broken hyperlink")
        cols = _find(root, "cols")
        if cols is not None:
            for col in _children(cols, "col"):
                width = col.get("width")
                zero_width = False
                if width is not None:
                    try:
                        zero_width = float(width) == 0.0
                    except ValueError:
                        zero_width = False
                # width="0" without hidden="1" is just as invisible.
                if col.get("hidden") in ("1", "true") or zero_width:
                    lo = max(1, int(col.get("min", 1)))
                    hi = min(16384, int(col.get("max", 1)))
                    for n in range(lo, hi + 1):
                        sheet.hidden_cols.add(n)
        for elem in root.iter():
            if _local(elem.tag) == "autoFilter":
                # Dropdowns alone hide nothing; criteria do. Rows
                # a filter excludes are normally marked hidden,
                # but generated files may carry criteria without
                # the hidden flags, so SUM silently includes them.
                if any(_local(c.tag) == "filterColumn"
                       and len(list(c)) > 0 for c in elem):
                    sheet.has_active_filter = True
        # (bounds, operator, threshold) — a conditional format
        # only hides cells that meet its condition. cellIs
        # rules are evaluated per cell; other rule types are
        # not guessed at.
        cf_hidden_ranges = []
        for elem in root.iter():
            if _local(elem.tag) == "conditionalFormatting":
                for rule in _children(elem, "cfRule"):
                    dxf_id = rule.get("dxfId", "")
                    if not (dxf_id.isdigit()
                            and int(dxf_id) in dxf_hidden):
                        continue
                    if rule.get("type") == "expression":
                        if "conditional-format expression" \
                                not in sheet.unread_parts:
                            sheet.unread_parts.append(
                                "conditional-format expression")
                        continue
                    if rule.get("type") not in (None, "cellIs"):
                        label = ("conditional-format "
                                 + str(rule.get("type")))
                        if label not in sheet.unread_parts:
                            sheet.unread_parts.append(label)
                        continue
                    operator = rule.get("operator")
                    formulas = [f.text for f in _children(rule, "formula")
                                if f.text]
                    threshold = parse_number(formulas[0]) \
                        if formulas else None
                    if operator in ("between", "notBetween") \
                            and len(formulas) >= 2:
                        lo = parse_number(formulas[0])
                        hi = parse_number(formulas[1])
                        if lo is None or hi is None:
                            if "conditional-format threshold" \
                                    not in sheet.unread_parts:
                                sheet.unread_parts.append(
                                    "conditional-format threshold")
                            continue
                        threshold = (lo, hi)
                    elif operator and threshold is None:
                        # Formula threshold ($Z$1, TODAY(), "x"):
                        # cannot tell which cells it hides.
                        if "conditional-format threshold" \
                                not in sheet.unread_parts:
                            sheet.unread_parts.append(
                                "conditional-format threshold")
                        continue
                    for ref in (elem.get("sqref") or "").split():
                        bounds = _range_bounds(ref)
                        if bounds is None:
                            m = _REF_TOKEN.fullmatch(ref)
                            bounds = _ref_bounds(m) if m else None
                        if bounds:
                            cf_hidden_ranges.append(
                                (bounds, operator, threshold))
                        elif "conditional-format range" \
                                not in sheet.unread_parts:
                            sheet.unread_parts.append(
                                "conditional-format range")
        _wb_sheet_names = {n.casefold()
                           for n, _p, _st in sheets_meta}
        sheet.workbook_sheets = _wb_sheet_names
        for elem in root.iter():
            if _local(elem.tag) == "dataValidation":
                for f_elem in (_children(elem, "formula1")
                               + _children(elem, "formula2")
                               + _children(elem, "f")):
                    text = (f_elem.text or "").strip()
                    _tbl = re.match(
                        r"([A-Za-z_\u4e00-\u9fff]"
                        r"[A-Za-z0-9_.\u4e00-\u9fff]*)\[", text)
                    bad = "#REF!" in text.upper() or re.search(
                        r"\b(?:INDIRECT|OFFSET)\s*\(",
                        text, re.IGNORECASE) or (
                        "[" in text and not (
                            _tbl and _tbl.group(1).casefold()
                            in sheet.tables))
                    if not bad and text and not text.startswith('"'):
                        qual = re.match(
                            r"(?:'((?:[^']|'')+)'|"
                            r"([^\s!(),;+\-*/^&=<>%]+))!", text)
                        if qual:
                            qname = (qual.group(1) or qual.group(2)
                                     ).replace("''", "'")
                            bad = qname.casefold() \
                                not in _wb_sheet_names
                        elif re.fullmatch(
                                r"[A-Za-z_\u4e00-\u9fff]"
                                r"[A-Za-z0-9_.\u4e00-\u9fff]*",
                                text):
                            _target = sheet.defined_names.get(
                                text.casefold(), "")
                            bad = (text.casefold() not in
                                   sheet.defined_names
                                   and text.upper()
                                   not in ("TRUE", "FALSE")) or \
                                bool(re.search(
                                    r"\[(?:\d+|[^\]]*\."
                                    r"(?:xlsx|xlsm|xlsb|xls|csv|"
                                    r"xltx|xltm|xlam))\]|#REF!",
                                    _target, re.IGNORECASE))
                    if bad and "data-validation formula" not in \
                            sheet.unread_parts:
                        sheet.unread_parts.append(
                            "data-validation formula")
        merges = []
        for elem in root.iter():
            if _local(elem.tag) == "mergeCell" and elem.get("ref"):
                bounds = _range_bounds(elem.get("ref"))
                if bounds:
                    area = (bounds[1] - bounds[0] + 1) * \
                        (bounds[3] - bounds[2] + 1)
                    if area > MAX_CELLS or len(merges) > MAX_CELLS:
                        raise ValueError(
                            "merged range area is over the "
                            f"{MAX_CELLS}-cell resource cap; "
                            "refusing a partial reading")
                    merges.append(bounds)
        shared_masters: dict[str, tuple[str, int, int]] = {}
        shared_followers: list[tuple[Cell, str]] = []
        array_ranges = []
        data = _find(root, "sheetData")
        if data is None:
            sheets.append(sheet)
            continue
        next_row = 1
        for row_elem in _children(data, "row"):
            row_no = int(row_elem.get("r", next_row))
            next_row = row_no + 1
            if row_elem.get("hidden") in ("1", "true"):
                sheet.hidden_rows.add(row_no)
            else:
                ht = row_elem.get("ht")
                try:
                    if ht is not None and float(ht) == 0.0:
                        sheet.hidden_rows.add(row_no)
                except ValueError:
                    pass
            next_col = 1
            for c_elem in _children(row_elem, "c"):
                ref = c_elem.get("r", "")
                m = CELL_REF.fullmatch(ref)
                if m:
                    col, row = col_to_num(m.group(1)), int(m.group(2))
                else:
                    # Some generators omit r; position is then the
                    # order within the row. Skipping these cells
                    # would report an unread sheet as clean.
                    col, row = next_col, row_no
                next_col = col + 1
                if not (1 <= row <= 1048576 and 1 <= col <= 16384):
                    raise ValueError(
                        f"cell reference {ref or coord(row, col)} is "
                        "outside the Excel grid; the file is corrupt")
                if (row, col) in sheet.cells:
                    raise ValueError(
                        f"duplicate cell {coord(row, col)} in sheet "
                        f"'{name}'; the file is corrupt")
                if len(sheet.cells) > MAX_CELLS:
                    raise ValueError(
                        f"more than {MAX_CELLS} cells; over the "
                        "resource cap")
                cell_type = c_elem.get("t")
                formula_elem = next(iter(_children(c_elem, "f")), None)
                value_elem = next(iter(_children(c_elem, "v")), None)
                formula = formula_elem.text if formula_elem is not None else None
                if formula_elem is not None and not formula and \
                        formula_elem.get("t") != "shared":
                    raise ValueError(
                        f"cell {coord(row, col)} has an empty "
                        "formula element; the file is corrupt")
                shared_si = None
                if formula_elem is not None and \
                        formula_elem.get("t") == "shared":
                    shared_si = formula_elem.get("si", "")
                    if formula:
                        shared_masters[shared_si] = (formula, row, col)
                raw = value_elem.text if value_elem is not None else None
                value: object = None
                is_text = False
                if cell_type == "s" and raw is not None:
                    try:
                        idx = int(raw)
                    except ValueError:
                        raise ValueError(
                            f"cell {coord(row, col)} has a non-integer "
                            "shared-string index; the file is corrupt")
                    if not 0 <= idx < len(shared):
                        raise ValueError(
                            f"cell {coord(row, col)} points at "
                            f"shared string {idx}, which does not "
                            "exist; the file is corrupt")
                    value = shared[idx]
                    is_text = True
                elif cell_type == "inlineStr":
                    is_elem = next(iter(_children(c_elem, "is")), None)
                    value = _rich_text(is_elem) \
                        if is_elem is not None else ""
                    is_text = True
                elif cell_type == "b":
                    if raw not in ("1", "0", "true", "false", None):
                        raise ValueError(
                            f"cell {coord(row, col)} has invalid "
                            f"boolean value {raw!r}; the file is corrupt")
                    value = raw in ("1", "true")  # logical; SUM skips it
                elif cell_type == "e":
                    if raw is None:
                        raise ValueError(
                            f"cell {coord(row, col)} is an error "
                            "cell with no error value; the file "
                            "is corrupt")
                    value = raw  # e.g. #DIV/0!
                elif cell_type == "str":
                    value = raw
                    is_text = True
                elif cell_type == "d" and raw is not None:
                    # ISO date cell: store the Excel serial and
                    # mark it date-formatted, not an error.
                    import datetime
                    try:
                        when = datetime.datetime.fromisoformat(
                            raw.replace("Z", "+00:00"))
                    except ValueError:
                        raise ValueError(
                            f"cell {coord(row, col)} has invalid "
                            f"date value {raw!r}; the file is corrupt")
                    epoch = datetime.datetime(1904, 1, 1) \
                        if date1904 else datetime.datetime(
                            1899, 12, 30)
                    value = (when.replace(tzinfo=None) - epoch
                             ).total_seconds() / 86400.0
                elif raw is not None:
                    if raw.strip().lower() in (
                            "nan", "inf", "-inf", "+inf", "infinity",
                            "-infinity"):
                        raise ValueError(
                            f"cell {coord(row, col)} holds non-finite "
                            f"value {raw!r}; the file is corrupt")
                    value = parse_number(raw)
                    if value is None:
                        raise ValueError(
                            f"cell {coord(row, col)} is a numeric "
                            f"cell holding {raw!r}; the file is "
                            "corrupt")
                if value is None and formula is None and shared_si is None:
                    continue
                style = c_elem.get("s")
                style_idx = int(style) if style is not None \
                    and style.isdigit() else None
                f_type = formula_elem.get("t") \
                    if formula_elem is not None else None
                if f_type == "array" and formula_elem.get("ref"):
                    _ab = _range_bounds(formula_elem.get("ref"))
                    if _ab:
                        array_ranges.append((_ab, row, col))
                if c_elem.get("vm") is not None and \
                        "value metadata" not in sheet.unread_parts:
                    sheet.unread_parts.append("value metadata")
                cell = Cell(
                    row, col, value=value, formula=formula,
                    is_text=is_text,
                    is_error=(cell_type == "e"),
                    hidden_format=(
                        (style_idx is not None
                         and style_idx in hidden_format_styles)
                        or _cf_hides(cf_hidden_ranges, row, col,
                                     parse_number(value)
                                     if not isinstance(value, bool)
                                     else None)),
                    merged_bounds=None,  # assigned sparsely below
                    format_currency=(style_currency.get(style_idx)
                                     if style_idx is not None else None),
                    is_date_format=(cell_type == "d"
                                    or (style_idx is not None
                                        and style_idx
                                        in style_is_date)),
                    is_percent_format=(style_idx is not None
                                       and style_idx
                                       in style_is_percent),
                    is_array=(f_type == "array"),
                    is_data_table=(f_type == "dataTable"))
                sheet.add(cell)
                if shared_si is not None and not formula:
                    # Excel writes the formula once (the master) and
                    # leaves follower cells empty; without translating
                    # it, every follower escapes every formula check.
                    shared_followers.append((cell, shared_si))
        for cell, si in shared_followers:
            master = shared_masters.get(si)
            if master is None:
                # A follower with no master was never read as a
                # formula; checking only its cache is a false
                # clean on a corrupt workbook.
                raise ValueError(
                    f"shared-formula follower {cell.ref} on sheet "
                    f"'{name}' has no master formula; the file "
                    "is corrupt")
            text, m_row, m_col = master
            cell.formula = _translate_formula(
                text, cell.row - m_row, cell.col - m_col)
        # Sparse merge/array assignment: only rows/cols that
        # hold cells are visited, never the merge rectangle.
        if merges:
            _merges_by_row = {}
            _cell_rows = sorted({c.row for c in sheet.cells.values()})
            import bisect as _bisect
            for _b in merges:
                _check_deadline()
                _lo = _bisect.bisect_left(_cell_rows, _b[0])
                _hi = _bisect.bisect_right(_cell_rows, _b[1])
                for _r in _cell_rows[_lo:_hi]:
                    _merges_by_row.setdefault(_r, []).append(_b)
            for _cell in sheet.cells.values():
                for _b in _merges_by_row.get(_cell.row, ()):
                    if _b[2] <= _cell.col <= _b[3]:
                        _cell.merged_bounds = _b
                        break
        for _ab, _ar, _ac in array_ranges:
            for _cell in sheet.cells.values():
                if _ab[0] <= _cell.row <= _ab[1] and \
                        _ab[2] <= _cell.col <= _ab[3] and \
                        (_cell.row, _cell.col) != (_ar, _ac):
                    # Non-anchor array/spill cell: its cache was
                    # never re-evaluated; do not call it clean.
                    _cell.is_array = True
        if sheet.has_active_filter:
            # Rows hidden by filter criteria are filtered out;
            # SUBTOTAL excludes them under every code.
            sheet.filtered_rows = set(sheet.hidden_rows)
        total_cells += len(sheet.cells)
        if total_cells > MAX_CELLS:
            raise ValueError(
                f"more than {MAX_CELLS} cells across the "
                "workbook; over the resource cap")
        sheets.append(sheet)
    if not sheets:
        raise ValueError(f"no worksheets found in {path}")
    if sum(len(sh.cells) for sh in sheets) > MAX_CELLS:
        raise ValueError(
            f"more than {MAX_CELLS} cells across the workbook; "
            "over the resource cap")
    # Table names are workbook-scoped: SUM(Table1[Amount]) on
    # another sheet resolves, not unresolved.
    _all_tables = {}
    for _sh in sheets:
        _all_tables.update(_sh.tables)
    for _sh in sheets:
        _sh.tables = {**_all_tables, **_sh.tables}
    return sheets


def load(path: Path) -> list[Sheet]:
    suffix = path.suffix.lower()
    if suffix == ".csv":
        return load_csv(path)
    if suffix in (".xlsx", ".xlsm"):
        return load_xlsx(path)
    hint = ""
    if suffix in (".tsv", ".txt"):
        # The delimiter is sniffed, so the same bytes check fine
        # under a .csv name; say so instead of a dead end.
        hint = ("; tab-delimited data is read when the file is "
                "named .csv")
    raise ValueError(f"unsupported file type '{suffix}' "
                     f"(use .csv, .xlsx or .xlsm){hint}")


# ---------------------------------------------------------------- checks

def _range_bounds(ref: str):
    """(row_lo, row_hi, col_lo, col_hi) for a range ref, else None.

    Bounds only — never enumerate the rectangle. A stray value in
    XFD1048576 or a SUM over the whole grid makes the rectangle
    ~17 billion cells; checks must iterate cells that exist.
    """
    m = RANGE_REF.fullmatch(ref.strip())
    if not m:
        return None
    c1, r1 = col_to_num(m.group(1)), int(m.group(2))
    c2 = col_to_num(m.group(3)) if m.group(3) else c1
    r2 = int(m.group(4)) if m.group(4) else r1
    return min(r1, r2), max(r1, r2), min(c1, c2), max(c1, c2)


def _aggregate(fn: str, numbers: list[float]) -> float | None:
    if fn == "COUNT":
        return float(len(numbers))
    if not numbers:
        # Excel: SUM/MIN/MAX over no numbers is 0 (a cached 999 is
        # stale), AVERAGE over no numbers is #DIV/0!, not a number.
        return 0.0 if fn in ("SUM", "MIN", "MAX") else None
    if fn == "SUM":
        return sum(numbers)
    if fn == "AVERAGE":
        return sum(numbers) / len(numbers)
    if fn == "MIN":
        return min(numbers)
    if fn == "MAX":
        return max(numbers)
    return None


def _close(a: float, b: float) -> bool:
    return abs(a - b) <= max(0.01, 1e-12 * max(abs(a), abs(b)))


# Argument positions (0-based) whose numeric literal is structure,
# not a magic business number: ROUND(x, 2) places, LEFT(s, 3)
# length, INDEX(range, 2) position, DATE(2024, 1, 1) components,
# VLOOKUP(..., 2, FALSE) column index. Warning on these teaches
# users to ignore the warning that matters.
_STRUCTURAL_ARGS = {
    "ROUND": {1}, "ROUNDUP": {1}, "ROUNDDOWN": {1}, "TRUNC": {1},
    "LEFT": {1}, "RIGHT": {1}, "MID": {1, 2},
    "INDEX": {1, 2}, "DATE": {0, 1, 2}, "TIME": {0, 1, 2},
    "VLOOKUP": {2}, "HLOOKUP": {2},
    "CHAR": {0}, "REPT": {1}, "WORKDAY": {1}, "NETWORKDAYS": set(),
    "XLOOKUP": {4, 5}, "MATCH": {2}, "SUBTOTAL": {0},
}
_FUNC_CALL = re.compile(r"\b([A-Z][A-Z0-9.]*)\s*\(", re.IGNORECASE)
_SHEET_QUALIFIER = re.compile(r"(?:'(?:[^']|'')+'|[^\s!]+)!")


def _blank_structural(formula: str) -> str:
    chars = list(formula)
    for match in _FUNC_CALL.finditer(formula):
        positions = _STRUCTURAL_ARGS.get(match.group(1).upper())
        if not positions:
            continue
        depth = 0
        end = None
        for i in range(match.end() - 1, len(formula)):
            if formula[i] == "(":
                depth += 1
            elif formula[i] == ")":
                depth -= 1
                if depth == 0:
                    end = i
                    break
        if end is None:
            continue
        args_text = formula[match.end():end]
        spans, depth, start = [], 0, 0
        for i, ch in enumerate(args_text):
            if ch == "(":
                depth += 1
            elif ch == ")":
                depth -= 1
            elif ch in ",;" and depth == 0:
                spans.append((start, i))
                start = i + 1
        spans.append((start, len(args_text)))
        for pos, (a, b) in enumerate(spans):
            if pos in positions and re.fullmatch(
                    r"\s*[+-]?(?:\d+(?:\.\d*)?|\.\d+)\s*",
                    args_text[a:b]):
                for i in range(match.end() + a, match.end() + b):
                    chars[i] = " "
    return "".join(chars)


def _magic_numbers(formula: str, decimal_comma: bool = False) -> list[str]:
    """Numeric literals in a formula, ignoring cell refs and strings."""
    if len(formula) > MAX_FORMULA_CHARS:
        return []  # overlong: unresolved warning covers it
    scrubbed = _scrub_strings(formula)
    if decimal_comma:
        # ';' files write =B1*0,9; read the decimal comma as a
        # point or the magic number reported is "9", not "0.9".
        scrubbed = re.sub(r"(\d),(\d)", r"\1.\2", scrubbed)
    # Sheet qualifiers are names, not numbers: 'My Sheet 2024'!A1
    # and Sheet2024!A1 hard-code nothing.
    scrubbed = _SHEET_QUALIFIER.sub("", scrubbed)
    scrubbed = _blank_structural(scrubbed)
    # An exponent is structure too: =A1^2, =A1^0.5.
    scrubbed = re.sub(r"\^\s*[+-]?(?:\d+(?:\.\d*)?|\.\d+)",
                      "^", scrubbed)
    # Unit conversions are structure, not magic business numbers:
    # =B2*100 (decimal to percent), =B2/12 (year to month),
    # =B2/100, =B2*12. Only directly multiplied/divided, so
    # =B2+100 still warns.
    scrubbed = re.sub(
        r"(?<=[*/])\s*(?:1000|365|100|60|24|12|7)(?![\d.])",
        " ", scrubbed)
    scrubbed = re.sub(
        r"(?<![\w.])(?:1000|365|100|60|24|12|7)\s*(?=[*/])",
        " ", scrubbed)
    # A percent literal is a rate written as a rate: =A2*5%.
    scrubbed = re.sub(r"(?<![\w.])(?:\d+(?:\.\d*)?|\.\d+)%",
                      " ", scrubbed)
    # Protect scientific notation (1e3) before cell refs are removed,
    # or the "E3" half is mistaken for a reference and 1e3 vanishes.
    protected: list[str] = []

    def keep(match):
        protected.append(match.group(0))
        return f"\x00{len(protected) - 1}\x00"

    scrubbed = re.sub(r"(?<![\w.])(?:\d+(?:\.\d*)?|\.\d+)[eE][+-]?\d+",
                      keep, scrubbed)
    scrubbed = CELL_REF.sub("", scrubbed)
    scrubbed = re.sub(r"[A-Za-z_][A-Za-z0-9_.]*", "", scrubbed)
    found = re.findall(r"(?<![\w.])(?:\d+(?:\.\d*)?|\.\d+)", scrubbed)
    found += protected
    return [n for n in found if float(n) not in (0.0, 1.0)]

_AGG_CALL = re.compile(
    r"\b(SUMIFS|SUMIF|COUNTIFS|COUNTIF|AVERAGEIFS|AVERAGEIF|"
    r"MINIFS|MAXIFS|SUMPRODUCT|SUBTOTAL|SUM|AVERAGE|COUNT|MIN|MAX|"
    r"PRODUCT)\s*\(", re.IGNORECASE)
_ARG_REF = re.compile(
    r"^(?:('(?:[^']|'')+'|[^\s!]+)!)?"
    r"(\$?[A-Z]{1,3}\$?\d+(?:\s*:\s*\$?[A-Z]{1,3}\$?\d+)?"
    r"|\$?[A-Z]{1,3}\s*:\s*\$?[A-Z]{1,3}|\$?\d+\s*:\s*\$?\d+)$",
    re.IGNORECASE)


def _aggregate_calls(formula: str):
    """Yield (fn, args_text, start, end) for aggregate calls.

    String literals are blanked first, so ="SUM(A1:A9)" is text,
    not a call. Parentheses are matched, so nested calls in an
    argument do not truncate the argument list.
    """
    if len(formula) > MAX_FORMULA_CHARS:
        return
    scrubbed = _scrub_strings(formula)
    for match in _AGG_CALL.finditer(scrubbed):
        depth = 0
        for i in range(match.end() - 1, len(scrubbed)):
            if scrubbed[i] == "(":
                depth += 1
            elif scrubbed[i] == ")":
                depth -= 1
                if depth == 0:
                    yield (match.group(1).upper(),
                           scrubbed[match.end():i],
                           match.start(), i + 1)
                    break


def _split_args(args_text: str) -> list[str]:
    args, depth, current = [], 0, ""
    for ch in args_text:
        if ch == "(":
            depth += 1
        elif ch == ")":
            depth -= 1
        if ch in ",;" and depth == 0:
            args.append(current)
            current = ""
        else:
            current += ch
    if current.strip():
        args.append(current)
    return [a.strip() for a in args]


def _arg_bounds(arg: str, sheet=None, _seen=()):
    """Bounds for one aggregate argument, or None if not resolvable
    to a same-sheet range (cross-sheet and computed arguments are
    not re-evaluated rather than guessed at). A qualifier naming
    this very sheet (SUM(Data!A1:A2) on Data) is same-sheet, and
    defined names / table columns resolve to their ranges."""
    sheet_name = sheet.name if sheet is not None else ""
    arg = arg.strip()
    while arg.startswith("(") and arg.endswith(")"):
        arg = arg[1:-1].strip()
    match = _ARG_REF.match(arg)
    if match:
        qualifier = match.group(1)
        if qualifier:
            name = qualifier[1:-1].replace("''", "'") \
                if qualifier.startswith("'") else qualifier
            if name.casefold() != sheet_name.casefold():
                return None
        ref = _REF_TOKEN.fullmatch(
            re.sub(r"\s+", "", match.group(2)))
        return _ref_bounds(ref) if ref else None
    if sheet is None:
        return None
    # Defined name: SUM(Sales) where Sales = Data!$A$1:$A$2.
    target = sheet.defined_names.get(arg.casefold())
    if target:
        if len(_seen) > 64:
            return None
        if arg.casefold() in _seen:
            return None  # name chain cycle: LoopA -> LoopB -> LoopA
        return _arg_bounds(
            target, sheet, _seen + (arg.casefold(),))
    # Structured reference: SUM(Table1[Amount]) / Table1[[#Data],[Amount]]
    table_match = re.fullmatch(
        r"([A-Za-z_][A-Za-z0-9_.]*)\[(.+)\]", arg)
    if table_match:
        table = sheet.tables.get(table_match.group(1).casefold())
        if table:
            (r_lo, r_hi, c_lo, c_hi), columns, totals = table
            inner = table_match.group(2).strip()
            names = [c.casefold() for c in columns]

            def column_bounds(column, first, last):
                if column.casefold() in names:
                    col = c_lo + names.index(column.casefold())
                    return (first, last, col, col)
                return None

            if inner == "#All":
                return (r_lo, r_hi, c_lo, c_hi)
            if inner == "#Data":
                return (r_lo + 1, r_hi - totals, c_lo, c_hi)
            if inner == "#Headers":
                return (r_lo, r_lo, c_lo, c_hi)
            if inner == "#Totals":
                return (r_hi - totals + 1, r_hi, c_lo, c_hi) \
                    if totals else None
            spec = re.fullmatch(
                r"\[(#Data|#Headers|#Totals|#All)\],\[([^\]]+)\]",
                inner)
            if spec:
                kind, column = spec.group(1), spec.group(2).strip()
                spans = {"#Data": (r_lo + 1, r_hi - totals),
                         "#Headers": (r_lo, r_lo),
                         "#Totals": (r_hi - totals + 1, r_hi),
                         "#All": (r_lo, r_hi)}
                first, last = spans[kind]
                return column_bounds(column, first, last)
            if inner.startswith("@"):
                # This-row reference: row unknown at this layer;
                # the evaluator resolves it with the cell row.
                return None
            column = inner.strip("[]")
            return column_bounds(column, r_lo + 1, r_hi - totals)
    return None


def _blank_iferror(formula: str) -> str:
    """Blank the first argument of IFERROR/IFNA: an error the
    formula explicitly handles (=IFERROR(A1/0, 0)) is not a fault.
    Errors outside the wrapper still count."""
    chars = list(formula)
    for match in re.finditer(r"\bIFERROR\s*\(", formula,
                             re.IGNORECASE):
        depth = 0
        for i in range(match.end() - 1, len(formula)):
            if formula[i] == "(":
                depth += 1
            elif formula[i] == ")":
                depth -= 1
                if depth == 0:
                    break
            elif depth == 1 and formula[i] in ",;":
                # Blank the handled argument, but never downgrade
                # a broken reference, an external link or a
                # defined name (which may itself be broken):
                # IFERROR(#REF!,0) is still a broken reference,
                # while IFERROR(A1/0,0) stays clean.
                arg = formula[match.end():i]
                keep = [False] * len(arg)
                for km in re.finditer(
                        r"#REF!|\[(?:\d+|[^\]]*\."
                        r"(?:xlsx|xlsm|xlsb|xls|csv|xltx|xltm|xlam))\]"
                        r"\s*'?[^'!]*'?!|"
                        r"\$?[A-Za-z]{1,3}\$?\d+|"
                        r"[A-Za-z_\u4e00-\u9fff]"
                        r"[A-Za-z0-9_.\u4e00-\u9fff]*",
                        arg, re.IGNORECASE):
                    # Identifiers, cell refs and function names
                    # survive: circular/volatile/external/
                    # indirect/defined-name faults are not
                    # downgraded by the wrapper. Numbers and
                    # operators are blanked, so a handled
                    # division by literal zero stays clean.
                    for j in range(km.start(), km.end()):
                        keep[j] = True
                for j, ch in enumerate(arg):
                    if ch in "()":
                        keep[j] = True
                for j in range(match.end(), i):
                    if not keep[j - match.end()]:
                        chars[j] = " "
                break
    # IFNA handles only #N/A; a #DIV/0! inside it still errors.
    result = "".join(chars)
    for match in re.finditer(r"\bIFNA\s*\(", result, re.IGNORECASE):
        depth = 0
        for i in range(match.end() - 1, len(result)):
            if result[i] == "(":
                depth += 1
            elif result[i] == ")":
                depth -= 1
                if depth == 0:
                    break
            elif depth == 1 and result[i] in ",;":
                head = result[match.end():i].replace("#N/A", "    ")
                result = result[:match.end()] + head + result[i:]
                break
    return result



# ------------------------------------------------------- re-evaluation
# A small, safe evaluator for the formula shapes whose cached
# value can be verified from same-sheet cells: arithmetic
# (=A1-B1, =A1*B1, =A1), plain aggregates, PRODUCT, SUMPRODUCT,
# the *IF/*IFS family, IF/IFERROR, VLOOKUP/HLOOKUP/INDEX/MATCH
# and a few scalar functions. Anything it cannot resolve raises
# _Unknown and the caller must not call the cell clean on that
# basis alone (see unresolved-reference for the loud cases).

class _Unknown(Exception):
    pass


class _KnownError(Exception):
    """The formula provably evaluates to an error value.

    kind distinguishes #N/A (IFNA catches only that) from
    every other error (IFNA must propagate it)."""

    def __init__(self, message="", kind="error"):
        super().__init__(message)
        self.kind = kind


_TOKEN_RE = re.compile(r"""
    (?P<space>\s+)
  | (?P<string>"(?:[^"]|"")*")
  | (?P<table>[A-Za-z_][A-Za-z0-9_.]*\[(?:[^\[\]]|\[[^\]]*\])*\])
  | (?P<qualified>(?:'(?:[^']|'')+'|[^\s!(),;+\-*/^&=<>%]+)!
      \$?[A-Za-z]{1,3}\$?\d+(?::\$?[A-Za-z]{1,3}\$?\d+)?)
  | (?P<range>\$?[A-Za-z]{1,3}\$?\d+\s*:\s*\$?[A-Za-z]{1,3}\$?\d+
      |\$?[A-Za-z]{1,3}\s*:\s*\$?[A-Za-z]{1,3}
      |\$?\d+\s*:\s*\$?\d+)
  | (?P<number>(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?)
  | (?P<ref>\$?[A-Za-z]{1,3}\$?\d+)
  | (?P<name>_xlfn\.[A-Za-z][A-Za-z0-9_.]*|[A-Za-z_\\][A-Za-z0-9_.]*)
  | (?P<op><=|>=|<>|[-+*/^&=<>%(),;:])
""", re.VERBOSE)


def _tokenize(formula: str):
    tokens, pos = [], 0
    while pos < len(formula):
        match = _TOKEN_RE.match(formula, pos)
        if not match:
            raise _Unknown(formula[pos:pos + 10])
        pos = match.end()
        kind = match.lastgroup
        if kind != "space":
            tokens.append((kind, match.group()))
    tokens.append(("end", ""))
    return tokens


class _Parser:
    def __init__(self, formula: str):
        self.tokens = _tokenize(formula)
        self.pos = 0

    def peek(self):
        return self.tokens[self.pos]

    def next(self):
        token = self.tokens[self.pos]
        self.pos += 1
        return token

    def expect_op(self, op):
        if self.next() != ("op", op):
            raise _Unknown(op)

    def parse(self):
        node = self.comparison()
        if self.peek()[0] != "end":
            raise _Unknown("trailing")
        return node

    def comparison(self):
        node = self.concat()
        while self.peek()[0] == "op" and self.peek()[1] in (
                "=", "<>", "<", ">", "<=", ">="):
            op = self.next()[1]
            node = ("bin", op, node, self.concat())
        return node

    def concat(self):
        node = self.additive()
        while self.peek() == ("op", "&"):
            self.next()
            node = ("bin", "&", node, self.additive())
        return node

    def additive(self):
        node = self.multiplicative()
        while self.peek()[0] == "op" and self.peek()[1] in "+-":
            op = self.next()[1]
            node = ("bin", op, node, self.multiplicative())
        return node

    def multiplicative(self):
        node = self.power()
        while self.peek()[0] == "op" and self.peek()[1] in "*/":
            op = self.next()[1]
            node = ("bin", op, node, self.power())
        return node

    def power(self):
        node = self.unary()
        while self.peek() == ("op", "^"):
            self.next()
            node = ("bin", "^", node, self.unary())
        return node

    def unary(self):
        if self.peek()[0] == "op" and self.peek()[1] in "+-":
            op = self.next()[1]
            return ("un", op, self.unary())
        node = self.primary()
        while self.peek() == ("op", "%"):
            self.next()
            node = ("pct", node)
        return node

    def primary(self):
        kind, text = self.next()
        if kind == "number":
            return ("num", float(text))
        if kind == "string":
            return ("str", text[1:-1].replace('""', '"'))
        if kind in ("ref", "range"):
            if kind == "ref" and self.peek() == ("op", "("):
                self.pos -= 1
                kind, text = "name", text
            else:
                return ("ref", text.replace(" ", ""), None)
        if kind == "qualified":
            qualifier, _, ref = text.rpartition("!")
            return ("ref", ref, qualifier)
        if kind == "table":
            return ("table", text)
        if kind == "name":
            if self.peek() == ("op", "("):
                self.next()
                args = []
                if self.peek() != ("op", ")"):
                    while True:
                        if self.peek()[0] == "op" and \
                                self.peek()[1] in ",;)":
                            args.append(("empty",))
                        else:
                            args.append(self.comparison())
                        if self.peek()[0] == "op" and \
                                self.peek()[1] in ",;":
                            self.next()
                            continue
                        break
                self.expect_op(")")
                fn = text.upper()
                if fn.startswith("_XLFN."):
                    fn = fn[6:]
                return ("call", fn, args)
            if text.upper() in ("TRUE", "FALSE"):
                return ("bool", text.upper() == "TRUE")
            return ("name", text)
        if (kind, text) == ("op", "("):
            node = self.comparison()
            self.expect_op(")")
            return node
        raise _Unknown(text)


def _parse_formula(formula: str):
    return _Parser(formula).parse()


class _Range:
    __slots__ = ("bounds",)

    def __init__(self, bounds):
        self.bounds = bounds


class _Evaluator:
    def __init__(self, sheet, ordered, by_col, by_row, depth=0):
        self.sheet = sheet
        self.ordered = ordered
        self.by_col = by_col
        self.by_row = by_row
        self.depth = depth

    # -- cell access -------------------------------------------------
    def cell_scalar(self, cell):
        if cell is None:
            return 0.0
        if cell.is_error:
            raise _KnownError("error value propagates")
        if cell.formula and cell.value is None:
            raise _Unknown("uncached formula input")
        if isinstance(cell.value, bool):
            return cell.value
        if cell.number is not None:
            return cell.number
        if isinstance(cell.value, str):
            return cell.value
        return 0.0

    def range_cells(self, bounds):
        r_lo, r_hi, c_lo, c_hi = bounds
        if c_lo == c_hi:
            candidates = self.by_col.get(c_lo, ())
        elif r_lo == r_hi:
            candidates = self.by_row.get(r_lo, ())
        elif c_hi - c_lo < 64:
            candidates = [c for col in range(c_lo, c_hi + 1)
                          for c in self.by_col.get(col, ())]
        else:
            candidates = self.ordered
        return [c for c in candidates
                if r_lo <= c.row <= r_hi and c_lo <= c.col <= c_hi]

    def range_numbers(self, bounds, skip_hidden=False,
                      skip_subtotal=False):
        numbers = []
        for cell in self.range_cells(bounds):
            # SUBTOTAL(101-111) ignores hidden rows only;
            # hidden columns still count in Excel.
            if skip_hidden and cell.row in self.sheet.hidden_rows:
                continue
            if skip_subtotal and cell.row in \
                    self.sheet.filtered_rows:
                # Filtered-out and manually hidden rows carry
                # the same hidden flag; SUBTOTAL treats them
                # differently, so do not guess.
                raise _Unknown(
                    "filtered/manual hidden rows indistinguishable")
            if skip_subtotal and cell.formula and (
                    re.match(
                        r"\s*\+?\(?\s*(?:_xlfn\.)?SUBTOTAL\s*\(",
                        cell.formula, re.IGNORECASE)
                    or re.fullmatch(
                        r"\s*\+?\(?\s*([A-Za-z_][A-Za-z0-9_.]*)"
                        r"\s*\)?\s*", cell.formula)
                    and re.match(
                        r"\s*\+?\(?\s*(?:_xlfn\.)?SUBTOTAL\s*\(",
                        self.sheet.defined_names.get(
                            re.fullmatch(
                                r"\s*\+?\(?\s*"
                                r"([A-Za-z_][A-Za-z0-9_.]*)"
                                r"\s*\)?\s*",
                                cell.formula).group(1).casefold(),
                            ""), re.IGNORECASE)):
                continue  # Excel SUBTOTAL ignores nested SUBTOTALs
            if cell.is_error:
                raise _KnownError("error value in aggregate range")
            if cell.formula and cell.value is None:
                raise _Unknown("uncached formula input")
            if cell.number is not None and (not cell.is_text
                                            or self.sheet.all_text) \
                    and not isinstance(cell.value, bool):
                numbers.append(cell.number)
        return numbers

    def range_grid(self, bounds):
        r_lo, r_hi, c_lo, c_hi = bounds
        if (r_hi - r_lo + 1) * (c_hi - c_lo + 1) > 1_000_000:
            raise _Unknown("range too large to re-evaluate")
        return [[self.sheet.cells.get((r, c))
                 for c in range(c_lo, c_hi + 1)]
                for r in range(r_lo, r_hi + 1)]

    # -- coercion ----------------------------------------------------
    def scalar(self, value):
        if isinstance(value, _Range):
            r_lo, r_hi, c_lo, c_hi = value.bounds
            if r_lo == r_hi and c_lo == c_hi:
                return self.cell_scalar(
                    self.sheet.cells.get((r_lo, c_lo)))
            raise _Unknown("range in scalar context")
        if value is None:
            return 0.0
        return value

    def number(self, value):
        value = self.scalar(value)
        if isinstance(value, bool):
            return 1.0 if value else 0.0
        if isinstance(value, (int, float)):
            return float(value)
        if isinstance(value, str):
            parsed = parse_number(value, self.sheet.decimal_comma)
            if parsed is not None:
                return parsed
            # SUM("2024-01-01") coerces the date string to its
            # Excel serial; swallowing it hides a stale cache.
            date_match = re.fullmatch(
                r"(\d{4})-(\d{1,2})-(\d{1,2})", value.strip())
            if date_match:
                import datetime
                try:
                    when = datetime.date(
                        *(int(g) for g in date_match.groups()))
                except ValueError:
                    raise _KnownError("invalid date literal")
                epoch = datetime.date(1904, 1, 1) \
                    if self.sheet.date1904 \
                    else datetime.date(1899, 12, 30)
                return float((when - epoch).days)
            if value.strip().upper() in ("TRUE", "FALSE"):
                return 1.0 if value.strip().upper() == "TRUE" else 0.0
            raise _Unknown("text in arithmetic")
        raise _Unknown("not a number")

    def boolean(self, value):
        value = self.scalar(value)
        if isinstance(value, bool):
            return value
        if isinstance(value, (int, float)):
            return value != 0
        if isinstance(value, str) and value.upper() in ("TRUE", "FALSE"):
            return value.upper() == "TRUE"
        raise _Unknown("not a boolean")

    # -- main dispatch ------------------------------------------------
    def eval(self, node):
        kind = node[0]
        if kind in ("num", "str", "bool"):
            return node[1]
        if kind == "empty":
            return None
        if kind == "pct":
            return self.number(self.eval(node[1])) / 100.0
        if kind == "un":
            value = self.number(self.eval(node[2]))
            return -value if node[1] == "-" else value
        if kind == "ref":
            qualifier = node[2]
            if qualifier:
                name = qualifier[1:-1].replace("''", "'") \
                    if qualifier.startswith("'") else qualifier
                if name.casefold() != self.sheet.name.casefold():
                    raise _Unknown("cross-sheet reference")
            bounds = _arg_bounds(node[1], self.sheet)
            if bounds is None:
                raise _Unknown("unresolvable reference")
            return _Range(bounds)
        if kind == "table":
            bounds = _arg_bounds(node[1], self.sheet)
            if bounds is None:
                raise _Unknown("unresolvable table reference")
            return _Range(bounds)
        if kind == "name":
            target = self.sheet.defined_names.get(node[1].casefold())
            if target is None or self.depth > 5:
                raise _Unknown("undefined name")
            bounds = _arg_bounds(target, self.sheet)
            if bounds is not None:
                return _Range(bounds)
            sub = _Evaluator(self.sheet, self.ordered, self.by_col,
                             self.by_row, self.depth + 1)
            return sub.eval(_parse_formula(target.lstrip("=")))
        if kind == "bin":
            return self.binary(node[1], node[2], node[3])
        if kind == "call":
            return self.call(node[1], node[2])
        raise _Unknown(kind)

    def binary(self, op, left_node, right_node):
        if op == "&":
            def text_of(node):
                value = self.scalar(self.eval(node))
                if isinstance(value, bool):
                    return "TRUE" if value else "FALSE"
                if isinstance(value, float):
                    return f"{value:g}"
                return str(value)
            return text_of(left_node) + text_of(right_node)
        if op in ("=", "<>", "<", ">", "<=", ">="):
            left = self.scalar(self.eval(left_node))
            right = self.scalar(self.eval(right_node))
            return _compare(op, left, right)
        left = self.number(self.eval(left_node))
        right = self.number(self.eval(right_node))
        if op == "+":
            return left + right
        if op == "-":
            return left - right
        if op == "*":
            return left * right
        if op == "/":
            if right == 0:
                raise _KnownError("division by zero")
            return left / right
        if op == "^":
            try:
                result = left ** right
            except (OverflowError, ZeroDivisionError):
                raise _KnownError("power error")
            if isinstance(result, complex) or not math.isfinite(result):
                raise _KnownError("power error")
            return result
        raise _Unknown(op)

    # -- functions -----------------------------------------------------
    def aggregate_numbers(self, args, skip_hidden=False,
                          skip_subtotal=False):
        numbers = []
        for arg in args:
            value = self.eval(arg)
            if isinstance(value, _Range):
                numbers.extend(self.range_numbers(
                    value.bounds, skip_hidden=skip_hidden,
                    skip_subtotal=skip_subtotal))
            elif value is not None:
                numbers.append(self.number(value))
        return numbers

    def criteria_pairs(self, args, first_is_value_range):
        """(value_cells, [(criteria_cells, criteria), ...]) for *IFS."""
        if first_is_value_range:
            value_node, rest = args[0], args[1:]
        else:
            value_node, rest = None, args
        if len(rest) % 2 or not rest:
            raise _Unknown("criteria arity")
        pairs = []
        for i in range(0, len(rest), 2):
            crit_range = self.eval(rest[i])
            if not isinstance(crit_range, _Range):
                raise _Unknown("criteria range")
            criteria = self.scalar(self.eval(rest[i + 1]))
            pairs.append((crit_range.bounds, criteria))
        value_bounds = None
        if value_node is not None:
            value = self.eval(value_node)
            if not isinstance(value, _Range):
                raise _Unknown("value range")
            value_bounds = value.bounds
        return value_bounds, pairs

    def matching_values(self, value_bounds, pairs):
        """Numeric values (or count markers) where all criteria hit."""
        # Whole-column ranges: iterate cells that exist instead
        # of materialising a million-row grid.
        if any((b[1] - b[0] + 1) * (b[3] - b[2] + 1) > 1_000_000
               for b, _ in pairs):
            offsets = set()
            for bounds, _ in pairs:
                for cell in self.range_cells(bounds):
                    offsets.add((cell.row - bounds[0],
                                 cell.col - bounds[2]))
            if value_bounds is not None:
                for cell in self.range_cells(value_bounds):
                    offsets.add((cell.row - value_bounds[0],
                                 cell.col - value_bounds[2]))
            out = []
            for dr, dc in sorted(offsets):
                if all(_criteria_match(
                        self.sheet.cells.get((b[0] + dr, b[2] + dc)),
                        criteria) for b, criteria in pairs):
                    if value_bounds is None:
                        out.append(1.0)
                    else:
                        cell = self.sheet.cells.get(
                            (value_bounds[0] + dr,
                             value_bounds[2] + dc))
                        if cell is not None and cell.formula \
                                and cell.value is None:
                            raise _Unknown("uncached formula input")
                        out.append(cell.number if cell is not None
                                   and cell.number is not None
                                   and (not cell.is_text
                                        or self.sheet.all_text)
                                   else None)
            return out
        grids = [self.range_grid(bounds) for bounds, _ in pairs]
        rows = len(grids[0])
        cols = len(grids[0][0]) if rows else 0
        for grid in grids:
            if len(grid) != rows or (grid and len(grid[0]) != cols):
                raise _KnownError("criteria ranges differ in size")
        value_grid = None
        if value_bounds is not None:
            value_grid = self.range_grid(value_bounds)
            if len(value_grid) != rows or \
                    (value_grid and len(value_grid[0]) != cols):
                # SUMIF allows a differently-sized sum range anchored
                # at its top-left; only honour the same-size shape
                # plus the single-column/row broadcast Excel does.
                raise _KnownError("value range differs in size")
        out = []
        for r in range(rows):
            for c in range(cols):
                if all(_criteria_match(grid[r][c], criteria)
                       for grid, (_, criteria) in zip(grids, pairs)):
                    if value_grid is None:
                        out.append(1.0)
                    else:
                        cell = value_grid[r][c]
                        if cell is not None and cell.formula \
                                and cell.value is None:
                            raise _Unknown("uncached formula input")
                        if cell is not None and cell.number is not None \
                                and (not cell.is_text
                                     or self.sheet.all_text):
                            out.append(cell.number)
                        else:
                            out.append(None)
        return out

    def call(self, fn, args):
        if fn == "NA":
            raise _KnownError("#N/A", kind="na")
        if fn == "IF":
            if len(args) not in (2, 3):
                raise _Unknown("IF arity")
            if self.boolean(self.eval(args[0])):
                return self.scalar(self.eval(args[1]))
            if len(args) == 3:
                return self.scalar(self.eval(args[2]))
            return False
        if fn in ("IFERROR", "IFNA"):
            if len(args) != 2:
                raise _Unknown("IFERROR arity")
            try:
                return self.scalar(self.eval(args[0]))
            except _KnownError as exc:
                if fn == "IFNA" and exc.kind != "na":
                    raise
                return self.scalar(self.eval(args[1]))
        if fn in ("SUM", "AVERAGE", "COUNT", "MIN", "MAX", "PRODUCT",
                  "COUNTA"):
            if fn == "COUNTA":
                count = 0
                for arg in args:
                    value = self.eval(arg)
                    if isinstance(value, _Range):
                        count += sum(
                            1 for cell in self.range_cells(value.bounds)
                            if cell.value is not None or cell.formula)
                    elif value is not None:
                        count += 1
                return float(count)
            numbers = self.aggregate_numbers(args)
            if fn == "PRODUCT":
                if not numbers:
                    return 0.0
                result = 1.0
                for n in numbers:
                    result *= n
                return result
            result = _aggregate(fn, numbers)
            if result is None:
                raise _KnownError("average of no numbers")
            return result
        if fn == "SUMPRODUCT":
            grids = []
            for arg in args:
                value = self.eval(arg)
                if not isinstance(value, _Range):
                    raise _Unknown("SUMPRODUCT argument")
                grids.append(self.range_grid(value.bounds))
            if not grids:
                raise _Unknown("SUMPRODUCT arity")
            rows, cols = len(grids[0]), len(grids[0][0]) if grids[0] else 0
            total = 0.0
            for r in range(rows):
                for c in range(cols):
                    product = 1.0
                    for grid in grids:
                        if len(grid) != rows or len(grid[r]) != cols:
                            raise _Unknown("SUMPRODUCT size mismatch")
                        cell = grid[r][c]
                        if cell is not None and cell.formula \
                                and cell.value is None:
                            raise _Unknown("uncached formula input")
                        product *= cell.number if cell is not None \
                            and cell.number is not None \
                            and (not cell.is_text
                                 or self.sheet.all_text) else 0.0
                    total += product
            return total
        if fn in ("SUMIF", "COUNTIF", "AVERAGEIF"):
            if fn == "COUNTIF":
                if len(args) != 2:
                    raise _Unknown("COUNTIF arity")
                value_bounds, pairs = self.criteria_pairs(args, False)
                return float(len(self.matching_values(None, pairs)))
            if len(args) not in (2, 3):
                raise _Unknown("SUMIF arity")
            crit = self.eval(args[0])
            if not isinstance(crit, _Range):
                raise _Unknown("SUMIF range")
            criteria = self.scalar(self.eval(args[1]))
            value_bounds = crit.bounds
            if len(args) == 3:
                value = self.eval(args[2])
                if not isinstance(value, _Range):
                    raise _Unknown("SUMIF sum range")
                # Excel anchors the sum range at its top-left and
                # takes the criteria range's shape from there.
                r_lo, _, c_lo, _ = value.bounds
                cr_lo, cr_hi, cc_lo, cc_hi = crit.bounds
                value_bounds = (r_lo, r_lo + (cr_hi - cr_lo),
                                c_lo, c_lo + (cc_hi - cc_lo))
            values = [v for v in self.matching_values(
                value_bounds, [(crit.bounds, criteria)])
                if v is not None]
            if fn == "SUMIF":
                return sum(values)
            if not values:
                raise _KnownError("average of no matching numbers")
            return sum(values) / len(values)
        if fn in ("SUMIFS", "COUNTIFS", "AVERAGEIFS", "MINIFS",
                  "MAXIFS"):
            if fn == "COUNTIFS":
                _, pairs = self.criteria_pairs(args, False)
                return float(len(self.matching_values(None, pairs)))
            value_bounds, pairs = self.criteria_pairs(args, True)
            values = [v for v in self.matching_values(value_bounds,
                                                      pairs)
                      if v is not None]
            if fn == "SUMIFS":
                return sum(values)
            if fn == "AVERAGEIFS":
                if not values:
                    raise _KnownError("average of no matching numbers")
                return sum(values) / len(values)
            if not values:
                return 0.0
            return min(values) if fn == "MINIFS" else max(values)
        if fn in ("VLOOKUP", "HLOOKUP"):
            if len(args) not in (3, 4):
                raise _Unknown("VLOOKUP arity")
            lookup = self.scalar(self.eval(args[0]))
            table = self.eval(args[1])
            if not isinstance(table, _Range):
                raise _Unknown("VLOOKUP table")
            index = int(self.number(self.eval(args[2])))
            exact = len(args) == 4 and not self.boolean(
                self.eval(args[3]))
            grid = self.range_grid(table.bounds)
            if fn == "HLOOKUP":
                grid = [list(row) for row in zip(*grid)] if grid else []
            chosen = None
            for row in grid:
                key_cell = row[0] if row else None
                key = self.cell_scalar(key_cell) \
                    if key_cell is not None else None
                if exact:
                    if _criteria_match(key_cell, lookup):
                        chosen = row
                        break
                elif key is not None and _compare("<=", key, lookup):
                    chosen = row
                elif key is not None:
                    break
            if chosen is None or not 1 <= index <= len(chosen):
                raise _KnownError("lookup not found", kind="na")
            return self.cell_scalar(chosen[index - 1])
        if fn == "INDEX":
            if len(args) not in (2, 3):
                raise _Unknown("INDEX arity")
            table = self.eval(args[0])
            if not isinstance(table, _Range):
                raise _Unknown("INDEX range")
            grid = self.range_grid(table.bounds)
            row_no = int(self.number(self.eval(args[1])))
            col_no = int(self.number(self.eval(args[2]))) \
                if len(args) == 3 else 1
            if len(grid) == 1 and len(args) == 2:
                row_no, col_no = 1, row_no
            if not (1 <= row_no <= len(grid)
                    and 1 <= col_no <= len(grid[0])):
                raise _KnownError("INDEX out of range")
            return self.cell_scalar(grid[row_no - 1][col_no - 1])
        if fn == "MATCH":
            if len(args) not in (2, 3):
                raise _Unknown("MATCH arity")
            lookup = self.scalar(self.eval(args[0]))
            table = self.eval(args[1])
            if not isinstance(table, _Range):
                raise _Unknown("MATCH range")
            match_type = int(self.number(self.eval(args[2]))) \
                if len(args) == 3 else 1
            grid = self.range_grid(table.bounds)
            cells = [row[0] for row in grid] if len(grid[0]) == 1 \
                else list(grid[0])
            chosen = None
            for i, cell in enumerate(cells, start=1):
                if match_type == 0:
                    if _criteria_match(cell, lookup):
                        return float(i)
                elif match_type == 1:
                    key = self.cell_scalar(cell) if cell else None
                    if key is not None and _compare("<=", key, lookup):
                        chosen = i
                    elif key is not None:
                        break
                else:
                    key = self.cell_scalar(cell) if cell else None
                    if key is not None and _compare(">=", key, lookup):
                        chosen = i
                    elif key is not None:
                        break
            if chosen is None:
                raise _KnownError("MATCH not found", kind="na")
            return float(chosen)
        if fn == "SUBTOTAL":
            if len(args) < 2:
                raise _Unknown("SUBTOTAL arity")
            code = int(self.number(self.eval(args[0])))
            names = {1: "AVERAGE", 2: "COUNT", 3: "COUNTA",
                     4: "MAX", 5: "MIN", 6: "PRODUCT",
                     7: "STDEV", 8: "STDEVP", 9: "SUM",
                     10: "VAR", 11: "VARP"}
            base = code - 100 if code > 100 else code
            if base not in names:
                raise _Unknown("SUBTOTAL code")
            if names[base] in ("STDEV", "STDEVP", "VAR", "VARP",
                               "COUNTA"):
                raise _Unknown("SUBTOTAL statistic code")
            numbers = self.aggregate_numbers(
                args[1:], skip_hidden=code > 100,
                skip_subtotal=True)
            if names[base] == "PRODUCT":
                result = 1.0
                for n in numbers:
                    result *= n
                return result if numbers else 0.0
            result = _aggregate(names[base], numbers)
            if result is None:
                raise _KnownError("subtotal of no numbers")
            return result
        if fn in ("AND", "OR"):
            values = []
            for arg in args:
                value = self.eval(arg)
                if isinstance(value, _Range):
                    values.extend(
                        self.boolean(self.cell_scalar(cell))
                        for cell in self.range_cells(value.bounds)
                        if cell.value is not None)
                else:
                    values.append(self.boolean(value))
            if not values:
                raise _KnownError("AND/OR of nothing")
            return all(values) if fn == "AND" else any(values)
        if fn == "NOT":
            return not self.boolean(self.eval(args[0]))
        if fn in ("ROUND", "ROUNDUP", "ROUNDDOWN", "TRUNC", "ABS",
                  "INT", "SQRT", "SIGN", "POWER", "MOD", "LEN",
                  "VALUE", "DATE", "TIME", "YEAR", "MONTH", "DAY",
                  "WEEKDAY", "EDATE", "EOMONTH", "NETWORKDAYS",
                  "DATEDIF", "WORKDAY", "CHAR", "CODE"):
            return self.scalar_function(fn, args)
        if fn == "XLOOKUP":
            if len(args) < 3:
                raise _Unknown("XLOOKUP arity")
            lookup = self.scalar(self.eval(args[0]))
            keys = self.eval(args[1])
            values = self.eval(args[2])
            if not isinstance(keys, _Range) \
                    or not isinstance(values, _Range):
                raise _Unknown("XLOOKUP range")
            key_grid = self.range_grid(keys.bounds)
            value_grid = self.range_grid(values.bounds)
            key_cells = [row[0] for row in key_grid] \
                if len(key_grid[0]) == 1 else list(key_grid[0])
            value_cells = [row[0] for row in value_grid] \
                if len(value_grid[0]) == 1 else list(value_grid[0])
            match_mode = int(self.number(self.eval(args[4]))) \
                if len(args) >= 5 else 0
            search_mode = int(self.number(self.eval(args[5]))) \
                if len(args) >= 6 else 1
            pairs = list(zip(key_cells, value_cells))
            if search_mode == -1:
                pairs.reverse()
            elif search_mode not in (1, 2, -2):
                raise _Unknown("XLOOKUP search_mode")
            if match_mode in (0, 2):
                for key_cell, value_cell in pairs:
                    criteria = lookup
                    if match_mode == 0 and isinstance(lookup, str):
                        criteria = lookup.replace("*", "~*") \
                            .replace("?", "~?")
                    if _criteria_match(key_cell, criteria):
                        return self.cell_scalar(value_cell)
            elif match_mode in (-1, 1):
                # Exact or next smaller (-1) / larger (1).
                best = None
                for key_cell, value_cell in pairs:
                    key = self.cell_scalar(key_cell)
                    if not isinstance(key, (int, float)) or \
                            isinstance(key, bool) or \
                            not isinstance(lookup, (int, float)):
                        continue
                    if match_mode == -1 and key <= lookup and \
                            (best is None or key > best[0]):
                        best = (key, value_cell)
                    if match_mode == 1 and key >= lookup and \
                            (best is None or key < best[0]):
                        best = (key, value_cell)
                if best is not None:
                    return self.cell_scalar(best[1])
            else:
                raise _Unknown("XLOOKUP match_mode")
            if len(args) >= 4:
                return self.scalar(self.eval(args[3]))
            raise _KnownError("XLOOKUP not found", kind="na")
        raise _Unknown(f"function {fn}")

    def scalar_function(self, fn, args):
        if fn == "LEN":
            value = self.scalar(self.eval(args[0]))
            return float(len(str(value)))
        if fn == "VALUE":
            value = self.scalar(self.eval(args[0]))
            parsed = parse_number(str(value), self.sheet.decimal_comma)
            if parsed is None:
                raise _KnownError("VALUE of non-number")
            return parsed
        if fn == "DATE":
            import datetime
            year, month, day = (int(self.number(self.eval(a)))
                                for a in args[:3])
            try:
                when = datetime.date(year, month, 1) + \
                    datetime.timedelta(days=day - 1)
            except ValueError:
                raise _KnownError("DATE out of range")
            epoch = datetime.date(1904, 1, 1) \
                if self.sheet.date1904 \
                else datetime.date(1899, 12, 30)
            return float((when - epoch).days)
        if fn == "TIME":
            hour, minute, second = (self.number(self.eval(a))
                                    for a in args[:3])
            return (hour * 3600 + minute * 60 + second) / 86400.0
        if fn in ("YEAR", "MONTH", "DAY", "WEEKDAY", "EDATE",
                  "EOMONTH", "NETWORKDAYS", "DATEDIF", "WORKDAY"):
            import datetime
            epoch = datetime.date(1904, 1, 1) \
                if self.sheet.date1904 \
                else datetime.date(1899, 12, 30)

            def to_date(value):
                return epoch + datetime.timedelta(
                    days=int(self.number(value)))

            if fn in ("YEAR", "MONTH", "DAY", "WEEKDAY"):
                when = to_date(self.eval(args[0]))
                if fn == "YEAR":
                    return float(when.year)
                if fn == "MONTH":
                    return float(when.month)
                if fn == "DAY":
                    return float(when.day)
                # Excel WEEKDAY default: Sunday=1 .. Saturday=7.
                return float(when.isoweekday() % 7 + 1)
            if fn in ("EDATE", "EOMONTH"):
                when = to_date(self.eval(args[0]))
                months = int(self.number(self.eval(args[1])))
                month = when.month - 1 + months
                year = when.year + month // 12
                month = month % 12 + 1
                if fn == "EOMONTH":
                    import calendar
                    day = calendar.monthrange(year, month)[1]
                else:
                    import calendar
                    day = min(when.day,
                              calendar.monthrange(year, month)[1])
                return float((datetime.date(year, month, day)
                              - epoch).days)
            start = to_date(self.eval(args[0]))
            if fn == "WORKDAY":
                days = int(self.number(self.eval(args[1])))
                if abs(days) > 36500:
                    raise _Unknown("WORKDAY offset too large")
                step = 1 if days >= 0 else -1
                remaining = abs(days)
                when = start
                while remaining:
                    when += datetime.timedelta(days=step)
                    if when.isoweekday() < 6:
                        remaining -= 1
                return float((when - epoch).days)
            end = to_date(self.eval(args[1]))
            if fn == "NETWORKDAYS":
                if abs((end - start).days) > 36500:
                    raise _Unknown("NETWORKDAYS span too large")
                if end < start:
                    start, end = end, start
                    sign = -1
                else:
                    sign = 1
                count, when = 0, start
                while when <= end:
                    if when.isoweekday() < 6:
                        count += 1
                    when += datetime.timedelta(days=1)
                return float(sign * count)
            # DATEDIF
            unit = str(self.scalar(self.eval(args[2]))).upper()
            if unit == "D":
                return float((end - start).days)
            months = (end.year - start.year) * 12 \
                + end.month - start.month \
                - (1 if end.day < start.day else 0)
            if unit == "M":
                return float(months)
            if unit == "Y":
                return float(months // 12)
            raise _Unknown("DATEDIF unit")
        if fn == "CHAR":
            return chr(int(self.number(self.eval(args[0]))))
        if fn == "CODE":
            text = str(self.scalar(self.eval(args[0])))
            return float(ord(text[0])) if text else 0.0
        numbers = [self.number(self.eval(a)) for a in args]
        if fn == "ABS":
            return abs(numbers[0])
        if fn == "INT":
            return float(math.floor(numbers[0]))
        if fn == "SIGN":
            return float((numbers[0] > 0) - (numbers[0] < 0))
        if fn == "SQRT":
            if numbers[0] < 0:
                raise _KnownError("SQRT of negative")
            return math.sqrt(numbers[0])
        if fn == "POWER":
            return self.binary("^", ("num", numbers[0]),
                               ("num", numbers[1]))
        if fn == "MOD":
            if numbers[1] == 0:
                raise _KnownError("MOD by zero")
            return numbers[0] % numbers[1]
        places = int(numbers[1]) if len(numbers) > 1 else 0
        factor = 10.0 ** places
        scaled = numbers[0] * factor
        if fn == "ROUND":
            rounded = math.floor(abs(scaled) + 0.5)
            if scaled < 0:
                rounded = -rounded
        elif fn == "ROUNDUP":
            rounded = math.ceil(abs(scaled))
            if scaled < 0:
                rounded = -rounded
        else:  # ROUNDDOWN / TRUNC
            rounded = math.trunc(scaled)
        return rounded / factor


def _compare(op, left, right) -> bool:
    def rank(value):
        if isinstance(value, bool):
            return 2
        if isinstance(value, (int, float)):
            return 0
        return 1

    if isinstance(left, str) and isinstance(right, str):
        left, right = left.casefold(), right.casefold()
    elif rank(left) != rank(right):
        left, right = rank(left), rank(right)
    elif isinstance(left, bool):
        left, right = int(left), int(right)
    return {"=": left == right, "<>": left != right,
            "<": left < right, ">": left > right,
            "<=": left <= right, ">=": left >= right}[op]


def _criteria_match(cell, criteria) -> bool:
    """Excel *IF criteria: ">=10", "<>x", "=x", wildcards, blanks."""
    if cell is not None and cell.formula and cell.value is None:
        raise _Unknown("uncached formula input")
    value = None
    if cell is not None:
        if cell.number is not None and not isinstance(cell.value, bool):
            value = cell.number
        elif isinstance(cell.value, str) and cell.value.strip():
            value = cell.value
        elif isinstance(cell.value, bool):
            value = cell.value
    if isinstance(criteria, str):
        match = re.match(r"^(>=|<=|<>|>|<|=)(.*)$", criteria,
                         re.DOTALL)
        op, rest = (match.group(1), match.group(2)) if match \
            else ("=", criteria)
        if rest == "":
            return (value is None) if op == "=" else (value is not None)
        numeric = parse_number(rest)
        if numeric is not None and op != "=" or \
                (numeric is not None and isinstance(value, float)):
            if value is None:
                return op == "<>"
            return _compare(op, value if isinstance(value, float)
                            else str(value), numeric)
        if value is None:
            return op == "<>"
        pattern = "^" + re.escape(rest).replace(
            r"\~\*", "\x00").replace(r"\~\?", "\x01").replace(
            r"\*", ".*").replace(r"\?", ".").replace(
            "\x00", r"\*").replace("\x01", r"\?") + "$"
        matched = bool(re.match(pattern, str(value),
                                re.IGNORECASE | re.DOTALL))
        if op == "=":
            return matched
        if op == "<>":
            return not matched
        return _compare(op, str(value).casefold(), rest.casefold())
    if value is None:
        return False
    if isinstance(criteria, bool) or isinstance(value, bool):
        return value is criteria
    if isinstance(criteria, (int, float)) and isinstance(value, float):
        return _close(value, float(criteria))
    return str(value).casefold() == str(criteria).casefold()


_EVAL_COUNT = [0]


def _eval_formula(formula, sheet, ordered, by_col, by_row):
    """(value, known_error): value None when not re-evaluable."""
    _EVAL_COUNT[0] += 1
    if _EVAL_COUNT[0] % 512 == 0:
        _check_deadline()
    if len(formula) > MAX_FORMULA_CHARS:
        return None, False
    try:
        node = _parse_formula(formula)
        result = _Evaluator(sheet, ordered, by_col, by_row).eval(node)
        if isinstance(result, _Range):
            result = _Evaluator(sheet, ordered, by_col,
                                by_row).scalar(result)
        if isinstance(result, bool):
            return (1.0 if result else 0.0), False
        if isinstance(result, (int, float)) and math.isfinite(result):
            return float(result), False
        return None, False
    except _KnownError:
        return None, True
    except (_Unknown, RecursionError, ValueError, OverflowError,
            ZeroDivisionError, IndexError):
        return None, False


def _formula_ref_bounds(formula, sheet):
    if len(formula) > MAX_FORMULA_CHARS:
        return None
    """All same-sheet ref bounds in a formula, or None if it uses
    anything else (other sheets, names, tables, unparseable)."""
    try:
        node = _parse_formula(formula)
    except _Unknown:
        return None
    bounds = []

    def walk(item):
        if isinstance(item, tuple):
            if item and item[0] == "ref":
                if item[2]:
                    name = item[2][1:-1].replace("''", "'") \
                        if item[2].startswith("'") else item[2]
                    if name.casefold() != sheet.name.casefold():
                        raise _Unknown("cross-sheet")
                found = _arg_bounds(item[1], sheet)
                if found is None:
                    raise _Unknown("ref")
                bounds.append(found)
                return
            if item and item[0] in ("name", "table"):
                raise _Unknown(item[0])
            for part in item:
                walk(part)
        elif isinstance(item, list):
            for part in item:
                walk(part)

    try:
        walk(node)
    except _Unknown:
        return None
    return bounds


def check_sheet(sheet: Sheet) -> list[Finding]:
    findings: list[Finding] = []

    def add(sev, code, cell_ref, msg):
        findings.append(Finding(sev, code, sheet.name, cell_ref, msg))

    ordered = sorted(sheet.cells.values(), key=lambda c: (c.row, c.col))
    by_col: dict[int, list[Cell]] = {}
    by_row: dict[int, list[Cell]] = {}
    for cell in ordered:
        by_col.setdefault(cell.col, []).append(cell)
        by_row.setdefault(cell.row, []).append(cell)

    header_text = {}
    for row in range(1, 6):
        for c in by_row.get(row, ()):
            if isinstance(c.value, str) and \
                    parse_number(c.value, sheet.decimal_comma) is None:
                header_text.setdefault(
                    c.col, normalize_label(c.value).casefold())
    id_cols = {col for col, text in header_text.items()
               if re.search(r"\bid\b|code|phone|postal|zip|編號|電話|郵遞",
                            text)}
    hidden_numeric = [c for c in ordered
                      if (c.row in sheet.hidden_rows
                          or c.col in sheet.hidden_cols)
                      and (c.number is not None or c.formula)]
    if sheet.hidden and ordered:
        add("warning", "hidden-sheet", "(sheet)",
            f"sheet '{sheet.name}' is hidden but holds "
            f"{len(ordered)} cell(s); its values can still feed "
            "totals elsewhere")
    if sheet.has_active_filter and not sheet.hidden_rows:
        add("warning", "hidden-in-aggregate", "(sheet)",
            "an autoFilter has criteria but no rows are marked "
            "hidden; aggregates include rows the filter appears "
            "to exclude")
    for row in sheet.ragged_rows:
        add("warning", "ragged-row", f"A{row}",
            f"row {row} has a different number of fields than "
            "the rest of the file; amounts may sit in the wrong "
            "column")
    total_label_rows = {
        row for row, cells in by_row.items()
        if any(is_total_label(c.value) for c in cells
               if isinstance(c.value, str))}
    # Missing-value markers inside an otherwise numeric column
    # are silently excluded from every total over that column.
    markers = {"-", "—", "–", "n/a", "na", "null", "tbd", "pending",
               "unknown", "missing", "缺值", "無資料", "无数据",
               "待補", "待补", "待定", "待確認", "待确认"}
    for col, cells in by_col.items():
        numeric = [c for c in cells if c.number is not None
                   and (not c.is_text or sheet.all_text)]
        if len(numeric) < 2:
            continue
        for c in cells:
            if isinstance(c.value, str) and not c.formula \
                    and c.value.strip().casefold() in markers \
                    and c.row < max(n.row for n in numeric):
                add("warning", "missing-value", c.ref,
                    f"'{c.value.strip()}' marks a missing value in "
                    "a numeric column; totals over this column "
                    "silently exclude it")

    for cell in ordered:
        if cell.merged_bounds and cell.number is not None and \
                (cell.row, cell.col) != (cell.merged_bounds[0],
                                         cell.merged_bounds[2]):
            add("warning", "hidden-in-aggregate", cell.ref,
                "cell holds a number inside a merged range but "
                "is not the merge anchor; it is invisible yet "
                "still feeds aggregates over the range")
    for _index, cell in enumerate(ordered):
        if _index % 1024 == 0:
            _check_deadline()
        # stored error values / literal error tokens
        if isinstance(cell.value, str) and (
                cell.is_error
                or (cell.value.strip().upper() in ERROR_TOKENS
                    and sheet.all_text)):
            # In .xlsx only t="e" is a real error; a text cell that
            # merely mentions #DIV/0! is documentation, not a fault.
            add("error", "formula-error", cell.ref,
                f"cell contains error value {cell.value.strip()}")
        if cell.hidden_format and cell.number is not None:
            add("warning", "hidden-by-format", cell.ref,
                "cell holds a number but its formatting (;;; / [White] / "
                "white font) hides it from view; it still feeds totals")
        # numbers stored as text (xlsx only; every CSV cell is text)
        if cell.is_text and cell.formula is None and isinstance(cell.value, str):
            v = cell.value.strip()
            if parse_number(v, sheet.decimal_comma) is not None \
                    and any(ch.isdigit() or ch in _CN_DIGITS
                            or ch in _CN_UNITS for ch in v):
                # Recognition is exactly parse_number's: 1.2E3,
                # 1/2 and "1200 AUD" are numbers stored as text
                # just as much as "1,200" is.
                # CSV: every cell is text, so only flag values a
                # spreadsheet would misread (separators / % / leading 0);
                # currency and accounting formats import as numbers,
                # so "$1,200" / "(1,200)" in a CSV are not a smell.
                # XLSX: a numeric-looking text cell is itself the smell.
                formatted_money = bool(
                    _CURRENCY_PREFIX.match(v.lstrip("+-("))
                    or _CURRENCY_SUFFIX.search(v)
                    or (v.startswith("(") and v.endswith(")")))
                # CSV: Excel imports "1,200" and 10% as numbers, so
                # warning on them is noise; only a leading zero
                # (an ID/phone/postal code Excel will mangle) is
                # worth flagging, and not under an ID-like header.
                if not sheet.all_text \
                        or (re.match(r"^-?0\d", v)
                            and not formatted_money
                            and cell.col not in id_cols):
                    add("warning", "number-as-text", cell.ref,
                        f"'{v}' looks like a number but may be stored as "
                        "text; SUM over it can silently skip it")

        if sheet.all_text and isinstance(cell.value, str) \
                and not cell.formula:
            text = cell.value
            if re.match(r"^[\s\x0b\x0c]*[=+@|]", text) or re.match(
                    r"^[+-](?:\d+\s*[-+*/^&]|[A-Za-z])",
                    text.strip()):
                add("warning", "formula-injection", cell.ref,
                    "cell text starts with a character a "
                    "spreadsheet may execute as a formula when "
                    f"this CSV is opened: {text.strip()[:60]!r}")
        if not cell.formula:
            continue
        formula = cell.formula
        if len(formula) > MAX_FORMULA_CHARS:
            if "#REF!" in formula.upper():
                add("error", "broken-reference", cell.ref,
                    "formula references a deleted cell/range "
                    "(overlong formula, not fully checked)")
            if sheet.all_text and re.search(
                    r"^\s*(?:cmd|dde)\b|\b(?:HYPERLINK|CALL|"
                    r"IMPORTXML|IMPORTDATA|WEBSERVICE)\s*\(",
                    formula, re.IGNORECASE):
                add("warning", "formula-injection", cell.ref,
                    "overlong CSV formula reaches outside the "
                    "sheet (not fully checked)")
            add("warning", "unresolved-reference", cell.ref,
                f"formula is {len(formula)} characters, over "
                f"Excel's {MAX_FORMULA_CHARS}-character limit; "
                "it was not re-evaluated, so its stored value "
                "was not verified")
            continue
        if sheet.all_text and cell.legacy_prefix:
            add("warning", "formula-injection", cell.ref,
                "CSV cell uses a legacy +/@ formula spelling a "
                f"spreadsheet may execute on open: ={formula[:80]}")
        if sheet.all_text and re.search(
                r"^\s*(?:cmd|dde)\b|\|.*!|"
                r"\b(?:HYPERLINK|CALL|IMPORTXML|IMPORTDATA|"
                r"IMPORTFEED|IMPORTHTML|IMPORTRANGE|IMAGE)\s*\(|"
                r"\bWEBSERVICE\s*\(",
                formula, re.IGNORECASE):
            add("warning", "formula-injection", cell.ref,
                "CSV formula reaches outside the sheet (DDE / "
                f"hyperlink / web service): ={formula[:80]}")
        scrubbed = _blank_iferror(_scrub_strings(formula))
        if "#REF!" in scrubbed.upper():
            add("error", "broken-reference", cell.ref,
                f"formula references a deleted cell/range: ={formula}")
        for token in ERROR_TOKENS:
            if token != "#REF!" and token in scrubbed.upper():
                add("error", "formula-error", cell.ref,
                    f"formula contains error value {token}: ={formula}")
                break
        # A defined name can itself be broken/external/circular:
        # =Broken where Broken = #REF! is a broken reference even
        # though the formula text looks innocent.
        used_names = {t.casefold() for t in re.findall(
            r"[A-Za-z_\u4e00-\u9fff][A-Za-z0-9_.\u4e00-\u9fff]*",
            scrubbed)}
        for name in sorted(used_names & sheet.defined_names.keys()):
            target = sheet.defined_names[name]
            # General name graph: A=B+1, B=C+1, C=A+1 and
            # LoopA=SUM(LoopB) are cycles too, not only bare
            # name-to-name chains. Sheet-qualified Data!LoopB
            # still names LoopB.
            def _name_refs(text):
                cleaned = _scrub_strings(text)
                # Data!LoopB names LoopB; Data!$B$1 names no
                # defined name (the B is a column, not name B).
                cleaned = re.sub(
                    r"(?:'(?:[^']|'')+'|[A-Za-z0-9_.]+)!", "",
                    cleaned)
                cleaned = _REF_TOKEN.sub(" ", cleaned)
                refs = {t.casefold() for t in re.findall(
                    r"[A-Za-z_\u4e00-\u9fff]"
                    r"[A-Za-z0-9_.\u4e00-\u9fff]*", cleaned)}
                return refs & sheet.defined_names.keys()
            chain, colour, stack = [], {}, [(name, iter(
                sorted(_name_refs(target))))]
            colour[name] = 1
            path = [name]
            cycle = None
            visited = {name}
            while stack and cycle is None:
                node_name, neighbours = stack[-1]
                advanced = False
                for nxt_name in neighbours:
                    if colour.get(nxt_name) == 1:
                        cycle = path[path.index(nxt_name):] \
                            + [nxt_name]
                        break
                    if not colour.get(nxt_name):
                        colour[nxt_name] = 1
                        visited.add(nxt_name)
                        path.append(nxt_name)
                        stack.append((nxt_name, iter(sorted(
                            _name_refs(
                                sheet.defined_names[nxt_name])))))
                        advanced = True
                        break
                if cycle is not None:
                    break
                if not advanced:
                    colour[node_name] = 2
                    stack.pop()
                    path.pop()
            chain = [sheet.defined_names[n] for n in sorted(visited)]
            if cycle is not None:
                shown = " -> ".join(cycle[:8])
                if len(cycle) > 8:
                    shown += f" -> ... ({len(cycle)} names)"
                add("error", "circular-reference", cell.ref,
                    f"formula uses defined name '{name}' which "
                    f"is part of a name cycle: {shown}")
            for link in chain:
                if re.search(
                        r"\b(?:NOW|TODAY|RAND|RANDBETWEEN|"
                        r"INDIRECT|OFFSET)\s*\(", link,
                        re.IGNORECASE):
                    add("warning", "volatile-function", cell.ref,
                        f"formula uses defined name '{name}' "
                        f"which hides a volatile/indirect "
                        f"function: {link}")
                if re.search(r'\bHYPERLINK\s*\(\s*"(?:[a-z][a-z0-9+.-]*:|\\\\|//)',
                             link, re.IGNORECASE):
                    add("warning", "external-link", cell.ref,
                        f"formula uses defined name '{name}' "
                        f"which hides an external hyperlink: "
                        f"{link}")
            _chain_missing = None
            for link in chain:
                for qm in re.finditer(
                        r"(?:'((?:[^']|'')+)'|"
                        r"([A-Za-z_\u4e00-\u9fff]"
                        r"[A-Za-z0-9_.\u4e00-\u9fff]*))!",
                        _scrub_strings(link)):
                    qname = (qm.group(1) or qm.group(2)).replace(
                        "''", "'")
                    if sheet.workbook_sheets and \
                            qname.casefold() not in \
                            sheet.workbook_sheets:
                        _chain_missing = qname
            if _chain_missing:
                add("error", "broken-reference", cell.ref,
                    f"formula uses defined name '{name}' which "
                    f"references sheet '{_chain_missing}', which "
                    f"is not in this workbook: {target}")
            elif any("#REF!" in link.upper() for link in chain):
                add("error", "broken-reference", cell.ref,
                    f"formula uses defined name '{name}' which "
                    f"points at a deleted reference: {target}")
            elif any(re.search(
                    r"\[(?:\d+|[^\]]*\.(?:xlsx|xlsm|xlsb|xls|csv|xltx|xltm|xlam))\]",
                    link, re.IGNORECASE) for link in chain):
                add("warning", "external-link", cell.ref,
                    f"formula uses defined name '{name}' which "
                    f"reads another workbook: {target}")
            else:
                bounds = _arg_bounds(target, sheet)
                if bounds and bounds[0] <= cell.row <= bounds[1] \
                        and bounds[2] <= cell.col <= bounds[3]:
                    add("error", "circular-reference", cell.ref,
                        f"formula uses defined name '{name}' which "
                        f"includes its own cell: {target}")
        # /(0) and /0 divide by zero; /(0+B1) does not -- the
        # parenthesised form must close right after the zero.
        if re.search(r"/\s*(?:\(\s*[+-]?0+(?:\.0*)?"
                     r"(?:[eE][+-]?\d+)?%?\s*\)"
                     r"|[+-]?0+(?:\.0*)?(?:[eE][+-]?\d+)?%?"
                     r"(?![\d.]))", scrubbed):
            add("error", "division-by-zero", cell.ref,
                f"formula divides by literal zero: ={formula}")
        if re.search(r"\[(?:\d+|[^\]]*\.(?:xlsx|xlsm|xlsm|xls|csv|xlsb))\]"
                     r"\s*'?[^'!]*'?!",
                     scrubbed, re.IGNORECASE):
            add("warning", "external-link", cell.ref,
                f"formula reads another workbook: ={formula} — "
                "the value depends on a file that may not travel "
                "with this one")
        for fn in sorted(set(re.findall(
                r"\b(NOW|TODAY|RAND|RANDBETWEEN|RANDARRAY|CELL|INFO)\s*\(",
                scrubbed, re.IGNORECASE))):
            add("warning", "volatile-function", cell.ref,
                f"formula uses volatile {fn.upper()}(); its value "
                "changes on every recalculation and the stored "
                "value cannot be trusted as a record")
        _hl_missing = None
        for _hm in re.finditer(
                r"\bHYPERLINK\s*\(\s*\"#(?:'((?:[^']|'')+)'|"
                r'([^"!]+))!',
                formula, re.IGNORECASE):
            _hname = (_hm.group(1) or _hm.group(2)).replace(
                "''", "'")
            if sheet.workbook_sheets and _hname.casefold() \
                    not in sheet.workbook_sheets:
                _hl_missing = _hname
        if _hl_missing:
            add("warning", "broken-reference", cell.ref,
                f"formula hyperlink points at sheet "
                f"'{_hl_missing}', which is not in this "
                f"workbook: ={formula}")
        if re.search(r"\bWEBSERVICE\s*\(", scrubbed, re.IGNORECASE) \
                or re.search(r'\bHYPERLINK\s*\(\s*"(?:[a-z][a-z0-9+.-]*:|\\\\|//)',
                             formula, re.IGNORECASE) \
                or (re.search(r"\bHYPERLINK\s*\(", scrubbed,
                              re.IGNORECASE)
                    and not re.search(
                        r'\bHYPERLINK\s*\(\s*"(?:#|[^"]*!)',
                        formula, re.IGNORECASE)):
            add("warning", "external-link", cell.ref,
                f"formula reaches outside the workbook: ={formula}")
        if re.search(r"\b(INDIRECT|OFFSET)\s*\(", scrubbed,
                     re.IGNORECASE):
            add("warning", "unresolved-reference", cell.ref,
                f"formula uses INDIRECT/OFFSET, whose target cannot "
                f"be resolved statically, so its stored value was "
                f"not verified: ={formula}")
        if cell.is_array or cell.is_data_table:
            kind = "array formula" if cell.is_array else "data table"
            expected, _ = _eval_formula(
                formula, sheet, ordered, by_col, by_row) \
                if cell.number is not None else (None, False)
            if expected is None:
                add("warning", "unresolved-reference", cell.ref,
                    f"{kind} could not be re-evaluated, so its "
                    "stored value was not verified")
        own = re.sub(
            r"(?:'" + re.escape(sheet.name.replace("'", "''")) +
            r"'|" + re.escape(sheet.name) + r")!",
            "", scrubbed, flags=re.IGNORECASE)
        # References qualified with another sheet's name point
        # elsewhere even when the coordinates match this cell:
        # ='Other 2024'!A2 in A2 is not circular.
        own = re.sub(
            r"(?:'(?:[^']|'')+'|[^\s!]+)!"
            r"\$?[A-Z]{1,3}\$?\d+(?::\$?[A-Z]{1,3}\$?\d+)?",
            " ", own, flags=re.IGNORECASE)
        circular = any(
            r_lo <= cell.row <= r_hi and c_lo <= cell.col <= c_hi
            for r_lo, r_hi, c_lo, c_hi in
            (_ref_bounds(m) for m in _REF_TOKEN.finditer(own)))
        if circular:
            add("error", "circular-reference", cell.ref,
                f"formula refers to its own cell: ={formula}")
        if cell.number is None:
            unknown_only = sorted({
                fn.upper().removeprefix("_XLFN.")
                for fn in re.findall(
                    r"\b(_xlfn\.[A-Za-z][A-Za-z0-9_.]*|"
                    r"[A-Za-z][A-Za-z0-9_.]*)\s*\(",
                    _scrub_strings(formula), re.IGNORECASE)
                if fn.upper().removeprefix("_XLFN.") not in {
                    "SUM", "AVERAGE", "COUNT", "COUNTA", "MIN", "MAX",
                    "PRODUCT", "SUMPRODUCT", "SUMIF", "SUMIFS",
                    "COUNTIF", "COUNTIFS", "AVERAGEIF", "AVERAGEIFS",
                    "MINIFS", "MAXIFS", "IF", "IFERROR", "IFNA",
                    "VLOOKUP", "HLOOKUP", "XLOOKUP", "INDEX", "MATCH",
                    "SUBTOTAL", "AND", "OR", "NOT", "ROUND", "ROUNDUP",
                    "ROUNDDOWN", "TRUNC", "ABS", "INT", "SQRT", "SIGN",
                    "POWER", "MOD", "LEN", "VALUE", "DATE", "TIME",
                    "YEAR", "MONTH", "DAY", "WEEKDAY", "EDATE",
                    "EOMONTH", "NETWORKDAYS", "DATEDIF", "WORKDAY",
                    "CHAR", "CODE", "NA", "INDIRECT", "OFFSET", "NOW",
                    "TODAY", "RAND", "RANDBETWEEN", "RANDARRAY",
                    "WEBSERVICE", "HYPERLINK", "CELL", "INFO"}})
            bare_name = re.fullmatch(
                r"[A-Za-z_][A-Za-z0-9_.]*", formula.strip())
            if unknown_only or "{" in formula or "#" in _scrub_strings(
                    formula).replace("#REF!", "").replace(
                    "#DIV/0!", "").replace("#VALUE!", "") or (
                    bare_name and bare_name.group(0).casefold()
                    not in sheet.defined_names
                    and bare_name.group(0).upper()
                    not in ("TRUE", "FALSE")):
                add("warning", "unresolved-reference", cell.ref,
                    "formula uses a function or array/spill shape "
                    "this checker does not re-evaluate, so its "
                    "value was not verified")
            elif not cell.is_error and not re.search(
                    r"\b(?:NOW|TODAY|RAND|RANDBETWEEN|RANDARRAY|"
                    r"INDIRECT|OFFSET|WEBSERVICE|CELL|INFO)\s*\(",
                    scrubbed, re.IGNORECASE):
                # No numeric cache: uncached (openpyxl-style),
                # text-cached, or boolean-cached. A known
                # function must not check silently clean just
                # because its stored value is not a number.
                expected, known_error = _eval_formula(
                    formula, sheet, ordered, by_col, by_row)
                if known_error:
                    add("error", "formula-error", cell.ref,
                        f"={formula} evaluates to an error"
                        + (f" but the stored value is "
                           f"{cell.value!r}"
                           if cell.value is not None else
                           " and has no stored value"))
                elif expected is not None:
                    if cell.value is not None:
                        cached = (1.0 if cell.value else 0.0) \
                            if isinstance(cell.value, bool) \
                            else parse_number(
                                cell.value, sheet.decimal_comma)
                        if cached is None or not _close(
                                cached, expected):
                            add("error", "stale-or-wrong-total",
                                cell.ref,
                                f"={formula} should be "
                                f"{_fmt(expected)} but the stored "
                                f"value is {cell.value!r} — the "
                                "file may have been edited "
                                "without recalculation")
                    # Uncached but re-evaluable: verified.
                elif isinstance(cell.value, str) and re.fullmatch(
                        r'"(?:[^"]|"")*"', formula.strip()):
                    literal = formula.strip()[1:-1].replace(
                        '""', '"')
                    if literal != cell.value:
                        add("error", "stale-or-wrong-total",
                            cell.ref,
                            f"={formula} should be {literal!r} "
                            f"but the stored value is "
                            f"{cell.value!r}")
                elif cell.value is None and sheet.all_text:
                    pass  # CSV formula: no cache exists by design;
                    # labelled totals still evaluate it above.
                else:
                    add("warning", "unresolved-reference",
                        cell.ref,
                        "formula could not be re-evaluated from "
                        "same-sheet cells, so its "
                        + ("stored value" if cell.value is not None
                           else "value (no cached result)")
                        + " was not verified")
        # Undefined names, including in dead branches
        # IF(FALSE,UndefinedName,5): the evaluator never
        # touches them, but the name does not exist.
        _scan = _scrub_strings(formula)
        _scan = re.sub(
            r"(?:'(?:[^']|'')+'|[^\s!(),;+\-*/^&=<>%]+)!",
            "", _scan)
        _scan = re.sub(
            r"[A-Za-z_\u4e00-\u9fff][A-Za-z0-9_.\u4e00-\u9fff]*"
            r"\[(?:[^\[\]]|\[[^\]]*\])*\]", " ", _scan)
        _scan = re.sub(
            r"[A-Za-z_][A-Za-z0-9_.]*\s*\(", "(", _scan)
        _scan = _REF_TOKEN.sub(" ", _scan)
        _undefined = sorted({
            t for t in re.findall(
                r"[A-Za-z_\u4e00-\u9fff]"
                r"[A-Za-z0-9_.\u4e00-\u9fff]*", _scan)
            if t.casefold() not in sheet.defined_names
            and t.casefold() not in sheet.tables
            and t.upper() not in ("TRUE", "FALSE")
            and not t.casefold().startswith("_xlfn")})
        if _undefined:
            add("warning", "unresolved-reference", cell.ref,
                f"formula uses undefined name(s) "
                f"{', '.join(_undefined[:4])}, which do not "
                f"exist in this workbook: ={formula}")
        magic = _magic_numbers(formula, sheet.decimal_comma)
        if magic:
            add("warning", "hardcoded-in-formula", cell.ref,
                f"formula hard-codes number(s) {', '.join(magic)}: "
                f"={formula} — put the value in a cell so it can be "
                "audited and changed in one place")

        for fn, args_text, start_at, end_at in _aggregate_calls(formula):
            if fn == "SUM":
                # Multi-argument / overlapping double count:
                # SUM(B3,B1:B2) where B3 is the subtotal of
                # B1:B2 counts them twice across arguments.
                _all_bounds = [b for b in (
                    _arg_bounds(a, sheet)
                    for a in _split_args(args_text)) if b]
                _dc = False
                for _r_lo, _r_hi, _c_lo, _c_hi in _all_bounds:
                    for _row in total_label_rows:
                        if not (_r_lo <= _row <= _r_hi):
                            continue
                        for _col in range(_c_lo, _c_hi + 1):
                            _sub = sheet.cells.get((_row, _col))
                            if _sub is None or _sub.number is None:
                                continue
                            _inputs = [
                                o for o in by_col.get(_col, ())
                                if o.row < _row
                                and o.row not in total_label_rows
                                and o.number is not None
                                and any(
                                    b[0] <= o.row <= b[1]
                                    and b[2] <= _col <= b[3]
                                    for b in _all_bounds)]
                            if _inputs:
                                _dc = True
                if not _dc and "#ALL" in args_text.upper():
                    for _tname, _tentry in sheet.tables.items():
                        if _tname in args_text.casefold() and \
                                _tentry[2]:
                            _dc = True
                if not _dc and len(_all_bounds) >= 2:
                    for _i in range(len(_all_bounds)):
                        for _j in range(_i + 1, len(_all_bounds)):
                            _a, _b = _all_bounds[_i], _all_bounds[_j]
                            if _a[0] <= _b[1] and _b[0] <= _a[1] \
                                    and _a[2] <= _b[3] \
                                    and _b[2] <= _a[3]:
                                _dc = True
                if _dc:
                    add("warning", "double-counted-subtotal",
                        cell.ref,
                        f"SUM({args_text}) includes a labelled "
                        "total and its inputs across arguments, "
                        "counting them twice")
            subtotal_code = None
            if fn == "SUBTOTAL":
                first = _split_args(args_text)
                if first:
                    code_value, _ = _eval_formula(
                        first[0], sheet, ordered, by_col, by_row)
                    if code_value is not None:
                        subtotal_code = int(code_value)
            for arg in _split_args(args_text):
                bounds = _arg_bounds(arg, sheet)
                if bounds is None:
                    if fn in ("SUM", "AVERAGE", "COUNT", "MIN", "MAX",
                              "PRODUCT") and arg.upper() not in (
                            "TRUE", "FALSE") and (
                            re.fullmatch(r"[A-Za-z_][A-Za-z0-9_.]*", arg)
                            or "#" in arg or "[" in arg):
                        # A name/table/spill reference we cannot
                        # resolve must not silently check clean.
                        add("warning", "unresolved-reference", cell.ref,
                            f"{fn}({arg}) could not be resolved to "
                            "a range, so its stored value was not "
                            "verified")
                    continue
                r_lo, r_hi, c_lo, c_hi = bounds
                if r_lo <= cell.row <= r_hi and \
                        c_lo <= cell.col <= c_hi and not circular:
                    add("error", "circular-reference", cell.ref,
                        f"formula aggregates a range that includes "
                        f"its own cell: ={formula}")
                    circular = True
                # SUBTOTAL(101-111) excludes hidden rows by
                # design, but hidden columns still count.
                hidden = any(
                    r_lo <= o.row <= r_hi and c_lo <= o.col <= c_hi
                    and not (fn == "SUBTOTAL"
                             and o.row in sheet.filtered_rows
                             and o.col not in sheet.hidden_cols)
                    and not (subtotal_code and subtotal_code > 100
                             and o.row in sheet.hidden_rows
                             and o.col not in sheet.hidden_cols)
                    for o in hidden_numeric)
                if True:
                    if hidden:
                        add("warning", "hidden-in-aggregate", cell.ref,
                            f"{fn}({arg}) includes hidden "
                            "row(s)/column(s); hidden values still count")
                if fn == "SUM":
                    # SUM over a SUBTOTAL cell plus its inputs
                    # counts them twice (Excel SUBTOTAL would
                    # skip the nested subtotal; SUM does not).
                    for o in ordered:
                        if not (r_lo <= o.row <= r_hi
                                and c_lo <= o.col <= c_hi
                                and o.formula and re.match(
                                    r"\s*\+?\(?\s*(?:_xlfn\.)?"
                                    r"SUBTOTAL\s*\(",
                                    o.formula, re.IGNORECASE)):
                            continue
                        inner = _formula_ref_bounds(
                            o.formula, sheet)
                        if inner and any(
                                not (b[1] < r_lo or b[0] > r_hi
                                     or b[3] < c_lo or b[2] > c_hi)
                                for b in inner):
                            add("warning",
                                "double-counted-subtotal",
                                cell.ref,
                                f"{fn}({arg}) includes the "
                                f"SUBTOTAL at {o.ref} and its "
                                "inputs, counting them twice")
                            break
                if fn == "SUM":
                    # Horizontal: =SUM(A2:C2) where C2 sits under
                    # a Subtotal header and A2:B2 are its inputs.
                    if r_lo == r_hi and c_lo < c_hi:
                        for sub_col in range(c_lo, c_hi + 1):
                            header = next(
                                (o.value for o in by_col.get(
                                    sub_col, ())
                                 if o.row < r_lo
                                 and isinstance(o.value, str)
                                 and is_total_label(o.value)), None)
                            sub_cell = sheet.cells.get(
                                (r_lo, sub_col))
                            left_inputs = [
                                o for o in by_row.get(r_lo, ())
                                if c_lo <= o.col < sub_col
                                and o.number is not None]
                            if header and sub_cell is not None \
                                    and sub_cell.number is not None \
                                    and left_inputs:
                                add("warning",
                                    "double-counted-subtotal",
                                    cell.ref,
                                    f"{fn}({arg}) includes the "
                                    f"labelled total at "
                                    f"{sub_cell.ref} and the cells "
                                    "to its left, counting them "
                                    "twice")
                                break
                    # =SUM(B1:B3) where B3 is itself the Subtotal
                    # of B1:B2 counts those rows twice. Summing
                    # subtotals alone, or a subtotal plus rows
                    # after it, is legitimate and stays clean.
                    for row in total_label_rows:
                        if c_lo != c_hi:
                            break
                        if not (r_lo <= row <= r_hi) or row == cell.row:
                            continue
                        subtotal_cell = sheet.cells.get((row, c_lo))
                        above = [o for o in by_col.get(c_lo, ())
                                 if r_lo <= o.row < row
                                 and o.row not in total_label_rows
                                 and o.number is not None]
                        if subtotal_cell is not None \
                                and subtotal_cell.number is not None \
                                and above:
                            add("warning", "double-counted-subtotal",
                                cell.ref,
                                f"{fn}({arg}) includes the labelled "
                                f"total at {subtotal_cell.ref} and "
                                "the rows above it, counting them "
                                "twice")
                            break

        if cell.number is not None and re.search(
                r"\(\s*\$?[A-Za-z]{1,3}\$?\d+\s*:\s*\$?[A-Za-z]{1,3}"
                r"\$?\d+\s*,|:\s*[A-Za-z_][A-Za-z0-9_.]*\s*\(|"
                r"\$?[A-Za-z]{1,3}\$?\d+\s+\$?[A-Za-z]{1,3}\$?\d+",
                scrubbed):
            # Reference union/intersection/range-of-ranges shapes
            # the evaluator does not resolve: say so instead of
            # a silent clean.
            expected, _ = _eval_formula(
                formula, sheet, ordered, by_col, by_row)
            if expected is None:
                add("warning", "unresolved-reference", cell.ref,
                    "reference union/intersection could not be "
                    "re-evaluated, so its stored value was not "
                    "verified")
        # Re-evaluate the whole formula against its cached value:
        # aggregates, PRODUCT/SUMPRODUCT, the *IF family, plain
        # arithmetic (=A1-B1, =A1*B1, =A1) and common lookups.
        # A stale cached value must not check silently clean.
        if cell.number is not None and not circular:
            expected, known_error = _eval_formula(
                formula, sheet, ordered, by_col, by_row)
            if expected is None and not known_error and re.fullmatch(
                    r'"(?:[^"]|"")*"', formula.strip()):
                literal = parse_number(
                    formula.strip()[1:-1].replace('""', '"'))
                if literal is None or not _close(cell.number, literal):
                    add("error", "stale-or-wrong-total", cell.ref,
                        f"={formula} is text, but the stored "
                        f"value is {_fmt(cell.number)}")
            elif expected is None and not known_error:
                known_fns = {
                    "SUM", "AVERAGE", "COUNT", "COUNTA", "MIN", "MAX",
                    "PRODUCT", "SUMPRODUCT", "SUMIF", "SUMIFS",
                    "COUNTIF", "COUNTIFS", "AVERAGEIF", "AVERAGEIFS",
                    "MINIFS", "MAXIFS", "IF", "IFERROR", "IFNA",
                    "VLOOKUP", "HLOOKUP", "XLOOKUP", "INDEX", "MATCH",
                    "SUBTOTAL", "AND", "OR", "NOT", "ROUND", "ROUNDUP",
                    "ROUNDDOWN", "TRUNC", "ABS", "INT", "SQRT", "SIGN",
                    "POWER", "MOD", "LEN", "VALUE", "DATE", "TIME",
                    "YEAR", "MONTH", "DAY", "WEEKDAY", "EDATE",
                    "EOMONTH", "NETWORKDAYS", "DATEDIF", "WORKDAY",
                    "CHAR", "CODE", "NA", "INDIRECT", "OFFSET", "NOW",
                    "TODAY", "RAND", "RANDBETWEEN", "RANDARRAY",
                    "WEBSERVICE", "HYPERLINK"}
                unknown_fns = sorted({
                    fn.upper().removeprefix("_XLFN.")
                    for fn in re.findall(
                        r"\b(_xlfn\.[A-Za-z][A-Za-z0-9_.]*|"
                        r"[A-Za-z][A-Za-z0-9_.]*)\s*\(",
                        _scrub_strings(formula), re.IGNORECASE)
                    if fn.upper().removeprefix("_XLFN.")
                    not in known_fns})
                if unknown_fns:
                    add("warning", "unresolved-reference", cell.ref,
                        f"formula uses {', '.join(unknown_fns)}, "
                        "which this checker does not re-evaluate, "
                        "so its stored value was not verified")
                elif scrubbed.strip():
                    # Known function but unresolvable here
                    # (cross-sheet range, whole-grid shape):
                    # never silently clean.
                    add("warning", "unresolved-reference", cell.ref,
                        "formula could not be re-evaluated from "
                        "same-sheet cells, so its stored value "
                        "was not verified")
            if known_error:
                add("error", "stale-or-wrong-total", cell.ref,
                    f"={formula} evaluates to an error but the "
                    f"stored value is {cell.number:g} — the file "
                    "may have been edited without recalculation")
            elif expected is not None and not _close(
                    cell.number, expected):
                note = (" (fullCalcOnLoad is set, so Excel will "
                        "recalculate on open, but other readers "
                        "see the stale value)"
                        if sheet.full_calc_on_load else "")
                add("error", "stale-or-wrong-total", cell.ref,
                    f"={formula} should be {expected:g} but the "
                    f"stored value is {cell.number:g} — the file "
                    f"may have been edited without recalculation"
                    f"{note}")

    findings.extend(_check_labelled_totals(sheet))
    return findings


def _tol(a: float, b: float, n: int = 1) -> bool:
    """Close, with rounding tolerance growing with the row count:
    33.33 x 3 legitimately totals 100.01 after cent rounding."""
    # Capped: uncapped, 1000 rows earn 5.01 of tolerance and a
    # total wrong by 5 checks clean. Cent-rounding slack is a
    # few cents, not a few units.
    return abs(a - b) <= min(0.01 + 0.005 * max(n, 1), 0.11) + \
        1e-9 * max(abs(a), abs(b))


def _total_formula_scale(formula: str):
    """(scale, offset, extra_tol) if a Total-row formula is a
    scaled/offset sum of same-column refs, else None.

    =SUM(B2:B2)+0, /1, ^1, ABS(...), INT(...), IFERROR(...,0)
    and =SUM(B2:B2)*1.05 (tax-inclusive) must not escape the
    labelled-total check: the stored value divided by the
    scale is compared with the numbers above. A genuinely
    different computation (qty*price, a lookup) returns None
    and is verified by re-evaluation instead."""
    try:
        node = _parse_formula(formula)
    except _Unknown:
        return None

    def ok(item):
        if item[0] == "ref":
            return (1.0, 0.0, 0.0)
        if item[0] == "call":
            if item[1] in ("SUM", "SUBTOTAL", "SUMPRODUCT"):
                return (1.0, 0.0, 0.0)
            if item[1] in ("MAX", "MIN", "AVERAGE", "PRODUCT", "COUNT") and len(item[2]) == 1:
                return ok(item[2][0])
            if item[1] in ("ROUND", "ROUNDUP", "ROUNDDOWN",
                           "ABS", "INT", "TRUNC") and item[2]:
                inner = ok(item[2][0])
                if inner is None:
                    return None
                extra = 1.0 if item[1] in ("INT", "TRUNC") else 0.01
                return (inner[0], inner[1], inner[2] + extra)
            if item[1] in ("IFERROR", "IFNA") and item[2]:
                return ok(item[2][0])
            if item[1] == "IF" and len(item[2]) >= 2:
                cond = item[2][0]
                if cond[0] == "bool":
                    chosen = item[2][1] if cond[1] else (
                        item[2][2] if len(item[2]) > 2 else None)
                    return ok(chosen) if chosen else None
                branches = [ok(a) for a in item[2][1:]]
                if branches and all(b is not None
                                    for b in branches) and \
                        len({(b[0], b[1]) for b in branches}) == 1:
                    return branches[0]
                return None
            return None
        if item[0] == "pct":
            inner = ok(item[1])
            if inner is None:
                return None
            return (inner[0] / 100.0, inner[1] / 100.0,
                    inner[2] / 100.0)
        if item[0] == "un":
            inner = ok(item[2])
            if inner is None:
                return None
            sign = -1.0 if item[1] == "-" else 1.0
            return (sign * inner[0], sign * inner[1], inner[2])
        if item[0] == "bin":
            op = item[1]
            if op in "+-":
                left, right = ok(item[2]), ok(item[3])
                if left is not None and right is not None and \
                        left[0] == right[0]:
                    sign = 1.0 if op == "+" else -1.0
                    # =B2+B3 (scale 1) or =SUM(..)-SUM(..) is a
                    # difference of sums, not this column's sum,
                    # unless one side is a plain ref chain the
                    # bounds check already confined to the column.
                    return (left[0], left[1] + sign * right[1],
                            left[2] + right[2])
                if left is not None and item[3][0] == "num":
                    sign = 1.0 if op == "+" else -1.0
                    return (left[0],
                            left[1] + sign * item[3][1], left[2])
                if right is not None and item[2][0] == "num" \
                        and op == "+":
                    return (right[0],
                            right[1] + item[2][1], right[2])
                return None
            if op == "*":
                for main, other in ((item[2], item[3]),
                                    (item[3], item[2])):
                    inner = ok(main)
                    if inner is not None and other[0] == "num" \
                            and other[1] != 0:
                        return (inner[0] * other[1],
                                inner[1] * other[1],
                                inner[2] * abs(other[1]))
                return None
            if op == "/":
                inner = ok(item[2])
                if inner is not None and item[3][0] == "num" \
                        and item[3][1] != 0:
                    return (inner[0] / item[3][1],
                            inner[1] / item[3][1],
                            inner[2] / abs(item[3][1]))
                return None
            if op == "^":
                inner = ok(item[2])
                if inner is not None and item[3][0] == "num" \
                        and item[3][1] == 1:
                    return inner
                return None
        return None

    result = ok(node)
    if result is None or result[0] == 0:
        return None
    return result


def _is_additive_shape(formula: str) -> bool:
    return _total_formula_scale(formula) is not None


def _rate_combo_matches(base, rates, signs, target, n):
    """True if base x prod(1 +/- rate) can equal target.

    Known signs collapse; unknown signs are searched with
    interval pruning so 30 unknown rates cannot build a
    2^30 candidate list (resource cap, not a silent pass:
    a match still has to be exact within tolerance)."""
    factors = []
    for rate, sign in zip(rates, signs):
        if sign < 0:
            factors.append((1 - rate,))
        elif sign > 0:
            factors.append((1 + rate,))
        else:
            factors.append((1 - rate, 1 + rate))
    suffix_lo = [1.0] * (len(factors) + 1)
    suffix_hi = [1.0] * (len(factors) + 1)
    for i in range(len(factors) - 1, -1, -1):
        lo = min(factors[i])
        hi = max(factors[i])
        suffix_lo[i] = suffix_lo[i + 1] * min(lo, hi) \
            if lo >= 0 else suffix_lo[i + 1] * lo
        suffix_hi[i] = suffix_hi[i + 1] * max(lo, hi)
    tol = min(0.01 + 0.005 * max(n, 1), 0.11) + \
        1e-9 * abs(target)
    stack = [(0, base)]
    steps = 0
    while stack:
        i, value = stack.pop()
        steps += 1
        if steps > 200_000:
            return False
        if i == len(factors):
            if abs(value - target) <= tol:
                return True
            continue
        lo = value * suffix_lo[i]
        hi = value * suffix_hi[i]
        if lo > hi:
            lo, hi = hi, lo
        if target < lo - tol or target > hi + tol:
            continue
        for factor in factors[i]:
            stack.append((i + 1, value * factor))
    return False


def _check_labelled_totals(sheet: Sheet) -> list[Finding]:
    """Rows/columns labelled Total whose numbers do not add up.

    Sparse throughout: only rows/columns/cells that exist are
    visited, so one stray value in the far corner of the grid
    cannot turn this into a scan of the whole sheet rectangle.
    Header-aware: price/rate/avg columns and id/year/postal/date
    columns are not amounts and are never totalled as money.
    """
    findings = []
    by_col: dict[int, list[Cell]] = {}
    by_row: dict[int, list[Cell]] = {}
    for cell in sorted(sheet.cells.values(), key=lambda c: (c.row, c.col)):
        by_col.setdefault(cell.col, []).append(cell)
        by_row.setdefault(cell.row, []).append(cell)

    _label_cache = {}

    def label_of(row: int):
        if row in _label_cache:
            return _label_cache[row]
        result = _label_of(row)
        _label_cache[row] = result
        return result

    def _label_of(row: int):
        # The Total label need not be the first text cell:
        # INV-3,Total,999 is a total row. Prefer a label-shaped
        # cell anywhere in the row over the first text cell.
        first_text = None
        for cell in by_row.get(row, ()):
            if isinstance(cell.value, str) and \
                    parse_number(cell.value, sheet.decimal_comma) is None:
                if is_total_label(cell.value):
                    return cell
                if first_text is None:
                    first_text = cell
        return first_text

    def row_is_total(row: int) -> bool:
        cell = label_of(row)
        return bool(cell and is_total_label(cell.value))

    total_rows = {r for r in by_row if row_is_total(r)}
    for _c in sheet.cells.values():
        if _c.merged_bounds and is_total_label(_c.value):
            total_rows.update(range(_c.merged_bounds[0],
                                    _c.merged_bounds[1] + 1))
    _merged_by_col = {}
    for _cell in sheet.cells.values():
        if _cell.merged_bounds:
            for _mc in range(_cell.merged_bounds[2],
                             _cell.merged_bounds[3] + 1):
                _merged_by_col.setdefault(_mc, []).append(_cell)
    _column_cache = {}

    def _column_cells(col):
        if col not in _column_cache:
            cells = list(by_col.get(col, ()))
            seen = {id(o) for o in cells}
            cells += [o for o in _merged_by_col.get(col, ())
                      if id(o) not in seen]
            cells.sort(key=lambda o: o.row)
            _column_cache[col] = cells
        return _column_cache[col]
    ordered = sorted(sheet.cells.values(),
                     key=lambda c: (c.row, c.col))
    # Header text per column: the text cell directly above the
    # first numeric cell, so a title row ("Revenue %") above the
    # real header ("amount") does not poison the whole column.
    header_text = {}
    for col, cells in by_col.items():
        first_numeric = next(
            (c.row for c in cells if c.number is not None), None)
        chosen = None
        for c in cells:
            if isinstance(c.value, str) and \
                    parse_number(c.value, sheet.decimal_comma) is None \
                    and c.row <= 10:
                if first_numeric is not None and c.row < first_numeric:
                    # A unit-only second header line (USD / 元 / $)
                    # must not overwrite the semantic header above
                    # it (discount / tax rate): keep the semantic one.
                    if chosen is not None and re.fullmatch(
                            r"(?:usd|eur|gbp|jpy|twd|cny|hkd|aud|cad|"
                            r"chf|ntd|rmb|nt\$|hk\$|us\$|[$€£¥￥₹₩]|"
                            r"元|圓|円|won|dollars?|%)",
                            normalize_label(c.value).casefold()):
                        continue
                    chosen = c  # keep the lowest text above data
        if chosen is not None:
            header_text[col] = normalize_label(chosen.value).casefold()
    def is_share_col(col, text):
        percent_formatted_early = any(
            isinstance(c.value, str)
            and c.value.strip()[:1] in ("%",)
            for c in by_col.get(col, ()))
        if re.search(r"tax|discount|rate|稅率|折扣|利率", text) \
                and not re.search(r"share|composition|占比|佔比", text) \
                and not percent_formatted_early:
            return False
        if re.search(r"share|composition|proportion|占比|佔比|"
                     r"% of|percent of", text):
            return True
        values = [c.number for c in by_col.get(col, ())
                  if c.number is not None and c.row not in total_rows]
        totals = [c.number for c in by_col.get(col, ())
                  if c.number is not None and c.row in total_rows]
        percent_formatted = any(
            isinstance(c.value, str)
            and c.value.strip()[:1] == "%"
            or isinstance(c.value, str)
            and c.value.strip()[-1:] == "%"
            for c in by_col.get(col, ()))
        if "%" in text or percent_formatted:
            if values and max(values) > 1:
                return True
            if totals and values and max(values) <= 1 \
                    and 0.5 <= totals[0] <= 1.5 \
                    and totals[0] > max(values):
                return True
        return False

    def is_non_amount(col, text):
        if is_share_col(col, text):
            return False
        if re.search(r"amount|revenue|sales|price|qty|quantity|"
                     r"金額|數量|售價", text) and not re.search(
                r"%|\brate\b|avg|average|平均|稅率|折扣率", text):
            return False
        return bool(re.search(
            r"(?<![a-z])date(?![a-z])|(?<![a-z])year(?![a-z])|"
            r"(?<![a-z])zip(?![a-z])|(?<![a-z])code(?![a-z])|"
            r"when|日期|年月日|\bid\b|postal|phone|編號|郵遞|年份|"
            r"avg|average|unit price|%|\brate\b|費率|平均|稅率|率|"
            r"利率|毛利率|折扣率|匯率|discount_rate|tax_rate", text))

    non_amount_cols = {
        col for col, text in header_text.items()
        if is_non_amount(col, text)}
    # Rows that are really a second header line: several year
    # headings, or a repeated header label.
    header_rows = set()
    for row, cells in by_row.items():
        years = [c for c in cells if c.number is not None
                 and c.number == int(c.number)
                 and 1900 <= c.number <= 2099]
        if len(years) >= 2 and row <= 3:
            header_rows.add(row)
    # Stacked tables: a repeated header row (same labels as the
    # first header row, no numbers) starts a new segment; the
    # second table's Total must not inherit the first table.
    _first_header_texts = None
    for row in sorted(by_row):
        texts = [normalize_label(c.value).casefold()
                 for c in by_row[row]
                 if isinstance(c.value, str)
                 and parse_number(c.value, sheet.decimal_comma)
                 is None]
        if _first_header_texts is None:
            if len(texts) >= 2:
                _first_header_texts = set(texts)
            continue
        if len(texts) >= 2 and not any(
                c.number is not None for c in by_row[row]) and \
                (len(set(texts) & _first_header_texts) >= 2
                 or (lambda prev: prev in total_rows)(
                     next((q for q in range(row - 1, 0, -1)
                           if by_row.get(q)), None))):
            # Repeated header, or a new table's header directly
            # after the previous table's Total row (labels may
            # differ entirely: Item,Amount -> Product,Price).
            header_rows.add(row)

    for r in sorted(total_rows):
        _check_deadline()
        label = label_of(r)
        label_col = label.col if label else None
        label_multiplier = 1000.0 if label and re.search(
            r"000s|千元|仟元", label.value) else 1.0
        is_subtotal = bool(label and re.search(
            r"sub[\s-]*total|小計|小计|소계", label.value,
            re.IGNORECASE))
        for cell in by_row.get(r, ()):
            if cell.col in non_amount_cols or cell.is_date_format:
                continue
            cell_value = cell.number
            if cell.formula:
                # A Total row whose own formula sums too short a
                # range (=SUM(B2:B2) over B2:B3) must be checked
                # against the numbers above, not skipped. Only
                # when the formula references this column above
                # (or nothing): a total pulled from elsewhere is
                # not this column's sum.
                bounds = _formula_ref_bounds(cell.formula, sheet)
                scale_info = _total_formula_scale(cell.formula)
                if scale_info is None:
                    continue
                if bounds is None or any(
                        c_lo != cell.col or c_hi != cell.col
                        or r_hi >= r
                        for _r_lo, r_hi, c_lo, c_hi in bounds):
                    # A pure same-sheet reference (=C1, =C1+0)
                    # copied from one input cell does not escape:
                    # it still claims to be this column's total.
                    # A SUM over another column, or a cross-sheet
                    # pull, is a different claim and is skipped.
                    if bounds is None:
                        # =SUM(Short) where Short is a defined
                        # name/table column over part of this
                        # column: resolve it, do not escape.
                        resolved = []
                        for arg in re.findall(
                                r"\b(?:SUM|SUBTOTAL)\s*\(\s*"
                                r"([A-Za-z_][A-Za-z0-9_.]*"
                                r"(?:\[[^\]]+\])?)",
                                _scrub_strings(cell.formula),
                                re.IGNORECASE):
                            found = _arg_bounds(arg, sheet)
                            if found is not None:
                                resolved.append(found)
                        if not resolved or any(
                                c_lo != cell.col or c_hi != cell.col
                                or r_hi >= r
                                for _r_lo, r_hi, c_lo, c_hi
                                in resolved):
                            continue
                    elif re.search(
                            r"\b(?:SUM|SUBTOTAL)\s*\(",
                            _scrub_strings(cell.formula),
                            re.IGNORECASE):
                        continue
                formula_scale, formula_offset, formula_tol = \
                    scale_info
                if cell_value is None:
                    cell_value, _ = _eval_formula(
                        cell.formula, sheet, ordered, by_col, by_row)
            if cell_value is None and isinstance(cell.value, str) \
                    and cell.value.strip().casefold() in (
                        "-", "—", "–", "n/a", "na", "null", "tbd"):
                # A dash total claims zero; over non-zero inputs
                # that is a mismatch, over +100/-100 it is clean.
                cell_value = 0.0
            if cell_value is None:
                continue
            if not cell.formula:
                formula_scale, formula_offset, formula_tol = \
                    1.0, 0.0, 0.0
            # "amount (000s)" in the column header plus
            # "Total (000s)" means the data is already in
            # thousands; scaling again manufactures a mismatch
            # whose message contradicts itself.
            multiplier = label_multiplier
            if multiplier != 1.0 and re.search(
                    r"000s|千元|仟元",
                    header_text.get(cell.col, "")):
                multiplier = 1.0
            target = (cell_value - formula_offset) \
                / formula_scale * multiplier
            columns = [cell.col]
            if cell.merged_bounds:
                # A merged total spans columns; its inputs may
                # sit under any of them.
                for merged_col in range(cell.merged_bounds[2],
                                        cell.merged_bounds[3] + 1):
                    if merged_col not in columns:
                        columns.append(merged_col)
            if label_col is not None and label_col != cell.col:
                columns.append(label_col)
            verdict = None
            # Stacked table segment: rows at/above the last
            # repeated header before this total belong to the
            # previous table.
            segment_start = max(
                (row for row in header_rows if row < r), default=0)
            for col in columns:
                if col in non_amount_cols:
                    continue
                above, above_no_year, visible, non_text = [], [], [], []
                currencies, unknown = set(), False
                column_cells = _column_cells(col)
                for other in column_cells:
                    if other.row >= r:
                        break
                    if other.row <= segment_start:
                        continue
                    if other.row in total_rows or \
                            other.row in header_rows:
                        continue
                    if other.is_date_format:
                        continue
                    _ol = label_of(other.row)
                    if (isinstance(other.value, str)
                            and other.value.strip().endswith("%")
                            or other.is_percent_format) and _ol \
                            and _RATE_WORDS.search(
                                normalize_label(_ol.value)
                                .casefold()):
                        continue  # rate row, not an amount
                    if other.formula and other.value is None:
                        # An uncached formula above may still be
                        # re-evaluable (CSV totals, =A1*B1 rows).
                        evaluated, _ = _eval_formula(
                            other.formula, sheet, ordered,
                            by_col, by_row)
                        if evaluated is None:
                            unknown = True
                        else:
                            above.append(evaluated)
                            above_no_year.append(evaluated)
                            if other.row not in sheet.hidden_rows:
                                visible.append(evaluated)
                            non_text.append(evaluated)
                    elif other.number is not None:
                        above.append(other.number)
                        if not (other.row <= 2
                                and other.number == int(other.number)
                                and 1900 <= other.number <= 2099):
                            above_no_year.append(other.number)
                        if other.row not in sheet.hidden_rows:
                            visible.append(other.number)
                        if not other.is_text:
                            non_text.append(other.number)
                        cur = currency_of(other.value) \
                            or other.format_currency
                        if cur:
                            currencies.add(cur)
                        # Currency in an adjacent column:
                        # a,USD,100 / b,EUR,100 / Total,,200.
                        for neighbour in by_row.get(other.row, ()):
                            if neighbour.col != col and isinstance(
                                    neighbour.value, str):
                                marker = neighbour.value.strip().strip("()")
                                chinese = {
                                    "新台幣": "TWD", "台幣": "TWD",
                                    "人民幣": "CNY", "美元": "USD",
                                    "歐元": "EUR", "日圓": "JPY",
                                    "日元": "JPY", "港幣": "HKD",
                                    "英鎊": "GBP", "韓元": "KRW",
                                }.get(marker)
                                if chinese:
                                    currencies.add(chinese)
                                elif re.fullmatch(
                                        r"[A-Za-z]{3}|NT\$|HK\$|US\$|"
                                        r"[$€£¥￥₹₩]", marker):
                                    code = normalize_currency(marker)
                                    if code in _KNOWN_CURRENCIES \
                                            or code == "¥":
                                        currencies.add(code)
                cur = currency_of(cell.value) or cell.format_currency
                if cur:
                    currencies.add(cur)
                header_text_col = header_text.get(col, "")
                header_cur = currency_of(
                    header_text_col.split("(")[-1].rstrip(")")) \
                    if "(" in header_text_col else None
                if header_cur is None:
                    suffix = re.search(
                        r"\b(USD|EUR|GBP|JPY|TWD|CNY|HKD|AUD|CAD|"
                        r"CHF|NTD|RMB)\s*$", header_text_col,
                        re.IGNORECASE)
                    if suffix:
                        header_cur = normalize_currency(suffix.group(1))
                if header_cur:
                    currencies.add(header_cur)
                if unknown:
                    continue
                if "¥" in currencies and currencies & {"JPY", "CNY"}:
                    currencies.discard("¥")  # ¥ is JPY or CNY
                if len(currencies) > 1:
                    verdict = ("mixed", currencies)
                    break
                candidates = [above, above_no_year, visible, non_text]
                # Signed composition: Subtotal/Discount/Tax rows
                # and A/Discount/Total deduct the discount row;
                # the bare sum must not make a wrong total clean.
                signed = []
                percent_row = False
                last_total = max(
                    (row for row in total_rows
                     if segment_start < row < r),
                    default=None)
                total_label_text = normalize_label(
                    label.value).casefold() if label else ""
                contextual_ok = bool(
                    _NET_LABEL.search(total_label_text)
                    or last_total is not None
                    or any(re.search(
                        r"gross|opening|beginning|balance|debit|期初|應發|薪資|庫存|stock|inventory",
                        normalize_label(
                            label_of(row).value).casefold()
                        if label_of(row) else "")
                        for row in by_row if row < r
                        and not re.search(
                            r"shrinkage|盤虧",
                            normalize_label(
                                label_of(row).value).casefold()
                            if label_of(row) else "")))
                salary_ok = bool(_SALARY_CONTEXT.search(
                    total_label_text)) or any(
                    _SALARY_CONTEXT.search(normalize_label(
                        label_of(row).value).casefold())
                    if label_of(row) else ""
                    for row in by_row
                    if (last_total or 0) <= row < r)
                inventory_ctx = bool(re.search(
                    r"庫存|stock|inventory", total_label_text)) or any(
                    re.search(
                        r"opening|purchases|期初庫存|庫存|進貨",
                        normalize_label(
                            label_of(row).value).casefold()
                        if label_of(row) else "")
                    for row in by_row if row < r)
                tax_pct_base = None
                excl_tax = bool(_EXCL_TAX.search(total_label_text))
                excl_seen = False
                _ship_before_tax = 0.0
                _tax_rate_after_ship = 0.0
                _unknown_pct_delta = 0.0
                _pending_pct = []
                cumulative = False
                _prev_total_value = None
                _segment_signed = []
                # Cumulative detection needs the raw segment rows
                # that the signed builder below skips (they are
                # already inside their subtotal).
                _pre_prev, _pre_seg = None, []
                for _o in column_cells:
                    if _o.row >= r or _o.row <= segment_start \
                            or _o.row in header_rows:
                        continue
                    _v = _o.number
                    if _v is None:
                        continue
                    if _o.row in total_rows:
                        if _pre_prev is not None and _pre_seg \
                                and _tol(_v, _pre_prev
                                         + sum(_pre_seg),
                                         len(_pre_seg) + 1) \
                                and not _tol(_v, sum(_pre_seg),
                                             len(_pre_seg)):
                            cumulative = True
                        _pre_prev, _pre_seg = _v, []
                    else:
                        _lc = label_of(_o.row)
                        _ll = normalize_label(_lc.value).casefold() \
                            if _lc else ""
                        _pre_seg.append(
                            -abs(_v) if _is_subtractive(
                                _ll, True, salary_ok) else _v)
                for other in column_cells:
                    if other.row >= r or other.row in header_rows:
                        continue
                    if other.row <= segment_start:
                        continue
                    if last_total is not None and \
                            other.row < last_total and \
                            other.row not in total_rows and not (
                                isinstance(other.value, str)
                                and other.value.strip()
                                .endswith("%")):
                        # Raw inputs are already inside their
                        # subtotal; earlier subtotals themselves
                        # still compose a multi-section total
                        # (100 + 50 - discount), not just the last.
                        # A percent rate row before the subtotal
                        # still applies to it (rate before base).
                        continue
                    if is_subtotal and last_total is not None \
                            and other.row == last_total:
                        continue  # this subtotal is its own segment
                    value = other.number
                    if value is None and other.formula:
                        value, _ = _eval_formula(
                            other.formula, sheet, ordered,
                            by_col, by_row)
                    if value is None:
                        continue
                    label_cell = label_of(other.row)
                    row_label = normalize_label(
                        label_cell.value).casefold() \
                        if label_cell is not None else ""
                    # A bare 0.5 tax/discount row is 0.5 of
                    # currency, not 50%: only a % sign, percent
                    # format, or an explicit rate label makes
                    # it a rate.
                    # Explicit rate label: 5 means 5%, 0.05 means
                    # 5%, 150 means 150% -- same magnitude rule
                    # as row rate columns. A bare tax/discount
                    # amount (Tax,0.5) stays an amount.
                    rate_labelled = bool(_RATE_WORDS.search(
                        row_label)) and bool(
                        re.search(r"\brate\b|率", row_label)
                        or ("%" in row_label
                            and abs(value) <= 100))
                    is_pct = (isinstance(other.value, str)
                              and other.value.strip().endswith("%")) \
                        or other.is_percent_format \
                        or (rate_labelled and signed and value != 0)
                    pct_value = value
                    if is_pct and not other.is_percent_format and \
                            not (isinstance(other.value, str)
                                 and other.value.strip()
                                 .endswith("%")) and \
                            abs(value) > 1:
                        pct_value = value / 100.0
                    subtractive_row = _is_subtractive(
                        row_label, contextual_ok, salary_ok) or (
                        inventory_ctx and re.search(
                            r"\bsold\b|damaged|spoilage|shrinkage|usage|"
                        r"write-?offs?|transfers? out|耗損|"
                            r"銷貨|出貨|損壞|報廢|盤虧", row_label))
                    if re.search(r"gross profit|毛利",
                                 total_label_text) and \
                            re.search(
                                r"cogs|cost of (?:goods|sales|revenue)|^cost$|銷貨成本|營業成本",
                                row_label):
                        subtractive_row = True
                    if re.search(
                            r"net (?:income|profit)|淨利|淨收入",
                            total_label_text) and re.search(
                            r"operating expenses?|expenses?|cogs|"
                            r"cost of (?:goods|sales|revenue)|opex|sg&a|g&a|"
                            r"depreciation|amortization|royalt(?:y|ies)|"
                            r"營業費用|費用|銷貨成本",
                            row_label):
                        subtractive_row = True
                    if inventory_ctx and re.search(
                            r"returns?\b|退貨入庫|銷貨退回入庫",
                            row_label) and not _RETURN_COST.search(
                            row_label) and not re.search(
                            r"purchase returns?|進貨退回",
                            row_label):
                        # Returned goods go back into stock.
                        subtractive_row = False
                    if excl_tax and other.row not in total_rows \
                            and _excluded_component(
                                total_label_text, row_label):
                        # Total excl. tax: the tax row is shown
                        # for information; it neither adds nor
                        # deducts. Including it is the cheat.
                        excl_seen = True
                        continue
                    if is_pct and other.row not in total_rows \
                            and not signed \
                            and _RATE_WORDS.search(row_label):
                        # Rate row before its base row.
                        _pending_pct.append((
                            pct_value,
                            _rate_sign(row_label, salary_ok,
                                       inventory_ctx,
                                       total_label_text),
                            bool(_TAX_LIKE.search(row_label))))
                        percent_row = True
                        continue
                    if is_pct and other.row not in total_rows \
                            and (_RATE_WORDS.search(row_label)
                                 or (isinstance(other.value, str)
                                     and other.value.strip()
                                     .endswith("%"))
                                 or other.is_percent_format) \
                            and signed:
                        # Tax 5% / Discount 10% row in a summary
                        # block: a rate on the running subtotal,
                        # not 0.05 of currency. Authoritative:
                        # the bare sum (100.05) must not pass.
                        # Dual taxes (GST+PST) both apply to
                        # the subtotal, not compounded; a tax
                        # after a discount applies to the
                        # discounted base.
                        tax_like = bool(_TAX_LIKE.search(row_label))
                        if tax_like and tax_pct_base is not None:
                            base = tax_pct_base
                        else:
                            base = sum(signed)
                            tax_pct_base = base if tax_like else None
                        sign = _rate_sign(
                            row_label, salary_ok, inventory_ctx,
                            total_label_text)
                        if sign == 0:
                            _unknown_pct_delta += \
                                base * pct_value
                        if tax_like and _ship_before_tax:
                            _tax_rate_after_ship += pct_value
                        delta = base * pct_value * (
                            -1 if sign < 0 else 1)
                        signed.append(delta)
                        _segment_signed.append(delta)
                        percent_row = True
                    elif subtractive_row:
                        signed.append(-abs(value))
                        _segment_signed.append(-abs(value))
                        tax_pct_base = None
                    else:
                        if other.row in total_rows:
                            # Cumulative subtotal: value already
                            # includes the previous subtotal plus
                            # this segment. It replaces, never
                            # adds to, the earlier subtotal.
                            if (cumulative and
                                    _prev_total_value is not None) \
                                    or (len(signed) >= 2 and _tol(
                                        value, sum(signed),
                                        len(signed))):
                                # Cumulative, including a
                                # percent-composed subtotal:
                                # it replaces its components.
                                cumulative = True
                                signed = [value]
                            else:
                                signed.append(value)
                            _prev_total_value = value
                            _segment_signed = []
                            if _pending_pct:
                                _tb = None
                                for _pv, _ps, _pt in _pending_pct:
                                    if _pt and _ps > 0:
                                        _b = _tb if _tb is not None \
                                            else value
                                        signed.append(_b * _pv)
                                        _tb = _b
                                    else:
                                        signed.append(
                                            value * _pv
                                            * (-1 if _ps < 0 else 1))
                                _pending_pct = []
                        else:
                            signed.append(value)
                            _segment_signed.append(value)
                            if _pending_pct:
                                _tb = None
                                for _pv, _ps, _pt in _pending_pct:
                                    if _pt and _ps > 0:
                                        _b = _tb if _tb is not None \
                                            else value
                                        signed.append(_b * _pv)
                                        _tb = _b
                                    else:
                                        signed.append(
                                            value * _pv
                                            * (-1 if _ps < 0 else 1))
                                _pending_pct = []
                            if re.search(
                                    r"shipping|freight|fee|運費|"
                                    r"手續費", row_label):
                                _ship_before_tax += value
                            tax_pct_base = None
                signed_authoritative = (
                    (len(signed) >= 2 and (
                        any(v < 0 for v in signed)
                        or percent_row))
                    or excl_seen or cumulative) \
                    and not (re.search(
                        r"gross|毛額|總額未扣", total_label_text)
                        and not re.search(
                            r"gross (?:profit|pay|sales|revenue)",
                            total_label_text))
                if signed_authoritative:
                    # Signed candidate is authoritative when a
                    # subtractive/percent row exists: drop bare
                    # sums, segments and x100 scalings that would
                    # bless forgetting the deduction.
                    candidates = [signed]
                    if _ship_before_tax and _tax_rate_after_ship:
                        # Tax-exempt shipping is a legitimate
                        # second tax base (both clean); omitting
                        # the tax entirely still flags.
                        candidates.append(
                            [sum(signed) - _ship_before_tax
                             * _tax_rate_after_ship, 0.0])
                    if _unknown_pct_delta:
                        candidates.append(
                            [sum(signed)
                             - 2 * _unknown_pct_delta, 0.0])
                # Summary block: Subtotal/Tax rows above compose
                # the Total even when each is itself a total row.
                parts = [c.number for row in sorted(total_rows)
                         if segment_start < row < r
                         for c in by_col.get(col, ())
                         if c.row == row and c.number is not None]
                if cumulative and parts:
                    parts = parts[-1:]
                if len(parts) >= 2 and not signed_authoritative:
                    candidates.append(parts)
                # Summary block: Subtotal, then Tax/Shipping
                # rows, then Total. The total composes the last
                # subtotal plus the rows after it, not the raw
                # inputs and not the tax row alone.
                prev_total = max(
                    (row for row in total_rows
                     if segment_start < row < r),
                    default=None)
                if prev_total is not None and not is_subtotal:
                    block = [c.number for c in by_col.get(col, ())
                             if c.row == prev_total
                             and c.number is not None]
                    block += [c.number for c in by_col.get(col, ())
                              if prev_total < c.row < r
                              and c.number is not None
                              and c.row not in header_rows
                              and not (excl_tax
                                       and _excluded_component(
                                           total_label_text,
                                           normalize_label(
                                               label_of(c.row)
                                               .value).casefold()
                                           if label_of(c.row)
                                           else ""))]
                    if len(block) >= 2 and not signed_authoritative:
                        candidates.append(block)
                # Multi-section sheets: the second Subtotal sums
                # only its own section (rows after the previous
                # total row), not every number above it. Limited
                # to subtotal labels so a grand Total that merely
                # equals the last section still flags.
                if is_subtotal:
                    prev = max((row for row in total_rows
                                if segment_start < row < r),
                               default=None)
                    if prev is not None:
                        segment = []
                        for o in by_col.get(col, ()):
                            if prev < o.row < r \
                                    and o.number is not None \
                                    and o.row not in header_rows:
                                seg_label = label_of(o.row)
                                seg_text = normalize_label(
                                    seg_label.value).casefold() \
                                    if seg_label else ""
                                segment.append(
                                    -abs(o.number)
                                    if _is_subtractive(
                                        seg_text, True, salary_ok)
                                    else o.number)
                        if segment and not (
                                signed_authoritative and any(
                                    v < 0 for v in segment)
                                and segment != signed):
                            candidates.append(segment)
                # Total at the top: amounts below it.
                if len(above_no_year) < 1 \
                        and not signed_authoritative:
                    below = [o.number for o in by_col.get(col, ())
                             if o.row > r and o.number is not None
                             and o.row not in total_rows]
                    if len(below) >= 2:
                        candidates.append(below)
                if not signed_authoritative and above_no_year \
                        and is_share_col(
                            col, header_text.get(col, "")) \
                        and all(0 <= v <= 1 for v in above_no_year):
                    # Share fractions 0.4 + 0.6 labelled Total 100.
                    candidates.append(
                        [v * 100 for v in above_no_year])
                if not signed_authoritative and signed and \
                        last_total is not None and len([
                            row for row in total_rows
                            if row < r]) == 1:
                    candidates.append(signed)
                usable = [c for c in candidates if len(c) >= 1]
                if not usable or max(len(c) for c in usable) < 1:
                    continue
                if is_share_col(col, header_text.get(col, "")):
                    # Percent-points (33.3) round at 0.05/row;
                    # fractions (0.333) at 0.0005/row.
                    scale = 0.05 if above_no_year and \
                        max(above_no_year) > 1 else 0.0005
                    share_tol = min(
                        scale * max(len(above_no_year), 1)
                        + scale / 5, 0.11 if scale > 0.001 else 0.0011)
                else:
                    share_tol = None
                def close_enough(candidate):
                    if share_tol is not None:
                        return abs(target - sum(candidate)) <= share_tol
                    return _tol(target, sum(candidate),
                                len(candidate)) or abs(
                        target - sum(candidate)) <= formula_tol

                if any(close_enough(c) for c in usable
                       if len(c) >= 2 or c is above_no_year
                       or c is signed):
                    if visible and above and \
                            _tol(target, sum(visible), len(visible)) \
                            and not _tol(target, sum(above), len(above)):
                        verdict = ("hidden", None)
                    else:
                        verdict = "ok"
                    break
                if signed_authoritative or (
                        signed and last_total is not None
                        and len([row for row in total_rows
                                 if row < r]) == 1):
                    verdict = (len(signed), sum(signed))
                    break
                below_candidates = [c for c in usable
                                    if len(c) >= 2]
                if not above_no_year and below_candidates \
                        and len(total_rows) == 1:
                    verdict = (len(below_candidates[0]),
                               sum(below_candidates[0]), "below")
                    break
                if len(above_no_year) >= 1:
                    verdict = (len(above_no_year), sum(above_no_year))
                    break
            if verdict == "hidden":
                findings.append(Finding(
                    "warning", "hidden-in-aggregate", sheet.name,
                    cell.ref,
                    "labelled total matches only the visible rows; "
                    "hidden rows above it are excluded"))
            elif isinstance(verdict, tuple) and verdict[0] == "mixed":
                findings.append(Finding(
                    "warning", "mixed-currency", sheet.name, cell.ref,
                    "total mixes currencies ("
                    + ", ".join(sorted(verdict[1]))
                    + "); conversion cannot be verified"))
            elif verdict not in (None, "ok"):
                count, total = verdict[0], verdict[1]
                direction = verdict[2] if len(verdict) > 2 \
                    else "above"
                findings.append(Finding(
                    "error", "total-mismatch", sheet.name, cell.ref,
                    f"labelled total is {_fmt(cell_value)} but "
                    f"the {count} numbers {direction} add up to "
                    f"{_fmt(total * formula_scale + formula_offset)}"))
    # Duration totals: 1:30 + 2:30 labelled Total 5:00. Times
    # are not amounts, so this only fires when the total and at
    # least two cells above it are all H:MM[:SS] durations.
    def duration_of(cell):
        if not isinstance(cell.value, str) or cell.formula:
            return None
        match = re.fullmatch(
            r"([+-]?)(\d+):([0-5]\d)(?::([0-5]\d))?",
            cell.value.strip())
        if not match:
            return None
        sign = -1 if match.group(1) == "-" else 1
        return sign * (int(match.group(2))
                       + int(match.group(3)) / 60
                       + int(match.group(4) or 0) / 3600)

    for r in sorted(total_rows):
        for cell in by_row.get(r, ()):
            total_duration = duration_of(cell)
            if total_duration is None:
                continue
            above = [duration_of(o) for o in by_col.get(cell.col, ())
                     if o.row < r and o.row not in total_rows]
            above = [d for d in above if d is not None]
            prev_total = max((row for row in total_rows if row < r),
                             default=None)
            segment = [duration_of(o)
                       for o in by_col.get(cell.col, ())
                       if prev_total is not None
                       and prev_total < o.row < r
                       and o.row not in total_rows]
            segment = [d for d in segment if d is not None]
            candidates = [c for c in (above, segment) if len(c) >= 2]
            if candidates and all(
                    abs(total_duration - sum(c)) > 1 / 120
                    for c in candidates):
                above = segment if len(segment) >= 2 else above
                findings.append(Finding(
                    "error", "total-mismatch", sheet.name, cell.ref,
                    f"labelled total is {cell.value.strip()} but "
                    f"the {len(above)} durations above add up to "
                    f"{sum(above):g} hours"))

    # Duration row totals: a,b,Total / 1:30,2:30,5:00.
    for c, header_row in sorted({
            (cell.col, row) for row in by_row
            for cell in by_row.get(row, ())
            if isinstance(cell.value, str)
            and is_total_label(cell.value)
            and sum(1 for o in by_row[row]
                    if isinstance(o.value, str)
                    and parse_number(o.value,
                                     sheet.decimal_comma)
                    is None) >= 2}):
        for cell in by_col.get(c, ()):
            if cell.row <= header_row:
                continue
            total_duration = duration_of(cell)
            if total_duration is None:
                continue
            left_cells_d = [o for o in by_row.get(cell.row, ())
                            if o.col < c]
            left_durations = [duration_of(o) for o in left_cells_d]
            left_durations = [d for d in left_durations
                              if d is not None]
            header_by_col_d = {
                o.col: o.value for o in by_row.get(header_row, ())
                if isinstance(o.value, str)}
            subtotal_cols_d = [
                o.col for o in left_cells_d
                if is_total_label(header_by_col_d.get(o.col, ""))
                and re.search(r"sub|小計|小计|소계",
                              header_by_col_d.get(o.col, ""),
                              re.IGNORECASE)]
            segment_d = []
            if subtotal_cols_d:
                keep = max(subtotal_cols_d)
                segment_d = [duration_of(o) for o in left_cells_d
                             if o.col >= keep]
                segment_d = [d for d in segment_d if d is not None]
            cand_d = [x for x in (left_durations, segment_d)
                      if len(x) >= 2]
            if cand_d and all(
                    abs(total_duration - sum(x)) > 1 / 120
                    for x in cand_d):
                left_durations = segment_d \
                    if len(segment_d) >= 2 else left_durations
                findings.append(Finding(
                    "error", "total-mismatch", sheet.name, cell.ref,
                    f"row total is {cell.value.strip()} but the "
                    f"{len(left_durations)} durations to its left "
                    f"add up to {sum(left_durations):g} hours"))
    # Total column: a header row (at least two text labels, so
    # a summary-block "Total,100" row is not a header) anywhere
    # in the sheet -- stacked tables repeat headers below row 10.
    header_total_cols = sorted({
        (cell.col, row) for row in by_row
        for cell in by_row.get(row, ())
        if isinstance(cell.value, str)
        and is_total_label(cell.value)
        and sum(1 for o in by_row[row]
                if isinstance(o.value, str)
                and parse_number(o.value, sheet.decimal_comma)
                is None) >= 2})
    _base_header_text = dict(header_text)
    _base_non_amount = set(non_amount_cols)
    for c, header_row in header_total_cols:
        _check_deadline()
        # This table's own headers win over the first table's,
        # and it only governs rows until the next header row
        # for the same total column (stacked tables).
        header_text = dict(_base_header_text)
        for o in by_row.get(header_row, ()):
            if isinstance(o.value, str) and parse_number(
                    o.value, sheet.decimal_comma) is None:
                header_text[o.col] = normalize_label(
                    o.value).casefold()
        non_amount_cols = {
            col for col, text in header_text.items()
            if is_non_amount(col, text)}
        _next_header = min(
            (row for col2, row in header_total_cols
             if col2 == c and row > header_row),
            default=None)
        for cell in by_col.get(c, ()):
            if cell.row <= header_row or cell.is_date_format:
                continue
            if _next_header is not None \
                    and cell.row >= _next_header:
                continue
            cell_value = cell.number
            if cell.formula:
                bounds = _formula_ref_bounds(cell.formula, sheet)
                if bounds is None:
                    # =SUM(RowAmt) / =SUM(Table1[Amount]): resolve
                    # the name/table instead of escaping the row
                    # total check.
                    resolved = []
                    for arg in re.findall(
                            r"([A-Za-z_][A-Za-z0-9_.]*"
                            r"(?:\[[^\]]+(?:\]\[[^\]]+)?\])?)",
                            _scrub_strings(cell.formula)):
                        found = _arg_bounds(arg, sheet)
                        if found is not None:
                            resolved.append(found)
                    bounds = resolved or None
                if bounds is None or any(
                        r_lo != cell.row or r_hi != cell.row
                        or c_hi >= c
                        for r_lo, r_hi, c_lo, c_hi in bounds):
                    continue
                if cell_value is None:
                    cell_value, _ = _eval_formula(
                        cell.formula, sheet, ordered, by_col, by_row)
            if cell_value is None:
                continue
            left_cells = [o for o in by_row.get(cell.row, ())
                          if o.col < c and o.col not in non_amount_cols
                          or (o.col < c and o.number is not None
                              and abs(o.number) < 1)]
            left_cells = [o for o in by_row.get(cell.row, ())
                          if o.col < c]
            def effective(o):
                if o.number is not None:
                    return o.number
                if o.formula:
                    value, _ = _eval_formula(
                        o.formula, sheet, ordered, by_col, by_row)
                    return value
                return None

            if any(o.formula and effective(o) is None
                   for o in left_cells):
                continue
            def _is_rate_cell(o):
                if effective(o) is None:
                    return False
                if o.is_percent_format or (
                        isinstance(o.value, str)
                        and o.value.strip().endswith("%")):
                    return True
                header = header_text.get(o.col, "")
                if re.search(r"fx|exchange|匯率", header):
                    return False  # FX rate is a multiplier
                if effective(o) == 0:
                    return False
                # Qualified rate label, any magnitude: interest/
                # markup/surcharge/fee/tax rate 5 = 5%, 150 =
                # 150%, 0.05 = 5%. Chinese 折讓率/優惠率/退款率
                # likewise. A bare "rate" stays a multiplier.
                if _RATE_LABEL.search(header) and \
                        _RATE_WORDS.search(header):
                    return True
                if "%" in header and _RATE_WORDS.search(header):
                    return True
                # Bare fractional tax/discount: tax 0.05 is a
                # 5% rate, not 0.05 of currency. Fee/shipping
                # fractions stay amounts.
                return abs(effective(o)) < 1 and bool(re.search(
                    r"tax|discount|withholding|vat|gst|pst|hst|"
                    r"qst|commission|rebate|markdown|credits?|"
                    r"returns?|稅|折扣|折讓|優惠|退款|回扣",
                    header))

            def _rate_value(o):
                # "100%" and percent-formatted 1.0 are already
                # the fraction 1.0; dividing again makes 0.01.
                if o.is_percent_format or (
                        isinstance(o.value, str)
                        and o.value.strip().endswith("%")):
                    return effective(o)
                return effective(o) / 100.0 \
                    if abs(effective(o)) > 1 or (
                        abs(effective(o)) == 1 and "%" in
                        header_text.get(o.col, "")) \
                    else effective(o)

            left = [effective(o) for o in left_cells
                    if effective(o) is not None
                    and o.col not in non_amount_cols
                    and not o.is_date_format
                    and not _is_rate_cell(o)]
            rate_cells = [o for o in left_cells
                          if _is_rate_cell(o)]
            rates = [_rate_value(o) for o in rate_cells]
            rate_signs = []
            _salary_row = bool(_SALARY_CONTEXT.search(
                header_text.get(c, ""))) or any(
                _SALARY_CONTEXT.search(
                    header_text.get(o.col, ""))
                for o in left_cells)
            _inv_early = any(re.search(
                r"inventory|stock|opening|beginning|purchases|庫存|期初|進貨",
                header_text.get(o.col, ""))
                for o in left_cells) or bool(re.search(
                r"inventory|stock|庫存",
                header_text.get(c, "")))
            for o in rate_cells:
                rate_signs.append(_rate_sign(
                    header_text.get(o.col, ""), _salary_row,
                    _inv_early, header_text.get(c, "")))
            # Percent composition row: A%,B%,Total 40%,30%,100%
            # where every numeric input is a percent column.
            pct_values = [effective(o) for o in left_cells
                          if effective(o) is not None
                          and "%" in header_text.get(o.col, "")]
            if not left and len(pct_values) >= 2:
                if not _tol(cell_value, sum(pct_values),
                            len(pct_values)):
                    findings.append(Finding(
                        "error", "total-mismatch", sheet.name,
                        cell.ref,
                        f"row total is {cell_value:g} but the "
                        f"percentages to its left add up to "
                        f"{sum(pct_values):g}"))
                continue
            multipliers_early = [
                effective(o) for o in left_cells
                if effective(o) is not None
                and not _is_rate_cell(o)
                and o.col in non_amount_cols
                and abs(effective(o)) >= 1
                and not re.search(
                    r"\bid\b|sku|code|year|date|phone|postal|"
                    r"zip|編號|年份|日期",
                    header_text.get(o.col, ""))]
            # A Subtotal column to the left already includes the
            # columns before it: price,Subtotal,tax,Total checks
            # Subtotal+tax, not price+Subtotal+tax (double count).
            subtotal_cols = [o.col for o in left_cells
                             if effective(o) is not None
                             and is_total_label(
                                 header_text.get(o.col, ""))
                             and re.search(
                                 r"sub|小計|小计|소계",
                                 header_text.get(o.col, ""))]
            _prev_subtotal_value = None
            if subtotal_cols:
                _prev_subtotal_value = effective(next(
                    o for o in left_cells
                    if o.col == max(subtotal_cols)))
                keep_from = max(subtotal_cols)
                total_is_subtotal = bool(re.search(
                    r"sub|小計|小计|소계",
                    header_text.get(c, ""), re.IGNORECASE))
                if total_is_subtotal:
                    # This subtotal covers only its segment:
                    # cells after the previous subtotal column.
                    left_cells = [o for o in left_cells
                                  if o.col > keep_from]
                elif len(subtotal_cols) >= 2:
                    # Cumulative subtotal (last = previous +
                    # segment) replaces earlier subtotals;
                    # segment subtotals compose by addition.
                    _sub_vals = [
                        effective(o) for o in left_cells
                        if o.col in subtotal_cols]
                    _between = [
                        (-abs(effective(o))
                         if _is_subtractive(
                             header_text.get(o.col, ""), True,
                             _salary_row)
                         else effective(o))
                        for o in left_cells
                        if subtotal_cols[-2] < o.col
                        < subtotal_cols[-1]
                        and effective(o) is not None
                        and not _is_rate_cell(o)]
                    if len(_sub_vals) >= 2 and _between and \
                            _tol(_sub_vals[-1],
                                 _sub_vals[-2] + sum(_between),
                                 len(_between) + 1) and \
                            not _tol(_sub_vals[-1],
                                     sum(_between),
                                     len(_between)):
                        left_cells = [o for o in left_cells
                                      if o.col >= keep_from]
                    else:
                        left_cells = [o for o in left_cells
                                      if o.col in subtotal_cols
                                      or o.col > keep_from]
                else:
                    left_cells = [o for o in left_cells
                                  if o.col >= keep_from]
                left = [effective(o) for o in left_cells
                        if effective(o) is not None
                        and o.col not in non_amount_cols
                        and not o.is_date_format
                        and not _is_rate_cell(o)]
                rate_cells = [o for o in rate_cells
                              if o in left_cells]
                rates = [_rate_value(o) for o in rate_cells]
                rate_signs = rate_signs[-len(rates):] if rates \
                    else []
            # Total excl. tax/VAT/shipping/discount: the excluded
            # component is displayed but not composed.
            _total_hdr_early = header_text.get(c, "")
            excl_seen = any(
                _excluded_component(
                    _total_hdr_early,
                    header_text.get(o.col, ""))
                for o in left_cells
                if effective(o) is not None)
            if excl_seen:
                left_cells = [
                    o for o in left_cells
                    if not _excluded_component(
                        _total_hdr_early,
                        header_text.get(o.col, ""))]
                left = [effective(o) for o in left_cells
                        if effective(o) is not None
                        and o.col not in non_amount_cols
                        and not o.is_date_format
                        and not _is_rate_cell(o)]
                rate_cells = [o for o in left_cells
                              if _is_rate_cell(o)]
                rates = [_rate_value(o) for o in rate_cells]
                rate_signs = [_rate_sign(
                    header_text.get(o.col, ""), _salary_row,
                    _inv_early, _total_hdr_early)
                    for o in rate_cells]
            row_currencies = {
                currency_of(o.value) or o.format_currency
                for o in left_cells}
            row_currencies.discard(None)
            if len(row_currencies) > 1:
                findings.append(Finding(
                    "warning", "mixed-currency", sheet.name,
                    cell.ref,
                    "row total mixes currencies ("
                    + ", ".join(sorted(row_currencies))
                    + "); conversion cannot be verified"))
                continue
            if len(left) < 1:
                continue
            if len(left) == 1 and not rates \
                    and not multipliers_early and not any(
                        o.col in non_amount_cols
                        for o in left_cells):
                if _prev_subtotal_value is not None and \
                        re.search(r"sub|小計|小计|소계",
                                  header_text.get(c, ""), re.I):
                    _seg_hdr = next(
                        (header_text.get(o.col, "")
                         for o in left_cells
                         if effective(o) == left[0]), "")
                    _seg_signed = -abs(left[0]) if _is_subtractive(
                        _seg_hdr, True, _salary_row) else left[0]
                    if _tol(cell_value,
                            _prev_subtotal_value + _seg_signed, 2):
                        continue  # cumulative subtotal column
                if not _tol(cell_value, left[0], 1):
                    findings.append(Finding(
                        "error", "total-mismatch", sheet.name,
                        cell.ref,
                        f"row total is {_fmt(cell_value)} but "
                        f"the single number to its left is "
                        f"{_fmt(left[0])}"))
                continue
            # Subtractive amount columns by header semantics:
            # Price,Discount,Total and Gross,Withholding,Total
            # deduct; a bare sum must not be a candidate there,
            # or a total that forgot the deduction checks clean.
            headers_by_col = {o.col: header_text.get(o.col, "")
                              for o in left_cells}
            total_header = header_text.get(c, "")
            contextual_ok = bool(
                _NET_LABEL.search(total_header)
                or any(re.search(
                    r"gross|opening|beginning|balance|stock|debit|"
                    r"salary|payroll|期初|庫存|應發|薪資", h)
                    for h in headers_by_col.values()
                    if not re.search(r"shrinkage|盤虧", h)))
            inventory_ctx = any(
                re.search(r"inventory|stock|opening|beginning|"
                          r"purchases|庫存|期初|進貨", h)
                for h in headers_by_col.values()) or bool(
                re.search(r"inventory|stock|庫存", total_header))
            salary_ok = bool(_SALARY_CONTEXT.search(total_header)) \
                or any(_SALARY_CONTEXT.search(h)
                       for h in headers_by_col.values())

            def _sub_header(o):
                header = headers_by_col.get(o.col, "")
                if inventory_ctx and re.search(
                        r"returns?\b|退貨入庫|銷貨退回入庫",
                        header) and not _RETURN_COST.search(header) \
                        and not re.search(
                            r"purchase returns?|進貨退回", header):
                    return False  # back into stock
                if re.search(r"gross profit|毛利", total_header) \
                        and re.search(
                            r"cogs|cost of (?:goods|sales|revenue)|^cost$|銷貨成本|營業成本",
                            header):
                    return True
                if re.search(r"net (?:income|profit)|淨利|淨收入",
                             total_header) and re.search(
                        r"operating expenses?|expenses?|cogs|"
                        r"cost of (?:goods|sales|revenue)|opex|sg&a|g&a|"
                            r"depreciation|amortization|royalt(?:y|ies)|"
                            r"營業費用|費用|銷貨成本",
                        header):
                    return True
                return _is_subtractive(
                    header, contextual_ok, salary_ok) or (
                    contextual_ok and inventory_ctx and re.search(
                        r"\bsold\b|damaged|spoilage|usage|"
                        r"write-?offs?|transfers? out|耗損|"
                        r"銷貨|出貨|損壞|報廢", header))

            subtractive = [
                effective(o) for o in left_cells
                if effective(o) is not None
                and o.col not in non_amount_cols
                and not _is_rate_cell(o)
                and _sub_header(o)]
            positive = [
                effective(o) for o in left_cells
                if effective(o) is not None
                and o.col not in non_amount_cols
                and not _is_rate_cell(o)
                and not _sub_header(o)]
            n = len(left) + len(rates)
            candidates = []
            headers_left = [header_text.get(o.col, "")
                            for o in left_cells
                            if effective(o) is not None
                            and o.col not in non_amount_cols]
            qty_price = any(re.search(
                r"(?<![a-z])qty(?![a-z])|quantity|units?|(?<![a-z])count(?![a-z])|items?|seats?|數量|件數|length|width|height|長|寬|高",
                h) for h in headers_left) and any(
                re.search(r"price|cost|售價|單價|優惠價|width|height|寬|高", h)
                for h in headers_left)
            semantic_headers = any(re.search(
                r"shipping|freight|deposit|withdrawal|opening|"
                r"inventory|stock|運費|存款|提款|期初|庫存",
                h) for h in headers_left)
            if subtractive:
                base = sum(positive) \
                    - sum(abs(v) for v in subtractive)
                if not rates:
                    candidates.append(base)
                if qty_price and len(positive) >= 2 and not rates:
                    prod = 1.0
                    for v in positive:
                        prod *= v
                    candidates.append(
                        prod - sum(abs(v) for v in subtractive))
                    # qty x price - discount + tax/fee amount:
                    # only the qty/price pair multiplies; the
                    # remaining positive amounts add.
                    qty_vals = [effective(o) for o in left_cells
                                if effective(o) is not None
                                and re.search(
                                    r"(?<![a-z])qty(?![a-z])|quantity|units?|(?<![a-z])count(?![a-z])|"
                                    r"items?|數量|件數",
                                    header_text.get(o.col, ""))]
                    price_vals = [effective(o) for o in left_cells
                                  if effective(o) is not None
                                  and re.search(
                                      r"price|cost|售價|單價|優惠價",
                                      header_text.get(o.col, ""))]
                    if qty_vals and price_vals:
                        rest = list(positive)
                        for v in (qty_vals[0], price_vals[0]):
                            if v in rest:
                                rest.remove(v)
                        candidates.append(
                            qty_vals[0] * price_vals[0]
                            - sum(abs(v) for v in subtractive)
                            + sum(rest))
                if rates:
                    # (price - discount) x (1 + tax%): the rate
                    # applies to the net base, and only in its
                    # signed direction. qty x price - discount
                    # is the other legitimate base.
                    combos = [base]
                    if salary_ok:
                        # Tax% applies to gross pay, then amount
                        # deductions (insurance) come off.
                        combos.append(sum(positive))
                    if qty_price:
                        qty_vals = [effective(o)
                                    for o in left_cells
                                    if effective(o) is not None
                                    and re.search(
                                        r"qty|quantity|units?|"
                                    r"(?<![a-z])count(?![a-z])|items?|數量|件數",
                                        header_text.get(o.col, ""))]
                        price_vals = [effective(o)
                                      for o in left_cells
                                      if effective(o) is not None
                                      and re.search(
                                          r"price|cost|售價|單價",
                                          header_text.get(o.col, ""))]
                        if qty_vals and price_vals:
                            rest = list(positive)
                            for v in (qty_vals[0], price_vals[0]):
                                if v in rest:
                                    rest.remove(v)
                            combos.append(
                                qty_vals[0] * price_vals[0]
                                - sum(abs(v) for v in subtractive)
                                + sum(rest))
                    for rate, sign in zip(rates, rate_signs):
                        nxt = []
                        if sign <= 0:
                            nxt += [b * (1 - rate) for b in combos]
                        if sign >= 0:
                            nxt += [b * (1 + rate) for b in combos]
                        combos = nxt[:4096]
                    candidates += combos
                    if salary_ok and rates:
                        for rate, sign in zip(rates, rate_signs):
                            factor = (1 - rate) if sign < 0 else \
                                (1 + rate)
                            candidates.append(
                                sum(positive) * factor
                                - sum(abs(v) for v in subtractive))
            elif not rates:
                if not qty_price:
                    candidates.append(sum(left))
            if left and not rates and not subtractive \
                    and not semantic_headers and (
                        (len(left) == 2 and qty_price)
                        or (len(left) >= 3 and qty_price)):
                prod = 1.0
                for v in left:
                    prod *= v
                candidates.append(prod)
            # a*b±c and a-b+c using every number on the row
            vals = left + rates
            semantic = semantic_headers or any(re.search(
                r"tax|稅", h) for h in headers_left)
            if len(vals) == 3 and not subtractive and not semantic \
                    and qty_price:
                a, b, d = vals
                candidates += [a * b + d, a * b - d]
            if len(rates) == 1 and not subtractive:
                for v in left:
                    if rate_signs[0] <= 0:
                        candidates.append(v * (1 - rates[0]))
                    if rate_signs[0] >= 0:
                        candidates.append(v * (1 + rates[0]))
            if left and rates and not subtractive:
                # qty x price x (1 - discount%) x (1 + tax%):
                # every sign combination over the rate columns.
                prod = 1.0
                for v in left:
                    prod *= v
                if qty_price or len(left) == 1:
                    # Bounded search: known signs collapse to one
                    # combo; unknown signs are searched against
                    # the target with pruning, never 2^30 lists.
                    if _rate_combo_matches(
                            prod, rates, rate_signs, cell_value, n):
                        candidates.append(cell_value)
                    if _rate_combo_matches(
                            sum(left), rates, rate_signs,
                            cell_value, n):
                        candidates.append(cell_value)
                if len(rates) == 1:
                    if rate_signs[0] <= 0:
                        candidates.append(sum(left) * (1 - rates[0]))
                    if rate_signs[0] >= 0:
                        candidates.append(sum(left) * (1 + rates[0]))
            multipliers = [effective(o) for o in left_cells
                           if effective(o) is not None
                           and not _is_rate_cell(o)
                           and o.col in non_amount_cols
                           and not re.search(
                               r"\bid\b|sku|code|year|date|phone|"
                               r"postal|zip|編號|年份|日期",
                               header_text.get(o.col, ""))
                           and (abs(effective(o)) >= 1
                                or (re.search(
                                    r"\brate\b|fx|exchange|匯率",
                                    header_text.get(o.col, ""))
                                    and effective(o) > 0
                                    and not (isinstance(o.value, str)
                                             and "%" in o.value)))]
            fee_values = [
                effective(o) for o in left_cells
                if effective(o) is not None
                and re.search(
                    r"fee|shipping|freight|運費|手續費",
                    header_text.get(o.col, ""))]
            for m in multipliers:
                for v in left:
                    candidates.append(v * m)
                    if m:
                        candidates.append(v / m)
                    for fee in fee_values:
                        candidates += [v * m + fee, v * m - fee]
                    for rate, sign in zip(rates, rate_signs):
                        if sign <= 0:
                            candidates.append(v * m * (1 - rate))
                        if sign >= 0:
                            candidates.append(v * m * (1 + rate))
            if len(rates) >= 2 and left and not subtractive:
                # Dual tax added, not compounded: 100*(1+5%+7%).
                # Only with two or more rates: with one rate the
                # signed combo above already decides direction.
                signed_rate = sum(
                    sign * rate if sign else rate
                    for rate, sign in zip(rates, rate_signs))
                candidates.append(sum(left) * (1 + signed_rate))
                if qty_price and len(left) >= 2:
                    prod = 1.0
                    for v in left:
                        prod *= v
                    candidates.append(prod * (1 + signed_rate))
            if len(left) >= 3 and not subtractive and qty_price:
                # qty x price + shipping, whatever the column
                # order: pair the qty and price columns, not
                # blindly the first two numbers.
                qty_vals = [effective(o) for o in left_cells
                            if effective(o) is not None
                            and re.search(
                                r"(?<![a-z])qty(?![a-z])|quantity|units?|(?<![a-z])count(?![a-z])|items?|數量|件數",
                                header_text.get(o.col, ""))]
                price_vals = [effective(o) for o in left_cells
                              if effective(o) is not None
                              and re.search(
                                  r"price|cost|售價|單價|優惠價",
                                  header_text.get(o.col, ""))]
                if qty_vals and price_vals:
                    pair_prod = qty_vals[0] * price_vals[0]
                    rest = list(left)
                    for _v in (qty_vals[0], price_vals[0]):
                        if _v in rest:
                            rest.remove(_v)  # one occurrence only
                else:
                    pair_prod = left[0] * left[1]
                    rest = left[2:]
                candidates.append(pair_prod + sum(rest))
                for rate in rates:
                    candidates += [
                        pair_prod * (1 - rate) + sum(rest),
                        pair_prod * (1 + rate) + sum(rest),
                        (pair_prod + sum(rest)) * (1 + rate),
                        (pair_prod + sum(rest)) * (1 - rate)]
            # Sequential composition in column order, mirroring
            # the column summary block: discount shrinks the tax
            # base, consecutive tax-like rates share one base
            # (added, never compounded unless tax-on-tax is
            # explicit), amounts after a rate are not taxed by
            # it. When any component carries direction semantics
            # this is authoritative -- compound/additive/bare-sum
            # candidates must not bless the cheat values.
            def _sequential(defer_fees=False):
                comps = []
                for o in sorted(left_cells, key=lambda x: x.col):
                    if effective(o) is None or o.is_date_format:
                        continue
                    hdr = header_text.get(o.col, "")
                    if _is_rate_cell(o):
                        comps.append(("rate", o, _rate_value(o),
                                      _rate_sign(
                                          hdr, salary_ok,
                                          inventory_ctx,
                                          total_header),
                                      bool(_TAX_LIKE.search(hdr))))
                    elif o.col not in non_amount_cols:
                        comps.append(("amt", o, effective(o),
                                      -1 if _sub_header(o) else 1,
                                      False))
                qty_c = next((x for x in comps if x[0] == "amt"
                              and re.search(
                                  r"(?<![a-z])qty(?![a-z])|quantity|"
                                  r"units?|(?<![a-z])count(?![a-z])|"
                                  r"items?|seats?|數量|件數",
                                  header_text.get(x[1].col, ""))),
                             None)
                price_c = next((x for x in comps if x[0] == "amt"
                                and x is not qty_c and re.search(
                                    r"price|cost|售價|單價|優惠價",
                                    header_text.get(x[1].col, ""))),
                               None)
                states = [(None, None)]  # (current, tax_base)
                if qty_c is not None and price_c is not None:
                    states = [(qty_c[2] * price_c[2], None)]
                    comps = [x for x in comps
                             if x is not qty_c and x is not price_c]
                deferred = []
                _pending_rates = []
                if defer_fees:
                    deferred = [x for x in comps if x[0] == "amt"
                                and re.search(
                                    r"shipping|freight|fee|運費|"
                                    r"手續費",
                                    header_text.get(x[1].col, ""))]
                    comps = [x for x in comps
                             if x not in deferred]
                for kind, o, value, sign, tax_like in comps + deferred:
                    nxt = []
                    for current, tax_base in states:
                        if kind == "amt":
                            delta = -abs(value) if sign < 0 else value
                            new_current = delta if current is None \
                                else current + delta
                            if current is None and _pending_rates:
                                _tax_base = None
                                for _pv, _ps, _pt in _pending_rates:
                                    if _pt and _ps > 0:
                                        _b = _tax_base \
                                            if _tax_base is not None \
                                            else new_current
                                        new_current += _b * _pv
                                        _tax_base = _b
                                    elif _ps == 0:
                                        new_current *= (1 + _pv)
                                    else:
                                        new_current *= \
                                            (1 + _ps * _pv)
                                _pending_rates = []
                            nxt.append((new_current, None))
                        elif current is None:
                            # Rate before its base: apply it to
                            # the first amount that follows.
                            _pending_rates.append(
                                (value, sign, tax_like))
                            nxt.append((current, tax_base))
                        elif tax_like and sign > 0:
                            base = tax_base if tax_base is not None \
                                else current
                            nxt.append((current + base * value,
                                        base))
                        elif sign == 0:
                            nxt.append((current * (1 - value), None))
                            nxt.append((current * (1 + value), None))
                        else:
                            nxt.append((
                                current * (1 + sign * value), None))
                    states = nxt[:64]
                return [cur for cur, _ in states
                        if cur is not None]
            if _prev_subtotal_value is not None and re.search(
                    r"sub|小計|小计|소계", total_header, re.I):
                # Cumulative subtotal column: previous subtotal
                # plus this segment is as legitimate as the
                # segment alone.
                candidates.append(
                    _prev_subtotal_value + sum(left)
                    - 2 * sum(abs(v) for v in subtractive)
                    if subtractive else
                    _prev_subtotal_value + sum(left))
            _semantic_row = bool(
                rates or subtractive or excl_seen
                or any(_RATE_WORDS.search(h)
                       for h in headers_left))
            if _semantic_row and left:
                seq_candidates = _sequential()
                if rates and any(_TAX_LIKE.search(
                        header_text.get(o.col, ""))
                        for o in rate_cells):
                    # Tax-exempt shipping/fee is a legitimate
                    # second tax base; compounding is not.
                    seq_candidates += _sequential(defer_fees=True)
                if salary_ok and rates and subtractive:
                    factor = 1.0
                    for rate, sign in zip(rates, rate_signs):
                        factor *= (1 + (sign or 1) * rate)
                    seq_candidates.append(
                        sum(positive) * factor
                        - sum(abs(v) for v in subtractive))
                if seq_candidates:
                    if multipliers:
                        # Bare rate/FX multiplier columns compose
                        # multiplicatively, not sequentially.
                        seq_candidates += [
                            cand for cand in candidates
                            if cand not in seq_candidates]
                    candidates = seq_candidates
            scale_info = _total_formula_scale(cell.formula) \
                if cell.formula else None
            row_scale, row_offset = (scale_info[0], scale_info[1]) \
                if scale_info else (1.0, 0.0)
            if any(_tol(cell_value, cand * row_scale + row_offset, n)
                   for cand in candidates):
                continue
            # A bare pair product with other numbers unexplained
            # (qty/price/discount where the discount was not
            # deducted) is suspicious, not a clean pass.
            pair = False
            if cell_value != 0:
                left_set = set(left)
                pair = any(
                    a != 0 and any(
                        _tol(cell_value, a * b, 2)
                        for b in left_set
                        if abs(b - cell_value / a)
                        <= 0.11 / abs(a) + 1e-9)
                    for a in left[:64])
            unexplained_rate = (bool(rates) or bool(subtractive)) and (
                pair or _tol(cell_value, sum(left), len(left))
                or any(_tol(cell_value, v, 1) for v in left))
            if unexplained_rate and (
                    _tol(cell_value, sum(left), len(left))
                    or any(_tol(cell_value, v, 1) for v in left)):
                findings.append(Finding(
                    "error", "total-mismatch", sheet.name, cell.ref,
                    f"row total is {_fmt(cell_value)} but the "
                    f"numbers to its left add up to "
                    f"{_fmt((sum(positive) - sum(abs(v) for v in subtractive) if subtractive else sum(left)) * row_scale + row_offset)} "
                    "(discount/tax not applied?)"))
            elif (pair and len(left) > 2) or unexplained_rate:
                findings.append(Finding(
                    "warning", "total-mismatch", sheet.name, cell.ref,
                    f"row total is {_fmt(cell_value)}, which matches a "
                    "product of two numbers to its left but leaves "
                    "the rest unexplained (discount/tax not applied?)"))
            elif not pair or not qty_price:
                findings.append(Finding(
                    "error", "total-mismatch", sheet.name, cell.ref,
                    f"row total is {_fmt(cell_value)} but the "
                    f"numbers to its left add up to "
                    f"{_fmt((sum(positive) - sum(abs(v) for v in subtractive) if subtractive else sum(left)) * row_scale + row_offset)}"))
    return findings


def check(sheets: list[Sheet]) -> list[Finding]:
    global _DEADLINE
    # main() sets the deadline before loading so load+check share
    # one budget; a direct check() call gets a fresh budget and
    # clears it afterwards so a later call is not poisoned.
    own_deadline = _DEADLINE is None
    if own_deadline:
        _DEADLINE = time.monotonic() + TIME_BUDGET_SECONDS
    try:
        return _check(sheets)
    finally:
        if own_deadline:
            _DEADLINE = None


def _check(sheets: list[Sheet]) -> list[Finding]:
    _check_deadline()
    findings = []
    for sheet in sheets:
        _check_deadline()
        findings.extend(check_sheet(sheet))
    # Cross-sheet references to a sheet that is not in the
    # workbook are broken references, not a clean pass.
    sheet_names = {sh.name.casefold() for sh in sheets}
    for sheet in sheets:
        for _i, cell in enumerate(sheet.cells.values()):
            if _i % 1024 == 0:
                _check_deadline()
            if not cell.formula:
                continue
            scrubbed = _scrub_strings(cell.formula) if len(cell.formula) <= MAX_FORMULA_CHARS else ""
            for match in re.finditer(
                    r"(?:^|[^\[\w])"
                    r"(?:'((?:[^']|'')+)'|"
                    r"([A-Za-z_\u4e00-\u9fff]"
                    r"[A-Za-z0-9_.\u4e00-\u9fff]*))!"
                    r"(?:\$?[A-Za-z]{1,3}\$?\d+"
                    r"(?::\$?[A-Za-z]{1,3}\$?\d+)?"
                    r"|\$?[A-Za-z]{1,3}:\$?[A-Za-z]{1,3}"
                    r"|\$?\d+:\$?\d+)", scrubbed):
                name = (match.group(1) or match.group(2)).replace(
                    "''", "'")
                if name.casefold() not in sheet_names:
                    findings.append(Finding(
                        "error", "broken-reference", sheet.name,
                        cell.ref,
                        f"formula references sheet '{name}', which "
                        f"is not in this workbook: ={cell.formula}"))
                    break
    # Unused defined names that are broken/external are still
    # workbook rot a reader should see, once per name.
    used_anywhere = set()
    for sheet in sheets:
        for cell in sheet.cells.values():
            if cell.formula and len(cell.formula) <= MAX_FORMULA_CHARS:
                used_anywhere |= {t.casefold() for t in re.findall(
                    r"[A-Za-z_][A-Za-z0-9_.]*",
                    _scrub_strings(cell.formula))}
    for sheet in sheets:
        for target in sheet.defined_names.values():
            used_anywhere |= {t.casefold() for t in re.findall(
                r"[A-Za-z_][A-Za-z0-9_.]*",
                _scrub_strings(target))}
    seen_names = set()
    for sheet in sheets:
        for name, target in sorted(sheet.defined_names.items()):
            if name in used_anywhere or name in seen_names:
                continue
            seen_names.add(name)
            if "#REF!" in target.upper():
                findings.append(Finding(
                    "warning", "unresolved-reference", sheet.name,
                    "(sheet)",
                    f"defined name '{name}' points at a deleted "
                    f"reference and is not used by any formula: "
                    f"{target}"))
            elif re.search(
                    r"\[(?:\d+|[^\]]*\.(?:xlsx|xlsm|xlsb|xls|csv|xltx|xltm|xlam))\]",
                    target, re.IGNORECASE):
                findings.append(Finding(
                    "warning", "external-link", sheet.name,
                    "(sheet)",
                    f"defined name '{name}' reads another "
                    f"workbook and is not used by any formula: "
                    f"{target}"))
            else:
                for qm in re.finditer(
                        r"(?:'((?:[^']|'')+)'|"
                        r"([A-Za-z_\u4e00-\u9fff]"
                        r"[A-Za-z0-9_.\u4e00-\u9fff]*))!",
                        _scrub_strings(target)):
                    qname = (qm.group(1) or qm.group(2)).replace(
                        "''", "'")
                    if qname.casefold() not in sheet_names:
                        findings.append(Finding(
                            "warning", "broken-reference",
                            sheet.name, "(sheet)",
                            f"defined name '{name}' references "
                            f"sheet '{qname}', which is not in "
                            f"this workbook: {target}"))
                        break
    # Longer cycles: A1=B1, B1=A1 with consistent caches is
    # still circular -- Excel reports it, and the stored values
    # are whatever was typed first. Build the reference graph
    # across sheets and report every cell on a cycle.
    formula_cells = {}
    for sheet in sheets:
        for cell in sheet.cells.values():
            if cell.formula:
                formula_cells[(sheet.name.casefold(),
                               cell.row, cell.col)] = (sheet, cell)
    edges = {key: set() for key in formula_cells}
    by_sheet_formula = {}
    for key in formula_cells:
        by_sheet_formula.setdefault(key[0], []).append(key)
    for _i, (key, (sheet, cell)) in enumerate(formula_cells.items()):
        if _i % 256 == 0:
            _check_deadline()
        if len(cell.formula) > MAX_FORMULA_CHARS:
            continue
        try:
            node = _parse_formula(cell.formula)
        except _Unknown:
            continue
        stack = [node]
        seen_names = set()
        while stack:
            item = stack.pop()
            if isinstance(item, tuple):
                if item and item[0] == "name":
                    if item[1].casefold() in seen_names:
                        continue
                    seen_names.add(item[1].casefold())
                    target = sheet.defined_names.get(
                        item[1].casefold())
                    if target:
                        try:
                            stack.append(_parse_formula(
                                target.lstrip("=")))
                        except _Unknown:
                            pass
                    continue
                if item and item[0] == "ref":
                    qualifier = item[2]
                    target_sheet = sheet.name.casefold()
                    if qualifier:
                        target_sheet = (
                            qualifier[1:-1].replace("''", "'")
                            if qualifier.startswith("'")
                            else qualifier).casefold()
                    bounds = _arg_bounds(
                        item[1], sheet) if not qualifier or \
                        target_sheet == sheet.name.casefold() \
                        else _arg_bounds(item[1])
                    if bounds is not None:
                        r_lo, r_hi, c_lo, c_hi = bounds
                        for other in by_sheet_formula.get(
                                target_sheet, ()):
                            if r_lo <= other[1] <= r_hi and \
                                    c_lo <= other[2] <= c_hi:
                                edges[key].add(other)
                    continue
                stack.extend(item)
            elif isinstance(item, list):
                stack.extend(item)
    # Iterative DFS colouring; a grey neighbour closes a cycle.
    colour = {}
    cycle_cells = set()
    for _i, root in enumerate(edges):
        if _i % 1024 == 0:
            _check_deadline()
        if colour.get(root):
            continue
        stack = [(root, iter(sorted(edges[root])))]
        colour[root] = 1
        path = [root]
        while stack:
            node_key, neighbours = stack[-1]
            advanced = False
            for nxt in neighbours:
                if colour.get(nxt) == 1:
                    cycle_cells.update(
                        path[path.index(nxt):])
                elif not colour.get(nxt):
                    colour[nxt] = 1
                    path.append(nxt)
                    stack.append(
                        (nxt, iter(sorted(edges[nxt]))))
                    advanced = True
                    break
            if not advanced:
                colour[node_key] = 2
                stack.pop()
                path.pop()
    reported = {(f.sheet, f.cell) for f in findings
                if f.code == "circular-reference"}
    for key in sorted(cycle_cells):
        sheet, cell = formula_cells[key]
        if (sheet.name, cell.ref) not in reported:
            findings.append(Finding(
                "error", "circular-reference", sheet.name,
                cell.ref,
                f"formula is part of a circular reference "
                f"chain: ={cell.formula}"))
    # Unread workbook parts (pivot cache, macros, dormant
    # external links, drawings) warn once, by kind.
    has_external = any(f.code == "external-link" for f in findings)
    seen_unread = set()
    for sheet in sheets:
        for label in sheet.unread_parts:
            if label in seen_unread:
                continue
            seen_unread.add(label)
            if label == "external-link part" and has_external:
                continue
            findings.append(Finding(
                "warning", "unread-content", sheet.name, "(sheet)",
                f"workbook contains a {label}, whose contents "
                "were not checked"))
    # Identical findings (e.g. from duplicate Total headers)
    # are reported once.
    unique, seen = [], set()
    for finding in findings:
        key = (finding.severity, finding.code, finding.sheet,
               finding.cell, finding.message)
        if key not in seen:
            seen.add(key)
            unique.append(finding)
    findings = unique
    order = {"error": 0, "warning": 1}

    def cell_key(ref):
        match = re.fullmatch(r"([A-Z]+)(\d+)", ref)
        return (col_to_num(match.group(1)), int(match.group(2))) \
            if match else (0, 0)

    return sorted(findings, key=lambda f: (
        order[f.severity], f.sheet, cell_key(f.cell), f.code,
        f.message))


# ---------------------------------------------------------------- output

def render_markdown(path: Path, sheets: list[Sheet],
                    findings: list[Finding]) -> str:
    errors = sum(1 for f in findings if f.severity == "error")
    warnings = len(findings) - errors
    def clean_text(text):
        # Strip terminal control characters (ANSI escapes in a
        # sheet name or formula must not inject into a terminal
        # or break the Markdown table).
        text = re.sub(r"\x1b\[[0-9;]*[A-Za-z]", "", text)
        text = re.sub(r"[\x00-\x1f\x7f]", " ", text)
        text = re.sub(r"[\u200b-\u200f\u202a-\u202e"
                      r"\u2066-\u2069\ufeff]", "", text)
        return text.replace("|", "\\|").replace(
            "<", "&lt;").replace(">", "&gt;").replace(
            "[", "\\[").replace("]", "\\]").replace(
            "`", "\\`")

    safe_name = clean_text(path.name)
    lines = [f"# GridGumshoe report — {safe_name}", ""]
    if not findings:
        cells = sum(len(sh.cells) for sh in sheets)
        lines.append(
            f"No problems found. ✅ (20 checks across "
            f"{len(sheets)} sheet(s), {cells} cell(s))")
        return "\n".join(lines) + "\n"
    lines.append(f"**{errors} error(s), {warnings} warning(s)** "
                 f"across {len(sheets)} sheet(s).")
    lines.append("")
    lines.append("| Severity | Sheet | Cell | Check | Detail |")
    lines.append("|---|---|---|---|---|")
    for f in findings:
        msg = clean_text(f.message)
        sheet_name = clean_text(f.sheet)
        lines.append(f"| {f.severity} | {sheet_name} | {f.cell} | "
                     f"`{f.code}` | {msg} |")
    return "\n".join(lines) + "\n"


def _fail(path: Path, fmt: str, message: str) -> int:
    global _DEADLINE
    _DEADLINE = None
    # Machine consumers get a parseable error object on stdout, not
    # an empty stream; humans still get the message on stderr.
    if fmt == "json":
        print(json.dumps(
            {"schema_version": 1, "file": str(path),
             "error": message, "findings": [],
             "summary": {"sheets": 0, "cells": 0, "errors": 0,
                         "warnings": 0}},
            indent=2, ensure_ascii=False))
    print(f"gridgumshoe: {message}", file=sys.stderr)
    return 2


def main(argv: list[str] | None = None) -> int:
    # Reports contain ✅, — and sheet names in any language; a
    # Windows console defaulting to cp1252 must not crash on them.
    for stream in (sys.stdout, sys.stderr):
        try:
            stream.reconfigure(encoding="utf-8", errors="replace")
        except (AttributeError, ValueError, OSError):
            pass
    try:
        # `gridgumshoe.py big.csv | head` must not end in a
        # BrokenPipeError traceback with exit 1 (== "findings").
        signal.signal(signal.SIGPIPE, signal.SIG_DFL)
    except (AttributeError, ValueError, OSError):
        pass
    effective_argv = list(sys.argv[1:] if argv is None else argv)

    class _Parser(argparse.ArgumentParser):
        def error(self, message):
            # --format json consumers get JSON even for bad
            # arguments, not argparse plain text on stdout's
            # sibling stream alone. Honour the argv main() was
            # actually called with, argparse abbreviations
            # (--form), and a case-typo'd JSON intent.
            fmt = None
            for i, arg in enumerate(effective_argv):
                if arg == "--":
                    break
                if re.fullmatch(r"--f(?:o(?:r(?:m(?:a(?:t)?)?)?)?)?",
                                arg) and i + 1 < len(effective_argv):
                    fmt = effective_argv[i + 1]
                elif re.match(r"--f(?:o(?:r(?:m(?:a(?:t)?)?)?)?)?=",
                              arg):
                    fmt = arg.split("=", 1)[1]
            if fmt is not None and fmt.casefold() == "json":
                print(json.dumps(
                    {"schema_version": 1, "file": None,
                     "error": message, "findings": [],
                     "summary": {"sheets": 0, "cells": 0,
                                 "errors": 0, "warnings": 0}},
                    indent=2, ensure_ascii=False))
            print(f"gridgumshoe: {message}", file=sys.stderr)
            raise SystemExit(2)

    parser = _Parser(
        prog="gridgumshoe",
        description="Spreadsheet health checks for .csv, .xlsx and .xlsm files.")
    parser.add_argument("file", type=Path)
    parser.add_argument("--format", choices=("markdown", "json"),
                        default="markdown")
    parser.add_argument("--fail-on", choices=("error", "warning", "never"),
                        default="warning",
                        help="lowest severity that makes the exit code 1")
    parser.add_argument("--version", action="version",
                        version=f"gridgumshoe {__version__}")
    args = parser.parse_args(effective_argv)

    if args.file.is_dir():
        return _fail(args.file, args.format,
                     f"{args.file} is a directory; pass a .csv, "
                     ".xlsx or .xlsm file")
    if not args.file.exists():
        return _fail(args.file, args.format,
                     f"no such file: {args.file}")
    if not args.file.is_file():
        return _fail(args.file, args.format,
                     f"not a regular file: {args.file}")
    global _DEADLINE
    _DEADLINE = time.monotonic() + TIME_BUDGET_SECONDS
    try:
        sheets = load(args.file)
    except (ValueError, KeyError, ElementTree.ParseError, OSError,
            csv.Error, RuntimeError, UnicodeDecodeError,
            MemoryError) as exc:
        return _fail(args.file, args.format,
                     f"cannot read {args.file}: {exc}")
    if not any(cell.formula or cell.number is not None
               or (isinstance(cell.value, str)
                   and cell.value.strip())
               for sheet in sheets for cell in sheet.cells.values()):
        # Nothing was checked, so "no problems found" would be a
        # false green -- exactly what this tool exists to prevent.
        return _fail(args.file, args.format,
                     f"{args.file} contains no cells; nothing to "
                     "check (empty export?)")

    try:
        findings = check(sheets)
    except Exception as exc:  # never traceback with exit 1
        return _fail(args.file, args.format,
                     f"cannot check {args.file}: {exc}")
    _DEADLINE = None
    if args.format == "json":
        print(json.dumps(
            {"schema_version": 1, "file": str(args.file),
             "error": None,
             "findings": [f.as_dict() for f in findings],
             "summary": {
                 "sheets": len(sheets),
                 "cells": sum(len(sh.cells) for sh in sheets),
                 "errors": sum(1 for f in findings
                               if f.severity == "error"),
                 "warnings": sum(1 for f in findings
                                 if f.severity == "warning")}},
            indent=2, ensure_ascii=False))
    else:
        print(render_markdown(args.file, sheets, findings), end="")

    if args.fail_on == "never":
        return 0
    threshold = {"error": {"error"}, "warning": {"error", "warning"}}
    return 1 if any(f.severity in threshold[args.fail_on]
                    for f in findings) else 0


if __name__ == "__main__":
    raise SystemExit(main())
