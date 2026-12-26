#!/usr/bin/env python3
# Copyright (c) 2026 nowpa
# SPDX-License-Identifier: MIT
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
import bisect
import codecs
import csv
import io
import json
import math
import os
from functools import lru_cache
import re
import sys
import time
import unicodedata
import zipfile
from dataclasses import dataclass, field
from pathlib import Path
from xml.etree import ElementTree

__version__ = "0.1.0"

# Single source of truth for the check codes: CI asserts the
# README table, the codes actually emitted, and every
# claimed count in the docs all equal this set exactly.
CHECK_CODES = (
    "total-mismatch", "stale-or-wrong-total",
    "double-counted-subtotal", "volatile-function",
    "unread-content", "missing-value", "ragged-row",
    "formula-error", "broken-reference",
    "circular-reference", "division-by-zero",
    "hardcoded-in-formula", "hidden-in-aggregate",
    "hidden-sheet", "external-link", "number-as-text",
    "hidden-by-format", "mixed-currency",
    "unresolved-reference", "formula-injection")

ERROR_TOKENS = ("#DIV/0!", "#VALUE!", "#REF!", "#NAME?", "#NUM!",
                "#N/A", "#NULL!", "#GETTING_DATA", "#SPILL!",
                "#CALC!", "#FIELD!", "#BLOCKED!", "#CONNECT!",
                "#BUSY!", "#PYTHON!", "#UNKNOWN!",
                # Localised CSV exports (fr/de/es/pt/it/nl):
                "#VALEUR!", "#NOM?", "#RÉF!", "#WERT!", "#BEZUG!",
                "#VALOR!", "#NOMBRE?", "#¡DIV/0!", "#NOME?",
                "#VALORE!", "#WAARDE!", "#NAAM?", "#VERW!")
_ERROR_TOKEN_RE = re.compile(
    "|".join(re.escape(t) for t in ERROR_TOKENS),
    re.IGNORECASE)
# Real sheets rarely label a total with the bare word "Total":
# "Total:", "Total Amount", "Grand Total ($)" and "Amount Total"
# are at least as common, and missing the label means a wrong
# total checks clean. Keep the match label-shaped (optional
# amount/sum/value suffix, optional parenthetical, optional
# colon) so prose like "Total items shipped yesterday" in a
# notes column is not mistaken for a total row.
TOTAL_LABEL = re.compile(
    r"^(?:(?:grand|net|gross|invoice|order|sum|overall|final|blended|weighted)[\s-]*)?"
    r"(?:sub[\s-]*)?totals?"
    r"(?:\s+(?:amount|sum|value|cost|price|due|payable|payments?|share|%|quantity|qty|units|items|orders|customers|users|members|sales|income|costs|count|headcount|employees|staff|weight|hours|score|rating|points|days|volume|area|length|distance|spaces|stalls|bays|spots|households|homes|visits|jobs|posts|sites|checkpoints|guard\s+posts|moves|trips|dispatches|truck\s+trips|sessions|shoots|storage\s+units|pallet\s+positions|bouquets|pastries|loaves|baked|sold|wasted|cups|books|leased\s+area|to\s+pay|"
    r"amount\s+due|USD|EUR|GBP|JPY|TWD|CNY|HKD|AUD|CAD|CHF|"
    r"NTD|RMB))?"
    r"(?:\s+(?:USD|EUR|GBP|JPY|TWD|CNY|HKD|AUD|CAD|CHF|"
    r"NTD|RMB|due))?"
    r"(?:\s+(?:ex-tax|ex tax))?"
    r"(?:\s+(?:incl\.?|inkl\.?|inc\.?|excl\.?|exkl\.?|ex|including|excluding)\s+"
    r"(?:tax|vat|gst|pst|hst|qst|btw|tps|tvq|ust|mwst|tva|iva|kdv|ppn|sst|gtgt|shipping|discount|payment|returns|allowance|fees?)"
    r"(?:\s+(?:and|&)\s*(?:tax|vat|gst|pst|hst|qst|shipping|"
    r"discount))?)?"
    r"(?:\s*\([^)]*\))?\s*[:：]?\s*$"
    r"|^(?:cups|books)\s+total(?:\s*\([^)]*\))?\s*[:：]?\s*$|^(?:全公司|公司平均|全體|全体|company\s+average|company\s+overall|store\s+average|all\s+stores|權重合計|權重總計|總權重|holdings?\s+total|weight\s+total)"
    r"(?:\s*(?:\([^)]*\)|（[^）]*）))?\s*[:：]?\s*$"
    r"|^(?:(?:outstanding|remaining|total)\s+balance|(?:total|amount)\s+outstanding|net\s+amount\s+due|payable\s+amount|amount\s+to\s+pay|total\s+due|overall\s+score|outstanding|amount\s+total|line\s+total|share\s+total|(?:quantity|units|count|weight|hours)\s+total|extended\s+price|balance\s+payable|"
    r"amount\s+due|balance\s+due|net\s+payable|sum)"
    r"(?:\s+(?:amount|sum|value|cost|price|due|payable|"
    r"USD|EUR|GBP|JPY|TWD|CNY|HKD|AUD|CAD|CHF|NTD|RMB))?"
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
    # X淨額 (應收帳款淨額 = gross - 備抵, 設備淨額 = cost -
    # 累計折舊) and cash-flow bottom lines (現金淨增加 =
    # operating + investing + financing) are totals; the
    # activity lines above them are components, signed by
    # 流入/流出. Anchored, so 淨額說明 stays prose.
    r"|^(?:[一-鿿A-Za-z]{1,12})?淨額"
    r"(?:\s*(?:\([^)]*\)|（[^）]*）))?\s*[:：]?\s*$"
    r"|^(?:本期|本年度|本年)?現金(?:及約當現金)?淨"
    r"(?:增加|減少)(?:（減少）|\(減少\))?"
    r"(?:\s*(?:\([^)]*\)|（[^）]*）))?\s*[:：]?\s*$"
    r"|^(?:現金)?(?:流出|流入|支出|收入)(?:合計|總計|總額)"
    r"(?:\s*(?:\([^)]*\)|（[^）]*）))?\s*[:：]?\s*$"
    r"|^(?:(?:total|net)\s+(?:cash\s+)?(?:outflows?|inflows?)|(?:inflow|outflow)\s+total|total\s+(?:cash\s+outflows?|"
    r"cash\s+inflows?))(?:\s*\([^)]*\))?\s*[:：]?\s*$"
    r"|^(?:現金流量淨額|淨現金流量|net\s+(?:increase|decrease)"
    r"\s+in\s+cash(?:\s+and\s+cash\s+equivalents)?|"
    r"net\s+cash\s+flow|carrying\s+amount|net\s+book\s+value)"
    r"(?:\s*\([^)]*\))?\s*[:：]?\s*$"
    r"|^(?:[a-z][a-z' -]{0,30}?\s+subtotals?|[一-鿿]{1,8}小計|"
    # Cash-flow activity bottom lines, full matrix: activity
    # (operating/investing/financing) x word order x plural
    # x from/provided by/used in. Anchored, so prose like
    # "Cash flow from investing activities rose" is no label.
    r"(?:net\s+)?cash\s+flows?\s+(?:from|provided\s+by|used\s+in)\s+"
    r"(?:operating|investing|financing)\s+activities|"
    r"net\s+cash\s+(?:from|provided\s+by|used\s+in)\s+"
    r"(?:operating|investing|financing)\s+activities|"
    r"(?:operating|investing|financing)\s+cash\s+flows?|"
    r"cash\s+(?:provided\s+by|used\s+in)\s+"
    r"(?:operating|investing|financing)\s+activities|"
    r"現金淨(?:流出|流入)|"
    r"cash\s+flows?\s+from\s+operations|"
    r"(?:營業|投資|籌資|融資)活動(?:之)?(?:淨)?現金流量(?:淨額)?|"
    r"(?:營業|投資|籌資|融資)活動現金流(?:量)?淨額|"
    r"(?:營業|投資|籌資|融資)活動(?:之)?(?:淨)?現金(?:流入|流出)(?:淨額)?|"
    r"淨營收|淨銷售收入|淨營業收入|net\s+operating\s+revenue|"
    r"(?:sub)?totals?\s+before\s+(?:tax(?:es)?|vat|gst|shipping|discount|fees?)"
    r"(?:\s+(?:and|&)\s*(?:tax(?:es)?|vat|gst|shipping|discount|fees?))*|"
    r"(?:未含|不含)[一-鿿]{1,4}(?:總計|小計|合計|總額|金額)|"
    r"總運費|運費總計|計費重量|計費重|學費總計|總學費|總產量|產量總計|"
    r"總用電量|用電量總計|自付總額|自付額總計|報廢總計|報廢總額|"
    r"gross\s+margin|net\s+debt|淨負債|淨債務|"
    r"net\s+working\s+capital|營運資金淨額|"
    r"net\s+operating\s+income|營業現金淨額|"
    r"net\s+(?:operating\s+)?cash\s+flows?|"
    r"total\s+(?:kcal|calories|emissions|waste|energy|water)|"
    r"總熱量|熱量總計|碳排放總量|排放總量|廢棄物總量|"
    r"總耗水量|總耗電量|總用水量|總用電量|"
    r"enterprise\s+value|企業價值|"

    r"net\s+(?:written|earned)\s+premium|自留保費|淨簽單保費|"
    r"total\s+market\s+cap(?:italization)?|總市值|市值總計|"
    r"reorder\s+point|訂購點|再訂購點|"
    r"(?:parallel|equivalent)\s+resistance|等效電阻|並聯總電阻|"
    r"total\s+(?:power|energy|area)|總功率|總面積|總耗電量|"
    r"保險給付總額|給付總額)"
    r"(?:\s*(?:\([^)]*\)|（[^）]*）))?\s*[:：]?\s*$"
    r"|^(?:합계|총계|소계|총액|합계금액|총금액|총합계|소계금액|합계액|"
    r"합계\s*금액|소계\s*금액|총\s*금액)"
    r"(?:\s*(?:\([^)]*\)|（[^）]*）))?\s*[:：]?\s*$"
    r"|^(?:المجموع|الإجمالي|المبلغ\s+المستحق|"
    r"סך\s+הכל|סה[\"״]כ|סכום\s+לתשלום|"
    r"कुल\s+योग|कुल\s+राशि|"
    r"সর্বমোট|মোট|উপমোট|"
    r"மொத்தம்|மொத்த\s+தொகை|துணை\s+மொத்தம்|"
    r"razem|do\s+zapłaty|celkem|k\s+úhradě|mezisoučet|"
    r"összesen|végösszeg|fizetendő|részösszeg|"
    r"osszesen|vegosszeg|fizetendo|reszosszeg|"
    r"yhteensä|välisumma|maksettavaa|delsum|i\s+alt|totalt|"
    r"å\s+betale|at\s+betale|summa|delsumma|att\s+betala|"
    # Greek/Romanian/Bulgarian/Ukrainian/Serbian/Croatian and
    # Slovak/Lithuanian/Latvian/Estonian/Slovenian totals,
    # anchored like every branch (prose starting with these
    # words is not a label). Subtotal words here must stay in
    # _SUBTOTAL_WORDS below so segment logic agrees.
    r"σύνολο|υποσύνολο|πληρωτέο(?:\s+ποσό)?|"
    r"γενικό\s+σύνολο|total\s+de\s+plată|"
    r"общо|обща\s+сума|междинна\s+сума|"
    r"сума\s+за\s+плащане|сума|"
    r"разом|всього|усього|загальна\s+сума|"
    r"сума\s+до\s+сплати|до\s+сплати|підсумок|"
    r"ukupno|ukupan\s+iznos|za\s+uplatu|"
    r"međuzbir|medjuzbir|укупно|међузбир|"
    r"međuzbroj|medjuzbroj|za\s+platiti|sveukupno|"
    r"medzisúčet|medzisucet|spolu|"
    r"celkom(?:\s+k\s+(?:úhrade|uhrade))?|"
    r"tarpinė\s+suma|tarpine\s+suma|iš\s+viso|is\s+viso|"
    r"mokėtina\s+suma|moketina\s+suma|"
    r"starpsumma|kopā|kopa|kopsumma|"
    r"vahesumma|kokku|"
    r"vmesna\s+vsota|skupaj|skupna\s+vsota|"
    r"za\s+plačilo|za\s+placilo|"
    # Turkish/Persian/Urdu, Indian, African, SE-Asian,
    # Central-Asian and Caucasus totals (anchored; bare
    # کل/umumiy/жалпы are not totals on their own).
    r"toplam|genel\s+toplam|ara\s+toplam|"
    r"ödenecek\s+tutar|odenecek\s+tutar|"
    r"toplam\s*\(kdv\s+(?:hariç|haric|dahil)\)|"
    r"kdv\s+(?:hariç|haric)\s+toplam|"
    r"جمع\s*کل|جمع\s*فرع[یي]|مبلغ\s+قابل\s+پرداخت|"
    r"کل\s+رقم|ذیلی\s+کل|قابل\s+ادائیگی\s+رقم|"
    r"మొత్తం|ఉపమొత్తం|చెల్లించాల్సిన\s+మొత్తం|"
    r"ಒಟ್ಟು|ಉಪಮೊತ್ತ|ಪಾವತಿಸಬೇಕಾದ\s+ಮೊತ್ತ|"
    r"ആകെ|ഉപആകെ|അടയ്ക്കേണ്ട\s+തുക|"
    r"ਕੁੱਲ|ਉਪ[-\s]?ਕੁੱਲ|"
    r"કુલ|પેટા\s+કુલ|"
    r"एकूण|उपएकूण|देय\s+रक्कम|एकूण\s+देय|"
    r"jumla\s+kuu|jumla\s+ndogo|"
    r"jimla|[ƙk]aramin\s+jimla|"
    r"àpapọ̀|àpapọ̀\s+kékeré|apapo|apapo\s+kekere|"
    r"ngụkọta|obere\s+ngụkọta|ngukota|obere\s+ngukota|"
    r"ድምር|ንዑስ\s+ድምር|ጠቅላላ|"
    r"जम्मा|उपजम्मा|कुल\s+जम्मा|तिर्नुपर्ने\s+रकम|"
    r"စုစုပေါင်း|ပေါင်းချုပ်|ကျသင့်ငွေ|"
    r"សរុប|សរុបរួម|សរុបរង|"
    r"එකතුව|උප\s+එකතුව|"
    r"ລວມທັງໝົດ|ລວມທັງຫມົດ|ຍອດຍ່ອຍ|"
    r"jami|oraliq\s+jami|umumiy\s+summa|"
    r"жами|оралик\s+жами|"
    r"барлығы|аралық\s+сома|жалпы\s+сома|"
    r"barlyğy|barlygy|aralyq\s+soma|jalpy\s+soma|"
    r"бардыгы|аралык\s+сумма|жыйынтык|"
    r"ҳамагӣ|ҷамъ|ҷамъи\s+мобайнӣ|"
    r"нийт\s+дүн|завсрын\s+дүн|"
    r"разам|усяго|прамежкавая\s+сума|"
    r"სულ|საერთო\s+ჯამი|შუალედური\s+ჯამი|"
    r"ընդամենը|ենթագումար|"
    r"cəmi|cemi|yekun|ara\s+cəm|ara\s+cem|"
    r"ödəniləcək\s+məbləğ|odenilecek\s+mebleg|"
    r"import\s+total|total\s+a\s+pagar|"
    r"guztira|azpitotala|ordaindzeko\s+guztira|"
    r"cyfanswm|is[-\s]gyfanswm|"
    r"iomlán|fo[-\s]iomlán|"
    r"totali|subtotali|zwëschenzomm|ze\s+bezuelen|"
    r"nëntotali|shuma\s+totale|samtals|millisumma|"
    r"вкупно|меѓузбир|zwischentotal|gesamttotal|"
    r"endtotal|totalbetrag|za\s+plaćanje|"
    r"ukupni\s+iznos|за\s+плаћање|укупни\s+износ|"
    r"spre\s+plată|spre\s+plata|suma\s+totală|"
    r"suma\s+totala|total\s+general|endbetrag|"
    r"rechnungssumme|zahlbetrag|te\s+betalen|"
    r"totaalbedrag|total\s+à\s+payer|montant\s+dû|"
    r"balance\s+owing|amount\s+owing|"
    r"total\s+amount\s+payable|"
    r"net\s+amount\s+payable|"
    r"amount\s+due\s+incl\.?\s+vat|"
    r"total\s+(?:inclusive|exclusive)\s+of\s+vat|"
    r"vat[-\s]inclusive\s+total|"
    r"vat[-\s]exclusive\s+total)"
    r"(?:\s+(?:ilman|ekskl\.?|exkl\.?|excl\.?|uten|uden|"
    r"eskluż|ouni|pa|án|без|hariç|haric|incl\.?|inkl\.?|"
    r"inc\.?|ex)\s+\S+)?"
    r"(?:\s*(?:\([^)]*\)|（[^）]*）))?\s*[:：]?\s*$"
    # 應付金額/實領薪資/金額合計 are sums (net of the deduction
    # rows above them). 期末餘額/closing balance is handled by
    # _CLOSING_LABEL below: it reconciles only with a same-kind
    # opening anchor in the same segment, otherwise it is a
    # disclosed non-label. Every branch is anchored:
    # 應付金額說明 is prose, not a total row.
    r"|^(?:合計金額|總計金額|小計金額|.{0,12}小計|佔比總計|占比总计|比重總計|資產總計|負債總計|權益總計|負債及權益總計|負債和權益總計|資產合計|負債合計|應付總額|含稅總計|含税总计|"
    r"稅後總計|含稅金額|含稅總額|含税总额|未稅總計|未稅金額|不含稅總計|稅前總計|應付金額|實領薪資|金額合計|應付總計|毛利額|毛利|營業毛利|應發總額|應扣總額|扣款總額|本期應繳總額|本期應繳總金額|本期應繳金額|應繳總金額|"
    r"應付總金額|應付|應繳|營收總計|訂單總額|應收總額|實付金額|淨額|"
    r"銷售總額|收入總計|支出總計|總數量|总数量|總車位數|車位總數|總停車格數|停車格總數|總戶數|戶數總計|總預約數|預約總數|總哨點數|哨點總數|總警衛人數|警衛總人數|總趟數|趟數總計|總車次|車次總計|總派車數|派車總數|總搬運趟數|總倉位數|倉位總數|總庫位數|庫位總數|總棧板位數|棧板位總數|總出租面積|出租面積總計|總組數|組數總計|拍攝總組數|總束數|束數總計|總售出件數|總報廢件數|總烘焙件數|總麵包數|總杯數|杯數合計|杯數總計|总杯数|總冊數|冊數合計|冊數總計|总册数|册数合计|總印量|总印量|售出件數總計|報廢件數總計|全店總計|全店合計|全店平均|門市平均|门市平均|總重量|總時數|總天數|總分|總評分|結欠|未付餘額|應付餘額|應繳總額|未付|尚欠|待付|應收金額|合計數量|數量合計|總件數|总件数|總訂單數|总订单数|總銷售額|总销售额|總成本|总成本|成本總計|成本总计|總支出|总支出|本月合計|本月合计|年度合計|年度合计|總和|加總|共計|合共|彙總|本期合計|年度總計|金額總計|應繳金額|總價|訂單合計|商品小計|本月總計|總收入|應收金額|"
    r"淨營收|淨GMV|實收金額|实收金额|淨流入|淨流出|淨進貨|進貨總計|薪酬總計|總薪酬|已付總額|付款總計|應收帳款淨額|流入淨額|流出淨額|流動資產合計|非流動資產合計|流動負債合計|非流動負債合計|權益合計|淨銷售額|淨利潤|營業利潤|預算總計|總人數|淨新增(?:MRR|ARR)?|(?:MRR|ARR)總計|自由現金流|營業現金流|本期應付金額|累計應付金額|合約總額|修訂後合約金額|合約金額總計|完工預估總成本|完工預估|未請款金額|未請款|剩餘金額|畢業總學分|保險給付總額|保險給付|給付總額|剩餘額度|剩餘給付|自付總額|病患自付總額|結餘|本期結餘|收支結餘|餘絀)"
    r"(?:\s*(?:\([^)]*\)|（[^）]*）))?\s*[:：]?\s*$"
    r"|^(?:total\s+(?:assets|liabilities|equity|liabilities\s+and\s+equity|purchases|compensation|paid|credits?)|total\s+revenue|net\s+(?:pay|purchases|receivables?)|amount\s+payable|balance|"

    r"net\s+(?:sales|revenue|income|profit|gmv)|淨利|淨收入|"
    r"free\s+cash\s+flow|net\s+new(?:\s+(?:users?|customers?|"
    r"subscribers?|arr|mrr))?|total\s+(?:mrr|arr)|"
    r"total\s+headcount|"
    r"gross(?:\s+(?:sales|revenue|pay|profit|income))?|total\s+deductions?|contract\s+total|revised\s+contract\s+amount|estimate\s+at\s+completion|eac|unbilled\s+amount|total\s+toward\s+degree|remaining\s+benefit|total\s+freight|chargeable\s+weight|due|net|surplus|net\s+surplus|change\s+in\s+net\s+assets|excess|deficit|"
    r"operating\s+(?:income|profit)|pretax\s+(?:income|profit)|本期淨利|稅後淨利|total\s+expenses?|總費用|費用總計|费用总计|"
    r"ebitda|ebit|net\s+earnings|(?:profit|earnings)\s+before\s+tax|"
    r"income\s+from\s+operations|營業損益|稅前損益|本期損益|綜合損益|"
    r"稅後損益|息稅前利益|息稅折舊攤銷前利益|"
    r"income\s+before\s+tax|營業利益|營業淨利|稅前淨利|稅前利益)"
    r"(?:\s*\([^)]*\))?\s*[:：]?\s*$"
    r"|^(?:overall|combined|year[-\s]to[-\s]date)"
    r"(?:\s+(?:amount|sum|value|sales|revenue|income))?"
    r"(?:\s*\([^)]*\))?\s*[:：]?\s*$"
    r"|^(?:combined|overall)[\s-]*(?:sub)?totals?"
    r"(?:\s*\([^)]*\))?\s*[:：]?\s*$"
    r"|^(?:Q[1-4]|quarter\s*[1-4]|第[一二三四]季)\s*(?:sub)?total"
    r"|^(?:Gesamt(?:betrag|summe)?|Totale|Итого|Всего|Сумма|"
    r"Подытог|Итого\s+к\s+оплате|รวม(?:ทั้งสิ้น)?|ยอดรวม|"
    r"รวมเงิน|ยอดสุทธิ|Tổng\s+cộng|Tổng\s+số|Thành\s+tiền)"
    r"(?:\s*\([^)]*\))?\s*[:：]?\s*$"
    r"(?:\s*\([^)]*\))?\s*[:：]?\s*$"
    r"|^(?:総計|総額|小計)(?:\s*\([^)]*\))?\s*[:：]?\s*$"
    r"|^(?:sous[-\s]total|zwischensumme|summe|gesamtsumme|"
    r"totale|subtotale|importo\s+totale|totaal|subtotaal|"
    r"eindtotaal|"
    r"gesamtbetrag|suma|importe\s+total|montant\s+total|"
    r"jumlah\s+(?:akhir|keseluruhan)|total\s+bayar|"
    r"kabuuang\s+(?:halaga|babayaran))"
    r"(?:\s+(?:ohne|hors|sans|sin|exkl\.?|excluding|excl\.?|incl\.?|inkl\.?|inc\.?|ex)"
    r"\s+\S+(?:\s+\S+)?)?(?:\s*\([^)]*\))?\s*[:：]?\s*$"
    r"|^(?:total|summe|suma|totale|totaal)\s+(?:ohne|hors|sans|sin|exclusief|zonder)\s+\S+(?:\s+\S+)?"
    r"(?:\s*\([^)]*\))?\s*[:：]?\s*$",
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
    r"discount(?!ed| price)|withholding|withheld|income tax|deductions?|advance\s+(?:recovery|repayment)|deductive\s+change|"
    r"retention|holdback|payments?(?! method)|gift cards?|"
    r"gift cards? redeemed|store credit applied|"
    r"deduct(?:ion|ed)?|markdowns?|shrinkage|"
    r"rebate|allowance|coupons?|vouchers?|promo(?!tion)|"
    r"chargebacks?|refunds?(?!able)|"
    r"returns?\b(?! rate| department| dept| policy)|"
    r"credit notes?|credits?(?! card)\b|less:|minus|cashback|"
    r"折扣|預扣|扣繳|扣款|減項|扣除|扣減|貸方|折讓|優惠券|優惠(?!價|价)|保留款|預付款扣回|扣回|變更減帳|"
    r"割引|値引き|クーポン|返品|返金|할인|쿠폰|환불|반품|"
    r"remise|rabatt|descuento|réduction|nachlass|skonto|"
    r"bonificación|devolución|remboursement|rückgabe|"
    r"desconto|sconto|korting|скидк|купон|ส่วนลด|คูปอง|"
    r"giảm\s+giá|chiết\s+khấu|diskon|diskaun|potongan|"
    r"diskwento|bawas|خصم|تخفيض|הנחה|छूट|ছাড়|தள்ளுபடி|rabat|upust|zniżk|slev|kedvezmény|kedvezmeny|alennus|"
    r"reducer|έκπτωσ|отстъпк|намален|знижк|popust|попуст|"
    r"descompte|deskontua|disgownt|lascaine|indirim(?!li)|iskonto(?!lu)|تخف[یي]ف|رعایت(?!ی)|తగ్గింపు|ರಿಯಾಯಿತಿ|കിഴിവ്|ਛੋਟ(?!ਾ)|છૂટ(?!ક)|सूट(?!केस)|punguzo|rangwame|ẹ̀dinwó|edinwo|mbelata|ቅናሽ|छुट(?!्टी)|လျှော့စျေး|បញ្ចុះតម្លៃ|වට්ටම|ສ່ວນຫຼຸດ|chegirma|чегирма|жеңілдік|jeñildik|jenildik|жеңилдик|чегирме|тахфиф|хөнгөлөлт|зніжка|ფასდაკლება|զեղչ|endirim|"
    r"\bwht\b|\btds\b|\bvds\b|\bait\b|উৎসে\s+কর|अग्रिम\s+कर\s+कट्टी|රඳවා\s+ගැනීමේ\s+බද්ද|ពន្ធកាត់ទុក|ကြိုတင်ခွန်|\bepf\b|\bnssf\b|\bssf\b|\bp\s*ph\s*(?:pasal\s*)?\d+\b|\bewt\b|\bcwt\b|\bfwt\b|cukai\s+pegangan|ภาษีหัก\s*ณ\s*ที่จ่าย|thuế\s+khấu\s+trừ|thuế\s+tncn|cukai\s+pendapatan|thuế\s+thu\s+nhập|ภาษีเงินได้|pajak\s+penghasilan|rabais|ristourne|escompte|prijsvermindering|vermindering|skont|zbritje|afsláttur|ermässigung|vergünstigung|sniženje|umanjenje|снижење|умањење|rabat|рабат|zľav|zlava|nuolaid|atlaid|allahindl|soodust|"
    r"erstattung|retour|gutschrift|"
    r"扣薪|勞退自提|自提|已執行|已使用|已支出|"
    r"退款|退貨|銷貨退回|提款|出庫|領料|勞保|健保|所得稅|回扣|耗損|盤虧|"
    r"流出|累計折舊|累計攤銷|備抵|庫藏股|處分|沖銷|報廢|減損|"
    r"disposals?|write-?offs?|eliminations?|intersegment|"
    r"withdrawals?|outbound|outflows?|cash\s*out|"
    r"accumulated\s+(?:depreciation|amortization)|"
    r"treasury\s+stock", re.IGNORECASE)
# One rate vocabulary for amount/percent/rate shapes in both
# orientations: a word that signs a percent row signs a rate
# column and an amount column identically.
_RATE_WORDS = re.compile(
    r"tax|vat|gst|pst|hst|qst|surcharge|discount|withholding|withheld|"
    r"coupon|voucher|promo(?!tional)|shipping|delivery|handling|"
    r"service|tip|gratuity|commission|rebate|refund|allowance|"
    r"cashback|savings|fee|returns?|credits?|deductions?|"
    r"chargebacks?|markdowns?|shrinkage|interest|markup|levy|duty|"
    r"contingency|apr|royalt(?:y|ies)|growth|margin|yield|cogs|"
    r"retention|holdback|opex|depreciation|amortization|"
    r"payments?|gift cards?|sg&a|g&a|"
    r"cost of (?:goods|sales|revenue)|operating expenses?|"
    r"稅|税|折扣|優惠|佣金|回扣|預扣|扣繳|退款|扣款|折讓|耗損|盤虧|"
    r"運費|手續費|附加|服務費|利息|利率|減免|促銷|特惠|加價|"
    r"割引|値引き|クーポン|할인|쿠폰|"
    r"remise|rabatt|descuento|desconto|sconto|korting|"
    r"скидк|купон|ส่วนลด|คูปอง|giảm\s+giá|chiết\s+khấu|"
    r"diskon|diskaun|potongan|diskwento|bawas|خصم|تخفيض|הנחה|छूट|ছাড়|தள்ளுபடி|rabat|upust|zniżk|slev|kedvezmény|kedvezmeny|alennus|"
    r"reducer|έκπτωσ|отстъпк|намален|знижк|popust|попуст|"
    r"descompte|deskontua|disgownt|lascaine|indirim(?!li)|iskonto(?!lu)|تخف[یي]ف|رعایت(?!ی)|తగ్గింపు|ರಿಯಾಯಿತಿ|കിഴിവ്|ਛੋਟ(?!ਾ)|છૂટ(?!ક)|सूट(?!केस)|punguzo|rangwame|ẹ̀dinwó|edinwo|mbelata|ቅናሽ|छुट(?!्टी)|လျှော့စျေး|បញ្ចុះតម្លៃ|වට්ටම|ສ່ວນຫຼຸດ|chegirma|чегирма|жеңілдік|jeñildik|jenildik|жеңилдик|чегирме|тахфиф|хөнгөлөлт|зніжка|ფასდაკლება|զեղչ|endirim|"
    r"\bwht\b|\btds\b|\bvds\b|\bait\b|উৎসে\s+কর|अग्रिम\s+कर\s+कट्टी|රඳවා\s+ගැනීමේ\s+බද්ද|ពន្ធកាត់ទុក|ကြိုတင်ခွန်|\bepf\b|\bnssf\b|\bssf\b|\bp\s*ph\s*(?:pasal\s*)?\d+\b|\bewt\b|\bcwt\b|\bfwt\b|cukai\s+pegangan|ภาษีหัก\s*ณ\s*ที่จ่าย|thuế\s+khấu\s+trừ|thuế\s+tncn|cukai\s+pendapatan|thuế\s+thu\s+nhập|ภาษีเงินได้|pajak\s+penghasilan|rabais|ristourne|escompte|prijsvermindering|vermindering|skont|zbritje|afsláttur|ermässigung|vergünstigung|sniženje|umanjenje|снижење|умањење|rabat|рабат|zľav|zlava|nuolaid|atlaid|allahindl|soodust|"
    r"kdv|مال[یي]ات|ٹیکس|დღგ|աահ|ədv|пдв|"
    r"réduction|nachlass|tva|mwst|iva|btw|tps|tvq|ust|"
    r"\btcs\b|\b(?:c|s|i|ut)?gst\b|\bfed\b|\bsd\b|"
    r"\bppn\b|\bsst\b|\bgtgt\b|ภาษีมูลค่าเพิ่ม|"
    r"pajak\s+pertambahan\s+nilai|"
    r"cukai\s+jualan|thuế\s+giá\s+trị\s+gia\s+tăng|"
    r"nhil|getfund|ভ্যাট|মূসক|আয়কর|मूल्य\s+अभिवृद्धि\s+कर|අගය\s+එකතු\s+කළ\s+බද්ද|អាករលើតម្លៃបន្ថែម|ကုန်သွယ်လုပ်ငန်းခွန်|\bsscl\b|\bapit\b|\btos\b|\bplt\b|"
    r"mehrwertsteuer", re.IGNORECASE)
_TAX_LIKE = re.compile(
    r"tax|vat|gst|pst|hst|qst|tva|mwst|iva|btw|alv|moms|mva|"
    r"kdv|مال[یي]ات|ٹیکس|დღგ|աահ|ədv|пдв|tvsh|vsk|ддв|"
    r"tps|tvq|ust|nhil|getfund|levy|sscl|apit|tos|plt|ppn|sst|gtgt|ภาษีมูลค่าเพิ่ม|pajak\s+pertambahan\s+nilai|cukai\s+jualan|thuế\s+giá\s+trị\s+gia\s+tăng|मूल्य\s+अभिवृद्धि\s+कर|අගය\s+එකතු\s+කළ\s+බද්ද|អាករលើតម្លៃបន្ថែម|ကုန်သွယ်လုပ်ငန်းခွန်|"
    r"(?:c|s|i|ut)?gst|ppn|sst|gtgt|ภาษีมูลค่าเพิ่ม|"
    r"pajak\s+pertambahan\s+nilai|cukai\s+jualan|"
    r"thuế\s+giá\s+trị\s+gia\s+tăng|"
    r"ভ্যাট|মূসক|আয়কর|稅|税",
    re.IGNORECASE)
# One subtotal vocabulary for segment logic in both
# orientations: a subtotal word recognised by TOTAL_LABEL
# must segment identically as a row label and as a column
# header, or the grand total double-counts its segment.
_SUBTOTAL_WORDS = re.compile(
    r"sub[\s-]*total|sous[-\s]total|zwischensumme|小計|小计|소계|"
    r"υποσύνολο|междинна\s+сума|підсумок|"
    r"međuzbir|medjuzbir|међузбир|međuzbroj|medjuzbroj|"
    r"medzisúčet|medzisucet|tarpinė\s+suma|tarpine\s+suma|"
    r"starpsumma|vahesumma|vmesna\s+vsota|"
    r"mezisoučet|mezisoucet|részösszeg|reszosszeg|"
    r"azpitotala|is[-\s]gyfanswm|fo[-\s]iomlán|"
    r"ara\s+toplam|جمع\s*فرع[یي]|ذیلی\s+کل|"
    r"subtotali|zwëschenzomm|nëntotali|millisumma|"
    r"меѓузбир|zwischentotal|"
    r"ఉపమొత్తం|ಉಪಮೊತ್ತ|ഉപആകെ|ਉਪ[-\s]?ਕੁੱਲ|"
    r"પેટા\s+કુલ|उपएकूण|jumla\s+ndogo|"
    r"[ƙk]aramin\s+jimla|àpapọ̀\s+kékeré|apapo\s+kekere|"
    r"obere\s+ngụkọta|obere\s+ngukota|ንዑስ\s+ድምር|"
    r"उपजम्मा|ပေါင်းချုပ်|សរុបរង|උප\s+එකතුව|ຍອດຍ່ອຍ|"
    r"oraliq\s+jami|оралик\s+жами|аралық\s+сома|"
    r"aralyq\s+soma|аралык\s+сумма|ҷамъи\s+мобайнӣ|"
    r"завсрын\s+дүн|прамежкавая\s+сума|"
    r"შუალედური\s+ჯამი|ենթագումար|ara\s+cəm|ara\s+cem|"
    r"välisumma|delsumma|delsum|subtotale|subtotaal|"
    r"Q[1-4]\s*total|第[一二三四]季|應發總額|應扣總額|扣款總額|total\s+deductions?|(?<!現金)(?<!流量)淨額", re.IGNORECASE)
# One identifier-header vocabulary for every consumer (row
# totals, number-as-text, missing-value): three drifting
# copies each missed headers the others knew.
_ID_HEADER = re.compile(
    r"\bid\b|[\u4e00-\u9fff]id(?![a-z])|"
    r"(?:booking|order|customer|member|user|hotel|flight|"
    r"account|employee|invoice|card)id(?![a-z])|_id(?![a-z])|"
    r"\bsku\b|code|phone|postal|zip|serial|barcode|"
    r"isbn|issn|account|rank|ranking|"
    r"latitude|longitude|staff\s*no|room\s*(?:no|number)|"
    r"license\s*plate|(?:post|checkpoint|site|guard|dispatch|truck|vehicle|crew|move|mover|session|shoot|storage\s+unit|bin|locker|pallet\s+position|item|product|pastry|pickup|queue|cup|book|edition)\s*(?:number|no\.?)|取餐號|取餐号|杯號|杯号|書號|书号|版次號|版次号|品項號|產品號|商品號|品项号|产品号|商品号|哨號|哨點號|哨点号|派車號|車號|車次號|司機號|搬運單號|派车号|车号|车次号|司机号|倉位號|庫位號|仓位号|库位号|(?:appointment|job|visit|service|cleaner)\s*(?:number|no\.?)|預約號|清潔員號|预约号|清洁员号|(?:space|stall|bay|spot)\s*(?:number|no\.?)|車位號|停車位號|停车位号|\bmrn\b|medical\s+record|patient\s+(?:number|no\.?)|bed\s+number|admission\s+number|"
    r"(?:order|member|card|invoice|passport|license|tax|vat|shipment|warehouse|waybill|store|branch|room|rm|pet|child|student|pupil|class|resident|case|couple|wedding|booking|table|"
    r"account|customer|employee|tracking)\s*(?:number|no\.?)|"
    r"編號|编号|號碼|号码|卡號|卡号|電話|郵遞|學號|学号|"
    r"工號|工号|員編|帳號|账号|"
    r"(?:會員|会员)(?:編號|编号|卡號|卡号|證號|证号|號|号)|證號|证号|身分證|身份證|房號|樓層|車牌|车牌|"
    r"序號|排名|名次|手機|座號|統編|發票號碼|緯度|經度|"
    r"代碼|代号|代號|代号|物件號|戶號|地號|建號|保單號|電號|表號|單號|单号|店號|店号|房間號|房间号|房號|房号|寵物編號|宠物编号|住民號|住民号|案號|案号|案件號|案件号|新人號|場次號|訂席號|桌號|订席号|桌号|門市號|门市号|門店號|门店号|分店號|分店号|bill\s+of\s+lading\s+no|"
    r"branch\s+number|unit\s+no|property\s+no|lot\s+no|"
    r"(?:機台|工單|批|設備)號|(?:machine|batch|equipment|work\s*order)\s*(?:no\.?|number)|"
    r"parcel\s+number|policy\s+no|meter\s+no|ticker|symbol|"
    r"班級(?![^|]{0,4}(?:人數|人数|數|数|率|占比))|"
    r"病歷號|床號|住院號|床位號|航班(?![數数總总準准取])|"
    r"座位(?![數数總总率])|區碼|條碼", re.IGNORECASE)
_EXCL_TAX = re.compile(
    r"excl\.?|exkl\.?|ekskl\.?|excluding|ex-tax|ex tax|hors\s|sans\s|ilman\s|uten\s|uden\s|"
    r"hariç|haric|بدون\s+مال[یي]ات|ٹیکس\s+کے\s+بغیر|"
    r"eskluż|ouni\s+tva|pa\s+tvsh|án\s+vsk|без\s+ддв|"
    r"(?:ex|excl\.?|exkl\.?)\s*(?:btw|tps|tvq|ust|mwst)|"
    r"(?:incl\.?|inkl\.?|inc\.?)\s*(?:btw|tps|tvq|ust|mwst)|"
    r"sin\s|ohne\s|exclusief\s|zonder\s|before\s+"
    r"(?:tax(?:es)?|vat|gst|shipping|discount|fees?)|未稅|不含稅|稅前|"
    r"未含|不含|不包括|未包括",
    re.IGNORECASE)


def _is_tax_component(component_text) -> bool:
    """A tax row itself (稅額/營業稅/Sales tax), not a service
    whose name merely contains 稅 (稅務諮詢費)."""
    if re.search(r"advisory|consult|preparation|service|"
                 r"諮詢|咨询|顧問|顾问|服務|服务",
                 component_text, re.IGNORECASE):
        return False
    return bool(re.search(
        r"稅額|稅金|稅款|營業稅|所得稅|消費稅|增值稅|"
        r"^(?:稅|税)$|(?<![a-z])(?:tax|vat|gst|pst|hst|qst|tva|mw\s*st|iva|btw|alv|moms|mva|kdv|tvsh|vsk|ддв|tps|tvq|ust|nhil|getfund|levy|sscl|apit|tos|plt|ppn|sst|gtgt|ภาษีมูลค่าเพิ่ม|pajak\s+pertambahan\s+nilai|cukai\s+jualan|thuế\s+giá\s+trị\s+gia\s+tăng|मूल्य\s+अभिवृद्धि\s+कर|අගය\s+එකතු\s+කළ\s+බද්ද|អាករលើតម្លៃបន្ថែម|ကုန်သွယ်လုပ်ငန်းခွန်|(?:c|s|i|ut)?gst|ভ্যাট|মূসক|আয়কর|টیکس)"
        r"(?![a-z])", component_text, re.IGNORECASE))


def _excluded_component(total_text, component_text):
    """Total excl. X: component X is shown but not composed.
    X may be tax/VAT/GST (any tax-like row), shipping or
    discount. Chinese 未稅/稅前 excludes tax rows."""
    if re.search(r"ex-tax|ex tax", total_text, re.I):
        return bool(_is_tax_component(component_text))
    m = re.search(
        r"(?:excl\.?|exkl\.?|ekskl\.?|excluding|hors|sans|sin|ohne|exclusief|zonder|ilman|uten|uden)\s+"
        r"((?:tax|vat|gst|pst|hst|qst|tva|mw\s*st|iva|btw|alv|moms|mva|ppn|sst|gtgt|kdv|shipping|discount|payment|returns|allowance|fees?)"
        r"(?:\s+(?:and|&)\s*(?:tax|vat|gst|pst|hst|qst|shipping|"
        r"discount))*)",
        total_text, re.I)
    if m:
        words = re.findall(
            r"tax|vat|gst|pst|hst|qst|tva|mw\s*st|iva|btw|alv|moms|mva|ppn|sst|gtgt|kdv|shipping|discount|payment|returns|allowance|fees?",
            m.group(1).casefold())
        for word in (w.replace(" ", "") for w in words):
            if word in ("tax", "vat", "gst", "pst", "hst", "qst",
                        "tva", "mwst", "iva", "btw", "alv", "moms", "mva",
                        "ppn", "sst", "gtgt", "kdv"):
                if _is_tax_component(component_text):
                    return True
            elif word in component_text.casefold():
                return True
        return False
    m = re.search(
        r"before\s+((?:tax(?:es)?|vat|gst|shipping|discount|fees?)"
        r"(?:\s+(?:and|&)\s*(?:tax(?:es)?|vat|gst|shipping|"
        r"discount|fees?))*)",
        total_text, re.I)
    if m:
        _zh = {"shipping": r"運費|运费|郵資|配送",
               "discount": r"折扣|優惠|折讓",
               "fee": r"手續費|手续费|費用",
               "fees": r"手續費|手续费|費用"}
        for word in re.findall(
                r"tax(?:es)?|vat|gst|shipping|discount|fees?",
                m.group(1).casefold()):
            if word in ("tax", "taxes", "vat", "gst"):
                if _is_tax_component(component_text):
                    return True
            elif word in ("fee", "fees"):
                if re.search(r"(?<![a-z])fees?(?![a-z])|"
                             r"手續費|手续费|費用",
                             component_text, re.I):
                    return True
            elif word == "shipping":
                if re.search(r"shipping|freight|delivery|"
                             r"運費|运费|郵資|配送",
                             component_text, re.I):
                    return True
            elif word in component_text.casefold() or \
                    re.search(_zh[word], component_text):
                return True
        return False
    # Chinese exclusion, generalised: 未含/不含/不包括 X
    # excludes the X component (未含運費, 不含稅, 未含折扣);
    # 稅前/未稅 exclude tax. 含運費 (including) never matches:
    # the negation is required.
    m = re.search(
        r"(?:未含|不含|不包括|未包括|排除|不計|未計)"
        r"([^）)\s]{1,8})",
        total_text) or re.search(
        r"([^（(\s]{1,8})除外", total_text)
    if m:
        excluded = m.group(1)
        # Compound exclusions (運費及稅金) exclude every named
        # category; unknown nouns (包裝費/保險費) exclude a
        # component whose label contains them verbatim.
        _known = False
        for _pat, _comp in (
                (r"運費|运费|郵資|邮资|配送|shipping",
                 r"運費|运费|郵資|邮资|配送|shipping|freight|"
                 r"delivery"),
                (r"稅|税|tax|vat|gst", None),
                (r"折扣|優惠|discount",
                 r"折扣|優惠|折讓|discount"),
                (r"手續費|手续费|fee",
                 r"手續費|手续费|fee")):
            if re.search(_pat, excluded, re.I):
                _known = True
                if _comp is None:
                    if _is_tax_component(component_text):
                        return True
                elif re.search(_comp, component_text, re.I):
                    return True
        if _known:
            return False
        _noun = re.sub(r"及|和|與|、", "", excluded)
        _noun = re.sub(
            r"(?:總計|小計|合計|總額|金額)$", "", _noun)
        return bool(_noun) and _noun in component_text
    if re.search(r"未稅|不含稅|稅前", total_text):
        return bool(_is_tax_component(component_text))
    return False
_RATE_LABEL = re.compile(
    # 稅率銷售額/零稅率銷售額 is a sales amount at that rate,
    # not the rate itself: 率 followed by an amount noun
    # (銷售額/金額) never makes a rate label.
    r"%|\brate\b(?!\s+(?:sales|amount))|"
    r"(?:稅率|税率|折扣率|折讓率|優惠率|退款率|扣款率|"
    r"利率|費率|回扣率|佣金率)"
    r"(?![一-鿿]{0,3}(?:額|额|金額|金额))|"
    r"率\s*(?:%|[:：])?\s*$", re.IGNORECASE)
# Salary-only deductions: bare tax/insurance/pension deduct from
# gross pay to net pay, but add in an expense list and (sales tax)
# in an invoice summary. They need a salary context, not merely
# a net/subtotal anchor.
_SALARY_DEDUCTION = re.compile(
    r"\btax\b|insurance|pension|401\s*\(k\)|403\s*\(b\)|"
    r"retirement|union dues|garnishment|medicare|"
    r"social security|\bfica\b|社保|公積金|公积金|"
    r"退休金|勞保費|健保費|\bpcb\b|cukai\s+pegangan|"
    r"cukai\s+pendapatan|thuế\s+thu\s+nhập|ภาษีเงินได้|"
    r"\bp\s*ph\s*(?:pasal\s*)?\d+\b|\bewt\b|\bcwt\b|"
    r"\bfwt\b|ภาษีหัก\s*ณ\s*ที่จ่าย|thuế\s+khấu\s+trừ|"
    r"thuế\s+tncn", re.IGNORECASE)
_SALARY_CONTEXT = re.compile(
    r"net\s+pay|(?:gross|base|basic)\s+(?:salary|pay)|"
    r"實領|應發薪資|應發工資|應發總額|應扣總額|扣款總額|"
    r"total\s+deductions?|基本薪資|底薪", re.IGNORECASE)
_DEDUCTION_SUBTOTAL = re.compile(
    r"^(?:扣款總額|應扣總額|扣除總額|扣繳總額|"
    r"total\s+deductions?)$", re.IGNORECASE)
# Premium-split base （投保金額/投保薪資） is the salary the
# shares are computed from, not a share itself: with
# 被保險人/投保單位/政府 share rows present, 總額 is the
# shares alone, never base + shares.
_PREMIUM_BASE = re.compile(
    r"^(?:投保金額|投保薪資|投保工资|投保工資|"
    r"insured\s+(?:amount|salary)|salary\s+base)$",
    re.IGNORECASE)
_PREMIUM_SHARE = re.compile(
    r"被保險人|投保單位|政府負擔|雇主負擔|員工負擔|^政府$|"
    r"insured|employer|government", re.IGNORECASE)
_CREDITS_HEADER = re.compile(
    r"^(?:credits?|學分|学分)$", re.IGNORECASE)
_GRADE_HEADER = re.compile(
    r"grade\s*point|gpa|績點|绩点|百分位|percentile|"
    r"平均成績|平均成绩", re.IGNORECASE)
_NET_LABEL = re.compile(
    r"net|payable|實領|應付|balance|餘額|庫存|stock|inventory",
    re.IGNORECASE)
# Closing balance / 期末餘額 is a total only with an opening
# anchor in the same block: without one the opening figure is
# invisible and checking would false-alarm (disclosed
# non-label); with one, opening + in - out must reconcile,
# exactly like 期末庫存/結存/ending inventory.
# Rollforward closings are totals only with their
# opening/prior anchor in the same segment (caller
# requires it). The noun after closing/ending/期末 is a
# whitelist of figures that roll forward: Closing remarks,
# Closing date, Closing ceremony and 期末會議 are prose,
# not closing balances.
_CLOSING_NOUN_ZH = (
    r"(?:餘額|余额|人數|人数|庫存量|庫存|库存|權益|权益|"
    r"股東權益|股东权益|現金餘額|现金余额|現金|现金|存款|營收|营收|收入|"
    r"固定資產|固定资产|累計折舊|累计折旧|備抵|备抵|"
    r"保留盈餘|股本|借款|負債|负债|點數|点数|積分|积分|"
    r"資產|资产|會員人數|會員|用戶數|用戶|客戶數|客戶|"
    r"訂閱數|訂閱|結存|結餘|應收帳款|應付帳款|存貨|存货|"
    r"在製品|在制品|預付費用|预付费用|應付費用|应付费用|應付稅款|应付税款|禮券負債|禮品卡負債|淨利|利潤|利润|"
    r"員工人數|員工|訂閱者|商譽|遞延收入|淨資產|營業收入|銷售額|會員數|会员数|訂單數|订单数|"
    r"訂單|订单|數量|数量|金額|金额|MRR|ARR|月經常性收入|訂閱收入|席次|授權席次|試用帳號|試用|學生人數|在學人數|"
    r"貸款餘額|放款餘額|存款餘額|貸款|放款)")
_CLOSING_LABEL = re.compile(
    r"^(?:(?:closing|ending)\s+(?:balance|equity|"
    r"shareholders'?\s+equity|inventory|stock|cash|bank|"
    r"headcount|users?|customers?|members?|subscribers?|employees?|staff|revenue|sales|profit|prepaid|subscriptions?|accounts?|funds?|reserves?|deposits?|loans?|bonds?|shares?|units?|tickets?|cases?|patients?|students?|enrollment|contracts?|projects?|tasks?|items?|products?|materials?|equipment|claims?|policies|premiums?|principal|liability|asset|goodwill|deferred\s+revenue|lease\s+liability|working\s+capital|tax\s+payable|accrued\s+(?:expenses?|liabilities)|gift\s+cards?\s+liabilit(?:y|ies)|prepaid\s+expenses?|"
    r"debt|loan|receivables?|payables?|assets?|"
    r"liabilities|capital|allowance|provision|"
    r"retained\s+earnings|fixed\s+assets?|"
    r"accumulated\s+depreciation|points?|backlog|wip|"
    r"mrr|arr|orders?|quantity|qty|amount|seats?|licensed\s+seats?|trials?|trial\s+accounts?|cash\s+balance|bank\s+balance|(?:deposits?|loans?)\s+balance|usd|eur|gbp|jpy|twd|cny|hkd)|"
    r"(?:month|quarter|year|period)[-\s]end(?:\s+(?:cash\s+balance|bank\s+balance|balance|cash|bank|headcount|users?|inventory|employees?|subscribers?|members?|customers?|orders?|revenue|sales|profit|staff|mrr|arr))?|end[-\s]of[-\s](?:the\s+)?period(?:\s+(?:balance|cash|bank))?|balance\s+at\s+(?:the\s+)?(?:period\s+)?end(?:\s+of\s+(?:the\s+)?period)?|"
    r"(?:期末|月末|季末|年末)" + _CLOSING_NOUN_ZH +
    r"(?:總額|總計|合計)?|"
    r"本期結餘|本期末餘額|結存|今年" + _CLOSING_NOUN_ZH + r"|本期營收|"
    r"current\s+(?:revenue|sales|ebitda|ebit|income|profit)|"
    r"carried\s+forward|balance\s+c/f|"
    r"remaining\s+budget|剩餘預算|剩餘(?:金額)?|剩余(?:金额)?|"
    r"(?:new|statement)\s+balance)"
    r"(?:\s+(?:usd|eur|gbp|jpy|twd|cny|hkd|aud|cad|chf|ntd|rmb))?"
    r"(?:\s*(?:\([^)]*\)|（[^）]*）))?\s*[:：]?\s*$",
    re.IGNORECASE)
_OPENING_LABEL = re.compile(
    r"^(?:opening(?:\s+(?:cash\s+balance|bank\s+balance|(?:deposits?|loans?)\s+balance|balance|equity|inventory|stock|cash|employees?|staff|revenue|sales|profit|prepaid|subscriptions?|accounts?|funds?|reserves?|deposits?|loans?|bonds?|shares?|units?|tickets?|cases?|patients?|students?|contracts?|projects?|tasks?|items?|products?|materials?|equipment|claims?|policies|premiums?|principal|liability|asset|goodwill|deferred\s+revenue|lease\s+liability|working\s+capital|tax\s+payable|accrued\s+(?:expenses?|liabilities)|gift\s+cards?\s+liabilit(?:y|ies)|prepaid\s+expenses?|"
    r"bank|provision|retained\s+earnings|subscribers?|"
    r"headcount|users?|customers?|points?|debt|loan|"
    r"receivables?|payables?|assets?|liabilities|capital|"
    r"allowance|wip|backlog|mrr|arr|members?|accumulated\s+(?:depreciation|amortization)|"
    r"fixed\s+assets?|orders?|quantity|qty|amount|seats?|licensed\s+seats?|trials?|trial\s+accounts?|enrollment|students?))?|balance\s+at\s+(?:the\s+)?beginning|"
    r"beginning(?:\s+(?:balance|equity|inventory|stock|cash|"
    r"headcount|users?|customers?|members?|subscribers?|"
    r"retained\s+earnings|of\s+(?:period|year|month)))?|"
    r"brought\s+forward|balance\s+b/f|"
    r"(?:prior|previous)(?:\s+(?:year|period|month))?\s+"
    r"(?:balance|revenue|sales|income|profit|ebitda|ebit|"
    r"equity|inventory|headcount|users?|customers?|"
    r"subscribers?|mrr|arr)|"
    # 期初X / 年初X / 上期X / 去年X / 上年度X with a noun
    # suffix, never prose: 期初營業時間/去年同期備註/去年支出
    # do not anchor a closing row.
    r"(?:期初|年初|月初|季初|上期|上期末|去年|上年度|上年)"
    r"(?!營業時間|營業日|日期|時間|同期|支出|費用|備註|說明|註)"
    # Suffix is a figure noun, never prose: 去年餘額已結清
    # is a sentence about last year, not an anchor.
    r"(?:餘額|余额|人數|人数|庫存量|庫存|库存|權益|权益|"
    r"現金餘額|现金余额|現金|现金|存款|營收|营收|營業收入|收入|銷售額|"
    r"固定資產|固定资产|累計折舊|累计折旧|備抵|备抵|"
    r"保留盈餘|股本|借款|負債|负债|點數|点数|積分|积分|"
    r"資產|资产|會員|用戶|客户|客戶|訂閱|結存|結餘|"
    r"應收帳款|應付帳款|存貨|存货|在製品|在制品|"
    r"預付費用|预付费用|應付費用|應付稅款|遞延收入|禮券負債|禮品卡負債|會員人數|員工人數|員工|訂閱者|用戶數|客戶數|"
    r"訂閱數|淨利|利潤|利润|會員數|会员数|訂單數|订单数|"
    r"貸款餘額|放款餘額|存款餘額|貸款|放款|"
    r"訂單|订单|股東權益|股东权益|數量|数量|金額|金额|MRR|ARR|月經常性收入|訂閱收入|席次|授權席次|試用帳號|試用|學生人數|在學人數)?)"
    r"(?:\s+(?:usd|eur|gbp|jpy|twd|cny|hkd|aud|cad|chf|ntd|rmb))?"
    r"(?:\s*(?:\([^)]*\)))?\s*[:：]?\s*$",
    re.IGNORECASE)
_REMAINING_BUDGET = re.compile(
    r"^(?:remaining\s+budget|剩餘預算|剩余预算|"
    r"剩餘(?:金額)?|剩余(?:金额)?)"
    r"(?:\s*(?:\([^)]*\)))?\s*[:：]?\s*$", re.IGNORECASE)
_BUDGET_ANCHOR = re.compile(
    r"^(?:budget|預算|预算|total\s+budget|預算總額|預算金額|"
    r"年度預算|本期預算)(?:\s*(?:\([^)]*\)))?\s*[:：]?\s*$",
    re.IGNORECASE)


def _is_opening_label(text) -> bool:
    return isinstance(text, str) and bool(
        _OPENING_LABEL.match(normalize_label(text)))


_ANCHOR_FAMILIES = (
    ("quantity", r"數量|数量|quantity|qty"),
    ("amount", r"金額|金额|amount"),
    ("headcount", r"人數|人数|headcount|users?|customers?|"
                  r"members?|subscribers?|員工|員工人數"),
    ("inventory", r"庫存|库存|inventory|stock"),
    ("equity", r"權益|权益|equity|retained|保留盈餘|股本|"
               r"capital"),
    ("revenue", r"營收|营收|revenue|sales|收入"),
    ("cash", r"現金|现金|存款|cash|bank|deposits?"),
    ("loans", r"貸款|放款|loans?"),
    ("balance", r"餘額|余额|結存|結餘|balance"),
    ("asset", r"固定資產|固定资产|累計折舊|累计折旧|accumulated\s+(?:depreciation|amortization)|備抵|"
              r"allowance|provision|資產|资产|assets?"),
    ("debt", r"借款|負債|负债|debt|loan|liabilit|payable|accrued|deferred|應付|遞延|禮券負債"),
    ("points", r"點數|点数|points?|積分|积分"),
    ("mrr", r"\bmrr\b|\barr\b|月經常性收入|訂閱收入"),
    ("seats", r"seats?|席次"),
    ("trials", r"trials?|試用"),
)


def _anchor_family(text):
    t = normalize_label(text).casefold()
    for name, pattern in _ANCHOR_FAMILIES:
        if re.search(pattern, t, re.IGNORECASE):
            return name
    return None


def _anchor_matches(open_text, close_text) -> bool:
    """An opening anchor must be the same kind of figure as
    the closing row: 期初人數 does not anchor 期末餘額, and
    去年營收 anchors 今年營收, not a closing balance. A bare
    Opening/Beginning/brought-forward anchors any closing;
    an opening balance anchors balance/cash closings."""
    if _REMAINING_BUDGET.match(normalize_label(close_text)):
        return bool(_BUDGET_ANCHOR.match(
            normalize_label(open_text)))
    open_norm = normalize_label(open_text)
    close_norm = normalize_label(close_text)
    # Chinese 期初X/期末X (and 去年X/今年X): same suffix is
    # the same figure; a different suffix is a different one.
    open_zh = re.match(
        r"(?:期初|年初|月初|季初|上期|上期末|去年|上年度|上年)"
        r"([一-鿿]{1,8})$", open_norm)
    close_zh = re.match(
        r"(?:期末|月末|季末|年末|本期|今年)"
        r"([一-鿿]{1,8})$", close_norm)
    if open_zh and close_zh:
        if open_zh.group(1) == close_zh.group(1):
            return True
        # 期初餘額 -> 期末現金/結存 are balance-family kin.
        return _anchor_family(open_text) is not None and \
            _anchor_family(open_text) == _anchor_family(
                close_text)
    if re.fullmatch(
            r"(?:opening|beginning|brought\s+forward|"
            r"balance\s+b/f)\s*[:：]?", open_norm,
            re.IGNORECASE):
        return True
    open_family = _anchor_family(open_text)
    close_family = _anchor_family(close_text)
    if close_norm.casefold() in ("結存", "期末結存",
                                  "month-end", "month end",
                                  "carried forward"):
        return open_family in (None, "inventory", "balance",
                               "cash")
    if open_family is None or close_family is None:
        # 結存 with an opening-inventory anchor, month-end
        # with an opening balance: one side is generic.
        return True
    if open_family == close_family:
        return True
    return {open_family, close_family} <= {"balance", "cash"}


def _is_closing_label(text) -> bool:
    return isinstance(text, str) and bool(
        _CLOSING_LABEL.match(normalize_label(text)))


_BS_SECTIONS = {
    "assets", "liabilities", "equity", "current assets",
    "non-current assets", "noncurrent assets",
    "current liabilities", "non-current liabilities",
    "noncurrent liabilities", "shareholders' equity",
    "shareholder equity", "資產", "負債", "權益", "流動資產",
    "非流動資產", "流動負債", "非流動負債", "股東權益",
    "revenue", "expenses", "income", "donations",
    "收入", "支出",
}


def _section_name(label):
    """Balance-sheet section of a Total X / X總計 label."""
    text = normalize_label(label or "").casefold()
    text = re.sub(r"\s*\([^)]*\)\s*[:：]?\s*$", "", text)
    m = re.fullmatch(r"total\s+(.+)", text)
    if m:
        return m.group(1).strip()
    m = re.fullmatch(r"(.+?)(?:總計|合計|總額)", text)
    if m:
        return m.group(1).strip()
    return None


def _combined_sections(section):
    """'liabilities and equity' / 負債及權益 -> its parts."""
    if not section:
        return []
    parts = re.split(r"\s+and\s+|及|和|與|\+", section)
    parts = [part.strip() for part in parts if part.strip()]
    return parts if len(parts) >= 2 else []


def _cashflow_activity(text):
    """operating/investing/financing for an activity
    cash-flow bottom line, else None. Activity lines are
    parallel sections: 投資活動現金流量 after
    營業活動現金流量 sums only its own segment, never the
    previous activity line."""
    t = (text or "").casefold()
    if not re.search(
            r"cash\s+flows?|cash\s+(?:provided|used)|"
            r"net\s+cash|現金流量|現金流", t):
        return None
    for name, pat in (("operating", r"operating|operations|營業"),
                      ("investing", r"investing|投資"),
                      ("financing", r"financing|籌資|融資")):
        if re.search(pat, t):
            return name
    return None


def _is_decrease_total(total_text) -> bool:
    """淨減少 / Net decrease in cash: the label itself carries
    the sign, so the figure is a positive magnitude (the
    Taiwan statement convention; documented in README).
    The composed signed sum is negated before comparison,
    so a signed negative figure under a decrease label
    flags. 淨增加（減少） combined labels keep signed
    figures and do not match."""
    text = (total_text or "").casefold()
    if "增加" in text or "increase" in text:
        return False
    return bool(re.search(
        r"淨減少|net\s+decrease|decrease\s+in\s+cash|"
        r"cash(?:\s+flows?)?\s+used\s+in\s+"
        r"(?:operating|investing|financing)\s+activities",
        text))


def _direction_override(total_text, row_text):
    """Contextual direction that must win over the generic
    vocabularies in both orientations: True deducts, False
    adds, None defers. The closing noun decides Collections/
    收款 (deduct from receivables, add to cash), revenue
    recognition (deduct from deferred revenue, add to
    revenue), gift-card redemption (add to revenue, deduct
    from the gift-card liability) and prepaid additions
    (grow the prepaid asset); Credit Sales / Purchases on
    Credit are sales/purchases, not credits, while Credits
    Applied always reduce what is owed; credit-card fees
    deduct only from a net/revenue/income/cash bottom line
    (they add in an expense list totalling to plain Total)."""
    total = (total_text or "").casefold()
    row = (row_text or "").casefold()
    # Amount-owed / closing bottom lines: a payment made
    # （本期繳款/還款）, cashback （現金回饋, like English
    # cashback in _SUBTRACTIVE) and a bare 匯出 reduce what
    # is owed / the closing balance. Anchored, so
    # 繳款手續費/匯出手續費 (fees, which add) and a plain
    # expense-list Total (繳款 as an expense) are untouched;
    # 紅利點數 earned is not 回饋 and still adds.
    if _is_closing_label(total) or re.search(
            r"應繳|結欠|未付|尚欠|payable|amount\s+due|"
            r"balance\s+due|new\s+balance|"
            r"statement\s+balance", total):
        if re.fullmatch(
                r"(?:本期|已)?(?:繳款|還款|繳納)(?:金額)?|"
                r"(?:現金|紅利|刷卡)?回饋(?:金額)?|"
                r"匯出(?:金額)?|payments?|payment\s+made",
                row.strip()):
            return True
    # Net outflow/inflow bottom lines are positive magnitudes:
    # 淨流出 = 流出 - 流入, 淨流入 = 流入 - 流出 (Net outflow /
    # Net inflow likewise). The inflow inside a net-outflow
    # total deducts; it must not add up to the gross sum.
    _out_row = re.search(
        r"流出|outflows?|現金支出|^支出$|payments?|"
        r"資本支出|capex|償還|還款|發放股利|股利支出|"
        r"dividends?\s+paid", row)
    _in_row = re.search(
        r"流入|inflows?|現金收入|^收入$|receipts?|"
        r"出售資產|處分資產|新增借款|借款收入|股利收入", row)
    if re.search(r"淨(?:現金)?流出|流出淨額|"
                 r"net\s+(?:cash\s+)?outflows?", total):
        if _in_row and not _out_row:
            return True
        if _out_row:
            return False
    if re.search(r"淨(?:現金)?流入|流入淨額|"
                 r"net\s+(?:cash\s+)?inflows?", total):
        if _out_row and not _in_row:
            return True
        if _in_row:
            return False
    # Activity cash-flow bottom line (signed): capex, loan
    # repayment and dividends paid are outflows that deduct;
    # asset-sale and borrowing proceeds add.
    if re.search(r"cash\s+flows?|cash\s+(?:provided|used)|"
                 r"net\s+cash|現金流量|現金流", total) \
            or _is_decrease_total(total):
        if re.search(r"payments?\s+received|receipts?|"
                     r"收款|收入", row) and not re.search(
                r"payments?\s+made|paid", row):
            return False
        if re.search(r"資本支出|capex|capital\s+expenditure|"
                     r"purchase\s+of\s+(?:equipment|assets?|"
                     r"property)|購買設備|購置設備|"
                     r"償還借款|償還|還款|loan\s+repayments?|"
                     r"borrowings?\s+repaid|repayments?\s+of\s+"
                     r"borrowings?|發放股利|股利支出|"
                     r"dividends?\s+paid|^payments?$|"
                     r"cash\s+payments?|支出",
                     row):
            return True
        if re.search(r"出售資產|處分資產|asset\s+sales?|"
                     r"proceeds|新增借款|借款收入|borrowings?|"
                     r"股利收入|dividends?\s+received", row):
            return False
    if re.search(r"credit\s+sales|sales\s+on\s+credit|"
                 r"purchases?\s+on\s+credit|credit\s+purchases?|"
                 r"賒銷|賒購|赊销|赊购", row):
        return False
    if re.search(r"credits?\s+applied|store\s+credit\s+applied|"
                 r"抵用金|折抵", row):
        if re.fullmatch(r"total\s+credits?|credits?\s+total",
                        total.strip()):
            return False  # activity total sums applied credits
        return True
    if re.fullmatch(r"credit\s+balance|貸方餘額", row.strip()):
        if re.search(r"cash|bank|現金|存款", total):
            return False
        return True  # a credit balance reduces what is owed
    if re.search(r"credit\s+card\s+fees?|merchant\s+fees?|"
                 r"信用卡手續費", row):
        if re.search(r"net|revenue|sales|income|profit|closing|"
                     r"ending|期末|營收|淨", total):
            return True
        return None
    if re.search(r"decrease\s+in\s+(?:deposits?|loans?)|"
                 r"(?:存款|貸款|放款)減少", row):
        return True  # a decrease drains the closing balance
    if re.search(r"increase\s+in\s+(?:deposits?|loans?)|"
                 r"(?:存款|貸款|放款)增加", row):
        return False
    if re.search(r"(?:貸款|放款)收回|loan\s+(?:collections?|"
                 r"repayments?\s+received)|loans?\s+repaid\s+"
                 r"by\s+borrowers?", row):
        if re.search(r"loan|貸款|放款", total):
            return True  # borrowers repaying shrink loans
        return None
    if re.search(r"loans?\s+disbursed|disbursements?|"
                 r"新增(?:貸款|放款)|放款新增", row):
        if re.search(r"loan|貸款|放款", total):
            return False  # disbursement grows the loan book
        return None
    if re.search(r"collections?\s+received|收款入帳", row) \
            and not re.search(r"receivables?|應收", total):
        return False
    if re.search(r"collections?|收款|收回款|催收", row):
        if re.search(r"receivables?|payables?|應收|应收|應付|应付", total):
            return True
        if re.search(r"cash|bank|現金|现金|存款|revenue|"
                     r"營收|营收|income|收入", total):
            return False
        if re.search(r"collections?", row) and re.search(
                r"closing|ending", total):
            return True  # generic closing balance: outflow
        return None
    if re.search(r"(?:deferred\s+revenue|revenue)\s+"
                 r"recogni[sz]ed|recogni[sz]ed\s+revenue|"
                 r"遞延收入認列|收入認列|認列收入|递延收入确认|"
                 r"确认收入", row):
        if re.search(r"deferred|遞延|递延|預收|预收", total):
            return True
        if re.search(r"revenue|營收|营收|income|收入", total):
            return False
        return None
    if re.search(r"prepaid\s+additions?|additions?\s+to\s+"
                 r"prepaid|預付(?:費用)?新增|新增預付", row):
        if re.search(r"prepaid|預付|预付", total):
            return False
        if re.search(r"cash|現金|现金", total):
            return True
        return None
    if re.search(r"gift\s+cards?\s+redeemed|"
                 r"(?:禮券|禮品卡|礼品卡)兌換|兌換禮券", row):
        if re.search(r"liabilit|負債|负债|balance|amount\s+due|"
                     r"outstanding|應付|余额|餘額", total):
            return True
        if re.search(r"revenue|sales|income|營收|营收|銷售|"
                     r"销售|收入", total):
            return False
        return None
    if re.search(r"^accruals?$|accrued\s+(?:expenses?|"
                 r"liabilities)|本期應付|應付費用新增|新增應付", row) \
            and re.search(r"accrued|payable|應付", total):
        return False  # accruals grow the accrued balance
    if re.fullmatch(r"payments?|payment\s+made", row.strip()) \
            and re.search(r"closing|ending|期末|payable|"
                          r"accrued|應付", total):
        return True  # payments settle the closing balance
    if re.fullmatch(r"sales|revenue|營收|銷售額|銷售收入", row.strip()):
        if re.search(r"inventory|stock|庫存|存貨", total):
            return True  # sold goods leave inventory
        if re.search(r"receivables?|cash|bank|應收|現金|"
                     r"balance|餘額", total):
            return False  # sales grow receivables/cash
    if re.fullmatch(r"charges?|費用支出|支出", row.strip()) \
            and re.search(r"closing|ending|期末", total) \
            and re.search(r"payable|accrued|應付|負債|liabilit",
                          total):
        return False  # charges grow a payable owed
    if re.fullmatch(r"支出|費用支出", row.strip()) and \
            re.search(r"closing|ending|期末", total):
        return True  # 支出 drains a generic closing balance
    if re.search(r"^(?:cash\s+)?receipts?$|收款總額", row.strip()):
        if re.search(r"receivables?|應收", total):
            return True
        return False
    if re.search(r"net\s+(?:income|profit)|operating\s+"
                 r"(?:income|profit)|pretax|income\s+before\s+tax|"
                 r"gross\s+profit|淨利|營業利益|稅前|毛利", total) \
            and re.fullmatch(
                r"rent|wages?|salaries|salary|utilities|"
                r"insurance|租金|薪資|工資|水電費|保險費|"
                r"人事費用|營業費用|operating\s+expenses?",
                row.strip()):
        return True  # plain expense lines deduct from income
    _patient_share = re.search(
        r"copay|coinsurance|deductible|部分負擔|共付|自負",
        row)
    if _patient_share and re.search(
            r"保險給付|給付總額|total\s+paid|insurer|"
            r"insurance\s+paid", total):
        return True  # patient share reduces insurer paid
    if (_patient_share or re.search(
            r"excluded|除外", row)) and re.search(
            r"total\s+due|自付總額|病患自付|patient", total):
        return False  # patient share composes amount due
    if re.search(r"remaining\s+benefit|剩餘額度|剩餘給付",
                 total) and re.search(
            r"benefits?\s+paid|已給付|this\s+claim|"
            r"本次給付|本次理賠", row):
        return True  # maximum - paid - this claim
    if re.search(r"toward\s+degree|畢業總學分", total) and \
            re.search(r"earned|transfer|取得|抵免", row):
        return False  # earned + transfer compose the degree
    if re.search(r"^net\b|淨營收|淨gmv|實收|net\s+(?:income|revenue|gmv)|"
                 r"淨利", total) and re.search(
            r"cancelled|cancellations?|platform\s+fee|"
            r"marketplace\s+commission|commission|fees?|"
            r"advertising|ad\s+spend|marketing|"
            r"shipping\s+subsidy|take\s+rate\s+amount|"
            r"^(?:income\s+)?tax(?:\s+expense)?$|"
            r"取消訂單|取消金額|金流手續費|運費補貼|"
            r"逆物流費|平台費|佣金|抽成|廣告費|廣告支出|投放",
            row):
        return True  # GMV - refunds/cancelled/fees/ads
    if re.search(r"stock|inventory|庫存|存貨", total) \
            and re.search(r"^sales\b|銷售", row):
        return True  # stock sold leaves closing inventory
    if re.search(r"payable|應付|自付|out[-\s]of[-\s]pocket|"
                 r"due|應繳", total) and re.search(
            r"subsidy|grant|waivers?|scholarships?|"
            r"financial\s+aid|補助|補貼|減免|獎學金|助學金|"
            r"獎助", row):
        return True  # equipment - subsidy = payable
    if re.search(r"surplus|deficit|excess|結餘|餘絀|"
                 r"^balance$", total) and re.search(
            r"expenses?|spent|支出|已支出", row):
        return True  # revenue - expenses = surplus/balance
    if re.search(r"remaining|unbilled|未請款|剩餘|剩余", total) \
            and re.search(
                r"billed\s+to\s+date|累計已請款|已請款", row):
        return True  # contract - billed = remaining
    if re.search(r"purchase\s+returns?|進貨退回|採購退回|"
                 r"进货退回|供應商退貨|supplier\s+returns?", row):
        return True  # goods go back to the supplier
    if re.search(r"存貨|庫存|在製品|inventory|wip|stock",
                 total) and re.search(
            r"製造費用|委外加工費|加工費用|進貨費用|採購費用|"
            r"manufacturing\s+overhead|processing\s+expense",
            row):
        return False  # production cost capitalises into WIP
    if re.search(r"存貨|庫存|在製品|inventory|wip|stock|"
                 r"期末|closing|ending", total) and re.search(
            r"客戶退貨|顧客退貨|銷售退貨|customer\s+returns?|"
            r"sales\s+returns?", row):
        return False  # customer returns go back into stock
    if re.search(r"gross|毛利", total) and re.search(
            r"cogs|cost of (?:goods|sales|revenue)|"
            r"ingredient|food\s+cost|waste|spoilage|"
            r"銷貨成本|營業成本|食材成本|損耗|報廢", row):
        return True  # sales - ingredient - waste = gross
    if re.search(r"net\s+debt|淨負債|淨債務", total) and \
            re.search(r"cash|現金|存款|bank", row):
        return True  # net debt = debt - cash
    return None


@lru_cache(maxsize=65536)
def _expense_deducts(total_text, row_text) -> bool:
    """Income-statement direction, shared by column rows, row
    headers and rate signs: SG&A/operating expenses deduct
    under operating/pretax/net income (they add in an expense
    list totalling to plain Total); tax and interest expense
    deduct under net income (tax adds on an invoice)."""
    if total_text and re.search(
            r"total\s+headcount|總人數|总人数|total\s+employees",
            total_text, re.IGNORECASE):
        return False  # department headcounts add
    _override = _direction_override(total_text, row_text)
    if _override is not None:
        return _override
    # The opening anchor itself never deducts from its
    # closing figure (期初預付費用 contains 費用, which the
    # closing-outflow vocabulary below would deduct).
    if _is_opening_label(row_text.strip()):
        return False
    if re.search(r"enterprise\s+value|企業價值", total_text,
                 re.IGNORECASE) and re.search(
            r"^cash|現金及約當現金|現金$", row_text.strip(),
            re.IGNORECASE):
        return True  # EV = market cap + debt - cash
    if re.search(r"cogs|cost\s+of\s+goods|銷貨成本",
                 total_text, re.IGNORECASE) and re.search(
            r"ending\s+inventory|期末存貨|期末庫存",
            row_text, re.IGNORECASE):
        return True  # COGS = beginning + purchases - ending
    if re.search(r"net\s+(?:written|earned)|自留|淨簽單",
                 total_text, re.IGNORECASE) and re.search(
            r"ceded|分出|再保分出", row_text, re.IGNORECASE):
        return True  # net written = gross - ceded
    if re.search(r"ebitda|息稅折舊攤銷前", total_text,
                 re.IGNORECASE) and re.search(
            r"interest|利息|所得稅|income\s+tax|^tax|稅|"
            r"depreciation|amortization|折舊|攤銷",
            row_text, re.IGNORECASE):
        return False  # EBITDA bridge adds these back
    if re.search(r"(?<![a-z])ebit(?![a-z])|息稅前",
                 total_text, re.IGNORECASE) and re.search(
            r"interest|利息|所得稅|income\s+tax|^tax|稅",
            row_text, re.IGNORECASE):
        return False  # EBIT bridge adds interest/tax back
    if re.search(r"cash\s+flows?|net\s+cash|現金流量|現金流|"
                 r"營業現金", total_text, re.IGNORECASE) and \
            re.search(
                r"支付|付款|cash\s+paid|paid\s+to|"
                r"repurchases?|loans?\s+made|處分利益|"
                r"出售利益|gain\s+on\s+(?:disposal|sale)",
                row_text, re.IGNORECASE):
        return True  # cash paid out / disposal gain removed
    if re.search(r"working\s+capital|營運資金", total_text,
                 re.IGNORECASE) and re.search(
            r"current\s+liabilit|流動負債", row_text,
            re.IGNORECASE):
        return True
    if re.search(r"net\s+operating\s+income|淨營業收入",
                 total_text, re.IGNORECASE) and re.search(
            r"operating\s+expenses?|營業費用|expenses?|費用",
            row_text, re.IGNORECASE):
        return True
    if re.search(r"liabilit|負債|负债", total_text,
                 re.IGNORECASE) and re.search(
            r"gift\s+cards?\s+(?:issued|sales|sold)|"
            r"deposits?(?:\s+paid|\s+received)?", row_text,
            re.IGNORECASE):
        return False  # issued gift cards grow the liability
    if re.search(r"churn\s+recovery|win-?backs?|回流|復訂",
                 row_text, re.IGNORECASE):
        return False  # recovered customers add back
    if re.search(r"gift\s+cards?\s+sold", row_text,
                 re.IGNORECASE):
        return False  # gift card sale is a cash inflow
    if re.search(r"equity|權益|权益", total_text,
                 re.IGNORECASE) and re.search(
            r"stock\s+issued|shares?\s+issued|發行股票",
            row_text, re.IGNORECASE):
        return False  # issued stock grows equity
    if re.search(r"cash|現金|现金", total_text,
                 re.IGNORECASE) and re.search(
            r"(?:cash|receivables?)\s+collected|收款",
            row_text, re.IGNORECASE):
        return False  # collected cash grows cash balance
    if re.search(r"prepaid|預付|预付", total_text,
                 re.IGNORECASE) and re.search(
            r"^prepaid$|預付金額|预付金额", row_text.strip(),
            re.IGNORECASE):
        return False  # prepaid additions grow the asset
    if re.search(r"fixed\s+assets?|固定資產|固定资产",
                 total_text, re.IGNORECASE) and re.search(
            r"capital\s+expenditure|capex|資本支出|资本支出",
            row_text, re.IGNORECASE):
        return False  # capex grows fixed assets (FCF deducts)
    if re.search(r"expenses?|costs?|費用|成本|receivables?|"
                 r"應收|payables?|應付", total_text,
                 re.IGNORECASE) and re.search(
            r"dividends?\s+(?:received|income)|股利收入|"
            r"股息收入|股利收到|退款|refunds?|rebate|cashback|回扣|"
            r"折讓|discount|credit\s+notes?|collections?|"
            r"supplier\s+refunds?|供應商退款|收到折扣",
            row_text, re.IGNORECASE) and re.search(
            r"expenses?|costs?|費用|成本|receivables?|應收|"
            r"payables?|應付", total_text, re.IGNORECASE):
        return True  # inflow offsets expense/receivable/payable
    if re.search(r"dividends?\s+(?:received|income)|"
                 r"股利收入|股息收入|退款入帳|退款入賬|"
                 r"退款到帳|退款到账|"
                 r"(?:rebates?|cashbacks?|refunds?|discounts?|credits?)\s+received|回扣收入|"
                 r"折讓收入|loan\s+repayments?\s+received|"
                 r"chargeback\s+reversal|purchase\s+discount|"
                 r"discount\s+earned|supplier\s+rebate|rebate\s+income|cashback\s+earned|"
                 r"(?:vat|tax)\s+refund|discount\s+received|收到折扣|"
                 r"supplier\s+refunds?|供應商退款|credit\s+notes?\s+received|collections?\s+received|advance\s+payment\s+received|(?:refund|discount|collection|credit\s+note)\s+income|回扣收到|折扣收到|股利入帳|(?:rebate|cashback)\s+income|股利收到|股息收到|"
                 r"^收款$|^收回$|收款入帳",
                 row_text, re.IGNORECASE):
        return False  # received/earned inflows
    if re.search(r"(?:interest|penalties|late\s+fees?)\s+"
                 r"charged|利息費用|罰息", row_text,
                 re.IGNORECASE):
        # Charged interest grows a loan/debt closing balance;
        # it drains a cash closing balance.
        return not re.search(
            r"loan|debt|liabilit|借款|負債|负债", total_text,
            re.IGNORECASE)
    # A contra account deducts from its gross asset, but not
    # from itself: 期末累計折舊 = 期初累計折舊 + 本期折舊,
    # and a 流出合計 sums its 流出 lines.
    if re.search(r"累計折舊|accumulated\s+depreciation",
                 total_text, re.IGNORECASE) and re.search(
            r"累計折舊|折舊|accumulated\s+depreciation|"
            r"depreciation", row_text, re.IGNORECASE):
        return False
    if re.search(r"流出|outflow", total_text, re.IGNORECASE) \
            and re.search(r"流出|outflow", row_text,
                          re.IGNORECASE):
        return False
    if re.search(r"流入|inflow", total_text, re.IGNORECASE):
        if re.search(r"流出|outflow", row_text, re.IGNORECASE):
            return True
        if re.search(r"流入|inflow", row_text, re.IGNORECASE):
            return False
    if re.search(r"備抵|allowance", total_text, re.IGNORECASE) \
            and re.search(r"備抵|提列|allowance", row_text,
                          re.IGNORECASE):
        return False  # 期末備抵 = 期初備抵 + 提列 - 沖銷
    if re.search(r"累計攤銷|accumulated\s+amorti[sz]ation",
                 total_text, re.IGNORECASE) and re.search(
            r"累計攤銷|攤銷|amorti[sz]ation", row_text,
            re.IGNORECASE):
        return False
    # Indirect cash flow working capital: an increase in a
    # current asset (receivables/inventory/prepaid) or a
    # decrease in a current liability (payables/accrued)
    # deducts from net income; the opposite movements add.
    if re.search(r"net\s+cash|operating\s+cash|cash\s+flow|營業現金流|"
                 r"現金流量|營業活動.*現金", total_text,
                 re.IGNORECASE):
        if re.search(
                r"increase[sd]?\s+in\s+(?:receivables?|"
                r"inventory|prepaid|contract\s+assets?)|"
                r"decrease[sd]?\s+in\s+(?:payables?|accrued|"
                r"deferred\s+revenue)|"
                r"(?:應收|存貨|預付).*增加|(?:應付|預收).*減少",
                row_text, re.IGNORECASE):
            return True
        if re.search(
                r"decrease[sd]?\s+in\s+(?:receivables?|"
                r"inventory|prepaid)|increase[sd]?\s+in\s+"
                r"(?:payables?|accrued|deferred\s+revenue)|"
                r"(?:應收|存貨|預付).*減少|(?:應付|預收).*增加",
                row_text, re.IGNORECASE):
            return False
    if re.search(r"provision\s+(?:charged|added|created)|"
                 r"charged\s+to\s+profit|提列", row_text,
                 re.IGNORECASE) and not re.search(
            r"utili[sz]ed|released|沖銷|迴轉", row_text,
            re.IGNORECASE):
        return False  # provision charged builds the balance
    if re.search(r"treasury\s+stock|accumulated\s+depreciation|"
                 r"庫藏股|累計折舊|累計攤銷|備抵", row_text,
                 re.IGNORECASE):
        return True
    # Under a net/closing bottom line, outflows and dividends
    # deduct (現金流入 - 現金流出 = 淨額; 期初權益 + 淨利 -
    # 股利 = 期末權益); in an expense list 支出 adds to 合計.
    if re.search(r"淨額|淨增加|淨減少|net|期末|closing|ending",
                 total_text, re.IGNORECASE) and re.search(
            r"流出|outflow|股利|股息|dividends?\s*(?:paid)?$|"
            r"發放股利|現金支出|^支出$|^費用支出$",
            row_text.strip(), re.IGNORECASE):
        return True
    if re.search(r"gain\s+on\s+(?:disposal|sale)|"
                 r"(?:disposal|sale)\s+gain|處分利益|出售利益",
                 row_text, re.IGNORECASE):
        return False  # disposal gain adds back
    if re.search(r"tax\s+benefit|所得稅利益|稅務利益",
                 row_text, re.IGNORECASE):
        return False  # a tax benefit adds to net income
    if re.search(r"ebitda|息稅折舊攤銷前", total_text,
                 re.IGNORECASE) and re.search(
            r"depreciation|amortization|折舊|攤銷",
            row_text, re.IGNORECASE):
        return False  # EBITDA adds depreciation back
    if re.search(r"operating\s+(?:income|profit)|pretax|"
                 r"income\s+before\s+tax|net\s+(?:income|profit)|"
                 r"net\s+earnings|ebit|income\s+from\s+operations|"
                 r"(?:profit|earnings)\s+before\s+tax|"
                 r"gross\s+profit|營業毛利|毛利|"
                 r"營業利益|營業淨利|稅前淨利|淨利|淨收入|損益|息稅前",
                 total_text, re.IGNORECASE) and re.search(
            r"sg&a|g&a|operating\s+expenses?|expenses?|opex|"
            r"r&d|research|selling|general\s+and\s+administrative|"
            r"depreciation|amortization|royalt(?:y|ies)|cogs|"
            r"finance\s+costs?|direct\s+costs?|"
            r"cost of (?:goods|sales|revenue)|營業費用|研發|折舊|"
            r"攤銷|銷貨成本|營業成本|財務成本|業外支出|直接成本|"
            r"損失|loss(?:es)?\b|impairment|減損|匯兌損失|"
            r"費用|费用", row_text, re.IGNORECASE):
        return True
    if re.search(r"net\s+(?:income|profit)|淨利|淨收入|淨利潤",
                 total_text, re.IGNORECASE) and re.search(
            r"^(?:income\s+)?tax(?:\s+expense)?$|"
            r"^(?:所得稅|所得税)(?:費用)?$|"
            r"interest\s+expense|利息費用",
            row_text.strip(), re.IGNORECASE):
        return True  # 稅前淨利 is the base, not the tax row
    if re.search(r"free\s+cash\s+flow|\bfcf\b|自由現金流",
                 total_text, re.IGNORECASE) and re.search(
            r"capital\s+expenditure|capex|資本支出",
            row_text, re.IGNORECASE):
        return True
    if re.search(r"剩餘|remaining", total_text,
                 re.IGNORECASE) and re.search(
            r"已支出|已使用|已執行|spent|used|支出", row_text,
            re.IGNORECASE):
        return True
    if re.search(r"net\s+new|淨新增|净新增", total_text,
                 re.IGNORECASE) and re.search(
            r"churn|cancelled|canceled|contraction|downgrades?|"
            r"流失|退訂|取消|縮減|降級",
            row_text, re.IGNORECASE):
        return True
    if _is_closing_label(total_text) and re.search(
            r"credits?|貸方|存入|refunds?\s+received|"
            r"received\s+refunds?|收到退款|退款收到|退稅|"
            r"interest\s+(?:received|earned)|收到利息",
            row_text, re.IGNORECASE):
        return False  # bank credits/refunds received add
    if (_is_closing_label(total_text)
            or re.search(r"總人數|total\s+headcount",
                         total_text, re.IGNORECASE)) \
            and re.search(
            r"expenses?|支出|費用|sold|出貨|銷貨|"
            r"cogs|cost of (?:goods|sales|revenue)|"
            r"debits?|fees?|charges?|借方|手續費|"
            r"處分|沖銷|報廢|disposals?|write-?offs?|"
            # Rollforward outflows, enabled only under a
            # closing/ending bottom line (Beginning + additions
            # - outflows = Ending): headcount leavers, member
            # churn, points redeemed, MRR contraction, loan
            # repayments, patient discharges. In a plain
            # expense list these words still add.
            r"leavers?|churn|contraction|converted|conversions?|"
            r"dropouts?|graduations?|withdrawals?|dispensed|"
            r"issues?|"
            r"removed|redeem(?:ed|ptions?)?|"
            r"distributions?|graduates?|scrap|loss(?:es)?|attrition|"
            r"departures?|exits?|repayments?|dividends?|"
            r"transfers?\s+out|discharges?|deaths?|"
            r"cancellations?|cancelled|canceled|downgrades?|"
            r"shrinkage|usage|depreciation|折舊|攤銷|"
            r"eliminations?|impairment|utili[sz]ed|released|"
            r"repurchases?|reclassifications?|write-?downs?|"
            r"obsolescence|amorti[sz]ation|benefits\s+paid|"
            r"warranty\s+claims?|principal\s+repayments?|"
            r"離職|退會|兌換|核銷|贖回|償還|股利|轉出|出院|"
            r"畢業|損失|退出|註銷|領用|耗用|減少|流失|退訂|"
            r"降級|縮減|調出|到期|轉付費|損耗|銷售量|銷售|退學|休學|輟學|畢業|發藥|過期|效期屆滿|減損|沖銷|報廢|取消|完成|"
            r"(?<![a-z])(?:left|done|completed|resignations?|"
            r"terminations?|resolved|closed|retirements?|"
            r"retired|shipped|paid\s+out|payouts?|"
            r"settlements?|expired|expirations?|forfeited|"
            r"refunds?|chargebacks?|matured|exercised|"
            r"disbursements?|separations?|unsubscribes?|"
            r"deactivations?|removals?|lapsed|expiries|"
            r"fulfilled|delivered|consumed|goods\s+issued|^issued$|"
            r"collections?|disbursed|remittances?|outgoing|"
            r"spending|settled|defaults?|voided|drawings?|"
            r"cleared\s+checks?|unsubscriptions?|"
            r"lost\s+customers?|members?\s+lost|"
            r"(?:inventory|materials?)\s+issued|breakage|"
            r"(?:cash|receivables?)\s+collected|"
            r"(?:principal|loan)\s+repaid|"
            r"(?:interest|taxes?|wages|salaries|claims?)\s+paid|"
            r"buybacks?|layoffs?|lost\s+subscribers?|unsubscribed|lost\s+members?|customers?\s+lost|stock\s+issued|headcount\s+reduction|spoilage|parts\s+issued|paid\s+amount|prepaid|已付金額|訂金已付|預付金額|已付|已付款|已繳款|訂金金額|付款金額|已支付|支付金額|繳款金額|已匯款|匯款金額|maturities|credits?\s+issued|capex|capital\s+expenditure|資本支出|资本支出|已出售|已死亡|死亡|出售|redemptions?|written\s+off|defaulted|deactivated|transferred\s+out|(?<![a-z])(?:repaid|used)(?![a-z])|[a-z]{1,64}\s+paid|"
            r"^(?:sales|tax|wages|rent\s+paid|paid|"
            r"amount\s+paid|cash\s+paid)$|"
            r"withdrawn|spent)(?![a-z])|"
            r"退休|付款|售出|盤損|損耗|裁員|結案數|匯出金額|退貨|退款|結清|清償|償付|支付|辭職|資遣|還款|發貨|交付|失效|解約|終止|刪除|移除|繳稅|納稅|匯款|提現|兌現|撥付|完工|結業|繳款|"
            r"領取|提領|出清|核退",
            row_text, re.IGNORECASE):
        return True
    # Bridge bottom line (今年營收 / Current EBITDA over a
    # prior anchor): cost lines deduct, growth/price/volume
    # lines add as signed.
    if re.search(r"今年|本期營收|current\s+(?:revenue|ebitda|"
                 r"ebit|income|profit)", total_text,
                 re.IGNORECASE) and re.search(
            r"^costs?$|成本增加|費用增加|cost\s+increase",
            row_text.strip(), re.IGNORECASE):
        return True
    return False


_COST_COMPONENT = re.compile(
    r"material|labor|labour|overhead|direct\s+cost|"
    r"材料|原料|人工|工資|費用|製造費用|加工費|"
    r"直接成本|間接成本", re.IGNORECASE)


@lru_cache(maxsize=65536)
def _metric_kind(text):
    """Non-sum KPI semantics from a label/header/row label:
    unique (deduplicated), cumulative, median, peak, or a
    bounded average/ratio (AOV, NPS, revenue per employee).
    A plain Total over such a metric is not a sum; checking
    it as one false-alarms, and suppressing it entirely
    misses impossible values. Each kind is verified
    against its parts instead."""
    if not text:
        return None
    # Labels are short; a 50k-char cell is prose/data, not a
    # metric label, and unbounded label regexes over it are
    # quadratic (50k x's hung >70s). Cap the scan window.
    t = text.casefold()[:512]
    if re.search(r"estimate\s+at\s+completion|完工預估|"
                 r"^(?:total\s+)?eac$", t.strip()):
        return None  # EAC is a sum: incurred + to-complete
    if re.search(
            r"月費|年費|入會費|月费|年费|入会费|"
            r"membership\s+fee|monthly\s+fee|annual\s+fee|"
            r"(?<![a-z])arpm(?![a-z])|"
            r"每(?:會員|会员|教練|教练|寵物|宠物|顧客|顾客|客戶|客户).{0,4}"
            r"(?:費|费|課堂|课堂|出席|消費|消费)", t) \
            and not re.search(r"收入|營收|营收|revenue", t):
        return "bounded"  # per-member fee, not fee revenue
    if re.search(
            r"(?:monthly|hourly)\s+parking\s+fee|"
            r"月租費|每小時停車費|時租費|臨停費|"
            r"月租费|每小时停车费|时租费|临停费", t) \
            and not re.search(
                r"收入|營收|营收|revenue|總計|总计|合計|total", t):
        # A parking rate per space/hour is bounded by its
        # parts; fee revenue sums, and monthly rent across
        # units is an additive amount, not a rate.
        return "bounded"
    if re.search(
            r"(?:每小時|小時|每小时|小时).{0,4}收費(?:金額|金额)?|"
            r"坪均收費|hourly\s+(?:cleaning\s+)?"
            r"(?:charge|fee|price)", t) \
            and not re.search(
                r"營收|营收|收入|revenue|總計|总计|合計|total", t):
        # Hourly/per-ping cleaning charge is a rate; hourly
        # revenue sums.
        return "bounded"
    if re.search(r"(?:每趟|趟均|單趟|每車次).{0,4}"
                 r"(?:收費|收入)|每公里收費|"
                 r"(?:per[-\s]?move|per[-\s]?trip)\s+"
                 r"(?:charge|fee|revenue)|"
                 r"(?:charge|fee|revenue)\s+per\s+"
                 r"(?:move|trip)", t) \
            and not re.search(
                r"總額|总额|總計|total|收費收入|"
                r"charge\s+revenue|fee\s+revenue", t):
        return "bounded"  # per-move charge; totals sum
    if re.search(
            r"(?:damage|claims?|on[-\s]?time(?:\s+"
            r"arrival)?|reshoot|leased|occupied|"
            r"損壞|客訴|準時(?:到達)?|重拍|退訂|出租|"
            r"佔用|占用)\s*(?:%|率|比例|占比|rate\b)|"
            r"on[-\s]?time\s+performance", t) \
            and not re.search(
                r"件數|组数|組數|金額|claims?\s*$|"
                r"moves?\s*$", t):
        return "bounded"  # anchored damage/on-time/etc %
    if re.search(
            r"坪均(?:租金|月租|收費)|每坪(?:租金|月租)|"
            r"rent\s+per\s+ping|per[-\s]?ping\s+rent", t) \
            and not re.search(
                r"收入|營收|revenue|總計|total", t):
        return "bounded"  # rent per ping; rent revenue sums
    if re.search(
            r"(?:每組|組均|單組).{0,4}(?:收費|收入)|"
            r"(?:session|shoot)\s+(?:fee|charge|price)|"
            r"fee\s+per\s+(?:session|shoot)", t) \
            and not re.search(
                r"收費收入|fee\s+revenue|總計|total|"
                r"收入總", t):
        return "bounded"  # per-session fee; fee revenue sums
    if re.search(r"(?:報廢|报废|售出|退貨|退货).{0,4}"
                 r"(?:占比|佔比|比例)|"
                 r"(?:waste|wasted|sold|returns?)\s+share", t):
        return "bounded"  # waste/sold share, not composition
    if re.search(r"售書收入|售书收入|book\s+revenue", t):
        return None  # book revenue sums
    if re.search(
            r"(?:每本|每冊|每册|書均|书均|單本|单本).{0,4}"
            r"(?:售價|售价|定價|定价|價|价)|book\s+price|"
            r"(?:退書|退书|電子書|电子书|ebook|e-book)"
            r"\s*[%％]", t) and not re.search(
                r"收入|營收|营收|revenue|總額|总额|總計|total", t):
        return "bounded"  # per-book price / returns share
    if re.search(r"售價收入|售价收入|cup\s+price\s+revenue|"
                 r"咖啡售價收入", t):
        return None  # cup-price revenue sums
    if re.search(
            r"(?:每杯|杯均|單杯|单杯).{0,4}(?:售價|售价|價|价)|"
            r"咖啡售價|咖啡售价|cup\s+price|翻桌(?!次數|次数)", t) \
            and not re.search(
                r"收入|營收|营收|revenue|總額|总额|總計|total", t):
        return "bounded"  # per-cup price / table turnover
    if re.search(
            r"(?:外帶|外带|內用|内用|外送).{0,4}"
            r"(?:占比|佔比|比例)|"
            r"(?:takeaway|takeout|dine[-\s]?in)\s+share", t):
        return "bounded"  # takeaway share, not composition
    if re.search(r"售價收入|售价收入|bouquet\s+price\s+"
                 r"revenue", t):
        return None  # bouquet-price revenue sums
    if re.search(
            r"(?:每束|束均).{0,4}(?:售價|價|毛利|收入|支數)|"
            r"花束售價|bouquet\s+price|freshness\s+score", t) \
            and not re.search(
                r"售價收入|營收|营收|revenue|總額|总额|"
                r"總計|total|金額|金额", t):
        return "bounded"  # per-bouquet price/margin
    if re.search(
            r"(?:損耗|损耗|花材損耗|報廢|报废|凋謝|凋谢|"
            r"spoilage|wilt)\s*(?:%|率|rate\b)", t) \
            and not re.search(r"金額|金额|amount", t):
        return "bounded"  # spoilage %; spoilage amount sums
    if re.search(r"收費收入|fee\s+revenue", t):
        return None  # fee revenue sums, not a per-post rate
    if re.search(
            r"(?:每哨|哨均|哨點).{0,4}(?:收費|收入)|"
            r"(?:guard\s+|monthly\s+)?post\s+fee|"
            r"fee\s+per\s+post|revenue\s+per\s+post", t) \
            and not re.search(
                r"收費收入|fee\s+revenue|保全收入|"
                r"security\s+revenue|總計|total", t):
        # Per-post security fee/revenue is a rate; total
        # security / post-fee revenue sums.
        return "bounded"
    if re.search(
            r"(?:巡邏達成|巡邏完成|巡邏|異常|事件|"
            r"patrol(?:\s+completion)?|anomaly|incident|"
            r"post\s+fill)\s*(?:%|率|rate\b)|"
            r"事件發生率|出勤率|到勤率", t):
        # Anchored patrol/anomaly/fill percents are bounded
        # rates; patrol/anomaly counts still sum.
        return "bounded"
    if re.search(
            r"師幼比|幼師比|教保員幼兒比|保育員幼兒比|"
            r"托育人員幼兒比|師生比|"
            r"(?:女童|男童|女生|男生|女孩|男孩|girl|boy)"
            r".{0,4}(?:占比|佔比|share)|"
            r"(?:托育費|學費|childcare\s+fee|tuition\s+fee|"
            r"幼兒收費|幼儿收费|每(?:幼兒|幼儿|童)收費)", t) \
            and not re.search(
                r"收入|營收|revenue|(?:學費|学费|托育費|fee)\s*(?:總計|总计|合計|total)", t):
        return "bounded"
    if re.search(
            r"(?:照服員|照顧員|照護員|護員|照護人力|人力配置|"
            r"照服员|照顾员|照护员|护员).{0,6}比|"
            r"住民.{0,4}(?:照服員|照顧員|照服员|照顾员)比|"
            r"(?:每住民|每位住民|住民每月).{0,4}"
            r"(?:收費|收费|費用|费用)|"
            r"resident\s+monthly\s+charge", t) \
            and not re.search(r"收入|總額|总额|revenue", t):
        return "bounded"
    if re.search(
            r"案均|單(?:件|案)(?:收入|營收|金额|金額|成本|價格|价格)|"
            r"/(?:件|案)\s*$|per[-_\s]case|"
            r"(?:火化|火葬)(?:%|百分比)|cremation\s*(?:%|pct)|"
            r"使用%|hall\s+usage", t):
        return "bounded"
    if re.search(
            r"[場桌场]均|每(?:場|场|桌).{0,4}"
            r"(?:消費|消费|收入|賓客|宾客|人數|人数)|"
            r"(?:table|wedding|banquet)\s+spend|"
            r"(?:訂席|訂桌|上桌|轉介紹|回訂|订席|订桌)%|"
            r"booking\s*%", t):
        return "bounded"
    if re.search(r"class\s+size|班級人數", t):
        return "bounded"
    if re.search(r"油耗(?:公升|量|總量)|fuel\s+(?:used|"
                 r"quantity)", t):
        return None  # fuel quantity sums
    if re.search(r"(?:churn|流失).{0,4}(?:mrr|arr|金額|金额|"
                 r"收入|營收|营收)", t) and not re.search(
            r"rate|%|率", t):
        return None  # churned MRR/ARR is an additive amount
    if re.search(
            r"(?:average|avg|平均).{0,8}(?:daily\s+"
            r"(?:census|patients?|inpatients?|available\s+rooms?|"
            r"rooms?\s+(?:available|sold)|room\s+nights?)|census)|"
            r"平均(?:每日|每天)?.{0,4}"
            r"(?:可售房間|可售房间|入住房間|入住房间|房間數|房间数|"
            r"間夜|间夜|住院人數|住院人数|門診人數|门诊人数|"
            r"佔用病床數|占用病床数|病床數|病床数|"
            r"住院人次)", t):
        return None  # average daily census sums across wards
    if re.search(
            r"(?:average|avg|平均).{0,6}(?:daily|day|每日|每天|日)"
            r".{0,6}(?:footfall|transactions?|sales|revenue|"
            r"來客|来客|客流|交易|營收|营收|銷售|销售)|"
            r"平均(?:每日|每天|日).{0,4}"
            r"(?:來客|来客|客流|交易|營收|营收)", t) \
            and not re.search(
                r"客單|客单|坪效|conversion|轉換|转换|ticket|"
                r"per\b|每(?!日|天|月|年)", t):
        return None  # average daily footfall sums across stores
    if re.search(
            r"(?:女性|男性|私人教練|私人教练|pt|female|male)"
            r".{0,6}(?:會員|会员|member).{0,4}"
            r"(?:占比|佔比|share)", t):
        return "bounded"  # population share of members
    if re.search(
            r"(?:會員|会员|member).{0,8}"
            r"(?:銷售|销售|毛利|促銷|促销|方案|組成|组成|"
            r"sales|margin|promo|plan)"
            r".{0,4}(?:占比|佔比|share)|"
            r"(?:方案|組成|组成)\s*(?:占比|佔比)|"
            r"(?:會員|会员)\s*(?:占比|佔比)|member\s+share", t):
        return "composition"  # member mix shares sum to 100
    if re.search(r"住院總天數|住院总天数|總住院天數|总住院天数|"
                 r"inpatient\s+days|bed[- ]days", t):
        return None  # total bed-days sum
    if re.search(r"\balos\b|平均住院|"
                 r"每(?!月|年|日|天|週|季|小時|分鐘|秒)"
                 r".{0,4}(?:門診量|診次|床|量)|"
                 r"[a-z]+/[a-z]+", t):
        return "bounded"
    if re.search(r"fuel\s+economy|"
                 r"fuel\s+consumption.*(?:l/100\s*km|km/l)|"
                 r"每公升里程|每升里程", t):
        return "bounded"
    if re.search(r"生均|每生|師均|班均|校均|每師|每班|"
                 r"per\s+(?:student|pupil)", t):
        return "bounded"
    if re.search(r"可用性|可用度|"
                 r"每(?:用戶|用户|訂戶|订户|門號|门号|客戶|"
                 r"客户|會員|会员).{0,6}"
                 r"(?:營收|营收|收入|收益|流量|用量|數據|数据)|"
                 r"/(?:用戶|用户|訂戶|订户|門號|门号|人|戶|户)",
                 t):
        return "bounded"  # per-subscriber / availability
    if re.search(r"每(?!月|年|日|天|週|季).{0,4}"
                 r"(?:租金|管理費|費用|價格|單價|收入|成本)",
                 t):
        return "bounded"  # per-ping/per-unit rate column
    if re.search(r"(?:average|avg|平均)\s*(?:inventory|"
                 r"balance|庫存|存貨|餘額|余额)", t) and not \
            re.search(r"days|天數|天数", t):
        return None  # stock level sums across items
    if re.search(r"流失(?:客戶|客户|人|用戶|用户)", t) \
            and "率" not in t:
        return None  # churned-customer count is additive
    if re.search(r"(?:日|月)活躍|(?:daily|monthly)\s+active",
                 t):
        return "bounded-or-sum"
    if re.search(r"active\s+users|活躍用戶|活跃用户", t):
        return "unique"
    if re.search(r"(?<![a-z])(?:nrr|grr)(?![a-z])|"
                 r"net\s+revenue\s+retention|"
                 r"gross\s+revenue\s+retention|"
                 r"淨收入留存|净收入留存", t):
        return "bounded"
    if re.search(r"bounce|click[- ]through|error\s*%|"
                 r"(?<![a-z0-9])p\d{1,3}(?![a-z0-9])", t):
        return "bounded"
    if re.search(r"(?<![a-z])(?:dau|wau|mau)(?![a-z])|"
                 r"throughput|吞吐量", t):
        return "bounded-or-sum"
    if re.search(r"完成百分比|進度百分比|完成度|"
                 r"completion|percent\s+complete|"
                 r"progress\s*%", t):
        return "bounded"
    if re.search(
            r"人數|人次|客戶數|客户数|時數|时数|金額|金额|總量|总量|"
            r"總分|总分|數量|数量|份數|份数|報告數|"
            r"\bcount\b|number\s+of|"
            r"\((?:people|customers|count|units|points|"
            r"kg|sqm|minutes|hours|\$)\)", t) and not re.search(
            r"%|率|average|avg|平均|rate|response\s+time|"
            r"bmi|class\s+size|班級|mtbf|mttr|oee|mean|"
            r"unit\s+(?:cost|price)|單位成本|單價|"
            r"房價|坪效|severity|每(?:筆|單|客|件|戶|車|店|坪|房|晚)|"
            r"[件單筆客車店戶]均|ticket|每(?:位|名|人)|"
            r"人均|戶均|户均|(?<![a-z])per(?![a-z])|"
            r"每(?:律師|律师|合夥人|合伙人|會計師|会计师|"
            r"員工|员工)|/(?:律師|律师|合夥人|合伙人)", t):
        return None  # additive count/amount, not a rate
    if re.search(r"vo2\s*max|peak\s+flow|"
                 r"cumulative\s+layout\s+shift", t):
        return "bounded"
    if re.search(r"power\s+factor|功率因數|功率因素", t):
        return "bounded"
    if "功率" in t:
        return None  # power is not a rate despite 率
    if re.search(r"(?<![a-z])var(?![a-z])|風險值|风险值", t):
        return "var"  # diversified VaR: 0..sum
    if re.search(r"volatility|波動度|波动度|波動率", t):
        return "spread"
    if re.search(r"drawdown|最大回撤|回撤", t):
        return "drawdown"
    if re.search(r"夏普|sharpe", t):
        return "bounded"
    if re.search(r"reliability|可靠度|可靠率", t):
        return "product"  # series reliability multiplies
    if re.search(r"(?<![a-z])db(?![a-z])|分貝|分贝", t):
        return "db"
    if re.search(r"(?:女性|男性|男女|性別|性别|female|"
                 r"women|men|gender).{0,6}"
                 r"(?:占比|佔比|比例|share|%)|"
                 r"%\s*(?:female|male|women|men)|"
                 r"(?:female|male|women|men)\s*\(%\)", t):
        return "bounded"  # population share is an average
    if re.search(r"time\s+to\s+fill|hourly\s+(?:wage|pay)|"
                 r"時薪|时薪|日薪|招募天數|招募天数", t):
        return "bounded"
    if re.search(r"(?:續會|续会|回訪|回访|滿班|满班|爽約|"
                 r"爽约|退會|退会|退費|退费|體驗轉換|"
                 r"体验转换|滲透|渗透|場地使用|场地使用|"
                 r"出席|會員留存|会员留存)\s*%|"
                 r"(?:penetration|usage)\s*%|"
                 r"(?:回訪客|回访客|PT\s*會員|PT\s*会员|續約|"
                 r"续约)占比|/(?:教練|教练|教室|會員|会员)", t):
        return "bounded"
    if re.search(r"(?:vacancy|collection|cap|lease\s+expiry)"
                 r"\s*(?:%|rate)|"
                 r"(?:出租|租賃|租赁|空置|收繳|收缴|續租|续租)"
                 r"\s*(?:%|率)|/(?:坪|車位|车位)|"
                 r"租期|修繕天數|修缮天数|lease\s+term|"
                 r"租約到期占比|租约到期占比|"
                 r"repair\s+days", t):
        return "bounded"
    if re.search(r"(?:realization|win|renewal|收款|勝訴|"
                 r"胜诉|續約|续约|壞帳|坏账)\s*%|"
                 r"每(?:律師|律师|合夥人|合伙人|會計師|"
                 r"会计师|員工|员工)|"
                 r"/(?:律師|律师|合夥人|合伙人|會計師|"
                 r"会计师|員工|员工)|"
                 r"(?:結案|结案|收款|回款)天數|"
                 r"days\s+to\s+close|勝訴占比|胜诉占比", t):
        return "bounded"
    if re.search(r"單次.{0,4}成本|单次.{0,4}成本|"
                 r"千次.{0,4}成本|"
                 r"(?:點擊|点击|觀看|观看|轉換|转换|互動|互动|"
                 r"獲客|获客|名單|名单|安裝|安装)成本|"
                 r"客戶取得成本|客户取得成本|"
                 r"customer\s+acquisition\s+cost|"
                 r"(?<![a-z])(?:cpv|cpe)(?![a-z])|"
                 r"(?<!總)(?<!总)(?:廣告)?頻次|(?<!总)频次|"
                 r"品質分數|品质分数|"
                 r"(?:reach|open|view)\s*%", t):
        return "bounded"
    if re.search(r"(?:單一|单一|最大|前\s*\d+\s*大|top\s*\d+)"
                 r".{0,8}(?:占比|佔比|share)|集中度|"
                 r"交期\s*[（(]天[）)]|交貨天數|交货天数|"
                 r"安全(?:庫存|存量).{0,4}天|存量天數|"
                 r"每張|每张|張均|张均|/張|/张|"
                 r"價格\s*[（(]元/|价格\s*[（(]元/|"
                 r"(?:on[- ]time\s+delivery|otd|cost\s+saving|"
                 r"stockout|supplier\s+return)\s*%", t):
        return "bounded"
    if re.search(r"(?:試駕成交|试驾成交|回廠|回厂|"
                 r"車間利用|车间利用|保固索賠|保固索赔|"
                 r"成交|續保|续保)\s*%|"
                 r"(?:customer\s+return|first\s+time\s+fix|"
                 r"closing)\s*%|days\s+supply|庫存天數|"
                 r"库存天数|庫存供應天數|库存供应天数|"
                 r"finance\s+penetration|"
                 r"per[- ]salesperson|每位顧問|每位顾问|"
                 r"(?<![a-z])ftfr(?![a-z])|零件周轉|零件周转|"
                 r"周轉次數|周转次数|一次修復|一次修复", t):
        return "bounded"
    if re.search(r"(?:food\s+cost|labor|labour|waste|"
                 r"delivery|franchised|complaint|repeat)"
                 r"\s*%|(?:食材成本|外送|加盟|投訴|投诉|"
                 r"回頭客|回头客)(?:%|占比|佔比|比例)|"
                 r"每(?:座位|席).{0,4}(?:營收|营收|收入)|"
                 r"座位營收|座位营收|revenue\s*/\s*seat|"
                 r"(?<![a-z])(?:revpash|sssg)(?![a-z])|"
                 r"翻桌次數|翻桌次数|table\s+turns|"
                 r"wait\s+time|等位時間|等位时间|"
                 r"出餐時間|出餐时间", t):
        return "bounded"
    if re.search(r"(?:會員|会员|促銷|促销|退貨|退货|"
                 r"缺貨|缺货|斷貨|断货|盤損|盘损|毛利|"
                 r"折扣|外送|加盟).{0,4}(?:占比|佔比|比例)|"
                 r"(?:member|promo|promotion)\s+"
                 r"(?:sales\s+)?share|"
                 r"(?:shrinkage|sell[- ]through|return|"
                 r"comp\s+sales|oos|markdown)\s*%|"
                 r"(?:盤損|盘损|缺貨|缺货|售罄|退貨|退货)"
                 r"\s*%|(?<![a-z])(?:atv|upt|sss|dioh)"
                 r"(?![a-z])|same\s+store\s+sales\s*%|"
                 r"進店轉換|进店转换|件單比|件单比|"
                 r"basket\s+size|客單金額|客单金额|"
                 r"每平方公尺|每平方米|員工均|员工均|"
                 r"days\s+of\s+inventory|周轉日數|周转日数|"
                 r"售罄進度|售罄进度|會員貢獻度|会员贡献度",
                 t):
        return "bounded"
    if re.search(r"(?:廣告花費|广告花费|自然流量|"
                 r"回購|回购).{0,4}(?:占比|佔比|比例)|"
                 r"(?:organic\s+traffic|ad\s+spend|"
                 r"repeat\s+customer)\s+share|"
                 r"(?:抽成|準時出貨|准时出货|購物車放棄|"
                 r"购物车放弃|結帳完成|结帐完成|回購|回购)"
                 r"\s*(?:%|比例)|(?<![a-z])take\s*%|"
                 r"平台抽成|客服回覆時間|客服回复时间|"
                 r"配送天數|配送天数|delivery\s+days|"
                 r"每訪客|每访客|客單(?![價价])", t):
        return "bounded"
    # Population/penetration shares are weighted averages of
    # the segment rates, NOT composition shares: 付費占比
    # 10% + 30% over two segments totals ~20%, never 40%.
    # This must precede the composition rule below, which
    # still owns revenue/market/bare 占比 (60+40=100).
    if re.search(
            r"stickiness|黏著|粘著|黏性|粘性|日活月活|"
            r"(?:付費|付费|訂閱|订阅|paying|paid|payer|"
            r"subscriber|subscription).{0,8}"
            r"(?:占比|佔比|比例|share|penetration|滲透|渗透)|"
            r"(?:penetration|滲透|渗透)(?!\s*(?:人數|人数|數|数))|"
            r"每(?:用戶|用户|玩家|觀眾|观众|訂戶|订户|會員|会员)"
            r".{0,6}(?:時長|时长|時間|时间|分鐘|分钟|duration)|"
            r"(?:watch|play|viewing|session).{0,16}"
            r"per\s+(?:user|player|viewer)", t):
        return "bounded"
    if re.search(r"(?:churn|流失).{0,4}(?:mrr|arr|金額|金额|"
                 r"收入|營收|营收)", t) and not re.search(
            r"rate|%|率", t):
        return None  # churned MRR/ARR is an additive amount
    if re.search(
            r"(?<![a-z])(?:arpa|ndr|rask|cask|prask)(?![a-z])|"
            r"magic\s+number|魔法數字|魔法数字|"
            r"payback\s+months|rule\s+of\s+40|40\s*法則|"
            r"每(?:帳戶|账户|帳號|账号|訂閱|订阅).{0,4}"
            r"(?:營收|营收|收入|收益)|"
            r"(?:入住|住房|取消|載客|载客|客座|準點|准点|"
            r"準時|准时|直訂|直订|出租|訂房轉換|订房转换|"
            r"點擊|点击|接單|接单|完成|空車|空车|空駛|空驶|"
            r"利用|(?<![a-z])ota(?![a-z])|direct\s+booking|acceptance|deadhead)"
            r".{0,6}(?:比例|占比|佔比|share|%)|"
            r"(?:on[- ]time|load|empty\s+miles?)\s*%|"
            r"座公里|可售房收益|客房收益|收益品質|收益品质|"
            r"(?:票價|票价|fare)(?!\s*(?:收入|revenue))", t) \
            and not re.search(r"票價收入|票价收入|fare\s+revenue", t):
        return "bounded"
    if re.search(r"delivery\s+time|配送時間|配送时间|"
                 r"配送時長|配送时长|送達時間|送达时间|"
                 r"訂單完成時間|订单完成时间|turnaround\s+time",
                 t) and not re.search(
            r"總配送|总配送|配送總|配送总|total\s+delivery", t):
        return "bounded"  # per-order duration, not a total
    if re.search(r"留存|完播", t) and not re.search(
            r"留存(?:人數|人数|人次|數量|数量|數|数|金額|金额)|"
            r"完播(?:數|数|人數|人数|數量|数量|金額|金额)|"
            r"(?:人數|人数|數量|数量).{0,4}(?:留存|完播)", t):
        return "bounded"  # bare retention/completion rate
    if re.search(r"yield\s*\(\s*(?:kg|t|tonnes?|tons?|"
                 r"lbs?)\s*\)", t):
        return None  # Yield (kg) is production, sums
    if re.search(
            r"單產|单产|單位面積產量|单位面积产量|"
            r"公斤\s*/\s*公頃|公斤\s*/\s*公顷|"
            r"(?<![a-z])fcr(?![a-z])|料肉比|"
            r"(?:survival|存活)(?!\s*(?:數|数|人數|人数|count))|"
            r"(?<![a-z])(?:cet1|lcr|nsfr|npl)(?![a-z])|"
            r"capital\s+adequacy|nonperforming|"
            r"(?:法人|活期|定期|外幣|外币|不良貸款|不良贷款)"
            r".{0,4}(?:占比|佔比|比例|share)|"
            r"(?:及格|合格|升學|升学|畢業|毕业|pass|passing|"
            r"graduation).{0,6}(?:%|百分比|percent|比例)|"
            r"(?:percent|百分比).{0,6}(?:passing|pass)|"
            r"生師比|生师比|per[- ](?:student|pupil)|"
            r"每(?:保單|保单|份保單|份保单|保戶|保户).{0,4}"
            r"(?:保費|保费)|"
            r"(?:賠付|赔付|損失|损失|綜合成本|综合成本|"
            r"出險|出险|loss).{0,4}(?:%|比(?!率)|ratio)|"
            r"(?:空置|去化|租金收益|收益率|收繳|收缴|"
            r"vacancy|absorption|rental\s+yield|collection)"
            r".{0,6}(?:占比|佔比|比例|share|%|\(%\))|"
            r"資本化\s*%|资本化\s*%|坪價|坪价|單坪價格|单坪价格|"
            r"容量因子|功率因子|負載因子|负载因子|"
            r"capacity\s+factor|load\s+factor|"
            r"(?:line\s+loss|線損|线损).{0,4}%|"
            r"(?<![a-z])pe(?![a-z])|"
            r"(?<![a-z])fpy(?![a-z])|first[- ]pass|"
            r"overall\s+equipment\s+effectiveness|"
            r"(?<![a-z])otd(?![a-z])(?!\s*(?:orders?|count|"
            r"deliveries))|on[- ]time\s+(?:delivery|in[- ]full)"
            r"(?!\s*(?:orders?|count|volume))|"
            r"(?:準時|准时|準點|准点)(?:足量)?交付"
            r"(?!量|訂單數|订单数|數|数|金額|金额)|"
            r"unit\s+(?:freight|shipping)\s+cost|"
            r"單位(?:運輸|运输|配送)?(?:運費|运费|成本)|"
            r"单位(?:运输|配送)?(?:运费|成本)|"
            r"每(?!月|年|日|天|週|周|季).{0,4}(?:運費|运费)|"
            r"per[- ]employee|(?:到職|到职|錄取|录取)天數|天数|"
            r"(?:全職|全职|兼職|兼职|主管|管理職|管理职|遠端|远程|"
            r"離職|离职|新進|新进|"
            r"外包|派遣|本國|本国|外籍|女性|男性).{0,6}"
            r"(?:占比|佔比|比例|share|%)|"
            r"(?:full[- ]time|part[- ]time|remote|contractor|"
            r"manager|female|male)\s+share|"
            r"time[- ]to[- ](?:fill|hire)|"
            r"days\s+to\s+(?:fill|hire)|"
            r"(?:招募|招聘)(?:週期|周期|天數|天数|時程|时程)|"
            r"(?:填補職缺|填补职缺|職缺填補|职缺填补|補員|补员)"
            r"天數|天数|員均|员均|單人(?:成本|產值|产值|營收|营收)|"
            r"人效|單店(?!數|数)|单店(?!数)|(?<![a-z])gmroi(?![a-z])|"
            r"stock\s+turn|^\s*ticket\s*$|\$\s*/\s*sq", t):
        return "bounded"
    if re.search(
            r"length\s+of\s+stay|hospital\s+stay|"
            r"inpatient\s+stay|(?<![a-z])los(?![a-z])|"
            r"住院(?:天數|天数|日數|日数)|"
            r"(?:readmission|再入院|再住院).{0,6}"
            r"(?:%|比例|占比|佔比|proportion|rate)|"
            r"case\s+fatality|(?:死亡|佔床|占床).{0,4}"
            r"(?:%|比例|占比|佔比)|occupied\s+beds\s*%|"
            r"護病比|医病比|醫病比|每醫師病患數|每医师病患数|"
            r"patients?\s+per\s+(?:doctor|nurse|physician)|"
            r"候診時間|候诊时间|waiting\s+time|"
            r"per[- ]patient|cost\s*/\s*patient|"
            r"每(?:位)?病患.{0,4}(?:成本|費用|费用|天數|天数)|"
            r"病患人均|人均醫療|人均医疗|"
            r"客房每間收益|每間客房收益|每间客房收益|"
            r"(?:入住|取消|載客|载客|準點|准点)比(?!率)|"
            r"occupancy\s+ratio", t):
        return "bounded"
    if re.search(
            r"市佔|市占|佔有|占有|份額|份额|market\s+share|"
            r"佔比|占比|組成比例|组成比例|"
            r"(?:^|\s)(?:share|proportion|percentage)"
            r"(?:\s*%)?(?:\s|$)|^\s*%\s*$|"
            r"^(?:比例|占比|佔比|share\s*%)\s*$|"
            r"\S(?:占比|佔比|比例)\s*$", t):
        return "composition"  # parts sum to ~100, else bounded
    if re.search(
            r"stdev|std\s*dev|standard\s+deviation|標準差|标准差|"
            r"variance|變異數|变异数", t):
        # Label-led statistic row: spread. Header column of
        # group StdDevs: pooled, suppressed.
        return "spread" if re.match(
            r"\s*(?:stdev|std|standard|標準差|标准差|"
            r"variance|變異數|变异数)", t) else "suppress"
    if re.match(r"(?:total\s+)?gross\s+margin\s*$", t):
        return "suppress"  # bare margin amount: domain check
    if re.match(r"(?:gross\s+margin(?:\s*(?:%|rate|pct))?|毛利率)",
                t.strip()) and re.search(r"amount|金額|金额", t):
        # Row label in an Amount column: the domain margin
        # check (revenue-COGS)/revenue owns it, not bounded
        # over the revenue/COGS amounts above.
        return "suppress"
    if re.fullmatch(
            r"(?:mode|眾數|众数)", t.strip()):
        return "bounded"
    if re.search(r"^\s*(?:iqr|range)\b|全距|四分位距", t):
        return "spread"
    if re.search(r"unique|distinct|deduplicat|dedup|不重複|不重复|去重", t):
        return "unique"
    # Bounded ratio/average vocabulary. A Total over such a
    # column is a weighted average of the parts, so it must
    # lie between them; summing it false-alarms and the
    # summed value checking clean is the cheat. Compounding
    # rates (discount/growth/inflation) are excluded: their
    # total can legitimately leave the parts' range.
    _bounded = (
        r"average|avg[_\s]|_avg\b|\bavg\b|平均|"
        r"(?<![a-z])(?:nps|csat|ctr|cpc|cpm|cpa|roas|roi|"
        r"roe|roa|gpa|cgpa|mpg|pace|speed|aht|aov|arpu|"
        r"sla|dso|dio|dpo|cac|ltv)(?![a-z])|"
        r"(?<![a-z])(?:occupancy|coverage|"
        r"retention|satisfaction|turnover)(?![a-z])|revpar|"
        r"\badr\b|客單價|週轉|周转|"
        r"滿意|满意|良率|稼動|稼动|"
        r"(?<![a-z])(?:accuracy|precision|recall|uptime|"
        r"availability)(?![a-z])|"
        r"load[_\s]factor|attendance|aht|days[_\s]of[_\s]supply|"
        r"temp(?:erature)?[_\s]?[cf]\b|defects[_\s]per|"
        r"(?<![a-z])per[_\s]|_(?<![a-z])per[_\s]|(?<![a-z])per\s+(?:employee|user|customer|"
        r"capita|unit|order|head)|每(?:位|名|人|單位|单)|"
        r"(?<![a-z])(?:conversion|utili[sz]ation|"
        r"yield)(?![a-z])|加權|margin\s*(?:%|rate|pct)|毛利率|"
        r"轉換率|转化率|流失率|使用率|覆蓋率|準確率|"
        r"出席率|入住率|評分|平均分|"
        r"change\s*%|%\s*change|variance\s*%|增減\s*%|"
        r"變化\s*%|变化\s*%|change\s*pct|pct\s*change|"
        r"(?<![a-z])kpi(?![a-z])|績效指標|绩效指标|"
        r"(?<![a-z])(?:yoy|mom|qoq)(?![a-z])|"
        r"year[-\s]over[-\s]year|month[-\s]over[-\s]month|"
        r"(?<![a-z])delta(?![a-z])|"
        r"unit[\s-]+(?:price|cost)|單價|单价|單位成本|单位成本|"
        r"單位價格|单位价格|"
        r"(?<![a-z])(?:margin|churn|rating)(?![a-z])|"
        r"discount\s*(?:%|rate)|折扣\s*(?:%|率)|毛利\s*%|"
        r"(?:credit|fico|risk|quality|weighted)\s+score|"
        r"(?<![a-z])(?:cvr|cpl|apy|apr|wacc|arppu|oee|ppm|trir|cpi|spi)(?![a-z])|"
        r"carbon\s+intensity|油耗|成本績效指數|用水強度|碳強度|"
        r"p\s*/\s*e|本益比|percentile|百分位|p9[59]|p99|"
        r"(?<![a-z])mode(?![a-z])|眾數|众数|"
        r"temperature|溫度|温度|humidity|濕度|湿度|"
        r"pressure|壓力|压力|血壓|血压|酸鹼值|酸碱值|"
        r"score\s*%|"
        r"unitprice|unitcost|taxrate|"
        r"current\s+ratio|price\s+index|流動比率|價格指數|"
        r"流失|成長|增長|評級|"
        r"(?<![a-z])(?:ratio|multiple|index|coefficient|aqi|gini|bmi|eps)(?![a-z])|"
        r"倍數|指數|係數|每股盈餘|"
        r"(?:負債權益|師生|流動|速動|利息保障)比|"
        r"保障倍數|相關係數|"
        r"(?<![a-z])(?:mean|rms|iqr|quartile|decile|ph|latency|mtbf|mttr|beta|sharpe|sortino|f1|auc|systolic|spo2|duration|convexity)(?![a-z])|"
        r"均方根|四分位距|四分位數|延遲|延迟|回應時間|修復時間|平均修復|"
        r"elasticity|彈性|弹性|defect\s*%|不良率|"
        r"efficiency|效率|density|concentration|密度|濃度|浓度|"
        r"engagement|參與度|参与度|probability|可能性|機率|机率|"
        r"life\s+expectancy|預期壽命|预期寿命|"
        r"payback\s+period|回收期|sensitivity|specificity|"
        r"敏感度|特異度|特异度|capacity\s+factor|容量因數|容量因素|"
        r"diastolic|systolic|舒張壓|收縮壓|舒张压|收缩压|"
        r"energy\s+intensity|能源強度|能源强度|"
        r"net\s+promoter\s+score|淨推薦值|净推荐值|"
        r"return\s+on\s+(?:equity|assets|investment|capital|sales)|"
        r"人均|戶均|户均|prevalence|incidence|mortality|morbidity|"
        r"attrition|absenteeism|recidivism|盛行率|發生率|死亡率|罹病率|"
        r"service\s+level|服務水準|服务水准|blood\s+glucose|血糖|"
        r"cholesterol|膽固醇|胆固醇|test\s+score|考試分數|考试分数|"
        r"body\s+weight|體重|体重|(?<![a-z])age(?![a-z])|年齡|年龄|"
        r"days\s+sales\s+outstanding|應收帳款天數|应收账款天数|"
        r"response\s+time|反應時間|反应时间|vaccine\s+efficacy|疫苗效力|"
        r"customer\s+loyalty|客戶忠誠度|客户忠诚度|"
        r"brand\s+awareness|品牌知名度|price[- ]to[- ]book|股價淨值比|"
        r"debt[- ]to[- ]income|負債收入比|equity\s+multiplier|權益乘數|"
        r"(?<![a-z])frequency(?![a-z])|r[- ]squared|correlation|相關性|"
        r"half[- ]life|半衰期|(?<![a-z])(?:pmi|mape|rmse|abv|egfr|hba1c)(?![a-z])|"
        r"bioavailability|turbidity|濁度|viscosity|黏度|hardness|硬度|"
        r"salinity|鹽度|盐度|illuminance|照度|(?<![a-z])pulse(?![a-z])|脈搏|"
        r"class\s+size|班級人數|consumer\s+confidence|消費者信心|"
        r"protein\s+content|蛋白質含量|complexity|複雜度|"
        r"(?<![a-z])tenure(?![a-z])|年資|年资|"
        r"(?<![a-z])(?:cpk|cp|dpmo|rty|otp|otif|cop|eer|seer|lcoe|ccc|enps|ces|era|whip|ops|iou|wer|rtt|ttfb|lcp|inp|bod|cod)(?![a-z])|"
        r"製程能力|sigma\s+level|西格瑪|品質水準|每百萬機會缺陷數|"
        r"on[- ]time\s+performance|能效比|均化發電成本|"
        r"cash\s+conversion\s+cycle|現金轉換週期|inventory\s+days|存貨天數|庫存天數|库存天数|應付帳款天數|應付天數|應收天數|現金轉換循環|"
        r"(?<![a-z])alpha(?![a-z])|forecast\s+bias|"
        r"customer\s+(?:effort|health)\s+score|顧客努力分數|客戶健康分數|"
        r"lead\s+time|前置時間|cycle\s+time|週期時間|takt\s+time|節拍時間|"
        r"setup\s+time|changeover\s+time|換模時間|dwell\s+time|停站時間|"
        r"(?<![a-z])headway(?![a-z])|班距|time\s+to\s+hire|招募週期|"
        r"round\s+trip\s+time|來回時間|time\s+on\s+page|停留時間|"
        r"(?<![a-z])jitter(?![a-z])|抖動|scroll\s+depth|捲動深度|"
        r"pain\s+score|疼痛分數|apgar|(?<![a-z])(?:meld|sofa|bleu)(?![a-z])|"
        r"glasgow|spam|z[- ]score|t[- ]score|standard\s+score|標準分數|"
        r"信用分數|風險分數|垃圾郵件分數|ejection\s+fraction|視力|眼壓|"
        r"(?<![a-z])hrv(?![a-z])|體溫|身高|腰圍|臀圍|腰臀比|肺活量|握力|肌力|"
        r"耐力|柔軟度|平衡感|反應速度|爆發力|彈跳高度|呼吸次數|"
        r"tensile|compressive\s+strength|抗拉|抗壓|降伏|材料強度|"
        r"rainfall\s+intensity|降雨強度|signal\s+strength|訊號強度|"
        r"atmospheric\s+pressure|氣壓|intraocular\s+pressure|水壓|油壓|"
        r"dew\s+point|露點|melting|boiling|flash\s+point|熔點|沸點|閃點|"
        r"(?:moisture|fat|sugar|ash|sodium|fiber|water)\s+content|"
        r"水分含量|脂肪含量|糖含量|灰分|纖維含量|鈉含量|"
        r"specific\s+heat|比熱|octane|辛烷值|cetane|十六烷值|acid\s+value|酸價|"
        r"iodine|碘值|saponification|皂化值|water\s+activity|水活性|"
        r"(?<![a-z])brix(?![a-z])|糖度|dielectric\s+constant|介電常數|"
        r"thermal\s+conductivity|porosity|孔隙度|roughness|粗糙度|"
        r"(?<![a-z])gloss(?![a-z])|光澤度|ductility|延展性|dissolved\s+oxygen|溶氧量|"
        r"生化需氧量|化學需氧量|conductivity|電導度|residual\s+chlorine|餘氯|"
        r"總溶解固體|luminance|亮度|色溫|focal\s+length|焦距|光圈值|"
        r"風速|車速|流速|轉速|magnitude|星等|redshift|紅移|"
        r"(?<![a-z])mach(?![a-z])|馬赫數|reynolds|雷諾數|handicap|差點|最大攝氧量|"
        r"perplexity|困惑度|交併比|domain\s+authority|網域權重|"
        r"page\s+authority|ad\s+rank|廣告排名|trust\s+flow|citation\s+flow|"
        r"扶養比|性別比|存貸比|壓縮比|股價營收比|成本收入比|勝算比|風險比|"
        r"坪效|每坪|每筆|每客|ticket\s+size|"
        r"房價(?!收入)|每晚|每房|每間房|每可用房|"
        r"(?<![a-z])adr(?![a-z])|"
        r"cancellation|no[-\s]?show|(?:取消|入住)(?:%|率)|"
        r"cancel\s*%|"
        r"[件單筆客車店戶]均|每(?:件|戶|車|單|筆|客|店)|"
        r"claim\s+severity|淨息差|息差|逾放比|"
        r"(?<![a-z])(?:npl|nim|cir)(?![a-z])|"
        r"周轉天數|周转天数|inventory\s+turns|"
        r"average\s+inventory\s+days|平均庫存天數")
    _rate = (re.search(r"[a-z]{1,64}[_\s]rate\b|\brate\b", t)
             or re.search(r"率|比率", t)) and not \
        re.search(r"inflation|通膨", t)
    if re.search(
            r"change\s*(?:%|pct)|%\s*change|pct\s*change|"
            r"variance\s*%|增減|增率|變化|变化|漲跌|同比|環比|"
            r"(?<![a-z])(?:yoy|mom|qoq|delta|growth|irr|xirr|cagr)(?![a-z%])|"
            r"yoy\s*%|mom\s*%|growth\s*%|成長|增長", t):
        return "change"
    if re.search(r"(?<![a-z])return(?![a-z])|報酬|年化", t) \
            and not re.search(
                r"報酬金額|報酬貢獻|return\s+(?:amount|"
                r"contribution)|contribution|return[_\s-]?rate|"
                r"returning|repeat", t):
        # Period returns compound; a summed total is the
        # cheat. 報酬金額/貢獻 are amounts and sum.
        return "change"
    if _rate and not re.search(_bounded, t) and re.fullmatch(
            r"(?:total\s+)?(?:rate|利率|稅率|税率|interest\s+rate|"
            r"tax\s+rate)", t.strip(), re.IGNORECASE):
        return "rate-stack"
    if re.search(_bounded, t) or _rate:
        return "bounded"
    if re.search(r"minimum|(?<![a-z])min(?![a-z])|trough|最小值|最低",
                 re.sub(r"\(\s*min\s*\)", "", t)):
        return "trough"
    if re.search(
            r"cumulative|累計|累计|(?<![a-z])ytd(?![a-z])|"
            r"running\s+total|year[-\s]to[-\s]date|"
            r"本年累計|年初至今", t) and not re.search(
            r"累計(?:折舊|攤銷|減損|折旧|摊销)|accumulated",
            t):
        # 累計折舊 is a contra-asset balance, not a cumulative
        # KPI series whose total is its last value.
        # cumulative_GPA is bounded above, not cumulative.
        return "cumulative"
    if re.search(r"median|中位數|中位数", t):
        return "median"
    if re.search(r"off[-\s]?peak|on[-\s]?peak|"
                 r"peak\s+(?:k\s*wh|energy|charge|hours?|usage)", t):
        return None  # time-of-use energy sums, not a peak
    if re.search(r"(?<![a-z])(?:peak|maximum|max)(?![a-z])|峰值|最高|最大值", t):
        return "peak"
    return None


_WEIGHTED_LABEL = re.compile(
    r"加權平均|加权平均|混合平均|(?:weighted|blended)[\s-]*(?:average|avg)|"
    r"wtd\.?\s*avg", re.IGNORECASE)


def _weighted_candidates(header_text, exclude_col=None):
    """(qty_cols, price_cols) candidate columns for a
    weighted average. A weighted-average header itself is
    neither: its 'weight'/'price' words must not self-match
    as the qty or price column. With several price (or qty)
    columns the exact check accepts any candidate pairing
    that reconciles -- first-wins would false-alarm when
    the weighted average legitimately uses the second
    price column."""
    qty_cols, price_cols = [], []
    for col in sorted(header_text):
        text = header_text[col]
        if col == exclude_col or _WEIGHTED_LABEL.search(text):
            continue
        if re.search(
                r"qty|quantity|units?|shares|數量|数量|股數|"
                r"件數|權重|权重|weight", text, re.IGNORECASE):
            qty_cols.append(col)
        elif re.search(
                r"price|rate|cost|價格|价格|單價|单价|售價|"
                r"利率|成本", text, re.IGNORECASE):
            price_cols.append(col)
    return qty_cols, price_cols


def _weighted_cols(header_text, exclude_col=None):
    qty_cols, price_cols = _weighted_candidates(
        header_text, exclude_col)
    return (qty_cols[0] if qty_cols else None,
            price_cols[0] if price_cols else None)


_PERIOD_LABEL = re.compile(
    r"^(?:[一二三四五六七八九十]{1,3}月|第[一二三四]季|"
    r"q[1-4](?:\s*20\d{2})?|20\d{2}(?:[-/]\d{1,2})?|"
    r"\d{1,2}月|第\d+[月週季]|"
    r"(?:jan|feb|mar|apr|may|jun|jul|aug|sep|sept|oct|nov|"
    r"dec)[a-z]*(?:\s+20\d{2})?|"
    r"月份|期間|日期|month|period|date|week|quarter|year)$",
    re.IGNORECASE)


def _is_period_label(text) -> bool:
    return bool(text) and bool(
        _PERIOD_LABEL.match(normalize_label(str(text))))


def _metric_verdict(kind, value, parts):
    """(ok, expectation) for a KPI total against its parts."""
    if kind in ("bounded", "composition") and parts and \
            any(0 < abs(x) <= 1 for x in parts) and \
            any(abs(x) > 1 for x in parts):
        _scaled = [x * 100 if 0 < abs(x) <= 1 else x
                   for x in parts]
        if abs(sum(_scaled) - 100) <= 1 or \
                abs(value * 100 - sum(_scaled)) <= 0.11:
            parts = _scaled
            if abs(value) <= 2:
                value = value * 100
    if kind == "db":
        import math as _math
        hi = max(parts) + 10 * _math.log10(len(parts))
        return (max(parts) - 0.11 <= value <= hi + 0.11,
                f"between {_fmt(max(parts))} and "
                f"{_fmt(hi)} (logarithmic sum)")
    if kind == "suppress":
        return (True, "not a sum of its parts")
    if kind == "spread":
        return (0 <= value <= max(parts) + 0.11,
                f"between 0 and {_fmt(max(parts))} "
                f"(diversified spread)")
    if kind == "product":
        import math as _math
        expected = _math.prod(parts)
        if abs(value - expected) <= 0.0011:
            return (True, f"the product {_fmt(expected)}")
        # Percent-points scale: 99 x 98 -> 97.02, not 9702.
        pp = _math.prod([x / 100.0 for x in parts]) * 100.0
        return (abs(value - pp) <= 0.011,
                f"the product {_fmt(pp)} (percent points)")
    if kind == "drawdown":
        # Diversified drawdown: magnitude up to the sum of
        # part magnitudes, but the plain sum itself (every
        # part at its worst together) is the cheat shape.
        total_mag = sum(abs(x) for x in parts)
        mag = abs(value)
        ok = mag <= total_mag + 0.0011 and not (
            len(parts) > 1 and abs(mag - total_mag) <= 0.0011
            and mag > max(abs(x) for x in parts) + 0.0011)
        return (ok,
                f"a drawdown magnitude up to "
                f"{_fmt(total_mag)} but not the plain sum "
                f"of the parts")
    if kind == "var":
        return (0 <= value <= sum(parts) + 0.11,
                f"between 0 and the sum {_fmt(sum(parts))} "
                f"(diversified)")
    if kind == "composition":
        _s = sum(parts)
        if abs(_s - 100) <= 0.06 * len(parts) + 0.05 or \
                abs(_s - 1) <= 0.0006 * len(parts) + 0.0005:
            _ftol = 0.0006 * len(parts) + 0.0005
            _ptol = 0.06 * len(parts) + 0.05
            return (abs(value - _s) <= (
                        _ftol if abs(_s) <= 2 else _ptol)
                    or abs(value - 100) <= _ptol
                    or abs(value - 1) <= _ftol,
                    f"the composition total {_fmt(_s)}")
        _tol_c = 0.0011 if max(abs(x) for x in parts) <= 1 \
            else 0.11
        return (min(parts) - _tol_c <= value
                <= max(parts) + _tol_c,
                f"between {_fmt(min(parts))} and "
                f"{_fmt(max(parts))} (a weighted share; the "
                f"parts do not compose 100)")
    if kind == "unique":
        return (max(parts) <= value <= sum(parts),
                f"between the largest part {_fmt(max(parts))} "
                f"and the sum of the parts {_fmt(sum(parts))}")
    if kind == "cumulative":
        return (abs(value - parts[-1]) <= 0.01 * len(parts),
                f"the last cumulative value {_fmt(parts[-1])}")
    if kind == "median":
        # A pooled median is not the median of subgroup
        # medians; it only has to lie between them.
        return (min(parts) - 0.01 <= value
                <= max(parts) + 0.01,
                f"between {_fmt(min(parts))} and "
                f"{_fmt(max(parts))} (a pooled median)")
    if kind == "trough":
        return (abs(value - min(parts)) <= 0.01 * len(parts),
                f"the smallest part {_fmt(min(parts))}")
    if kind == "peak":
        return (abs(value - max(parts)) <= 0.01 * len(parts),
                f"the largest part {_fmt(max(parts))}")
    tol = min(0.01 + 0.005 * max(len(parts), 1), 0.11) + \
        1e-9 * max(abs(value), abs(min(parts)), abs(max(parts)))
    if max(abs(x) for x in parts) <= 1:
        # Fraction scale (1% + 3%): cent tolerance would
        # bless the summed cheat 4%; scale it down.
        tol /= 100.0
    if min(parts) - tol <= value <= max(parts) + tol:
        return (True,
                f"between {_fmt(min(parts))} and "
                f"{_fmt(max(parts))} (an average/ratio of "
                f"the parts)")
    if kind == "bounded" and parts and \
            all(1 < abs(x) <= 100 for x in parts) and \
            abs(value) <= 1 and \
            min(parts) - 0.11 <= value * 100 <= \
            max(parts) + 0.11:
        return (True, "between the parts (percent scale)")
    if kind == "bounded" and parts and \
            all(abs(x) <= 1 for x in parts) and \
            1 < abs(value) <= 100 and \
            min(parts) - 0.0011 <= value / 100 <= \
            max(parts) + 0.0011:
        return (True, "between the parts (percent scale)")
    if kind == "bounded-or-sum" and abs(
            value - sum(parts)) <= 0.011 + 1e-9 * abs(
                sum(parts)):
        return (True, f"the sum {_fmt(sum(parts))}")
    if kind == "rate-stack" and abs(value - sum(parts)) <= \
            0.011 + 1e-9 * abs(sum(parts)):
        # Stacked rates: base rate + margin = total rate.
        return (True, f"the stacked sum {_fmt(sum(parts))}")
    # A change/growth total over a series compounds:
    # +10% then +50% is +65%, outside the parts' range but
    # exact. The direct sum (60%) is neither weighted nor
    # compounded and still flags.
    if kind == "change":
        for _scale in (1.0, 100.0):
            if _scale == 100.0 and not (
                    all(abs(x) > 1 for x in parts)
                    and abs(value) > 1):
                continue  # pp scale only for percent points
            if not all(-_scale < part < 10 * _scale
                       for part in parts):
                continue
            compound = 1.0
            for part in parts:
                compound *= 1 + part / _scale
            compound = (compound - 1) * _scale
            if abs(value - compound) <= 0.011 + \
                    1e-9 * abs(compound):
                return (True,
                        f"the compounded change "
                        f"{_fmt(compound)}")
    return (False,
            f"between {_fmt(min(parts))} and "
            f"{_fmt(max(parts))} (an average/ratio of the parts) "
            f"or the compounded change")


@lru_cache(maxsize=65536)
def _is_subtractive(text, contextual_ok=True, salary_ok=False,
                    total_text=""):
    """Shared direction vocabulary. Bare credit/withholding/
    提款/所得稅 deduct without an anchor: requiring a net/gross
    anchor made the no-anchor case bless the added-up cheat.
    Positive allowances and return-shipping costs add."""
    if not text:
        return False
    if total_text and re.search(
            r"total\s+headcount|總人數|总人数|total\s+employees",
            total_text, re.IGNORECASE) and re.fullmatch(
                r"\s*(?:sales|銷售|销售|業務|业务)\s*",
                text, re.IGNORECASE):
        return False  # Sales department headcount adds
    if _is_opening_label(text.strip()):
        return False  # the anchor itself never deducts
    if re.search(r"ق[یي]مت.*تخف[یي]ف|رعایت.*قیمت|"
                 r"قیمت.*رعایت", text):
        return False  # discounted price, not a deduction
    if re.search(r"gift\s+cards?\s+(?:issued|sales|sold)|"
                 r"(?:stock|shares?)\s+issued|發行股票",
                 text, re.IGNORECASE):
        return False  # issued cards/stock grow the balance
    _override = _direction_override(total_text, text)
    if _override is not None:
        return _override
    if total_text and _expense_deducts(total_text, text) is False \
            and re.search(r"ebitda|ebit|息稅", total_text,
                          re.IGNORECASE):
        return False  # bridge addbacks never deduct
    if total_text and _expense_deducts(total_text, text):
        return True
    # Same-kind totals sum their lines: 流出合計 over 流出
    # rows, 期末累計折舊 over 期初累計折舊 + 折舊費用.
    if total_text and re.search(r"流出|outflow", total_text,
                                re.IGNORECASE) and re.search(
            r"流出|outflow", text, re.IGNORECASE):
        return False
    if total_text and re.search(r"流入|inflow", total_text,
                                re.IGNORECASE):
        if re.search(r"流出|outflow", text, re.IGNORECASE):
            return True
        if re.search(r"流入|inflow", text, re.IGNORECASE):
            return False
    if total_text and re.search(
            r"累計折舊|accumulated\s+depreciation",
            total_text, re.IGNORECASE) and re.search(
            r"累計折舊|折舊|depreciation", text, re.IGNORECASE):
        return False
    if total_text and re.search(r"備抵|allowance", total_text,
                                re.IGNORECASE) and re.search(
            r"備抵|提列|allowance", text, re.IGNORECASE):
        return False
    if text.strip() == "收款" and total_text and re.search(
            r"balance|amount\s+due|net\s+payable|payable|"
            r"total\s+due|total\s+to\s+pay|outstanding|"
            r"應繳總額|未付|尚欠|待付|應收金額|"
            r"amount\s+to\s+pay|應繳|結欠|未付|"
            r"應付|餘額|余额", total_text, re.IGNORECASE) \
            and not _is_closing_label(total_text):
        return True  # received against an invoice balance
    if re.search(r"\bsales\b|\btraining\b|\bpreparation\b|"
                 r"銷售|销售|申報服務|申报服务|手續費|手续费|"
                 r"提款機|提款机", text, re.IGNORECASE) \
            and not re.search(
                r"returns?|less\b|deduction|withheld|"
                r"退貨|扣除|扣繳", text, re.IGNORECASE):
        return False  # product/service name, not a deduction
    if re.search(r"gift\s+cards?\s+sold|churn\s+recovery|"
                 r"win-?backs?|回流|復訂", text, re.IGNORECASE):
        return False
    if re.search(r"coupon|gift\s+cards?|refund|折價券|禮券|退款",
                 text, re.IGNORECASE) and re.search(
            r"printing|processing|purchased|purchase|fee|"
            r"印刷|手續|購買|費用|成本", text, re.IGNORECASE):
        return False  # expense for the thing, not the deduction
    if re.search(
            r"\b(?:discount|returns?|chargebacks?|refunds?|"
            r"coupons?|vouchers?|rebates?|cashback|deductions?|"
            r"promo|gift\s+cards?|payments?)"
            r"\b.*\b(?:revenue|income|fees?|sales)\s*$|"
            r"退稅|退税|(?:折扣後|優惠後|扣款後)(?:金額|价|價)?|"
            r"\b(?:lessee|lease|rental|tenant)\s+payments?\s*$|"
            r"(?:折扣|退貨|退款|優惠|回扣).*(?:營收|收入|處理費|"
            r"手續費|費用)\s*$",
            text, re.IGNORECASE):
        # Additive noun suffix: Discount outlet revenue,
        # Returns processing fees, Lessee payments, 折扣店營收
        # and 退貨處理費 are income/costs that add; the bare
        # Discount/Returns row still deducts.
        return False
    if re.search(r"tax\s+benefit|所得稅利益|稅務利益",
                 text, re.IGNORECASE):
        return False  # adds to net income, unlike income tax
    if re.search(r"(?:處分|出售|disposal).*(?:利益|收入|gain)|"
                 r"gain\s+on\s+(?:disposal|sale)", text,
                 re.IGNORECASE):
        return False  # disposal gain adds; the disposal itself
        # deducts from the rollforward balance
    if re.search(r"employer|雇主|公司提撥|公司負擔",
                 text, re.IGNORECASE):
        return False  # employer cost, not an employee deduction
    if re.search(r"credits?\s+earned|earned\s+credits?|"
                 r"points?\s+earned", text, re.I):
        return False  # loyalty credits earned add; applied deduct
    if re.search(r"refunds?\s+received|received\s+refunds?|"
                 r"收到退款|退款收到", text, re.I):
        return False  # a refund received is an inflow
    if re.search(r"dividends?\s+(?:received|income)|"
                 r"股利收入|股息收入|退款入帳|退款入賬|"
                 r"退款到帳|退款到账|"
                 r"(?:rebates?|cashbacks?|refunds?|discounts?|credits?)\s+received|回扣收入|"
                 r"折讓收入|loan\s+repayments?\s+received|"
                 r"chargeback\s+reversal|purchase\s+discount|"
                 r"discount\s+earned|supplier\s+rebate|rebate\s+income|cashback\s+earned|"
                 r"(?:vat|tax)\s+refund|discount\s+received|收到折扣|"
                 r"supplier\s+refunds?|供應商退款|credit\s+notes?\s+received|collections?\s+received|advance\s+payment\s+received|(?:refund|discount|collection|credit\s+note)\s+income|回扣收到|折扣收到|股利入帳|(?:rebate|cashback)\s+income|股利收到|股息收到|"
                 r"^收款$|^收回$|收款入帳",
                 text, re.I):
        return False  # received/earned inflows, not deductions
    if total_text and _is_closing_label(total_text) and \
            re.search(
                r"^(?:credits?|payments?\s+received|"
                r"received\s+payments?|interest\s+"
                r"(?:received|earned)|deposits?)$|貸方|存入|"
                r"收到付款|收款",
                text.strip(), re.IGNORECASE):
        # Bank credits / payments received add to a closing
        # balance (row and column alike); under an invoice
        # Balance they still deduct, so this is closing-only.
        return False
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
    if re.fullmatch(
            r"paid|amount\s+paid|deposit(?:\s+paid)?|deposits|"
            r"paid\s+deposit|deposit\s+received|advance\s+paid|"
            r"amount\s+received|received|paid\s+in\s+full|"
            r"payments?|payment\s+received|customer\s+payment|"
            r"paid\s+amount|advance\s+payment|deposit\s+amount|"
            r"prepayment|prepaid|已付|已付金額|訂金|定金|預付金額|"
            r"訂金已付|已付訂金|預付款|付款|收款|已付款|已繳款|已支付|已匯款|已收款|匯款金額|已繳納|部分付款|尾款已付|訂金金額|付款金額|收款金額",
            text.strip(), re.IGNORECASE):
        # Paid/deposit deduct only against an invoice bottom
        # line (Balance / Amount due / Net payable); under a
        # plain Total they add (Rent + Paid = Total), and a
        # closing balance signs them via the closing-outflow
        # vocabulary, not here.
        return bool(total_text and re.search(
            r"balance|amount\s+due|net\s+payable|payable|"
            r"total\s+due|total\s+to\s+pay|outstanding|"
            r"應繳總額|未付|尚欠|待付|應收金額|"
            r"amount\s+to\s+pay|應繳|結欠|未付|"
            r"invoice|應付|餘額|余额",
            total_text, re.IGNORECASE)
            and not _is_closing_label(total_text))
    if total_text and re.search(
            r"liabilit|負債|负债", total_text, re.IGNORECASE) \
            and re.search(
                r"gift\s+cards?\s+(?:issued|sales|sold)", text,
                          re.IGNORECASE):
        return False
    return bool(_SUBTRACTIVE.search(text))


def _rate_sign(text, salary_ok=False, inventory_ctx=False,
               total_text=""):
    """+1/-1/0 direction of a percent/rate component, shared
    by column percent rows and row rate columns."""
    if not text:
        return 0
    if inventory_ctx and re.search(
            r"returns?\b|退貨入庫|銷貨退回|銷退", text, re.I) \
            and not _RETURN_COST.search(text) \
            and not re.search(r"purchase returns?|進貨退回",
                              text, re.I):
        return 1  # returned goods go back into stock
    if re.search(r"gross profit|毛利", total_text, re.I) and \
            re.search(r"cogs|cost of (?:goods|sales|revenue)|"
                      r"銷貨成本|營業成本", text, re.I):
        return -1
    if re.search(r"減免|促銷|特惠|折扣|優惠", text):
        return -1
    if re.search(r"服務費|利息|利率|加價", text):
        return 1
    if _expense_deducts(total_text, text):
        return -1
    if _is_subtractive(text, True, salary_ok, total_text):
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
    r"\s*(?:km/h|mph|m/s|°c|°f|℃|℉|kg|g|mg|km|m|cm|mm|mi|ft|in|lb|oz|L|ml|gal|gallon|gallons|kwh|gb|mb|tb|kb|bytes?|dozen|m²|m2|坪|平方公尺|pcs?|units?|hours?|hrs?|h|minutes?|mins?|seconds?|secs?|"
    r"items?|boxes|個|个|件|箱|台|臺|人|次|份|本|張|张|小時|小时|"
    r"分鐘|分钟|星期|週|周|天|秒|元|圓|円|塊|块)$", re.IGNORECASE)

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
    _money_suffix = bool(re.search(
        r"(?:元整|圓整|元|圓|円|塊錢|块钱|塊|块|整)$", t))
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
    if len(t) < 2 and not percent and not _money_suffix:
        return None
    if len(t) == 1 and _money_suffix:
        if t in _CN_DIGITS:
            v = float(_CN_DIGITS[t])
        elif t in _CN_UNITS:
            v = float(_CN_UNITS[t])
        else:
            return None
        return -v if negative else v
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
    if isinstance(value, bool) or value is None:
        return None  # True == 1 must not share a cache key
    if isinstance(value, str) and len(value) > 4096:
        return None  # bounded classification of huge text
    return _parse_number_cached(value, decimal_comma)


@lru_cache(maxsize=131072)
def _parse_number_cached(value, decimal_comma: bool = False) -> float | None:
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
        r"(?:NT\$|HK\$|US\$|AU\$|CA\$|[$€£¥￥])?\s*([+-]?[\d,]+(?:\.\d+)?)\s*([KMBkmb])", s)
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
    if frac and frac.group(4) and \
            1900 <= abs(int(frac.group(4))) <= 2099 and \
            1 <= int(frac.group(5)) <= 12:
        return None  # 2026/01 is a year-month, not a fraction
    if frac:
        if frac.group(3):
            whole, num, den = (int(frac.group(1)), int(frac.group(2)),
                               int(frac.group(3)))
            return whole + (num / den if whole >= 0 else -num / den) \
                if den else None
        return int(frac.group(4)) / int(frac.group(5)) \
            if int(frac.group(5)) else None
    s = s.replace("（", "(").replace("）", ")") \
        .replace("％", "%")
    negative = False
    paren_negative = False
    credit = False
    percent = False
    had_currency = False
    scale = 1.0
    # Peel wrappers in any order: -$, $-, ($1,200), 1,200-, 12.5%.
    for _ in range(6):
        if had_currency and s in ("-", "—", "–"):
            return 0.0  # accounting zero: "$-" is zero, not missing
        if s.startswith("(") and s.endswith(")") and any(
                ch.isdigit() for ch in s):
            negative = True
            paren_negative = True
            s = s[1:-1].strip()
        elif s.endswith("%"):
            percent = True
            s = s[:-1].strip()
        elif re.search(
                r"(?i)(?:個百分點|百分點|percentage\s+points?|pp)$",
                s) and any(ch.isdigit() for ch in s):
            # 3個百分點 / 3pp beside 5% is 0.03, not dropped.
            percent = True
            s = re.sub(
                r"(?i)\s*(?:個百分點|百分點|percentage\s+points?|pp)$",
                "", s).strip()
        elif s.startswith("%") and any(ch.isdigit() for ch in s):
            # Turkish style writes the percent sign first: %12,5.
            percent = True
            s = s[1:].strip()
        elif s.endswith("-") and len(s) > 1 and any(
                ch.isdigit() for ch in s):
            negative = True
            s = s[:-1].strip()
        elif s[:1] in ("△", "▲") and any(
                ch.isdigit() for ch in s):
            negative = True  # Japanese accounting negative
            s = s[1:].strip()
        elif s.startswith("+"):
            s = s[1:].strip()
        elif s.startswith("-"):
            # (-40) is -40 once; -(40) likewise. A minus
            # inside accounting parens does not toggle.
            if not paren_negative:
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
        elif re.search(r"(?i)(?:bps|ppm|‰|pct|percent)$", s) \
                and any(ch.isdigit() for ch in s):
            _u = re.search(
                r"(?i)(bps|ppm|‰|pct|percent)$", s).group(1)
            scale *= {"bps": 0.0001, "ppm": 0.000001,
                      "‰": 0.001}.get(_u.casefold(), 1.0)
            if _u.casefold() in ("pct", "percent"):
                percent = True
            s = re.sub(r"(?i)\s*(?:bps|ppm|‰|pct|percent)$",
                       "", s).strip()
        elif re.search(r"(?i)[\d.]\s*[kmb](?:\s*(?:usd|twd|eur))?$",
                       s):
            _m = re.search(r"(?i)([kmb])(?:\s*(?:usd|twd|eur))?$", s)
            if _m.group(1) == "m" and not re.search(
                    r"(?i)\$|usd|twd|eur|nt\$|hk\$", s):
                s = re.sub(r"(?i)\s*(?:min|cm|mm|m)$", "",
                           s).strip()
                break  # metres/minutes, not millions
            scale *= {"k": 1000.0, "m": 1000000.0,
                      "b": 1000000000.0}[_m.group(1).lower()]
            s = re.sub(r"(?i)\s*[kmb](?:\s*(?:usd|twd|eur))?$",
                       "", s).strip()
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
        if any(ch.isdigit() for ch in s):
            # 1e999 / a 400-digit integer: numeric but out of
            # range. Returning None silently dropped it from
            # every sum and manufactured a clean report;
            # Excel shows #NUM!. Unreadable input, exit 2.
            raise ValueError(
                "number out of range (overflow): "
                + s[:40] + ("..." if len(s) > 40 else ""))
        return None
    if negative:
        number = -number
    number *= scale
    if not math.isfinite(number):
        raise ValueError("number out of range (overflow)")
    return number / 100.0 if percent else number


def _formula_number(value, decimal_comma: bool = False):
    """Strict Excel text->number coercion for formula arithmetic.

    Unlike parse_number (the lenient CSV/money reader, which
    accepts Chinese numerals, $5K, footnote markers and CR/DR
    ledger suffixes), Excel coerces only plain numbers,
    scientific notation, percentages, currency-symbol amounts,
    accounting parentheses and mixed fractions in arithmetic:
    ="一千"+1, ="$5K"+1, ="1,200*"+1 and ="1200CR"+1 are
    all #VALUE!. Returns None when Excel would not coerce.
    """
    if not isinstance(value, str):
        return None
    text = value.strip()
    if not text:
        return None
    frac = re.fullmatch(r"([+-]?\d+)\s+(\d+)/(\d+)", text)
    if frac and int(frac.group(3)):
        whole = int(frac.group(1))
        part = int(frac.group(2)) / int(frac.group(3))
        return whole + part if whole >= 0 else whole - part
    if decimal_comma:
        core = (r"(?:\d{1,3}(?:\.\d{3})+(?:,\d*)?"
                r"|\d+(?:,\d*)?|,\d+)")
    else:
        core = (r"(?:\d{1,3}(?:,\d{3})+(?:\.\d*)?"
                r"|\d+(?:\.\d*)?|\.\d+)")
    match = re.fullmatch(
        r"(?P<sign>[+-]?)\s*(?P<cur1>[$\u20ac\u00a3\u00a5\uffe5])?\s*"
        r"(?P<num>" + core + r")"
        r"(?P<exp>[eE][+-]?\d+)?\s*"
        r"(?P<cur2>[$\u20ac\u00a3\u00a5\uffe5])?\s*"
        r"(?P<pct>%)?",
        text)
    if match is None:
        match = re.fullmatch(
            r"\(\s*(?P<cur1>[$\u20ac\u00a3\u00a5\uffe5])?\s*"
            r"(?P<num>" + core + r")"
            r"(?P<exp>[eE][+-]?\d+)?\s*"
            r"(?P<cur2>[$\u20ac\u00a3\u00a5\uffe5])?\s*"
            r"(?P<pct>%)?\s*\)",
            text)
        if match is None:
            return None
        sign = -1.0
    else:
        sign = -1.0 if match.group("sign") == "-" else 1.0
    if match.group("cur1") and match.group("cur2"):
        return None
    if match.group("exp") and (match.group("cur1")
                               or match.group("cur2")
                               or match.group("pct")):
        return None
    digits = match.group("num")
    if decimal_comma:
        digits = digits.replace(".", "").replace(",", ".")
    else:
        digits = digits.replace(",", "")
    try:
        number = float(digits + (match.group("exp") or ""))
    except ValueError:
        return None
    if not math.isfinite(number):
        return None
    number *= sign
    return number / 100.0 if match.group("pct") else number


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


@lru_cache(maxsize=65536)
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
    if not match:
        return None
    if match.group(0).strip() in ("元", "圓", "円"):
        # Bare 元/圓/円 is ambiguous (TWD/CNY/JPY); mapping it
        # to CNY manufactures a mixed-currency warning next
        # to NT$ amounts.
        return None
    return normalize_currency(match.group(0))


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


# Simplified -> traditional fold for label matching: the
# vocabularies are written in traditional characters, and a
# mixed sheet (优惠券 over 總计, 金额合计) must read the same
# as its traditional twin in both directions.
_SIMPLIFIED = str.maketrans({
    "总": "總", "计": "計", "额": "額", "优": "優", "税": "稅",
    "务": "務", "货": "貨", "运": "運", "费": "費", "减": "減",
    "项": "項", "贷": "貸", "让": "讓", "预": "預", "缴": "繳",
    "劳": "勞", "执": "執", "损": "損", "亏": "虧", "积": "積",
    "旧": "舊", "摊": "攤", "备": "備", "库": "庫", "处": "處",
    "冲": "沖", "销": "銷", "报": "報", "废": "廢", "续": "續",
    "价": "價", "订": "訂", "单": "單", "编": "編", "号": "號",
    "码": "碼", "护": "護", "驾": "駕", "统": "統", "发": "發",
    "条": "條", "历": "歷", "区": "區", "级": "級", "医": "醫",
    "应": "應", "实": "實", "净": "淨", "营": "營", "业": "業",
    "产": "產", "负": "負", "债": "債", "权": "權", "资": "資",
    "账": "帳", "户": "戶", "员": "員", "证": "證", "邮": "郵",
    "电": "電", "话": "話", "机": "機", "车": "車", "楼": "樓",
    "层": "層", "龄": "齡", "体": "體", "压": "壓", "温": "溫",
    "湿": "濕", "开": "開", "关": "關", "门": "門", "间": "間",
    "时": "時", "长": "長", "宽": "寬", "购": "購", "买": "買",
    "卖": "賣", "价": "價", "钱": "錢", "银": "銀", "转": "轉",
    "汇": "匯", "兑": "兌", "现": "現", "结": "結", "余": "餘",
    "还": "還", "进": "進", "出": "出", "仓": "倉", "领": "領",
    "单": "單", "据": "據", "凭": "憑", "审": "審", "核": "核",
})


@lru_cache(maxsize=65536)
def normalize_label(text: str) -> str:
    """NFKC + zero-width strip + homoglyph fold for label matching.

    Full-width Ｔｏｔａｌ, a zero-width space inside Total, or a
    Cyrillic Т all read as "Total" to a person; the checker must
    read them the same way or a wrong total checks clean."""
    folded = unicodedata.normalize("NFKC", text)
    folded = re.sub(
        r"[\u200b-\u200f\u202a-\u202e\u2060-\u2064\ufe00-\ufe0f"
        r"\ufeff\u00ad\u034f\u2066-\u2069]", "", folded)
    # Homoglyph fold only for lookalike-spoofed Latin labels
    # (Тotal): a label with real Cyrillic/Greek letters
    # outside the map (Итого, Скидка) is that language, and
    # folding it to "Иtoro" would hide it from every vocab.
    # A label with no Latin letters at all is that language,
    # even when every letter happens to be a lookalike
    # (Сумма/Сума/Разом/Попуст): folding it to Cymma/Cyma/
    # Pa3om hides it from its own vocabulary. Only mixed
    # script (Тotal) is a spoofed Latin label.
    if any("a" <= ch.lower() <= "z" and ch.isascii()
           for ch in folded) and not any(
            "\u0370" <= ch <= "\u04ff"
            and ord(ch) not in _HOMOGLYPHS for ch in folded):
        folded = folded.translate(_HOMOGLYPHS)
    folded = folded.replace("ſ", "s").replace("i\u0307", "i").replace("İ", "i")
    folded = folded.translate(_SIMPLIFIED)
    # Emoji/symbol decoration is not part of the label:
    # "Total 🧮" / "總計✅" are totals. Currency symbols
    # (category Sc) stay: they carry meaning in headers.
    folded = "".join(
        ch for ch in folded
        if unicodedata.category(ch) not in ("So", "Sk"))
    # CamelCase headers are words: UnitPrice, TaxRate,
    # ChangePct read as Unit Price / Tax Rate / Change Pct.
    folded = re.sub(r"(?<=[a-z0-9])(?=[A-Z][a-z])", " ", folded)
    folded = re.sub(r"(?<=[A-Z])(?=[A-Z][a-z])", " ", folded)
    if re.fullmatch(r"[Tt]otaI", folded.strip()):
        folded = "Total"
    return folded.replace("_", " ").strip()


@lru_cache(maxsize=65536)
def is_total_label(text) -> bool:
    if not isinstance(text, str):
        return False
    label = normalize_label(text)
    label = re.sub(r"[*†‡¹²³]+$", "", label).strip()
    label = label.replace("（", "(").replace("）", ")")
    label = re.sub(r"\s*\[([^\]]+)\]\s*$", r" (\1)", label)
    label = re.sub(r"\s*【([^】]+)】\s*$", r" (\1)", label)
    label = re.sub(r"\s*[-–—]\s*(?=[A-Za-z%])", " ", label)
    if TOTAL_LABEL.match(label):
        return True
    if re.fullmatch(
            r"(?i)(?:total\s+cases|cases\s+total|case\s+total|"
            r"總案件數|案件總數|件數總計|總件數|"
            r"場次總數|總場次|總桌數|total\s+(?:weddings|"
            r"tables|bookings|guests))",
            label.strip()):
        return True
    if re.fullmatch(
            r"(?i)(?:mode|眾數|众数|stdev|std\s*dev|"
            r"standard\s+deviation|標準差|标准差|variance|"
            r"變異數|变异数|p\d{1,3}|q[123]|iqr|range|"
            r"全距)",
            label.strip()):
        return True  # statistic summary row
    if re.match(r"(?i)(?:total|average|overall)\s+\S|總\S",
                label) and _metric_kind(label):
        return True  # Total defect rate / Total OEE / 總不良率
    if re.search(r"(?:未含|不含).+(?:總計|合計|小計)$", label) or \
            re.match(r"(?i)total\s+(?:excluding|excl\.?|before)\b",
                     label):
        return True
    stripped = re.sub(r"\.$", "", label.strip())
    if len(stripped) >= 2 and stripped[0] in "【[（(" \
            and stripped[-1] in "】]）)":
        stripped = stripped[1:-1].strip()
    return bool(TOTAL_LABEL.match(stripped))


_STAT_LABEL_RE = re.compile(
    r"(?i)(?:mode|眾數|众数|stdev|std\s*dev|"
    r"standard\s+deviation|標準差|标准差|variance|"
    r"變異數|变异数|p\d{1,3}|q[123]|iqr|range|全距)")


def is_stat_label(text) -> bool:
    """Statistic summary labels (Q1/P90/Mode/STDEV/...).

    These are ROW-direction summaries (a P90 row under the
    data). As a COLUMN header they name a per-row metric
    column (Q1..Q4 quarters, P50/P90/P99 percentiles), never
    the sum of the cells to their left, so column-direction
    total checks must exclude them."""
    if not isinstance(text, str):
        return False
    label = normalize_label(text)
    label = re.sub(r"[*†‡¹²³]+$", "", label).strip()
    if len(label) >= 2 and label[0] in "【[（(" \
            and label[-1] in "】]）)":
        label = label[1:-1].strip()
    return bool(_STAT_LABEL_RE.fullmatch(label))


def _header_like_rows(by_row, decimal_comma=False) -> set:
    """Rows that are table headers carrying a total/stat
    label (item,2023,2024,Total / item,Q1,Q2,Q3,Q4).

    Such a row is not itself a total row: the year/quarter
    headings are not totals of the numbers below them.
    A genuine total row (INV-3,Total,999 / Total,15,25)
    carries a non-year number and stays a total row."""
    rows = sorted(by_row)
    out = set()
    for idx, row in enumerate(rows):
        cells = by_row[row]
        if any(c.formula for c in cells):
            continue
        texts = [c for c in cells
                 if isinstance(c.value, str)
                 and parse_number(c.value, decimal_comma)
                 is None]
        if not any(is_total_label(c.value) for c in texts):
            continue
        numbers = [c for c in cells if c.number is not None]
        years = [c for c in numbers
                 if c.number == int(c.number)
                 and 1900 <= c.number <= 2099]
        if len(numbers) != len(years):
            continue  # a real amount: total row, not header
        if len(texts) < 2 and len(years) < 2:
            continue
        header_cols = {c.col for c in texts} | \
            {c.col for c in years}
        # Data below a heading (allowing one all-text second
        # header line, e.g. a units row).
        for nxt in rows[idx + 1:idx + 3]:
            below = by_row[nxt]
            if any(c.number is not None
                   and c.col in header_cols for c in below):
                out.add(row)
                break
            if any(c.number is not None for c in below):
                break
    return out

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
    _number: object = field(default=None, repr=False,
                            compare=False)

    @property
    def ref(self) -> str:
        return coord(self.row, self.col)

    @property
    def number(self) -> float | None:
        # Parsed once: checks read .number millions of times
        # on large sheets and value never changes after load.
        if self._number is None:
            self._number = (parse_number(
                self.value, self.decimal_comma),)
        return self._number[0]


class _IntervalSet:
    """Membership set stored as merged intervals: 6000
    <col min=1 max=16384> elements must not expand to
    98M set adds (a 2KB xlsx blowing the time budget)."""

    def __init__(self):
        self._segs = []  # sorted disjoint [lo, hi]
        self._pending = []

    def add_range(self, lo, hi):
        if lo <= hi:
            self._pending.append((lo, hi))

    def add(self, n):
        self.add_range(n, n)

    def _flush(self):
        if not self._pending:
            return
        merged = []
        for lo, hi in sorted(self._segs + self._pending):
            if merged and lo <= merged[-1][1] + 1:
                if hi > merged[-1][1]:
                    merged[-1] = (merged[-1][0], hi)
            else:
                merged.append((lo, hi))
        self._segs = merged
        self._pending = []

    def __contains__(self, n):
        self._flush()
        import bisect
        i = bisect.bisect_right(
            self._segs, (n, float("inf"))) - 1
        return i >= 0 and self._segs[i][0] <= n <= \
            self._segs[i][1]

    def __bool__(self):
        return bool(self._segs or self._pending)


@dataclass
class Sheet:
    name: str
    cells: dict[tuple[int, int], Cell] = field(default_factory=dict)
    hidden_rows: set[int] = field(default_factory=set)
    hidden_cols: object = field(default_factory=_IntervalSet)
    all_text: bool = False  # CSV: every cell is text by construction
    decimal_comma: bool = False
    hidden: bool = False  # worksheet state hidden/veryHidden
    defined_names: dict = field(default_factory=dict)
    tables: dict = field(default_factory=dict)
    table_specs: list = field(default_factory=list)
    unread_parts: list = field(default_factory=list)
    has_active_filter: bool = False
    filtered_rows: set[int] = field(default_factory=set)
    ragged_rows: list = field(default_factory=list)
    full_calc_on_load: bool = False
    workbook_sheets: set = field(default_factory=set)
    all_sheets: dict = field(default_factory=dict)
    qualified_names: dict = field(default_factory=dict)
    qualified_targets: dict = field(default_factory=dict)
    global_names: dict = field(default_factory=dict)
    cf_dv_formulas: list = field(default_factory=list)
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
                "sheet": _sanitize_terminal(self.sheet),
                "cell": self.cell,
                "message": _sanitize_terminal(self.message)}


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
MAX_FIELD_CHARS = 4 * 1024 * 1024  # single CSV field cap;
# over-cap is exit 2, never an OOM (128x Excel's 32767
# cell-text limit, so legal long notes still parse)
TIME_BUDGET_SECONDS = 55

_DEADLINE = None


class _BudgetExceeded(ValueError):
    """Time budget exceeded. A ValueError for callers, but
    per-formula error handling re-raises it so checking
    cannot continue past the budget."""


def _check_deadline():
    """55s budget for load + check; over-budget exits 2,
    never a partial clean."""
    if _DEADLINE is not None and time.monotonic() > _DEADLINE:
        raise _BudgetExceeded(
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
        if b"\xff" in raw:
            # 0xFF is invalid in UTF-8 and in every legacy
            # candidate below (Big5/GB18030/Shift_JIS/EUC-KR
            # trail bytes never reach it): a damaged file,
            # not a latin-1 reading that checks clean.
            raise ValueError(
                "file contains invalid byte 0xFF; it is "
                "corrupt or not a text CSV")
        pass
    # Legacy East-Asian Excel writes Big5/CP950 (zh-TW), GB18030
    # (zh-CN), Shift_JIS (ja) or EUC-KR (ko). Decoding GB18030
    # bytes as CP950 "succeeds" into mojibake with no recognisable
    # total label -- a false clean. Score every candidate that
    # decodes and keep the most plausible reading.
    _label_re = re.compile("|".join(map(re.escape, (
        "總計", "合計", "小計", "总计", "合计", "小计",
        "합계", "총계", "소계", "Total", "total",
        "Итого", "Всего", "Сумма", "Σύνολο", "รวม",
        "סך הכל", "المجموع", "Razem", "razem", "Toplam",
        "Összesen", "Celkem", "Spolu", "Ukupno",
        "Общо", "Разом", "Suma", "Summa"))))

    def score(text: str) -> float:
        # Labels are scanned over the FULL text (one C-speed
        # pass): sampling only the head let a GB18030 total
        # label after >200k ASCII filler decode as cp950
        # mojibake and check clean. Per-character statistics
        # use a head/middle/tail sample instead.
        labels = sum(1 for _ in _label_re.finditer(text))
        n = len(text)
        if n > 200_000:
            text = (text[:70_000]
                    + text[n // 2 - 30_000:n // 2 + 30_000]
                    + text[-70_000:])
        cjk = sum(1 for ch in text if "\u2e80" <= ch <= "\ud7ff"
                  or "\uf900" <= ch <= "\ufaff")
        kana_hangul = sum(1 for ch in text
                          if "\u3040" <= ch <= "\u30ff"
                          or "\uac00" <= ch <= "\ud7a3")
        bad = sum(1 for ch in text if ch in "�\ufffd"
                  or unicodedata.category(ch) in ("Co", "Cn"))
        mojibake = sum(text.count(w) for w in ("Ã", "Â", "â€", "æ", "ç"))
        script = sum(1 for ch in text if
                     "\u0400" <= ch <= "\u04ff"
                     or "\u0370" <= ch <= "\u03ff"
                     or "\u0590" <= ch <= "\u05ff"
                     or "\u0600" <= ch <= "\u06ff"
                     or "\u0e00" <= ch <= "\u0e7f")
        currency = sum(text.count(w)
                       for w in ("€", "£", "¥"))
        # Script characters alone are weak evidence (a
        # cp1252 euro sign decodes as Cyrillic under
        # cp1251); they count only with a label match.
        return labels * 100 + cjk + kana_hangul * 2 \
            + (script if labels else 0) + currency * 5 \
            - bad * 50 - mojibake * 5

    best = None
    for encoding in ("cp950", "gb18030", "shift_jis", "euc_kr",
                     "cp1252", "cp1250", "cp1251", "cp1253",
                     "cp1254", "cp1255", "cp1256", "cp1257",
                     "cp1258", "cp874", "cp866"):
        _check_deadline()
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
            import itertools as _it
            rows = list(_it.islice(csv.reader(
                io.StringIO(text[:4_000_000], newline=""),
                delimiter=delim), 10000))
        except csv.Error:
            continue
        widths = [len(row) for row in rows
                  if any(field.strip() for field in row)]
        # Title rows are one field under every delimiter;
        # they must not outvote the data rows below them.
        multi = [w for w in widths if w >= 2]
        if not multi:
            continue
        mode = max(set(multi), key=multi.count)
        hits = multi.count(mode)
        if hits < max(1, len(multi) // 2):
            continue
        # Content evidence breaks width ties: a European
        # semicolon file with decimal commas ties the comma
        # parse on shape, but only the semicolon parse
        # yields a Total label field and decimal-comma
        # numbers.
        evidence = 0
        for row in rows:
            for field in row:
                f = field.strip()
                if is_total_label(f):
                    evidence += 10
                if re.fullmatch(
                        r"-?\d{1,3}(?:\.\d{3})*,\d{1,2}",
                        f) or re.fullmatch(r"-?\d+,\d{1,2}",
                                           f):
                    evidence += 3
                elif parse_number(f) is not None:
                    evidence += 1
        key = (hits, mode, evidence, -priority)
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
    del raw_bytes  # one full copy less at peak
    # Field cap before delimiter sniffing too (see below):
    # a >128 KiB field must not make sniffing fail and
    # silently default to comma on a semicolon file.
    _prev_field_limit = csv.field_size_limit(MAX_FIELD_CHARS)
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
    # Evidence-based: a semicolon file with dot decimals
    # (5.5) and no decimal-comma numbers is a programmatic
    # export, not European Excel; 1.200 stays 1.2 there.
    _comma_dec = re.search(r"\d,\d{1,2}(?!\d)", text)
    _dot_dec = re.search(r"\d\.\d{1,2}(?!\d)", text)
    decimal_comma = (
        delimiter in (";", "\t", "|")
        and bool(_comma_dec or delimiter == ";")
        and not (_dot_dec and not _comma_dec))
    sheet = Sheet(path.stem, all_text=True,
                  decimal_comma=bool(decimal_comma))
    # A cell holding a JSON blob or long note easily exceeds the csv
    # module's 128 KiB default field limit; that is a legal file,
    # not a reason to refuse the whole check. But an uncapped
    # field amplifies memory ~12x (a 128 MiB field peaked at
    # 1.5 GiB RSS): cap one field at MAX_FIELD_CHARS and refuse
    # over-cap input with exit 2 instead of OOM. The cap is set
    # before delimiter sniffing too, so a >128 KiB field cannot
    # make sniffing fail and silently default to comma.
    # StringIO, not splitlines: a quoted field may contain
    # newlines or Unicode line separators that must survive.
    def _parse_rows(escape):
        kwargs = {"escapechar": "\\"} if escape else {}
        rows, fields = [], 0
        try:
            return _parse_rows_inner(escape, kwargs, rows, fields)
        except csv.Error as exc:
            if "field larger than field limit" in str(exc):
                # ValueError, not csv.Error: the dialect loop
                # must not retry the huge field escaped.
                raise ValueError(
                    f"single CSV field over "
                    f"{MAX_FIELD_CHARS // (1024 * 1024)} MiB; "
                    "over the resource cap") from None
            raise

    def _parse_rows_inner(escape, kwargs, rows, fields):
        for row in csv.reader(
                io.StringIO(text, newline=""),
                delimiter=delimiter, strict=True, **kwargs):
            fields += max(len(row), 1)
            if fields > MAX_CELLS or len(rows) > 1048576:
                raise ValueError(
                    f"more than {MAX_CELLS} fields "
                    "(including empty rows); over the "
                    "resource cap")
            if len(rows) % 4096 == 0:
                _check_deadline()
            rows.append(row)
        return rows
    # Backslash-escaped quotes and empty fields ("") coexist
    # in real exports; a substring heuristic cannot tell
    # which dialect parses. Try the escape dialect first
    # when \" appears, fall back to plain, and vice versa.
    _dialects = [True, False] if '\\"' in text else [False]
    rows = None
    _parse_error = None
    for _escape in _dialects:
        try:
            rows = _parse_rows(_escape)
            break
        except csv.Error as exc:
            _parse_error = exc
        except BaseException:
            csv.field_size_limit(_prev_field_limit)
            raise
    csv.field_size_limit(_prev_field_limit)
    if rows is None:
        raise _parse_error
    widths = []
    _total_fields = 0
    for r, row in enumerate(rows, start=1):
        if r > 1048576 or len(row) > 16384:
            raise ValueError(
                "CSV exceeds Excel grid limits "
                "(1,048,576 rows / 16,384 columns); "
                "refusing to check beyond the grid")
        if r % 4096 == 0:
            _check_deadline()
        _total_fields += max(len(row), 1)
        if _total_fields > MAX_CELLS:
            raise ValueError(
                f"more than {MAX_CELLS} fields (including "
                "empty rows); over the resource cap")
        if len(row) > MAX_CELLS or \
                len(sheet.cells) + len(row) > MAX_CELLS:
            raise ValueError(
                f"more than {MAX_CELLS} cells; over the resource cap")
        if row and re.match(r"#(?:\s|$)", row[0].lstrip()):
            widths.append((r, 0, False, False))
            continue
        widths.append((r, len(row),
                       any((len(f) <= 64 and parse_number(
                               f, sheet.decimal_comma) is not None)
                           or f.startswith("=")
                           for f in row),
                       bool(row) and row[-1] == ""))
        for c, raw in enumerate(row, start=1):
            if raw == "":
                continue
            stripped = raw.lstrip(" \t")
            if stripped.startswith("="):
                # Bounded store: >MAX_FORMULA_CHARS still trips
                # the unresolved-reference path downstream.
                sheet.add(Cell(r, c, formula=stripped[
                    1:MAX_FORMULA_CHARS + 2]))
            elif re.match(r"\+[A-Za-z$]", stripped) or \
                    re.match(r"@[A-Za-z][A-Za-z0-9_.]*\s*\(",
                             stripped) or \
                    re.match(r"@\$?[A-Za-z]{1,3}\$?\d+\b",
                             stripped):
                # Legacy Lotus/Excel formula spellings +A1, @SUM.
                sheet.add(Cell(r, c, formula=stripped[
                                   1:MAX_FORMULA_CHARS + 2],
                               legacy_prefix=True))
            else:
                if len(raw) > 32767:
                    # Excel's own cell text limit; classify
                    # on a bounded prefix (a long note is
                    # legal, not a finding).
                    raw = raw[:32767]
                sheet.add(Cell(
                    r, c, value=raw, is_text=True,
                    is_error=raw.strip().upper()
                    in ERROR_TOKENS,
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
    # Streaming parse with element/depth caps: a small zip
    # can expand to tens of millions of junk elements, and
    # caps checked after a full tree build are too late.
    _count = _depth = 0
    _it = ElementTree.iterparse(
        io.BytesIO(raw), events=("start", "end"))
    try:
        for _event, _elem in _it:
            if _event == "start":
                _count += 1
                _depth += 1
                if _count > 8_000_000 or _depth > 512:
                    raise ValueError(
                        "workbook XML exceeds the element/"
                        "depth resource cap; refusing to "
                        "parse it")
                if _count % 65536 == 0:
                    _check_deadline()
            else:
                _depth -= 1
    except ElementTree.ParseError:
        raise
    root = _it.root
    # mc:AlternateContent Fallback is legacy markup for
    # readers that cannot process the Choice; Excel reads
    # the Choice. Scanning the Fallback subtree reports
    # faults (a legacy #REF! CF rule) that are not in the
    # workbook as Excel sees it.
    for parent in root.iter():
        for child in list(parent):
            if _local(child.tag) == "Fallback":
                parent.remove(child)
    return root


def _local(tag: str) -> str:
    return tag.rsplit("}", 1)[-1]


def _children(elem, name: str):
    return [e for e in elem if _local(e.tag) == name]


def _find(elem, name: str):
    for e in elem.iter():
        if _local(e.tag) == name:
            return e
    return None



def _call_arg_spans(scan, open_at):
    depth, end = 0, None
    for i in range(open_at, len(scan)):
        if scan[i] == "(":
            depth += 1
        elif scan[i] == ")":
            depth -= 1
            if depth == 0:
                end = i
                break
    if end is None:
        return None, None
    spans, depth, start = [], 0, open_at + 1
    for i in range(open_at + 1, end):
        ch = scan[i]
        if ch in "([{":
            depth += 1
        elif ch in ")]}":
            depth -= 1
        elif ch in ",;" and depth == 0:
            spans.append((start, i))
            start = i + 1
    spans.append((start, end))
    return spans, end


def _fault_scan(scrubbed):
    """Blank spans that cannot fault live: IS* guards, the
    guarded first argument of IFERROR, #N/A inside IFNA's
    first argument, error literals in lazy branch values
    (IF/IFS/SWITCH/IFERROR/IFNA fallback), and whole dead
    branches of literal IF/IFS/SWITCH. #REF! stays live."""
    scan = list(scrubbed)

    def blank(a, b):
        for i in range(max(0, a), min(len(scan), b)):
            if scan[i] != "\n":
                scan[i] = " "

    def blank_errors(a, b, only=None):
        seg = "".join(scan[a:b])
        for m in _ERROR_TOKEN_RE.finditer(seg):
            if only and m.group(0).upper() not in only:
                continue
            if m.group(0).upper() == "#REF!":
                continue
            blank(a + m.start(), a + m.end())

    text = scrubbed
    for match in list(re.finditer(
            r"\b(?:ISERROR|ISERR|ISNA|ISNUMBER|ISTEXT|ISBLANK|"
            r"ISLOGICAL|ISREF|ISNONTEXT|ISFORMULA|ERROR\.TYPE|"
            r"TYPE)\s*\(", text, re.IGNORECASE)):
        spans, end = _call_arg_spans(text, match.end() - 1)
        if end is not None:
            blank(match.start(), end + 1)
    for match in list(re.finditer(
            r"\b(IFERROR|IFNA|IF|IFS|SWITCH)\s*\(",
            text, re.IGNORECASE)):
        fn = match.group(1).upper()
        spans, end = _call_arg_spans(text, match.end() - 1)
        if not spans:
            continue
        args = [text[a:b].strip().upper() for a, b in spans]
        if fn == "IFERROR":
            blank(*spans[0])
            if len(spans) > 1:
                blank_errors(*spans[1])
        elif fn == "IFNA":
            blank_errors(*spans[0], only={"#N/A"})
            # NA() inside IFNA arg1 is the guarded case
            seg = "".join(scan[spans[0][0]:spans[0][1]])
            for m in re.finditer(r"\bNA\s*\(\s*\)", seg,
                                 re.IGNORECASE):
                blank(spans[0][0] + m.start(),
                      spans[0][0] + m.end())
            if len(spans) > 1:
                blank_errors(*spans[1])
        elif fn == "IF":
            cond = args[0]
            lit = cond in ("TRUE", "FALSE") or bool(
                re.fullmatch(r"[+-]?\d+(?:\.\d*)?", cond))
            if lit and len(spans) > 1:
                truthy = cond == "TRUE" or (
                    cond != "FALSE" and float(cond) != 0)
                dead = 2 if truthy else 1
                if dead < len(spans):
                    blank(*spans[dead])
                live = 1 if truthy else 2
                if live < len(spans):
                    blank_errors(*spans[live])
            else:
                for sp in spans[1:]:
                    blank_errors(*sp)
        elif fn == "IFS":
            dead_from = None
            for i in range(0, len(spans) - 1, 2):
                if dead_from is not None:
                    blank(*spans[i]); blank(*spans[i + 1])
                elif args[i] == "TRUE":
                    blank_errors(*spans[i + 1])
                    dead_from = i + 2
                elif args[i] == "FALSE":
                    blank(*spans[i + 1])
                else:
                    blank_errors(*spans[i + 1])
            if len(spans) % 2 and dead_from is not None:
                blank(*spans[-1])
        elif fn == "SWITCH":
            expr = args[0]
            lit_expr = bool(re.fullmatch(
                r"[+-]?\d+(?:\.\d*)?|TRUE|FALSE", expr))
            matched = False
            i = 1
            while i + 1 < len(spans):
                if matched:
                    blank(*spans[i]); blank(*spans[i + 1])
                elif lit_expr and args[i] == expr:
                    blank_errors(*spans[i + 1])
                    matched = True
                elif lit_expr and re.fullmatch(
                        r"[+-]?\d+(?:\.\d*)?|TRUE|FALSE",
                        args[i]):
                    blank(*spans[i + 1])
                else:
                    blank_errors(*spans[i + 1])
                i += 2
            if i < len(spans):
                if matched:
                    blank(*spans[i])
                else:
                    blank_errors(*spans[i])
    return "".join(scan)


def _unguarded_fault(scrubbed):
    """True when a CF/DV formula has a live unguarded error
    literal or literal division by zero."""
    scan = _fault_scan(scrubbed)
    if any(tok in scan.upper() for tok in ERROR_TOKENS):
        return True
    scan = _ERROR_TOKEN_RE.sub(" ", scan)
    return bool(re.search(
        r"/\s*0(?:\.0+)?(?![\d.])", scan))


def _scrub_strings(formula: str) -> str:
    """Blank out "..." string literals (with "" escapes).

    Text a formula merely displays -- ="see #REF! /0" -- is not a
    broken reference or a division, and SUM(...) inside a string
    must not be re-evaluated against the cached value.
    """
    return re.sub(r'"(?:[^"]|"")*"', '""', formula)


_REF_TOKEN = re.compile(
    r"(?<![A-Za-z0-9_!.\'])"
    # Trim-reference operators (A1.:.B10, A.:B, 1:.2) are
    # range operators, not entity fields or decimals.
    r"(?:\$?([A-Z]{1,3})\$?(\d+)"
    r"(?:\.?\:\.?\$?([A-Z]{1,3})\$?(\d+))?"
    r"|\$?([A-Z]{1,3})\.?\:\.?\$?([A-Z]{1,3})"
    r"|\$?(\d+)\.?\:\.?\$?(\d+))(?![A-Za-z0-9_(])",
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
        if re.fullmatch(r"\$?\d+\.?\:\.?\$?\d+", text):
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
            # Park each shifted qualified ref behind a placeholder
            # first: running the unqualified pass over it again
            # would shift its endpoint a second time
            # (Data!A1:A2 -> Data!B2:C4 instead of Data!B2:B3).
            parked = []
            def _park(m):
                parked.append(m.group(1) + shift(
                    _REF_TOKEN.match(m.group(2))))
                return f"\x00{len(parked) - 1}\x00"
            part = re.sub(
                r"((?:'(?:[^']|'')+'|[^\s!(),;+\-*/^&=<>%]+)!)"
                r"(\$?[A-Za-z]{1,3}\$?\d+"
                r"(?:\.?\:\.?\$?[A-Za-z]{1,3}\$?\d+)?)",
                _park, part)
            part = _REF_TOKEN.sub(shift, part)
            scrubbed_parts[i] = re.sub(
                r"\x00(\d+)\x00",
                lambda m: parked[int(m.group(1))], part)
    return "".join(scrubbed_parts)




def _filter_has_criteria(auto_filter) -> bool:
    """True when a filterColumn carries actual criteria
    (filters with filter/dateGroupItem children, top10,
    customFilters, dynamicFilter, colorFilter, iconFilter,
    extLst). An empty <filters/> excludes nothing."""
    for col in auto_filter:
        if _local(col.tag) != "filterColumn":
            continue
        for child in col:
            tag = _local(child.tag)
            if tag in ("top10", "customFilters",
                       "dynamicFilter", "colorFilter",
                       "iconFilter", "extLst"):
                return True
            if tag == "filters" and any(
                    _local(g.tag) in ("filter", "dateGroupItem")
                    for g in child):
                return True
    return False


def _sheet_tables(zf, names, sheet_part):
    """Excel tables on one sheet: name -> (bounds, [column names],
    totals_row_count). Structured references like Table1[Amount]
    in aggregates resolve through this instead of checking clean
    because the argument was not a plain range."""
    tables = {}
    specs = []
    has_filter = False
    table_unread = []
    rels_part = (sheet_part.rsplit("/", 1)[0] + "/_rels/"
                 + sheet_part.rsplit("/", 1)[1] + ".rels")
    targets = []
    if rels_part in names:
        rel_root = _xml_fromstring(_zip_read(zf, rels_part))
        for rel in rel_root:
            target = rel.get("Target", "")
            if rel.get("TargetMode") == "External":
                continue
            if not (rel.get("Type", "").endswith("/table")
                    or "tables/" in target
                    and "://" not in target):
                continue
            import posixpath as _pp
            base = sheet_part.rsplit("/", 1)[0]
            part = _pp.normpath(
                target.lstrip("/") if target.startswith("/")
                else _pp.join(base, target))
            if part.startswith("../"):
                continue
            targets.append(part)
    for part in targets:
        if part not in names:
            raise ValueError(
                f"table part {part} is referenced but missing "
                "from the file; the workbook is corrupt")
        root = _xml_fromstring(_zip_read(zf, part))
        if any(_local(e.tag) == "extLst"
               for e in root.iter()):
            table_unread.append("table extension (extLst)")
        # A table's own autoFilter hides rows exactly like a
        # worksheet autoFilter; SUBTOTAL excludes them.
        for elem in root.iter():
            if _local(elem.tag) == "autoFilter" and \
                    _filter_has_criteria(elem):
                has_filter = True
        ref = root.get("ref", "")
        m = _REF_TOKEN.fullmatch(ref)
        if not m:
            raise ValueError(
                f"table part {part} has an unreadable ref "
                f"{ref!r}; the workbook is corrupt")
        columns = []
        col_specs = []
        cols_elem = _find(root, "tableColumns")
        _col_ids = []
        if cols_elem is not None:
            _col_elems = _children(cols_elem, "tableColumn")
            columns = [c.get("name", "") for c in _col_elems]
            _col_ids = [c.get("id") for c in _col_elems]
            # totalsRowFunction/Label and the calculated-column
            # and totals-row formulas are part of what the table
            # claims: a totals cell that disagrees with its
            # declared function, or a data cell that overrides
            # its calculated column, must not check clean just
            # because the metadata was never read.
            for c in _col_elems:
                _fn = c.get("totalsRowFunction") or "none"
                if _fn not in ("none", "sum", "min", "max",
                               "average", "count", "countNums",
                               "stdDev", "var", "custom"):
                    raise ValueError(
                        f"table part {part} column "
                        f"{c.get('name', '')!r} has unknown "
                        f"totalsRowFunction {_fn!r}; the "
                        "workbook is corrupt")
                def _child_text(elem, name):
                    for kid in _children(elem, name):
                        return (kid.text or "").strip() or None
                    return None
                col_specs.append((
                    _fn, c.get("totalsRowLabel"),
                    _child_text(c, "calculatedColumnFormula"),
                    _child_text(c, "totalsRowFormula")))
            _declared = cols_elem.get("count")
            if _declared is not None and (
                    not _declared.isdigit()
                    or int(_declared) != len(columns)):
                raise ValueError(
                    f"table part {part} declares "
                    f"{_declared!r} columns but lists "
                    f"{len(columns)}; the workbook is corrupt")
        _bounds = _ref_bounds(m)
        _width = _bounds[3] - _bounds[2] + 1
        _height = _bounds[1] - _bounds[0] + 1
        if columns and len(columns) != _width:
            raise ValueError(
                f"table part {part} lists {len(columns)} "
                f"columns for a {_width}-column ref; "
                "the workbook is corrupt")
        if any(not c.strip() for c in columns) or len(
                {c.casefold() for c in columns}) != len(columns):
            raise ValueError(
                f"table part {part} has empty or duplicate "
                "column names; the workbook is corrupt")
        if len(set(_col_ids)) != len(_col_ids):
            raise ValueError(
                f"table part {part} has duplicate "
                "tableColumn ids; the workbook is corrupt")
        # headerRowCount=0: the first row is data, not a
        # header; assuming 1 drops it from Table1[Amount]
        # (false alarm on the correct sum, clean on the
        # short one). Honour the count as written.
        try:
            # "" is corrupt, not 0: `or 0` would silently
            # turn an unreadable count into headerless.
            _headers = int(root.get("headerRowCount")) \
                if root.get("headerRowCount") is not None else 1
            _totals = int(root.get("totalsRowCount")) \
                if root.get("totalsRowCount") is not None else 0
        except ValueError:
            raise ValueError(
                f"table part {part} has an unreadable "
                "header/totals row count; the workbook "
                "is corrupt")
        if _headers < 0 or _totals < 0 \
                or _headers + _totals > _height:
            raise ValueError(
                f"table part {part} has header/totals row "
                "counts that do not fit its ref; "
                "the workbook is corrupt")
        _entry = (_bounds, columns, _totals, _headers)
        for _existing in set(tables.values()):
            _eb = _existing[0]
            if _existing != _entry and not (
                    _bounds[1] < _eb[0] or _eb[1] < _bounds[0]
                    or _bounds[3] < _eb[2]
                    or _eb[3] < _bounds[2]):
                raise ValueError(
                    f"table part {part} overlaps another "
                    "table on the sheet; the workbook "
                    "is corrupt")
        for key in {root.get("name"), root.get("displayName")}:
            if key:
                if key.casefold() in tables and \
                        tables[key.casefold()] != _entry:
                    raise ValueError(
                        f"duplicate table name {key!r}; "
                        "the workbook is corrupt")
                tables[key.casefold()] = _entry
        specs.append((_bounds, columns, _totals, _headers,
                      col_specs,
                      root.get("displayName")
                      or root.get("name") or "table"))
    return tables, has_filter, specs, table_unread


_EXCEL_FUNCTIONS = {
    "ABS", "ACOS", "LAMBDA", "LET", "ACOSH", "ADDRESS", "AGGREGATE", "AND",
    "AREAS", "ASIN", "ASINH", "ATAN", "ATAN2", "ATANH",
    "AVERAGE", "AVERAGEA", "AVERAGEIF", "AVERAGEIFS", "BASE",
    "CEILING", "CEILING.MATH", "CELL", "CHAR", "CHOOSE",
    "CLEAN", "CODE", "COLUMN", "COLUMNS", "CONCAT",
    "CONCATENATE", "COS", "COSH", "COUNT", "COUNTA",
    "COUNTBLANK", "COUNTIF", "COUNTIFS", "DATE", "DATEDIF",
    "DATEVALUE", "DAY", "DAYS", "DECIMAL", "DEGREES",
    "EDATE", "EOMONTH", "EXACT", "EXP", "FIND", "FIXED",
    "FLOOR", "FLOOR.MATH", "FORMULATEXT", "HLOOKUP", "HOUR",
    "HYPERLINK", "IF", "IFERROR", "IFNA", "IFS", "INDEX",
    "INDIRECT", "INFO", "INT", "IRR", "ISBLANK", "ISERROR",
    "ISERR", "ISEVEN", "ISFORMULA", "ISLOGICAL", "ISNA",
    "ISNONTEXT", "ISNUMBER", "ISODD", "ISREF", "ISTEXT",
    "LAMBDA", "LARGE", "LEFT", "LEN", "LET", "LN", "LOG",
    "LOG10", "LOOKUP", "LOWER", "MATCH", "MAX", "MAXA",
    "MAXIFS", "MEDIAN", "MID", "MIN", "MINA", "MINIFS",
    "MINUTE", "MOD", "MONTH", "MROUND", "TRIMRANGE", "PIVOTBY", "GROUPBY", "MUNIT", "MDETERM", "MINVERSE", "MMULT", "N", "NA", "NETWORKDAYS",
    "NETWORKDAYS.INTL", "NOT", "NOW", "NPV", "OFFSET", "OR",
    "PERCENTILE", "PERCENTILE.EXC", "PERCENTILE.INC", "PI",
    "PMT", "POWER", "PRODUCT", "PROPER", "QUOTIENT", "RADIANS",
    "PV", "FV", "NPER", "IPMT", "PPMT", "XNPV", "MIRR",
    "CUMIPMT", "CUMPRINC", "ISPMT",
    "RAND", "RANDBETWEEN", "RANDARRAY", "RATE", "REPLACE",
    "REPT", "RIGHT", "ROUND", "ROUNDDOWN", "ROUNDUP", "ROW",
    "ROWS", "SEARCH", "SECOND", "SEQUENCE", "SIGN", "SIN",
    "SINH", "SMALL", "SORT", "SQRT", "STDEV", "STDEVA",
    "STDEV.P", "STDEV.S", "SUBSTITUTE", "SUBTOTAL", "SUM",
    "SUMIF", "SUMIFS", "SUMPRODUCT", "SWITCH", "T", "TAN",
    "TANH", "TEXT", "TEXTJOIN", "TIME", "TIMEVALUE", "TODAY",
    "TRANSPOSE", "TRIM", "TRUE", "FALSE", "TRUNC", "TYPE",
    "UNIQUE", "UPPER", "VALUE", "VLOOKUP", "WEEKDAY",
    "WEEKNUM", "WORKDAY", "WORKDAY.INTL", "XIRR", "XLOOKUP",
    "XMATCH", "YEAR", "YEARFRAC",
    # Dynamic-array / lambda / modern family: a defined name
    # pointing at LAMBDA/FILTER is legal, not workbook rot.
    "FILTER", "MAP", "REDUCE", "SCAN", "BYROW", "BYCOL",
    "MAKEARRAY", "ISOMITTED", "TEXTSPLIT", "TEXTBEFORE",
    "TEXTAFTER", "VSTACK", "HSTACK", "TOROW", "TOCOL",
    "WRAPROWS", "WRAPCOLS", "TAKE", "DROP", "EXPAND",
    "CHOOSEROWS", "CHOOSECOLS", "SORTBY", "LET", "LAMBDA",
    "SUMSQ", "SUMX2MY2", "SUMX2PY2", "SUMXMY2", "IMAGE",
    "FIELDVALUE", "PERCENTOF", "COPILOT", "TRANSLATE",
    "DETECTLANGUAGE", "STOCKHISTORY",
    "EVEN", "ODD", "GCD", "LCM", "FACT", "FACTDOUBLE",
    "COMBIN", "COMBINA", "PERMUT", "PERMUTATIONA",
    "MULTINOMIAL", "SQRTPI", "SERIESSUM",
    "CEILING.PRECISE", "FLOOR.PRECISE", "ISO.CEILING",
    "RTD", "CALL", "EVALUATE", "AGGREGATE", "CHOOSE",
    "LARGE", "SMALL", "ADDRESS", "TRUE", "FALSE",
    "DSUM", "DAVERAGE", "DCOUNT", "DCOUNTA", "DMAX", "DMIN",
    "DPRODUCT", "DSTDEV", "DSTDEVP", "DVAR", "DVARP", "DGET",
    "GETPIVOTDATA", "SHEET", "SHEETS",
    "MODE", "MODE.SNGL", "MODE.MULT", "VAR", "VAR.S", "VAR.P",
    "STDEVP", "VARP", "STDEVA",
    "VARA", "VARPA", "STDEVPA", "QUARTILE", "QUARTILE.INC",
    "QUARTILE.EXC", "RANK", "RANK.EQ", "RANK.AVG",
    "PERCENTRANK", "PERCENTRANK.INC", "PERCENTRANK.EXC",
    "TRIMMEAN", "GEOMEAN", "HARMEAN", "CORREL", "COVARIANCE.P",
    "COVARIANCE.S", "FREQUENCY", "FORECAST", "FORECAST.LINEAR",
    "LINEST", "LOGEST", "TREND", "GROWTH", "SLOPE", "INTERCEPT",
    "RSQ", "STEYX", "PEARSON", "AVEDEV", "DEVSQ", "SKEW",
    "SKEW.P", "KURT", "NORM.DIST", "NORM.INV", "NORM.S.DIST",
    "NORM.S.INV", "NORMSDIST", "NORMSINV", "NORMDIST",
    "NORMINV", "BINOM.DIST", "BINOM.INV", "POISSON.DIST",
    "EXPON.DIST", "GAMMA.DIST", "GAMMA.INV", "BETA.DIST",
    "BETA.INV", "CHISQ.DIST", "CHISQ.INV", "T.DIST", "T.INV",
    "F.DIST", "F.INV", "HYPGEOM.DIST", "LOGNORM.DIST",
    "LOGNORM.INV", "NEGBINOM.DIST", "WEIBULL.DIST",
    "CONFIDENCE.NORM", "CONFIDENCE.T", "Z.TEST", "T.TEST",
    "CHISQ.TEST", "F.TEST", "PROB", "PERMUTATIONA",
    "ERROR.TYPE", "ISREF", "XOR",
    "ACCRINT", "ACCRINTM", "PRICE", "YIELD", "DURATION",
    "MDURATION", "COUPNCD", "COUPPCD", "COUPDAYBS",
    "COUPDAYS", "COUPDAYSNC", "COUPNUM", "DISC", "INTRATE",
    "RECEIVED", "TBILLPRICE", "TBILLEQ", "TBILLYIELD",
    "DOLLARDE", "DOLLARFR", "EFFECT", "NOMINAL", "ODDFPRICE",
    "ODDFYIELD", "ODDLPRICE", "ODDLYIELD", "PRICEDISC",
    "PRICEMAT", "YIELDDISC", "YIELDMAT", "FVSCHEDULE",
    "PDURATION", "RRI", "WEBSERVICE",
    "CONVERT", "BITAND", "BITOR", "BITXOR", "BITLSHIFT",
    "BITRSHIFT", "ERF", "ERF.PRECISE", "ERFC", "ERFC.PRECISE",
    "BESSELI", "BESSELJ", "BESSELK", "BESSELY", "COMPLEX",
    "IMABS", "IMAGINARY", "IMARGUMENT", "IMCONJUGATE",
    "IMCOS", "IMCOSH", "IMCOT", "IMCSC", "IMCSCH", "IMDIV",
    "IMEXP", "IMLN", "IMLOG10", "IMLOG2", "IMPOWER",
    "IMPRODUCT", "IMREAL", "IMSEC", "IMSECH", "IMSIN",
    "IMSINH", "IMSQRT", "IMSUB", "IMSUM", "IMTAN",
    "ARRAYTOTEXT", "VALUETOTEXT", "REGEXTEST",
    "REGEXEXTRACT", "REGEXREPLACE", "UNICODE", "UNICHAR",
    "NUMBERVALUE", "DOLLAR", "REPLACEB", "LEFTB", "RIGHTB",
    "MIDB", "LENB", "BAHTTEXT", "PHONETIC", "ASC", "JIS",
    "DBCS", "TEXTBEFORE", "TEXTAFTER", "FIXED",
    "DAYS360", "ISOWEEKNUM", "WORKDAY.INTL",
    "NETWORKDAYS.INTL",
    "FILTERXML", "ENCODEURL", "CUBEVALUE", "CUBEMEMBER",
    "CUBEMEMBERPROPERTY", "CUBERANKEDMEMBER",
    "CUBEKPIMEMBER", "CUBESET", "CUBESETCOUNT",
    "BIN2DEC", "BIN2HEX", "BIN2OCT", "DEC2BIN", "DEC2HEX",
    "DEC2OCT", "HEX2BIN", "HEX2DEC", "HEX2OCT", "OCT2BIN",
    "OCT2DEC", "OCT2HEX", "DELTA", "GESTEP",
}


# Functions the evaluator actually re-evaluates; the
# no-cache disclosure and README family list share this
# one set so they cannot drift apart.
_REEVALUATED_FUNCTIONS = {
    "SUM", "AVERAGE", "COUNT", "COUNTA", "MIN", "MAX",
    "PRODUCT", "SUMPRODUCT", "SUMIF", "SUMIFS",
    "COUNTIF", "COUNTIFS", "AVERAGEIF", "AVERAGEIFS",
    "MINIFS", "MAXIFS", "IF", "IFERROR", "IFNA",
    "CHOOSE", "IFS", "SWITCH", "LET", "LAMBDA",
    "VLOOKUP", "HLOOKUP", "XLOOKUP", "INDEX", "MATCH",
    "SUBTOTAL", "AGGREGATE", "AND", "OR", "NOT", "XOR",
    "ROUND", "ROUNDUP", "ROUNDDOWN", "TRUNC", "ABS",
    "INT", "SQRT", "SIGN", "POWER", "MOD", "LEN",
    "VALUE", "DATE", "TIME", "YEAR", "MONTH", "DAY",
    "WEEKDAY", "EDATE", "EOMONTH", "NETWORKDAYS",
    "DATEDIF", "WORKDAY", "CHAR", "CODE", "TEXT", "NA",
    "ISERROR", "ISERR", "ISNA", "ISBLANK", "ISNUMBER",
    "ISTEXT", "ISLOGICAL", "ISREF", "TYPE", "ERROR.TYPE",
    "ISFORMULA", "ISNONTEXT", "ISOMITTED", "T",
    "N", "TRUE", "FALSE",
    "PMT", "PV", "FV", "NPER", "IPMT", "PPMT", "NPV",
    "IRR", "XNPV", "RATE", "DAYS",
    "SIN", "COS", "TAN", "ASIN", "ACOS", "ATAN", "ATAN2",
    "SINH", "COSH", "TANH", "ASINH", "ACOSH", "ATANH",
    "PI", "RADIANS", "DEGREES", "LOG", "LN", "LOG10",
    "EXP", "FACT", "FACTDOUBLE", "COMBIN", "COMBINA",
    "PERMUT", "PERMUTATIONA", "GCD", "LCM", "EVEN",
    "ODD", "SQRTPI", "INDIRECT", "OFFSET",
    "LEFT", "RIGHT", "MID", "UPPER", "LOWER", "PROPER",
    "TRIM", "SUBSTITUTE", "REPLACE", "CONCATENATE",
    "CONCAT", "TEXTJOIN", "FIND", "SEARCH", "HOUR",
    "XMATCH", "LOOKUP", "XOR", "MROUND", "CEILING",
    "QUOTIENT", "SUMSQ", "SERIESSUM", "MULTINOMIAL",
    "FLOOR", "CEILING.MATH", "FLOOR.MATH",
    "CEILING.PRECISE", "FLOOR.PRECISE", "ISO.CEILING",
    "MINUTE", "SECOND", "WEEKNUM", "YEARFRAC",
    "ISOWEEKNUM", "DAYS360", "WORKDAY.INTL",
    "NETWORKDAYS.INTL", "DATEVALUE", "TIMEVALUE",
    "MEDIAN", "MODE", "MODE.SNGL", "STDEV", "STDEV.S",
    "STDEV.P", "VAR", "VAR.S", "VAR.P", "LARGE", "SMALL",
    "PERCENTILE", "PERCENTILE.INC", "PERCENTILE.EXC",
    "QUARTILE", "QUARTILE.INC", "QUARTILE.EXC",
    "DSUM", "DAVERAGE", "DCOUNT", "DCOUNTA", "DMAX", "DMIN",
    "DPRODUCT", "DSTDEV", "DSTDEVP", "DVAR", "DVARP", "DGET",
    "NOW", "TODAY", "RAND", "RANDBETWEEN", "RANDARRAY",
    "WEBSERVICE", "HYPERLINK", "CELL", "INFO",
}


def _bound_names(formula):
    """LET/LAMBDA bound variable names (casefolded)."""
    scrub = _scrub_strings(formula or "")
    bound = set()
    for _lm in re.finditer(
            r"\b(?:_xlfn\.)?(LET|LAMBDA)\s*\(", scrub,
            re.IGNORECASE):
        _depth, _end = 0, None
        for _i in range(_lm.end() - 1, len(scrub)):
            if scrub[_i] == "(":
                _depth += 1
            elif scrub[_i] == ")":
                _depth -= 1
                if _depth == 0:
                    _end = _i
                    break
        if _end is None:
            continue
        _args = _split_args(scrub[_lm.end():_end])
        _names = (_args[0::2][:-1] if len(_args) >= 3 else []) \
            if _lm.group(1).upper() == "LET" else _args[:-1]
        for _nm in _names:
            _nm = _nm.strip().strip("[]").removeprefix(
                "_xlpm.").strip("[]")
            if re.fullmatch(r"(?:[^\W\d_]|_)[\w.]*", _nm):
                bound.add(_nm.casefold())
                bound.add("_xlpm." + _nm.casefold())
    return bound

# ------------------------------------------------ structured references
# One parser for Excel table structured references, shared by
# cell formulas, conditional-format / data-validation formulas,
# defined names and table calculated-column / totals formulas:
#   Table1[Amount]            Table1[#Data] / [#All] / [#Headers]
#   Table1[#Totals]           Table1[@Amount] / [@[Amount]]
#   Table1[[#Data],[Amount]]  Table1[[#Data],[Qty]:[Amount]]
#   Table1[[Qty]:[Amount]]    Table1[[@],[Amount]]
#   Table1[[#This Row],[Amount]]   [@Qty] / [@[Qty]] (unqualified,
#   inside the table)         Table1 (bare = data body)
# Column names escape [ ] # @ with a leading apostrophe
# (Table1[X']2024] is the column named "X]2024"); an unescaped
# ] ends the bracket.  A reference naming a missing table, a
# missing column or an unknown item specifier (#Bogus) is rot
# wherever it appears -- never silently clean, and a correct
# nested form is never "unread" just for being nested.

_STRUCT_SPECS = {
    "#all": "all", "#data": "data", "#headers": "headers",
    "#totals": "totals", "#this row": "thisrow",
}
_IDENT_RE = re.compile(
    r"[A-Za-z_\\一-鿿][A-Za-z0-9_.一-鿿]*")


def _unescape_column(name):
    return re.sub(r"'([\[\]#@])", r"\1", name).strip()


def _bracket_span(text, start):
    """(inner, end) for the [...] starting at text[start], or
    None.  Escaped brackets ('[ and ']) do not nest/close."""
    if start >= len(text) or text[start] != "[":
        return None
    depth = 0
    i = start
    while i < len(text):
        ch = text[i]
        if ch == "'" and i + 1 < len(text) \
                and text[i + 1] in "[]#@":
            i += 2
            continue
        if ch == "[":
            depth += 1
        elif ch == "]":
            depth -= 1
            if depth == 0:
                return text[start + 1:i], i + 1
        i += 1
    return None


def _structured_refs(text, first_only=False):
    """[(start, end, table_name_or_None, inner)] for every
    structured reference in scrubbed formula text.  External
    [Book.xlsx]Sheet! references and LAMBDA optional-parameter
    brackets ([x]) are not structured references."""
    refs = []
    i = 0
    while i < len(text):
        ch = text[i]
        if ch == "[":
            # Unqualified this-row: [@Qty], [@[Qty]],
            # [[@],[Qty]], [[#This Row],[Qty]].
            rest = text[i + 1:i + 16].lstrip()
            if rest.startswith("@") or \
                    rest.casefold().startswith(("[@]", "[#this row]")):
                span = _bracket_span(text, i)
                if span:
                    refs.append((i, span[1], None, span[0]))
                    if first_only:
                        return refs
                    i = span[1]
                    continue
            i += 1
            continue
        m = _IDENT_RE.match(text, i)
        if m and (i == 0 or not (text[i - 1].isalnum()
                                 or text[i - 1] in "_.!]")):
            j = m.end()
            if j < len(text) and text[j] == "[":
                span = _bracket_span(text, j)
                if span:
                    refs.append((i, span[1], m.group(0),
                                 span[0]))
                    if first_only:
                        return refs
                    i = span[1]
                    continue
                # Unbalanced bracket after a name: still a
                # (broken) structured reference, not clean.
                refs.append((i, len(text), m.group(0), None))
                break
            i = j
            continue
        i += 1
    return refs


def _parse_column_part(text):
    """Column name or [first]:[last] span -> [names] or None."""
    text = text.strip()
    if not text:
        return None
    if text.startswith("["):
        span = _bracket_span(text, 0)
        if not span:
            return None
        first, end = span
        rest = text[end:].strip()
        if not rest:
            name = _unescape_column(first)
            return [name] if name else None
        if rest.startswith(":"):
            second = rest[1:].strip()
            if second.startswith("["):
                span2 = _bracket_span(second, 0)
                if span2 and not second[span2[1]:].strip():
                    a = _unescape_column(first)
                    b = _unescape_column(span2[0])
                    return [a, b] if a and b else None
            return None
        return None
    # Plain column name; a colon span without brackets is not
    # a structured form (column names containing ':' escape
    # nothing, but Excel writes such spans bracketed).
    if any(c in re.sub(r"'[\[\]#@]", "", text)
           for c in "[],"):
        return None
    name = _unescape_column(text)
    return [name] if name else None


def _parse_structured(inner):
    """(spec, [column names] or None) or None when the shape
    is not a structured reference at all.  spec is one of
    data/headers/totals/all/thisrow; columns None means the
    whole specifier range.  Validity against a concrete
    table is _structured_ok's job."""
    if inner is None:
        return None
    text = inner.strip()
    if not text:
        return None
    low = text.casefold()
    if low in _STRUCT_SPECS:
        if low == "#this row":
            return None  # needs a column part
        return _STRUCT_SPECS[low], None
    if text.startswith("@"):
        cols = _parse_column_part(text[1:])
        return ("thisrow", cols) if cols else None
    if text.startswith("["):
        span = _bracket_span(text, 0)
        if not span:
            return None
        first, end = span
        rest = text[end:].strip()
        spec = _STRUCT_SPECS.get(first.strip().casefold())
        if first.strip() == "@":
            spec = "thisrow"
        if spec is not None:
            if not rest.startswith(","):
                return None
            cols = _parse_column_part(rest[1:])
            return (spec, cols) if cols else None
        # [[Qty]:[Amount]] / [[Amount]]: column span, data rows.
        cols = _parse_column_part(text)
        return ("data", cols) if cols else None
    if text.startswith("#"):
        return None  # unknown item specifier, e.g. #Bogus
    cols = _parse_column_part(text)
    return ("data", cols) if cols else None


def _structured_ok(inner, entry):
    """True when inner names real columns/specs of entry
    (bounds, columns, totals, headers[, owner])."""
    parsed = _parse_structured(inner)
    if parsed is None or entry is None:
        return False
    spec, cols = parsed
    _bounds, columns, totals = entry[0], entry[1], entry[2]
    headers = entry[3] if len(entry) > 3 else 1
    if spec == "totals" and not totals:
        return False
    if spec == "headers" and not headers:
        return False
    if cols is not None:
        names = {c.casefold() for c in columns}
        if any(c.casefold() not in names for c in cols):
            return False
    return True


def _structured_bounds(inner, entry, row=None):
    """Bounds for a structured reference against entry, or
    None (invalid, empty specifier range, or a this-row
    reference outside the data rows)."""
    if not _structured_ok(inner, entry):
        return None
    spec, cols = _parse_structured(inner)
    (r_lo, r_hi, c_lo, c_hi), columns, totals = \
        entry[0], entry[1], entry[2]
    headers = entry[3] if len(entry) > 3 else 1
    if spec == "thisrow":
        if row is None or not (r_lo + headers <= row
                               <= r_hi - totals):
            return None
        first = last = row
    else:
        first, last = {
            "data": (r_lo + headers, r_hi - totals),
            "headers": (r_lo, r_lo + headers - 1),
            "totals": (r_hi - totals + 1, r_hi),
            "all": (r_lo, r_hi),
        }[spec]
    if first > last:
        return None
    if cols is None:
        return first, last, c_lo, c_hi
    names = [c.casefold() for c in columns]
    idx = [c_lo + names.index(c.casefold()) for c in cols]
    return first, last, min(idx), max(idx)



_ENTITY_FIELD_RE = re.compile(
    r"(?P<operand>\$?[A-Za-z]{1,3}\$?\d+|\)|\]|"
    r"[A-Za-z_][A-Za-z0-9_]*)"
    r"(?P<field>\s*\.\s*(?:\[[^\]\n]+\]|"
    r"[A-Za-z_][A-Za-z0-9_]*))(?![A-Za-z0-9_]|\s*\()")


def _entity_field_spans(text, defined_names=()):
    """(start, end, field) for entity field access postfixes:
    A1.Price, Data!A1.[52 Week High], INDEX(...).Price,
    Table1[Ticker].Price, LAMBDA(x,x.Price). The field is not
    a defined name and its value lives in linked-entity data
    this checker does not re-evaluate. Dotted function names
    (CEILING.MATH(), _xlfn.FIELDVALUE(), _xlpm.x) and a dotted
    defined name that actually exists are not entity access."""
    spans = []
    names = {str(n).casefold() for n in (defined_names or ())}
    for m in _ENTITY_FIELD_RE.finditer(text or ""):
        operand = m.group("operand")
        if operand.casefold().startswith("_xl"):
            continue
        field = m.group("field").strip().lstrip(".").strip()
        if field.startswith("["):
            field = field[1:-1].strip()
        if f"{operand}.{field}".casefold() in names:
            continue
        spans.append((m.start("field"), m.end("field"), field))
    return spans


def _blank_entity_fields(text, defined_names=()):
    """Blank only the .Field postfix, keeping the operand so
    an undefined operand name is still reported."""
    chars = list(text or "")
    for a, b, _f in _entity_field_spans(text, defined_names):
        for i in range(a, b):
            chars[i] = " "
    return "".join(chars)



def _groupby_pivotby_calls(text):
    """(fn, arg_texts, arg_spans) for GROUPBY/PIVOTBY calls."""
    out = []
    for m in re.finditer(
            r"\b(?:_xlfn\.)?(?:_xlws\.)?(GROUPBY|PIVOTBY)\s*\(",
            text or "", re.IGNORECASE):
        spans, end = _call_arg_spans(text, m.end() - 1)
        if spans is None:
            continue
        out.append((m.group(1).upper(),
                    [text[a:b] for a, b in spans], spans))
    return out


def _blank_eta_names(text):
    """Blank eta-reduced lambda names in the function
    argument of GROUPBY (3rd) / PIVOTBY (4th), including
    HSTACK/VSTACK vectors and the _xleta. prefix:
    GROUPBY(...,SUM), GROUPBY(...,_xleta.PERCENTOF).
    A bare name anywhere else, and an unknown aggregator
    (NoSuchAgg), stays for the undefined-name scan."""
    chars = list(text or "")
    _eta_spans = []
    for fn, _args, spans in _groupby_pivotby_calls(text):
        idx = 2 if fn == "GROUPBY" else 3
        if idx < len(spans):
            _eta_spans.append((spans[idx], None))
    # Lambda helpers take an eta-reduced function as the
    # last argument: MAP(a,b,PERCENTOF), BYROW(r,SUM),
    # REDUCE(init,arr,SUM). PERCENTOF is binary, so it is
    # only legal eta when the helper supplies 2 params
    # (MAP with 2 arrays, REDUCE/SCAN/MAKEARRAY); a bare
    # eta name elsewhere still flags.
    for m in re.finditer(
            r"\b(?:_xlfn\.)?(?:_xlws\.)?"
            r"(MAP|BYROW|BYCOL|REDUCE|SCAN|MAKEARRAY)\s*\(",
            text or "", re.IGNORECASE):
        spans, _end = _call_arg_spans(text, m.end() - 1)
        if not spans or len(spans) < 2:
            continue
        fn = m.group(1).upper()
        params = (len(spans) - 1 if fn == "MAP" else
                  1 if fn in ("BYROW", "BYCOL") else 2)
        _eta_spans.append((spans[-1], params))
    for (a, b), _params in _eta_spans:
        seg = text[a:b]
        for m in re.finditer(
                r"(?<![\w.])(_xleta\.)?"
                r"([A-Za-z][A-Za-z0-9_.]*)(?!\s*\()",
                seg, re.IGNORECASE):
            if m.group(2).upper() in _EXCEL_FUNCTIONS and \
                    not (m.group(2).upper() == "PERCENTOF"
                         and _params is not None
                         and _params != 2):
                for i in range(a + m.start(), a + m.end()):
                    chars[i] = " "
    return "".join(chars)


def _groupby_pivotby_errors(text):
    """Illegal GROUPBY/PIVOTBY arity/enum literals.
    Non-literal arguments (refs, expressions) cannot be
    verified statically and are not judged. total_depth
    is checked as an integer only, not against the field
    column count."""
    errors = []
    specs = {
        # fn: (min, max, {arg_index: (lo, hi, label)})
        "GROUPBY": (3, 8, {3: (0, 3, "field_headers"),
                           7: (0, 1, "field_relationship")}),
        "PIVOTBY": (4, 11, {4: (0, 3, "field_headers"),
                            10: (0, 4, "relative_to")}),
    }
    depth_at = {"GROUPBY": (4,), "PIVOTBY": (5, 7)}
    sort_at = {"GROUPBY": (5,), "PIVOTBY": (6, 8)}
    for fn, args, _spans in _groupby_pivotby_calls(text):
        lo, hi, enums = specs[fn]
        if not lo <= len(args) <= hi:
            errors.append(
                f"{fn} takes {lo}-{hi} arguments, "
                f"got {len(args)}")
            continue
        def literal(i):
            if i >= len(args):
                return None
            t = args[i].strip()
            return t or None
        for i, (elo, ehi, label) in enums.items():
            t = literal(i)
            if t is None:
                continue
            if re.fullmatch(r"[+-]?\d+(?:\.\d*)?", t):
                v = float(t)
                if v != int(v) or not elo <= v <= ehi:
                    errors.append(
                        f"{fn} {label} must be an integer "
                        f"{elo}-{ehi}, got {t}")
        for i in depth_at[fn]:
            t = literal(i)
            if t is not None and re.fullmatch(
                    r"[+-]?\d+(?:\.\d*)?", t) and \
                    float(t) != int(float(t)):
                errors.append(
                    f"{fn} total_depth must be an integer, "
                    f"got {t}")
        for i in sort_at[fn]:
            t = literal(i)
            if t is None:
                continue
            parts = re.split(r"[,;]", t.strip("{}")) \
                if t.startswith("{") else [t]
            for part in parts:
                part = part.strip()
                if re.fullmatch(r"[+-]?\d+(?:\.\d*)?",
                                part):
                    v = float(part)
                    if v == 0 or v != int(v):
                        errors.append(
                            f"{fn} sort_order must be a "
                            f"nonzero integer, got {part}")
    return errors



def _trimrange_errors(text):
    """Illegal TRIMRANGE arity/enum literals: 1-3 args,
    range required, trim_rows/trim_cols each 0-3."""
    errors = []
    for m in re.finditer(
            r"\b(?:_xlfn\.)?(?:_xlws\.)?TRIMRANGE\s*\(",
            text or "", re.IGNORECASE):
        spans, _end = _call_arg_spans(text, m.end() - 1)
        if spans is None:
            continue
        args = [text[a:b].strip() for a, b in spans]
        if not 1 <= len(args) <= 3 or not args[0]:
            errors.append(
                "TRIMRANGE takes 1-3 arguments with a "
                f"required range, got {len(args)}")
            continue
        for i, label in ((1, "trim_rows"), (2, "trim_cols")):
            if i < len(args) and args[i] and re.fullmatch(
                    r"[+-]?\d+(?:\.\d*)?", args[i]):
                v = float(args[i])
                if v != int(v) or not 0 <= v <= 3:
                    errors.append(
                        f"TRIMRANGE {label} must be an "
                        f"integer 0-3, got {args[i]}")
    return errors



def _copilot_errors(text):
    """COPILOT() with no prompt is illegal, not merely
    unverified. Context arguments are optional pairs."""
    errors = []
    for m in re.finditer(
            r"\b(?:_xlfn\.)?(?:_xlws\.)?COPILOT\s*\(",
            text or "", re.IGNORECASE):
        spans, _end = _call_arg_spans(text, m.end() - 1)
        if spans is None:
            continue
        args = [text[a:b].strip() for a, b in spans]
        if not args or not args[0]:
            errors.append(
                "COPILOT takes a required prompt argument")
    return errors



def _percentof_errors(text):
    """Standalone PERCENTOF takes exactly 2 non-empty
    arguments; bare eta PERCENTOF (no call) is not judged
    here."""
    errors = []
    for m in re.finditer(
            r"\b(?:_xlfn\.)?(?:_xlws\.)?PERCENTOF\s*\(",
            text or "", re.IGNORECASE):
        spans, _end = _call_arg_spans(text, m.end() - 1)
        if spans is None:
            continue
        args = [text[a:b].strip() for a, b in spans]
        if len(args) != 2 or not all(args):
            errors.append(
                "PERCENTOF takes exactly 2 arguments, "
                f"got {len(args)}")
    return errors



def _blank_optional_params(text):
    """Blank LAMBDA optional-parameter declarations
    ([x], [_xlpm.x]) so external-workbook scans do not
    read [x]...Sheet! as [Book]Sheet! and structured-ref
    scans do not read [x] as a table reference."""
    text = text or ""
    chars = list(text)
    for m in re.finditer(
            r"\b(?:_xlfn\.)?(?:_xlws\.)?LAMBDA\s*\(",
            text, re.IGNORECASE):
        spans, _e = _call_arg_spans(text, m.end() - 1)
        if not spans:
            continue
        for a, b in spans[:-1]:  # parameters, not body
            seg = text[a:b]
            pm = re.fullmatch(
                r"(\s*)\[\s*((?:_xlpm\.)?[A-Za-z_]"
                r"[A-Za-z0-9_]*)\s*\](\s*)", seg)
            if pm:
                chars[a:b] = list(
                    (pm.group(1) + " " + pm.group(2)
                     + " " + pm.group(3)).ljust(b - a))
    return "".join(chars)


def _lambda_errors(text):
    """Illegal ISOMITTED/LAMBDA shapes: ISOMITTED arity,
    optional parameter before a required one, LAMBDA with
    no body, immediate call with excess arguments or a
    dropped required argument (empty slot is legal)."""
    errors = []
    scrub = text or ""
    for m in re.finditer(
            r"\b(?:_xlfn\.)?(?:_xlws\.)?ISOMITTED\s*\(",
            scrub, re.IGNORECASE):
        spans, _e = _call_arg_spans(scrub, m.end() - 1)
        if spans is not None:
            _n = 0 if (len(spans) == 1 and not scrub[
                spans[0][0]:spans[0][1]].strip()) else len(spans)
            if _n != 1:
                errors.append(
                    "ISOMITTED takes exactly 1 argument, "
                    f"got {_n}")
    for m in re.finditer(
            r"\b(?:_xlfn\.)?(?:_xlws\.)?(LET|LAMBDA)\s*\(",
            scrub, re.IGNORECASE):
        _spans0, _e0 = _call_arg_spans(scrub, m.end() - 1)
        if _spans0:
            _args0 = [scrub[a:b].strip()
                      for a, b in _spans0]
            _is_let = m.group(1).upper() == "LET"
            _params0 = (_args0[0::2][:-1]
                        if _is_let and len(_args0) >= 3
                        else [] if _is_let else _args0[:-1])
            for _pn in _params0:
                _bare = _pn.strip("[]").removeprefix(
                    "_xlpm.").strip("[]")
                if _bare.upper() in ("C", "R") or \
                        re.fullmatch(
                            r"[A-Za-z]{1,3}\d+", _bare) or \
                        re.fullmatch(
                            r"[Rr]\d+[Cc]\d+", _bare):
                    errors.append(
                        f"{m.group(1).upper()} parameter "
                        f"{_bare!r} is a reserved name")
                elif not _is_let and "." in _bare:
                    errors.append(
                        "LAMBDA parameter names cannot "
                        f"contain a dot: {_bare!r}")
        if m.group(1).upper() == "LET":
            continue
        spans, end = _call_arg_spans(scrub, m.end() - 1)
        if spans is None:
            continue
        args = [scrub[a:b].strip() for a, b in spans]
        if len(args) < 1 or not args[-1]:
            errors.append("LAMBDA takes a required body")
            continue
        params = args[:-1]
        seen_optional = False
        required = 0
        for param in params:
            optional = param.startswith("[") and \
                param.endswith("]")
            if optional:
                seen_optional = True
            else:
                required += 1
                if seen_optional:
                    errors.append(
                        "LAMBDA optional parameter before "
                        "a required parameter")
                    break
        # Immediate call LAMBDA(...)(...) / (LAMBDA(...))(...)
        rest = scrub[end + 1:]
        call = re.match(r"\s*\)?\s*\(", rest)
        if call:
            open_at = end + 1 + call.end() - 1
            cspans, _ce = _call_arg_spans(scrub, open_at)
            if cspans is not None:
                supplied = 0 if (len(cspans) == 1 and not
                                 scrub[cspans[0][0]:
                                       cspans[0][1]].strip()
                                 ) else len(cspans)
                if supplied > len(params):
                    errors.append(
                        "LAMBDA called with too many "
                        f"arguments ({supplied} > "
                        f"{len(params)})")
                elif supplied < required:
                    errors.append(
                        "LAMBDA called without a required "
                        "argument")
    return errors


def _blank_structured(text, tables, context_entry=None):
    """(blanked_text, rot): replace every structured
    reference with spaces; rot when one names a missing
    table/column/specifier.  Unqualified [@Col] validates
    against context_entry (calculated column) or, without a
    context, against any table that has the column -- the
    cell-level check pins it to the containing table."""
    refs = _structured_refs(text)
    if not refs:
        return text, False
    chars = list(text)
    rot = False
    entries = list((tables or {}).values()) \
        if isinstance(tables, dict) else []
    for start, end, name, inner in refs:
        if name is not None:
            entry = (tables or {}).get(name.casefold()) \
                if isinstance(tables, dict) else None
            if entry is None or not _structured_ok(inner, entry):
                rot = True
        else:
            # Unqualified inner is the whole bracket content:
            # @Qty, @[Qty], [@],[Qty], [#This Row],[Qty].
            probe = inner
            if context_entry is not None:
                ok = _structured_ok(probe, context_entry)
            elif entries:
                ok = any(_structured_ok(probe, e)
                         for e in entries)
            else:
                ok = _parse_structured(probe) is not None \
                    and False
            if not ok:
                rot = True
        for k in range(start, min(end, len(chars))):
            chars[k] = " "
    return "".join(chars), rot


def _formula_rot_parts(formula, defined_names, tables=(),
                       qualified=None, context_entry=None,
                       qualified_targets=None, _seen=frozenset()):
    """(local_rot, referenced defined names) for one formula:
    unknown function, undefined name, #REF! or external
    [Book] reference in the formula text itself, plus the
    defined names it reads (whose own rot is the caller's
    graph problem, solved once with memoisation below)."""
    scrub = _blank_eta_names(_blank_entity_fields(
        _blank_optional_params(
            _scrub_strings(formula or "")), defined_names))
    # Structured references validate against the real tables
    # (missing table/column/specifier is rot) and are then
    # blanked, so a correct nested form's column names are
    # not mistaken for undefined names.
    scrub, _struct_rot = _blank_structured(
        scrub, tables if isinstance(tables, dict) else {},
        context_entry)
    refs = set()
    local = _struct_rot or bool(
        _groupby_pivotby_errors(scrub)) or bool(
        _trimrange_errors(scrub)) or bool(
        _copilot_errors(scrub)) or bool(
        _percentof_errors(scrub)) or bool(
        _lambda_errors(_scrub_strings(formula or "")))
    # LET/LAMBDA scope: bound names are legal only inside
    # their own span; arity and binding shapes are checked
    # (LET odd >=3 with identifier bindings, LAMBDA >=1).
    _spans = []  # (start, end, bound-name set)
    _depth = _peak = 0
    for _ch in scrub:
        if _ch == "(":
            _depth += 1
            _peak = max(_peak, _depth)
        elif _ch == ")":
            _depth = max(0, _depth - 1)
    if _peak > 64:
        local = True
    for _lm in re.finditer(
            r"\b(?:_xlfn\.)?(?:_xlws\.)?(LET|LAMBDA)\s*\(",
            scrub, re.IGNORECASE):
        _depth, _end = 0, None
        for _i in range(_lm.end() - 1, len(scrub)):
            if scrub[_i] == "(":
                _depth += 1
            elif scrub[_i] == ")":
                _depth -= 1
                if _depth == 0:
                    _end = _i
                    break
        if _end is None:
            local = True
            continue
        _args = _split_args(scrub[_lm.end():_end])
        _is_let = _lm.group(1).upper() == "LET"
        if _is_let:
            if len(_args) < 3 or len(_args) % 2 == 0:
                local = True
            _names = _args[0::2][:-1]
        else:
            if len(_args) < 1:
                local = True
            _names = _args[:-1]
        _bound = set()
        for _nm in _names:
            _nm = _nm.strip().strip("[]").removeprefix(
                "_xlpm.")
            if re.fullmatch(r"(?:[^\W\d_]|_)[\w.]*", _nm):
                _bound.add(_nm.casefold())
                _bound.add("_xlpm." + _nm.casefold())
            else:
                local = True  # LET(5,5,5) binds a number
        _spans.append((_lm.start(), _end, _bound))
    # LAMBDA helpers: MAP/BYROW/BYCOL/REDUCE/SCAN need a
    # LAMBDA (or defined-name) last argument, and MAP's
    # array count must match the lambda's parameters.
    for _hm in re.finditer(
            r"\b(?:_xlfn\.)?(?:_xlws\.)?"
            r"(MAP|BYROW|BYCOL|REDUCE|SCAN|MAKEARRAY)\s*\(",
            scrub, re.IGNORECASE):
        _depth, _end = 0, None
        for _i in range(_hm.end() - 1, len(scrub)):
            if scrub[_i] == "(":
                _depth += 1
            elif scrub[_i] == ")":
                _depth -= 1
                if _depth == 0:
                    _end = _i
                    break
        if _end is None:
            local = True
            continue
        _args = _split_args(scrub[_hm.end():_end])
        _fn = _hm.group(1).upper()
        _min = 3 if _fn in ("REDUCE", "SCAN") else 2
        if _fn == "MAKEARRAY":
            _min = 3
        if len(_args) < _min:
            local = True
            continue
        _last = _args[-1].strip()
        _lam = re.match(
            r"(?:_xlfn\.)?(?:_xlws\.)?LAMBDA\s*\(",
            _last, re.IGNORECASE)
        if not _lam and _last.casefold() not in defined_names:
            local = True
            continue
        if _fn == "MAP" and _lam:
            _d, _e = 0, None
            for _i in range(_lam.end() - 1, len(_last)):
                if _last[_i] == "(":
                    _d += 1
                elif _last[_i] == ")":
                    _d -= 1
                    if _d == 0:
                        _e = _i
                        break
            if _e is not None:
                _params = _split_args(
                    _last[_lam.end():_e])[:-1]
                if len(_params) != len(_args) - 1:
                    local = True
    def _in_scope(word, pos):
        return any(a <= pos <= b and word in names
                   for a, b, names in _spans)
    if qualified:
        def _qual(_m):
            _sh = (_m.group(1) or _m.group(2)).replace(
                "''", "'").casefold()
            _nm = _m.group(3).casefold()
            if _nm in qualified.get(_sh, ()):
                # Existence is not enough: the target itself
                # may be broken/volatile/external rot.
                _tgt = (qualified_targets or {}).get(
                    _sh, {}).get(_nm)
                if _tgt is not None and \
                        (_sh, _nm) not in _seen:
                    _l, _r = _formula_rot_parts(
                        _tgt, defined_names, tables,
                        qualified, context_entry,
                        qualified_targets,
                        _seen | {(_sh, _nm)})
                    if _l or (not _seen and _r &
                            _defined_name_rot(
                                defined_names, tables,
                                qualified,
                                qualified_targets)):
                        _qual.bad = True
                    if _volatile_via_names(
                            _tgt, defined_names,
                            qualified_targets):
                        _qual.bad = True
                return " "
            return _m.group(0)
        _qual.bad = False
        scrub = re.sub(
            r"(?:'((?:[^']|'')+)'|"
            r"([A-Za-z_\u4e00-\u9fff]"
            r"[A-Za-z0-9_.\u4e00-\u9fff]*))!"
            r"([A-Za-z_\u4e00-\u9fff]"
            r"[A-Za-z0-9_.\u4e00-\u9fff]*)", _qual, scrub)
        if _qual.bad:
            local = True
    if re.search(r"\[[^\]]+\]\s*'?[^'!]*'?!", scrub):
        local = True
    for _fm in re.finditer(
            r"((?:[^\W\d_]|_)[\w.]*)\s*\(", scrub):
        fn = _fm.group(1)
        if _in_scope(fn.casefold(), _fm.start()):
            continue  # LET-bound lambda call
        name = fn.upper().removeprefix("_XLFN.").removeprefix(
            "_XLWS.")
        if fn.casefold() in defined_names:
            refs.add(fn.casefold())
            _target = defined_names.get(fn.casefold(), "")
            _lam = re.match(
                r"\s*(?:_xlfn\.)?(?:_xlws\.)?LAMBDA\s*\(",
                _target or "", re.IGNORECASE)
            if _lam:
                _d, _e = 0, None
                for _i in range(_fm.end() - 1, len(scrub)):
                    if scrub[_i] == "(":
                        _d += 1
                    elif scrub[_i] == ")":
                        _d -= 1
                        if _d == 0:
                            _e = _i
                            break
                _d2, _e2 = 0, None
                for _i in range(_lam.end() - 1,
                                len(_target)):
                    if _target[_i] == "(":
                        _d2 += 1
                    elif _target[_i] == ")":
                        _d2 -= 1
                        if _d2 == 0:
                            _e2 = _i
                            break
                if _e is not None and _e2 is not None:
                    _call = _split_args(
                        scrub[_fm.end():_e])
                    _params = _split_args(
                        _target[_lam.end():_e2])[:-1]
                    _required = sum(
                        1 for _p in _params
                        if not _p.strip().startswith("["))
                    if not _required <= len(_call) \
                            <= len(_params):
                        local = True
        elif name not in _EXCEL_FUNCTIONS:
            local = True
    scan = re.sub(
        r"(?:'(?:[^']|'')+'|[^\s!(),;+\-*/^&=<>%]+)!",
        lambda m: " " * len(m.group(0)), scrub)
    scan = re.sub(r"(?:[^\W\d_]|_)[\w.]*\s*\(",
                  lambda m: " " * len(m.group(0)), scan)
    scan = re.sub(r"\b\d+(?:\.\d*)?[eE][+-]?\d+\b|"
                  r"\B\.\d+[eE][+-]?\d+\b",
                  lambda m: " " * len(m.group(0)), scan)
    scan = _REF_TOKEN.sub(
        lambda m: " " * len(m.group(0)), scan)
    for _wm in re.finditer(
            r"(?:[^\W\d_]|_)[\w.]*", scan):
        word = _wm.group(0)
        if word.upper() in ("TRUE", "FALSE"):
            continue
        if _in_scope(word.casefold(), _wm.start()):
            continue
        if word.casefold() in defined_names:
            refs.add(word.casefold())
        elif word.casefold() not in tables:
            local = True
    if "#REF!" in scrub.upper():
        local = True
    return local, refs


_ROT_CACHE: dict = {}
_ROT_IN_PROGRESS: set = set()


def _defined_name_rot(defined_names, tables=(),
                      qualified=None,
                      qualified_targets=None):
    """Set of defined names that are workbook rot, computed
    once over the name graph (iterative DFS + memoisation):
    a sound chain of any length -- bare (Rate0=Rate1) or
    expression (Rate0=Rate1+0) -- is not rot and must not
    flood one warning per link or cost quadratic time.
    A name is rot when its own target is rot, it reads a
    rot name, or it sits on a name cycle.

    Cached by identity: CF/DV checks call this once per
    formula, and recomputing the whole name graph each time
    is quadratic in (formulas x names). The cache holds a
    strong reference so an id cannot be reused by a later
    workbook's dict while its entry lives."""
    cache_key = (id(defined_names), len(defined_names),
                 id(tables), len(tables),
                 id(qualified_targets))
    hit = _ROT_CACHE.get(cache_key)
    if hit is not None and hit[0] is defined_names:
        return hit[1]
    if cache_key in _ROT_IN_PROGRESS:
        return set()  # re-entrant via qualified target
    _ROT_IN_PROGRESS.add(cache_key)
    local = {}
    refs = {}
    for i, (name, target) in enumerate(defined_names.items()):
        if i % 1024 == 0:
            _check_deadline()
        local[name], refs[name] = _formula_rot_parts(
            target, defined_names, tables, qualified,
            qualified_targets=qualified_targets)
        if re.search(r"\b(?:_xlfn\.)?LAMBDA\s*\(",
                     target, re.IGNORECASE):
            refs[name] = {r for r in refs[name] if not re.search(
                r"\b(?:_xlfn\.)?LAMBDA\s*\(",
                defined_names.get(r, ""), re.IGNORECASE)}
    rot = set()
    colour = {}
    for root in defined_names:
        if colour.get(root):
            continue
        stack = [(root, iter(sorted(refs[root])))]
        colour[root] = 1
        path = [root]
        while stack:
            node, neighbours = stack[-1]
            advanced = False
            for nxt in neighbours:
                if colour.get(nxt) == 1:
                    rot.update(path[path.index(nxt):])
                elif not colour.get(nxt):
                    colour[nxt] = 1
                    path.append(nxt)
                    stack.append(
                        (nxt, iter(sorted(refs[nxt]))))
                    advanced = True
                    break
            if not advanced:
                if local[node] or node in rot or any(
                        r in rot for r in refs[node]):
                    rot.add(node)
                colour[node] = 2
                stack.pop()
                path.pop()
    _ROT_IN_PROGRESS.discard(cache_key)
    if len(_ROT_CACHE) >= 8:
        _ROT_CACHE.clear()
    _ROT_CACHE[cache_key] = (defined_names, rot)
    return rot


_VOLATILE_EXTERNAL = re.compile(
    r"\b(?:INDIRECT|OFFSET|NOW|TODAY|RAND|RANDBETWEEN|"
    r"RANDARRAY|CELL|INFO|HYPERLINK|WEBSERVICE|FIELDVALUE|"
    r"COPILOT|TRANSLATE|DETECTLANGUAGE|STOCKHISTORY|"
    r"FILTERXML|ENCODEURL|CUBEVALUE|CUBEMEMBER|"
    r"CUBEMEMBERPROPERTY|CUBERANKEDMEMBER|CUBEKPIMEMBER|"
    r"CUBESET|CUBESETCOUNT|GETPIVOTDATA)\s*\(|"
    r"\[(?:\d+|[^\]]*\.(?:xlsx|xlsm|xlsb|xls|csv|xltx|"
    r"xltm|xlam))\]", re.IGNORECASE)


def _volatile_via_names(formula, defined_names,
                        qualified_targets=None) -> bool:
    """Volatile/external call in a CF/DV formula or in any
    defined name it reads, transitively (Stamp=NOW())."""
    seen = set()
    stack = [formula or ""]
    while stack:
        text = stack.pop()
        if _VOLATILE_EXTERNAL.search(_scrub_strings(text)) \
                or _entity_field_spans(
                    _scrub_strings(text), defined_names):
            return True
        for word in re.findall(
                r"[A-Za-z_][A-Za-z0-9_.]*",
                _scrub_strings(text)):
            key = word.casefold()
            if key in defined_names and key not in seen:
                seen.add(key)
                stack.append(defined_names[key])
        if qualified_targets:
            for _qm in re.finditer(
                    r"(?:'((?:[^']|'')+)'|"
                    r"([A-Za-z_\u4e00-\u9fff]"
                    r"[A-Za-z0-9_.\u4e00-\u9fff]*))!"
                    r"([A-Za-z_\u4e00-\u9fff]"
                    r"[A-Za-z0-9_.\u4e00-\u9fff]*)",
                    _scrub_strings(text)):
                _sh = (_qm.group(1) or _qm.group(2)).replace(
                    "''", "'").casefold()
                _tgt = qualified_targets.get(_sh, {}).get(
                    _qm.group(3).casefold())
                if _tgt is not None and \
                        (_sh, _qm.group(3).casefold()) \
                        not in seen:
                    seen.add((_sh,
                              _qm.group(3).casefold()))
                    stack.append(_tgt)
    return False


def _formula_rot(formula, defined_names, tables=(),
                 _depth=0, qualified=None, context_entry=None,
                 qualified_targets=None):
    """Unknown function, undefined/broken name, or external
    [Book] reference in a CF/DV/defined-name formula,
    following defined-name chains of any length."""
    local, refs = _formula_rot_parts(
        formula, defined_names, tables, qualified,
        context_entry, qualified_targets)
    if local:
        return True
    if not refs:
        return False
    return bool(refs & _defined_name_rot(
        defined_names, tables, qualified,
        qualified_targets))


_CF_INDEX_CACHE = {}


def _cf_index(ranges):
    """Bucket CF hide ranges so a cell only tests ranges
    that can cover it: scanning all 4000 rules per cell is
    O(cells x rules). Small areas expand to cells, short
    ranges bucket by row, narrow by column, the rest are
    global (identical duplicates collapse first)."""
    key = (id(ranges), len(ranges))
    hit = _CF_INDEX_CACHE.get(key)
    if hit is not None and hit[0] is ranges:
        return hit[1]
    by_cell, by_row, by_col, global_ = {}, {}, {}, []
    seen = set()
    for entry in ranges:
        sig = (entry[0], entry[1],
               entry[2] if not isinstance(entry[2], tuple)
               else entry[2],
               entry[3] if len(entry) > 3 else None)
        if sig in seen:
            continue
        seen.add(sig)
        (r_lo, r_hi, c_lo, c_hi) = entry[0]
        height, width = r_hi - r_lo + 1, c_hi - c_lo + 1
        if height * width <= 1024:
            for r in range(r_lo, r_hi + 1):
                for c in range(c_lo, c_hi + 1):
                    by_cell.setdefault((r, c), []).append(entry)
        elif height <= 64:
            for r in range(r_lo, r_hi + 1):
                by_row.setdefault(r, []).append(entry)
        elif width <= 64:
            for c in range(c_lo, c_hi + 1):
                by_col.setdefault(c, []).append(entry)
        else:
            global_.append(entry)
    index = (by_cell, by_row, by_col, global_)
    if len(_CF_INDEX_CACHE) >= 4:
        _CF_INDEX_CACHE.clear()
    _CF_INDEX_CACHE[key] = (ranges, index)
    return index


def _cf_hides(ranges, row, col, number) -> bool:
    if not ranges:
        return False
    by_cell, by_row, by_col, global_ = _cf_index(ranges)
    candidates = (by_cell.get((row, col), [])
                  + by_row.get(row, [])
                  + by_col.get(col, []) + global_)
    for entry in candidates:
        (r_lo, r_hi, c_lo, c_hi), operator, threshold = entry[:3]
        # A dxf numFmt may hide only some values ([White]0;-0,
        # [>100][White]0;0): it hides this cell only when the
        # section that applies to its value hides it. A white
        # dxf font (no format code) hides unconditionally.
        fmt_code = entry[3] if len(entry) > 3 else None
        if not (r_lo <= row <= r_hi and c_lo <= col <= c_hi):
            continue
        if fmt_code and not _format_hides_value(fmt_code, number):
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


def _split_format_sections(code: str) -> list[str]:
    """Split a number format on unquoted, unescaped ';'."""
    sections, buf, quoted = [], [], False
    i = 0
    while i < len(code):
        ch = code[i]
        if quoted:
            buf.append(ch)
            if ch == '"':
                quoted = False
        elif ch == '"':
            quoted = True
            buf.append(ch)
        elif ch == "\\" and i + 1 < len(code):
            buf.append(code[i:i + 2])
            i += 1
        elif ch == ";":
            sections.append("".join(buf))
            buf = []
        else:
            buf.append(ch)
        i += 1
    sections.append("".join(buf))
    return sections


def _section_hides(sec: str) -> bool:
    """One format section renders nothing visible: it is blank
    (;;; style, "" or spaces) or paints the value [White]."""
    unquoted = re.sub(r'"[^"]*"', "", sec)
    if re.search(r"\[\s*white\s*\]", unquoted, re.IGNORECASE):
        return True
    # [>50]"" / [>50]" " render blank for matching values:
    # strip condition/colour brackets and quoted literals.
    bare = re.sub(r"\[[^\]]*\]", "", unquoted)
    quoted = "".join(re.findall(r'"([^"]*)"', sec))
    if not bare.strip(" \t") and not quoted.strip():
        return True
    # Literal-only format ("OK", "-") replaces the value
    # with constant text: no numeric/date/text placeholder.
    if not re.search(r"[0#?@]|general|yyyy|yy|mmm|dd|"
                     r"h\s*:\s*m|m\s*:\s*s", bare,
                     re.IGNORECASE):
        return True
    return False


def _format_hides(code: str) -> bool:
    """;;; variants and [White] formats hide every value."""
    if not code:
        return False
    sections = _split_format_sections(code)
    if len(sections) == 1:
        return _section_hides(sections[0])
    return all(_section_hides(sec) for sec in sections)


def _format_hides_value(code: str, value) -> bool:
    """Value-specific hiding. Sign sections: [White]0;-0 hides
    positives only, 0;[White]-0 negatives only, ;-0;0;@ hides
    positives, 0;;0;@ hides negatives. Condition sections:
    [>100][White]0;0 hides only values over 100 (the first
    matching condition wins, else the unconditional section).
    An empty zero section alone is ordinary accounting format
    and is not flagged; a [White] zero section is."""
    if not code or value is None or isinstance(value, bool):
        return False
    if _format_hides(code):
        return True
    sections = _split_format_sections(code)
    cond_re = re.compile(
        r"\[\s*(>=|<=|<>|>|<|=)\s*(-?\d+(?:\.\d+)?)\s*\]")
    conditions = []
    for sec in sections:
        m = cond_re.search(re.sub(r'"[^"]*"', "", sec))
        conditions.append(
            (m.group(1), float(m.group(2))) if m else None)
    if any(conditions):
        for sec, cond in zip(sections, conditions):
            if cond is None:
                continue
            op, limit = cond
            hit = {">": value > limit, ">=": value >= limit,
                   "<": value < limit, "<=": value <= limit,
                   "=": value == limit,
                   "<>": value != limit}[op]
            if hit:
                return _section_hides(sec)
        for sec, cond in zip(sections, conditions):
            if cond is None:
                return _section_hides(sec)
        return False
    if len(sections) == 1:
        return _section_hides(sections[0])
    if value == 0:
        if len(sections) >= 3:
            sec = sections[2]
            # Blank zero section = accounting dash convention;
            # only a [White] zero section hides a real zero.
            return bool(re.search(
                r"\[\s*white\s*\]",
                re.sub(r'"[^"]*"', "", sec), re.IGNORECASE))
        sec = sections[0]
    elif value > 0:
        sec = sections[0]
    else:
        sec = sections[1]
    return _section_hides(sec)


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


def _color_key(elem):
    rgb = (elem.get("rgb") or "").upper()
    if len(rgb) == 8:
        return ("rgb", rgb)
    if elem.get("theme") is not None:
        return ("theme", elem.get("theme"),
                elem.get("tint") or "0")
    if elem.get("indexed") is not None:
        return ("indexed", elem.get("indexed"))
    return None


def _zip_read(zf, name):
    """Stream a zip part with a cumulative decompressed
    budget; never trust the central-directory size."""
    budget = getattr(zf, "_gg_budget", None)
    if budget is None:
        budget = MAX_UNCOMPRESSED_BYTES
    chunks = []
    total = 0
    with zf.open(name) as fh:
        while True:
            chunk = fh.read(1024 * 1024)
            if not chunk:
                break
            total += len(chunk)
            if total > budget:
                raise ValueError(
                    "workbook decompresses past the "
                    f"{MAX_UNCOMPRESSED_BYTES // (1024 * 1024)} "
                    "MiB cap; refusing a possible zip bomb")
            chunks.append(chunk)
    zf._gg_budget = budget - total
    return b"".join(chunks)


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
    except (zipfile.BadZipFile, NotImplementedError,
            RuntimeError, EOFError, OSError) as exc:
        raise ValueError(f"not a valid .xlsx file: {path}") from exc
    except Exception as exc:
        if exc.__class__.__name__ in ("error",) and \
                exc.__class__.__module__.startswith("zlib"):
            raise ValueError(
                f"not a valid .xlsx file: {path}") from exc
        raise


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
    import posixpath as _pp2
    _norm_parts = [
        _pp2.normpath(
            n.replace("\\", "/").lstrip("/")).casefold()
        for n in zf.namelist()]
    if len(_norm_parts) != len(set(_norm_parts)):
        raise ValueError(
            "workbook zip contains duplicate part names; "
            "the file is corrupt")
    names = set(zf.namelist())
    # Parts whose contents this checker does not read. Their mere
    # presence must not check silently clean: pivot caches hold
    # values, macros can compute, dormant external links point
    # elsewhere, drawing text boxes can carry numbers.
    unread = []
    _lower_names = _norm_parts  # normalised: ./, //, \\ variants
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
            ("xl/threadedComments", "threaded comments part"),
            ("xl/slicers/", "slicer part"),
            ("xl/timelines/", "timeline part"),
            ("xl/timelineCaches/", "timeline cache part"),
            ("xl/queryTables/", "query table part"),
            ("xl/persons", "persons part"),
            ("xl/model/", "data model part"),
            ("xl/macrosheets/", "macro sheet part"),
            ("xl/chartsheets/", "chart sheet part"),
            ("xl/activeX/", "ActiveX part"),
            ("xl/slicerCaches/", "slicer cache part"),
            ("xl/richData/", "rich data part"),
            ("xl/metadata.xml", "metadata part"),
            ("customUI/", "custom UI part"),
            ("customUI14/", "custom UI part"),
            ("xl/customUI/", "custom UI part"),
            ("ui/", "custom UI part"),
            ("xl/vbaProjectSignature.bin", "VBA signature part"),
            ("xl/printerSettings/", "printer settings part"),
            ("xl/attachedToolbars.bin", "attached toolbars part"),
            ("xl/webextensions/", "web extension part"),
            ("xl/ctrlProps/", "form-control part"),
            ("xl/dialogsheets/", "dialog sheet part"),
            ("xl/volatileDependencies.xml",
             "volatile-dependencies part"),
            ("xl/revisions/", "revision part"),
            ("xl/vmlDrawing", "VML drawing part"),
            ("xl/media/", "media/image part"),
            ("xl/diagrams/", "diagram part"),
            ("xl/cellImages.xml", "cell-image part")):
        if any(n.startswith(prefix.casefold())
               for n in _lower_names):
            unread.append(label)
    # Renamed parts still betray themselves via relationship
    # types and content types: xl/custom/vba.bin with a
    # vbaProject relationship is macros whatever its path.
    _rel_type_labels = (
        ("vbaproject", "VBA macros (never executed)"),
        ("externallink", "external-link part"),
        ("pivottable", "pivot table part"),
        ("pivotcache", "pivot cache"),
        ("chart", "chart part"),
        ("macrosheet", "macro sheet part"),
        ("oleobject", "embedded OLE object"),
        ("activex", "ActiveX part"),
        ("connections", "external connections part"),
        ("querytable", "query table part"),
        ("drawing", "drawing/text-box part"),
        ("slicercache", "slicer cache part"),
        ("slicer", "slicer part"),
        ("timelinecache", "timeline cache part"),
        ("timeline", "timeline part"),
        ("customxml", "custom XML part"),
        ("threadedcomment", "threaded comments part"),
        ("comments", "comments part"),
        ("vmldrawing", "VML drawing part"),
        ("ctrlprop", "form-control part"),
        ("richdata", "rich data part"),
        ("webextension", "web extension part"),
        ("volatiledependencies", "volatile-dependencies part"),
        ("dialogsheet", "dialog sheet part"),
        ("chartsheet", "chart sheet part"),
        ("image", "media/image part"),
        ("diagram", "diagram part"),
        ("printersettings", "printer settings part"),
        ("cellimage", "cell-image part"),
        ("control", "form-control part"),
        ("oleobject", "embedded OLE object"),
        ("package", "embedded package part"),
        ("person", "persons part"),
        ("extensibility", "custom UI part"),
        ("customui", "custom UI part"))
    # Relationship/content-type scanning parses XML
    # attributes: raw-text scanning is bypassed by UTF-16,
    # single quotes, spacing or entities in Type values.
    _all_rel_targets = set()
    _package_rels = []
    for _part in sorted(names):
        _low = _part.casefold()
        if not (_low.endswith(".rels")
                or _low == "[content_types].xml"):
            continue
        _check_deadline()
        try:
            _rel_root = _xml_fromstring(_zip_read(zf, _part))
        except Exception:
            if _low.endswith(".rels") or \
                    _low == "[content_types].xml":
                raise ValueError(
                    f"package part {_part} is not readable "
                    "XML; the workbook is corrupt")
        _seen_rel_ids = {}
        for _rel in _rel_root.iter():
            _attrs = {k.casefold(): (v or "")
                      for k, v in _rel.attrib.items()}
            _type = _attrs.get("type", "").casefold()
            _ctype = _attrs.get("contenttype", "").casefold()
            for _needle, _label in _rel_type_labels:
                # Content types match on exact tokens:
                # substring matching flags every real file
                # (core-properties contains "package",
                # thumbnail image/jpeg contains "image").
                _ct_tokens = set(re.split(
                    r"[^a-z0-9]+", _ctype))
                if (_type.rsplit("/", 1)[-1].startswith(
                        _needle)
                        or (any(_t.startswith(_needle)
                                for _t in _ct_tokens)
                            and _needle != "image")) \
                        and "core-properties" not in _ctype \
                        and "extended-properties" not in _ctype \
                        and "custom-properties" not in _ctype \
                        and "thumbnail" not in _ctype \
                        and "relationships" not in _ctype \
                        and _label not in unread:
                    unread.append(_label)
            if _attrs.get("targetmode", "").casefold() \
                    == "external" and \
                    "external relationship" not in unread:
                unread.append("external relationship")
            if _low.endswith(".rels") and \
                    _local(_rel.tag) == "Relationship":
                _rid = _rel.get("Id")
                _sig = (_rel.get("Type", ""),
                        _rel.get("Target", ""),
                        _rel.get("TargetMode", ""))
                if _rid is not None:
                    if _rid in _seen_rel_ids and \
                            _seen_rel_ids[_rid] != _sig:
                        raise ValueError(
                            f"duplicate relationship id "
                            f"{_rid!r} in {_part}; the "
                            "workbook is corrupt")
                    _seen_rel_ids[_rid] = _sig
                # Resolve target against the rels part's
                # source folder for orphan detection.
                import posixpath as _pp0
                _src_dir = _pp0.dirname(
                    _pp0.dirname(_part)) \
                    if "/_rels/" in _part else ""
                _tgt = _rel.get("Target", "")
                if _tgt and _rel.get("TargetMode") != "External":
                    _resolved = _pp0.normpath(
                        _tgt.lstrip("/") if _tgt.startswith("/")
                        else _pp0.join(_src_dir, _tgt))
                    _all_rel_targets.add(_resolved.casefold())
                if _part == "_rels/.rels":
                    _package_rels.append(_rel)

    def _rich_text(elem, _top=True):
        parts = []
        for child in elem:
            if _local(child.tag) == "rPh":
                continue  # phonetic guide, not the value
            if _local(child.tag) == "r":
                # An invisible run (white / near-zero font)
                # appended to a label is not part of the
                # label a reader sees; keeping it breaks
                # label matching (Total + white "x").
                _invisible = False
                for _rpr in _children(child, "rPr"):
                    for _e in _rpr.iter():
                        if _local(_e.tag) == "color" and \
                                (_e.get("rgb") or "").upper() \
                                .endswith("FFFFFF"):
                            _invisible = True
                        if _local(_e.tag) == "sz":
                            try:
                                if float(_e.get("val")) <= 1:
                                    _invisible = True
                            except (TypeError, ValueError):
                                pass
                if _invisible:
                    continue
            if _local(child.tag) == "t":
                parts.append(child.text or "")
            else:
                parts.append(_rich_text(child, False))
        # OOXML _xHHHH_ escapes encode characters XML
        # cannot carry; an undecoded "_x005F_" disguises
        # a label ("Total_x005F_" is "Total_").
        text = "".join(parts)
        if not _top:
            return text
        return re.sub(
            r"_x([0-9A-Fa-f]{4})_",
            lambda m: chr(int(m.group(1), 16)), text)
    # Package validation: [Content_Types].xml and the
    # package relationships decide which part is the
    # workbook. Reading a hard-coded xl/workbook.xml while
    # _rels/.rels points at xl/real/workbook.xml checks a
    # decoy and reports the real workbook clean.
    if "[Content_Types].xml" not in names:
        raise ValueError(
            "workbook has no [Content_Types].xml; it is not "
            "a valid OOXML package")
    if "_rels/.rels" not in names:
        raise ValueError(
            "workbook has no _rels/.rels; it is not a valid "
            "OOXML package")
    _office_docs = [
        r for r in _package_rels
        if (r.get("Type") or "").endswith("/officeDocument")]
    if len(_office_docs) != 1:
        raise ValueError(
            "package relationships must name exactly one "
            "officeDocument workbook part; the workbook "
            "is corrupt")
    _od = _office_docs[0]
    if _od.get("TargetMode") == "External" or \
            not _od.get("Target"):
        raise ValueError(
            "officeDocument relationship is external or "
            "empty; the workbook is corrupt")
    import posixpath as _pp
    workbook_part = _pp.normpath(
        _od.get("Target").lstrip("/"))
    if workbook_part.startswith("../") or \
            workbook_part not in names:
        raise ValueError(
            f"workbook part {workbook_part!r} named by "
            "_rels/.rels is missing from the file")
    _ct_root = _xml_fromstring(_zip_read(zf, "[Content_Types].xml"))
    _wb_ctype = None
    for _ov in _ct_root.iter():
        if _local(_ov.tag) == "Override" and \
                (_ov.get("PartName") or "").lstrip("/") \
                .casefold() == workbook_part.casefold():
            _wb_ctype = (_ov.get("ContentType") or "").casefold()
    if _wb_ctype is None or not (
            "spreadsheetml.sheet.main" in _wb_ctype
            or "macroenabled.main" in _wb_ctype
            or "spreadsheetml.template.main" in _wb_ctype):
        raise ValueError(
            f"workbook part {workbook_part!r} has no "
            "spreadsheet main content type in "
            "[Content_Types].xml; the workbook is corrupt")
    _wb_dir = _pp.dirname(workbook_part)
    _wb_rels_part = (_wb_dir + "/_rels/"
                     + _pp.basename(workbook_part) + ".rels") \
        if _wb_dir else "_rels/" + workbook_part + ".rels"
    rels = {}
    rel_types = {}
    if _wb_rels_part in names:
        rel_root = _xml_fromstring(_zip_read(zf, _wb_rels_part))
        for rel in rel_root:
            if rel.get("Id") in rels and \
                    rels[rel.get("Id")] != rel.get("Target", ""):
                raise ValueError(
                    f"duplicate relationship id "
                    f"{rel.get('Id')!r}; the workbook "
                    "is corrupt")
            rels[rel.get("Id")] = rel.get("Target", "")
            rel_types[rel.get("Id")] = rel.get("Type", "")

    def _rel_part(type_suffix, conventional):
        """Part for a workbook relationship type; the rel
        target wins over the conventional path (a decoy at
        the conventional path must not be read instead)."""
        for _rid, _type in rel_types.items():
            if _type.endswith(type_suffix):
                _t = rels.get(_rid, "")
                _part = _pp.normpath(
                    _t.lstrip("/") if _t.startswith("/")
                    else _pp.join(_wb_dir, _t))
                if _part not in names:
                    raise ValueError(
                        f"{type_suffix} part {_part!r} is "
                        "referenced but missing from the "
                        "file; the workbook is corrupt")
                return _part
        return conventional if conventional in names else None

    shared: list[str] = []
    _shared_part = _rel_part(
        "/sharedStrings", "xl/sharedStrings.xml")
    if _shared_part is not None:
        _check_deadline()
        root = _xml_fromstring(_zip_read(zf, _shared_part))
        for _si_i, si in enumerate(_children(root, "si")):
            if _si_i % 4096 == 0:
                _check_deadline()
            if _si_i >= MAX_CELLS:
                raise ValueError(
                    "more shared strings than the cell cap; "
                    "over the resource cap")
            shared.append(_rich_text(si))

    # sheet name -> worksheet part, via workbook + rels
    wb = _xml_fromstring(_zip_read(zf, workbook_part))
    sheets_meta = []
    _sheet_ids, _sheet_rids = set(), set()
    for sh in wb.iter():
        if _local(sh.tag) != "sheet":
            continue
        if sh.get("sheetId") is not None:
            if sh.get("sheetId") in _sheet_ids:
                raise ValueError(
                    f"duplicate sheetId "
                    f"{sh.get('sheetId')!r}; the workbook "
                    "is corrupt")
            _sheet_ids.add(sh.get("sheetId"))
        rid = next((v for k, v in sh.attrib.items()
                    if _local(k) == "id"), None)
        if rid is not None:
            if rid in _sheet_rids:
                raise ValueError(
                    f"duplicate sheet relationship id "
                    f"{rid!r}; the workbook is corrupt")
            _sheet_rids.add(rid)
        target = rels.get(rid, "")
        part = _pp.normpath(
            target.lstrip("/") if target.startswith("/")
            else _pp.join(_wb_dir, target))
        if part.startswith("../") or part == "..":
            raise ValueError(
                f"worksheet target {target!r} escapes "
                "the workbook package")
        sheets_meta.append((sh.get("name", "Sheet"), part,
                            sh.get("state", "visible")))
    _sheet_parts_seen = set()
    for _name, _part, _state in sheets_meta:
        if _part.casefold() in _sheet_parts_seen:
            raise ValueError(
                f"two worksheets share part {_part!r}; "
                "the workbook is corrupt")
        _sheet_parts_seen.add(_part.casefold())
    # Orphan table parts no relationship points at are
    # never read; a referenced table is checked, an
    # orphan must not pass silently.
    for _part in sorted(names):
        _low = _part.casefold()
        if (_low.startswith("xl/tables/")
                or _low == "xl/tablestyles.xml") and \
                _low not in _all_rel_targets and \
                "orphan table part" not in unread:
            unread.append("orphan table part")
    _sheet_names_seen = set()
    for _name, _part, _state in sheets_meta:
        if _name.casefold() in _sheet_names_seen:
            raise ValueError(
                f"duplicate worksheet name {_name!r}; "
                "the workbook is corrupt")
        _sheet_names_seen.add(_name.casefold())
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
            # A duplicate defined name silently overwriting
            # the first hides a broken/external target behind
            # a good one (or vice versa): differing duplicates
            # are corrupt, identical ones are harmless.
            if local is not None:
                if not local.lstrip("-").isdigit() or not (
                        0 <= int(local) < len(sheets_meta)):
                    raise ValueError(
                        f"defined name {dn.get('name')!r} "
                        f"has invalid localSheetId "
                        f"{local!r}; the workbook is corrupt")
                _scope = local_names.setdefault(int(local), {})
            else:
                _scope = global_names
            if key in _scope and _scope[key] != dn.text.strip():
                raise ValueError(
                    f"duplicate defined name "
                    f"{dn.get('name')!r} with different "
                    "targets; the workbook is corrupt")
            _scope[key] = dn.text.strip()
            _dn_name = dn.get("name")
            if (dn.get("hidden") in ("1", "true")
                    or dn.get("function") in ("1", "true")
                    or dn.get("xlm") in ("1", "true")) and not (
                    _dn_name.casefold().startswith("_xlnm")
                    or _dn_name.casefold().startswith("print_")):
                _lbl = f"hidden defined name {_dn_name}"
                if _lbl not in unread:
                    unread.append(_lbl)
            if len(dn.text.strip()) > MAX_FORMULA_CHARS and \
                    "over-long defined-name formula" \
                    not in unread:
                unread.append(
                    "over-long defined-name formula")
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
    style_format_codes = {}
    _font_rgb = {}
    _fill_rgb = {}
    style_currency: dict[int, str] = {}
    style_is_date: set[int] = set()
    style_is_percent: set[int] = set()
    dxf_hidden: set[int] = set()
    _cell_xf_count = 0
    dxf_hidden_formats: dict[int, str] = {}
    _dxf_count = 0
    _styles_part = _rel_part("/styles", "xl/styles.xml")
    if _styles_part is not None:
        styles = _xml_fromstring(_zip_read(zf, _styles_part))
        if any(_local(e.tag) == "extLst"
               for e in styles.iter()) and \
                "styles extension (extLst)" not in unread:
            unread.append("styles extension (extLst)")
        formats = {}
        _num_fmts = _find(styles, "numFmts")
        if _num_fmts is not None:
            for nf in _children(_num_fmts, "numFmt"):
                formats[nf.get("numFmtId")] = \
                    nf.get("formatCode", "")
        # A dxf numFmt reusing a cell format id with a
        # different code must not overwrite the cell format
        # (that un-hides a ;;; cell); dxf codes stay in
        # dxf_hidden_formats, conflicts are disclosed.
        _dxfs_pre = _find(styles, "dxfs")
        if _dxfs_pre is not None:
            for _dxf in _children(_dxfs_pre, "dxf"):
                for _nf in _dxf.iter():
                    if _local(_nf.tag) == "numFmt" and \
                            _nf.get("numFmtId") in formats and \
                            formats[_nf.get("numFmtId")] != \
                            _nf.get("formatCode", "") and \
                            "dxf number-format id conflict" \
                            not in unread:
                        unread.append(
                            "dxf number-format id conflict")
        fonts = _find(styles, "fonts")
        white_fonts = set()
        if fonts is not None:
            for i, font in enumerate(_children(fonts, "font")):
                for _sz in font.iter():
                    if _local(_sz.tag) == "sz":
                        try:
                            if float(_sz.get("val")) <= 1:
                                white_fonts.add(i)
                        except (TypeError, ValueError):
                            pass
                for color in font.iter():
                    if _local(color.tag) == "color":
                        rgb = (color.get("rgb") or "").upper()
                        _font_rgb[i] = _color_key(color)
                        if rgb.endswith("FFFFFF") and len(rgb) >= 6:
                            white_fonts.add(i)
                        elif len(rgb) == 8:
                            try:
                                if all(int(rgb[j:j + 2], 16) >= 240
                                       for j in (2, 4, 6)):
                                    white_fonts.add(i)
                            except ValueError:
                                pass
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
                _pat = next((e.get("patternType") for e in
                             fill.iter()
                             if _local(e.tag) == "patternFill"),
                            None)
                if _pat in (None, "none"):
                    continue
                for color in fill.iter():
                    if _local(color.tag) in ("fgColor", "bgColor"):
                        rgb = (color.get("rgb") or "").upper()
                        if _local(color.tag) == (
                                "fgColor" if _pat == "solid"
                                else "bgColor"):
                            _fill_rgb[i] = _color_key(color)
                        if _pat == "solid" and _local(
                                color.tag) == "bgColor":
                            continue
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
        _style_xfs = []
        _csx = _find(styles, "cellStyleXfs")
        if _csx is not None:
            _style_xfs = _children(_csx, "xf")
        xfs = _find(styles, "cellXfs")
        if xfs is not None:
            _cell_xf_count = len(_children(xfs, "xf"))
            for i, xf in enumerate(_children(xfs, "xf")):
                fmt_id = xf.get("numFmtId", "")
                font_id = xf.get("fontId", "")
                fill_id = xf.get("fillId", "")
                _xfid = xf.get("xfId")
                if _xfid is not None:
                    if not _xfid.isdigit() or \
                            int(_xfid) >= len(_style_xfs):
                        if "dangling style xfId" not in unread:
                            unread.append("dangling style xfId")
                    else:
                        _base = _style_xfs[int(_xfid)]
                        # Inherit fields the cell xf does not
                        # apply: a default cell xf over a
                        # ;;;/white named style still hides.
                        if xf.get("applyNumberFormat") \
                                in ("0", "false") or (
                                xf.get("applyNumberFormat")
                                is None
                                and fmt_id in ("", "0")):
                            fmt_id = _base.get("numFmtId", fmt_id)
                        if xf.get("applyFont") \
                                in ("0", "false") or (
                                xf.get("applyFont") is None
                                and font_id in ("", "0")):
                            font_id = _base.get("fontId", font_id)
                        if xf.get("applyFill") \
                                in ("0", "false") or (
                                xf.get("applyFill") is None
                                and fill_id in ("", "0")):
                            fill_id = _base.get("fillId", fill_id)
                code = formats.get(fmt_id, "")
                if code:
                    style_format_codes[i] = code
                if _format_hides(code):
                    hidden_format_styles.add(i)
                if font_id.isdigit() and int(font_id) in white_fonts \
                        and not (fill_id.isdigit()
                                 and int(fill_id) in dark_fills):
                    hidden_format_styles.add(i)
                if font_id.isdigit() and fill_id.isdigit() and \
                        _font_rgb.get(int(font_id)) and \
                        _font_rgb.get(int(font_id)) == \
                        _fill_rgb.get(int(fill_id)):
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
            _dxf_count = len(_children(dxfs, "dxf"))
            for i, dxf in enumerate(_children(dxfs, "dxf")):
                # Only a white *font* (or hiding numFmt) hides a
                # value; a white fill or border does not. White
                # on a dark dxf fill is visible, not hidden.
                dxf_dark = False
                _dxf_fill_rgb = None
                for fill in _children(dxf, "fill"):
                    for elem in fill.iter():
                        if _local(elem.tag) in ("fgColor",
                                                "bgColor"):
                            rgb = (elem.get("rgb") or "").upper()
                            if len(rgb) == 8:
                                _dxf_fill_rgb = rgb
                                try:
                                    if sum(int(rgb[j:j + 2], 16)
                                           for j in (2, 4, 6)) < 384:
                                        dxf_dark = True
                                except ValueError:
                                    pass
                for font in _children(dxf, "font"):
                    for elem in font.iter():
                        if _local(elem.tag) == "sz":
                            try:
                                if float(elem.get("val")) <= 2:
                                    dxf_hidden.add(i)
                            except (TypeError, ValueError):
                                pass
                        if _local(elem.tag) == "color" \
                                and not dxf_dark:
                            rgb = (elem.get("rgb") or "").upper()
                            _near_white = False
                            if len(rgb) == 8:
                                try:
                                    _near_white = all(
                                        int(rgb[j:j + 2], 16)
                                        >= 235
                                        for j in (2, 4, 6))
                                except ValueError:
                                    pass
                            if (rgb.endswith("FFFFFF")
                                    and len(rgb) >= 6) \
                                    or _near_white \
                                    or (rgb and rgb
                                        == _dxf_fill_rgb) \
                                    or elem.get("indexed") == "9" \
                                    or elem.get("theme") == "0":
                                dxf_hidden.add(i)
                for elem in dxf.iter():
                    if _local(elem.tag) == "numFmt":
                        _dxf_code = elem.get("formatCode", "")
                        # Segmented/conditional codes ([White]0;-0,
                        # [>100][White]0;0) hide only some values;
                        # keep the code and judge per cell value
                        # instead of requiring every section white.
                        if _dxf_code and any(
                                _section_hides(sec)
                                for sec in _split_format_sections(
                                    _dxf_code)):
                            _font_hides = i in dxf_hidden
                            dxf_hidden.add(i)
                            if not _font_hides and not _format_hides(
                                    _dxf_code):
                                dxf_hidden_formats[i] = _dxf_code
    for _elem in wb.iter():
        _tag = _local(_elem.tag)
        if _tag == "workbookView":
            if _elem.get("showSheetTabs") in ("0", "false") \
                    or _elem.get("tabRatio") in ("0", "0.0") \
                    or _elem.get("visibility") == "hidden":
                if "hidden workbook view (sheet tabs)" \
                        not in unread:
                    unread.append(
                        "hidden workbook view (sheet tabs)")
            _at = _elem.get("activeTab")
            if _at is not None and (
                    not _at.isdigit()
                    or int(_at) >= max(1, len(sheets_meta))):
                if "workbook view activeTab out of range" \
                        not in unread:
                    unread.append(
                        "workbook view activeTab out of range")
        elif _tag == "calcPr":
            if _elem.get("fullPrecision") in ("0", "false") \
                    and "calcPr fullPrecision=0" not in unread:
                unread.append("calcPr fullPrecision=0")
            if _elem.get("calcMode") == "manual" and \
                    "manual calculation mode" not in unread:
                unread.append("manual calculation mode")
        elif _tag in ("pivotCache", "slicerCache",
                      "timelineCache"):
            # A cache declaration is unread content by
            # itself; a missing/dangling r:id or a wrong
            # relationship type must not check clean.
            _rid = next((v for k, v in _elem.attrib.items()
                         if _local(k) == "id"), None)
            _expect = {
                "pivotCache": "/pivotcachedefinition",
                "slicerCache": "/slicercache",
                "timelineCache": "/timelinecache"}[_tag]
            if _rid is None:
                _lbl = f"{_tag} declaration without r:id"
            elif _rid not in rels:
                _lbl = f"dangling {_tag} declaration"
            elif not rel_types.get(_rid, "").casefold() \
                    .endswith(_expect):
                _lbl = f"{_tag} relationship type"
            else:
                _lbl = f"{_tag} cache declaration"
            if _lbl not in unread:
                unread.append(_lbl)
        elif _tag == "extLst":
            for _sub in _elem.iter():
                if _local(_sub.tag) not in (
                        "extLst", "ext", "slicerCaches",
                        "slicerCache", "timelineCaches",
                        "timelineCache", "pivotCaches",
                        "pivotCache") and \
                        "workbook extension (extLst)" \
                        not in unread:
                    unread.append(
                        "workbook extension (extLst)")
    full_calc = any(
        _local(elem.tag) == "calcPr"
        and elem.get("fullCalcOnLoad") in ("1", "true")
        for elem in wb.iter())
    date1904 = any(
        _local(elem.tag) == "workbookPr"
        and (elem.get("date1904") or "").strip().casefold()
        in ("1", "true", "on")
        for elem in wb.iter())
    sheets = []
    total_cells = 0
    # Table names are workbook-scoped, and CF/DV formulas are
    # validated while their sheet is parsed: pre-scan every
    # sheet's tables so a cross-sheet structured reference
    # validates against the real table, not as missing.
    _prescan_tables = {}
    _all_table_entries = {}
    for _pname, _ppart, _pstate in sheets_meta:
        if _ppart not in names:
            continue
        _pt, _pf, _ps, _pu = _sheet_tables(zf, names, _ppart)
        _prescan_tables[_ppart] = (_pt, _pf, _ps, _pu)
        for _tk, _tv in _pt.items():
            _entry = _tv + (_pname,)
            if _tk in _all_table_entries and \
                    _all_table_entries[_tk] != _entry:
                raise ValueError(
                    f"duplicate table name {_tk!r} with "
                    "different ranges; the workbook is corrupt")
            _all_table_entries[_tk] = _entry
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
        sheet.qualified_names = {
            sheets_meta[i][0].casefold(): set(names_)
            for i, names_ in local_names.items()
            if i < len(sheets_meta)}
        sheet.qualified_targets = {
            sheets_meta[i][0].casefold(): dict(names_)
            for i, names_ in local_names.items()
            if i < len(sheets_meta)}
        sheet.global_names = dict(global_names)
        sheet.full_calc_on_load = full_calc
        sheet.date1904 = date1904
        if sheet_index == 0:
            sheet.unread_parts = list(unread)
        sheet.tables, _table_filter, sheet.table_specs, \
            _table_unread = _prescan_tables[part]
        for _lbl in _table_unread:
            if _lbl not in sheet.unread_parts:
                sheet.unread_parts.append(_lbl)
        sheet.tables = dict(_all_table_entries)
        if _table_filter:
            sheet.has_active_filter = True
        rels_part = (part.rsplit("/", 1)[0] + "/_rels/"
                     + part.rsplit("/", 1)[1] + ".rels")
        if rels_part in names:
            rel_root = _xml_fromstring(_zip_read(zf, rels_part))
            if any("hyperlink" in (rel.get("Type") or "")
                   and rel.get("TargetMode") == "External"
                   for rel in rel_root):
                sheet.unread_parts.append(
                    "external hyperlink relationship")
        root = _xml_fromstring(_zip_read(zf, part))
        _sheet_rel_ids = set()
        if rels_part in names:
            _sheet_rel_ids = {
                rel.get("Id") for rel in
                _xml_fromstring(_zip_read(zf, rels_part))}
        _wb_names_hl = {n.casefold()
                        for n, _p, _st in sheets_meta}
        for elem in root.iter():
            if _local(elem.tag) != "hyperlink":
                continue
            rid = next((v for k, v in elem.attrib.items()
                        if _local(k) == "id"), None)
            location = elem.get("location") or ""
            bad_hl = False
            _hl_ref = elem.get("ref") or ""
            _hl_b = _range_bounds(_hl_ref)
            if _hl_b is None:
                _m = _REF_TOKEN.fullmatch(_hl_ref)
                _hl_b = _ref_bounds(_m) if _m else None
            if _hl_b is None or not (
                    1 <= _hl_b[0] and _hl_b[1] <= 1048576
                    and 1 <= _hl_b[2] and _hl_b[3] <= 16384):
                bad_hl = True
            if rid and rid not in _sheet_rel_ids:
                bad_hl = True
            if location:
                if "#REF" in location.upper() or re.search(
                        r"://|\\\\|\.(?:xlsx|xlsm|xlsb|csv)\b"
                        r"|^(?:mailto|file|javascript|data|"
                        r"vbscript|tel|sms):",
                        location.strip(), re.I):
                    bad_hl = True
                else:
                    qm = re.match(
                        r"(?:'((?:[^']|'')+)'|([^\s!]+))!",
                        location.lstrip("#"))
                    if qm and (qm.group(1) or qm.group(2)
                               ).replace("''", "'").casefold() \
                            not in _wb_names_hl:
                        bad_hl = True
                    elif qm:
                        _rest = location.lstrip("#")[
                            qm.end():].strip()
                        _sh = (qm.group(1) or qm.group(2)
                               ).replace("''", "'").casefold()
                        if re.fullmatch(
                                r"[A-Za-z_\u4e00-\u9fff]"
                                r"[A-Za-z0-9_.\u4e00-\u9fff]*",
                                _rest) and not _REF_TOKEN \
                                .fullmatch(_rest):
                            _idx = next(
                                (i for i, _m in enumerate(
                                    sheets_meta)
                                 if _m[0].casefold() == _sh),
                                None)
                            if _rest.casefold() not in \
                                    local_names.get(
                                        _idx, {}) and \
                                    _rest.casefold() not in \
                                    global_names:
                                bad_hl = True
            if bad_hl and "broken hyperlink" not in \
                    sheet.unread_parts:
                sheet.unread_parts.append("broken hyperlink")
        # Worksheet extensions (extLst): sparklines live here
        # (x14:sparklineGroups), not in sheetData. Read their
        # data range (f) and location (sqref) and verify both
        # point inside this workbook; an extension this
        # checker does not understand is disclosed, never
        # silently clean. x14 conditional formatting / data
        # validation are handled by their own passes below.
        for ext_lst in root.iter():
            if _local(ext_lst.tag) != "extLst":
                continue
            for _child in ext_lst:
                if _local(_child.tag) != "ext" and \
                        "worksheet extension (extLst)" \
                        not in sheet.unread_parts:
                    sheet.unread_parts.append(
                        "worksheet extension (extLst)")
            for ext in _children(ext_lst, "ext"):
                _kinds = {_local(e.tag) for e in ext.iter()}
                _known = {"ext", "sparklineGroups",
                          "sparklineGroup", "sparklines",
                          "sparkline", "f",
                          "colorSeries", "colorNegative",
                          "colorMarkers", "colorFirst",
                          "colorLast", "colorHigh",
                          "colorLow",
                          "sqref", "conditionalFormatting",
                          "cfRule", "formula", "dataValidation",
                          "dataValidations", "formula1",
                          "formula2"}
                # CF/DV subtrees carry their own children;
                # anything else unknown beside a known
                # label is still unread payload.
                _has_cf_dv = bool(_kinds & {
                    "conditionalFormatting", "dataValidation"})
                if not _has_cf_dv and _kinds - _known and \
                        "worksheet extension (extLst)" \
                        not in sheet.unread_parts:
                    sheet.unread_parts.append(
                        "worksheet extension (extLst)")
                if "sparklineGroups" in _kinds and not any(
                        _local(e.tag) == "sparkline"
                        for e in ext.iter()):
                    if "sparkline reference" not in \
                            sheet.unread_parts:
                        sheet.unread_parts.append(
                            "sparkline reference")
                if "sparklineGroups" in _kinds:
                    for spark in ext.iter():
                        if _local(spark.tag) != "sparkline":
                            continue
                        _fs = [(e.text or "").strip()
                               for e in spark.iter()
                               if _local(e.tag) == "f"]
                        _f = _fs[0] if _fs else ""
                        _sq = next(
                            ((e.text or "").strip()
                             for e in spark.iter()
                             if _local(e.tag) == "sqref"), "")
                        _bad_spark = not _f or not _sq \
                            or any("#REF" in _x.upper()
                                   or "[" in _x
                                   for _x in _fs)
                        if not _bad_spark:
                            _qm = re.match(
                                r"(?:'((?:[^']|'')+)'|"
                                r"([^\s!]+))!(.+)$", _f)
                            _range = _f
                            if _qm:
                                if (_qm.group(1) or _qm.group(2)
                                        ).replace(
                                            "''", "'").casefold() \
                                        not in _wb_names_hl:
                                    _bad_spark = True
                                _range = _qm.group(3)
                            _b = _range_bounds(_range)
                            if _b is None:
                                _m = _REF_TOKEN.fullmatch(_range)
                                _b = _ref_bounds(_m) if _m else None
                            if _b is None or not (
                                    1 <= _b[0]
                                    and _b[1] <= 1048576
                                    and 1 <= _b[2]
                                    and _b[3] <= 16384):
                                _bad_spark = True
                            _sb = _range_bounds(_sq)
                            if _sb is None:
                                _m = _REF_TOKEN.fullmatch(_sq)
                                _sb = _ref_bounds(_m) if _m else None
                            if _sb is None or not (
                                    1 <= _sb[0]
                                    and _sb[1] <= 1048576
                                    and 1 <= _sb[2]
                                    and _sb[3] <= 16384):
                                _bad_spark = True
                        if _bad_spark and "sparkline reference" \
                                not in sheet.unread_parts:
                            sheet.unread_parts.append(
                                "sparkline reference")
                elif _kinds & {"conditionalFormatting",
                               "dataValidation"}:
                    continue
                elif "worksheet extension (extLst)" \
                        not in sheet.unread_parts:
                    sheet.unread_parts.append(
                        "worksheet extension (extLst)")
        _col_style_segs: list = []
        _col_style_cache: dict = {}
        _row_styles: dict[int, int] = {}
        for _elem in root.iter():
            _tag = _local(_elem.tag)
            if _tag == "sheetFormatPr":
                _drh = _elem.get("defaultRowHeight")
                _dcw = _elem.get("defaultColWidth")
                try:
                    _tiny = _elem.get("zeroHeight") in \
                        ("1", "true") or (
                        _drh is not None
                        and float(_drh) <= 1.0) or (
                        _dcw is not None
                        and float(_dcw) <= 0.5)
                except ValueError:
                    _tiny = False
                if _tiny and "near-zero default row/column " \
                        "size" not in sheet.unread_parts:
                    sheet.unread_parts.append(
                        "near-zero default row/column size")
            elif _tag in ("oleObjects", "controls", "drawing",
                          "legacyDrawing", "legacyDrawingHF",
                          "background", "tableParts"):
                _lbl = {"oleObjects": "embedded OLE object",
                        "controls": "form-control part",
                        "drawing": "drawing part",
                        "legacyDrawing": "VML drawing part",
                        "legacyDrawingHF": "VML drawing part",
                        "background": "media/image part",
                        "tableParts": None}[_tag]
                if _lbl and _lbl not in sheet.unread_parts:
                    sheet.unread_parts.append(_lbl)
                for _sub in _elem.iter():
                    _rid = next(
                        (v for k, v in _sub.attrib.items()
                         if _local(k) == "id"), None)
                    if _rid is not None and \
                            _rid not in _sheet_rel_ids:
                        _dlbl = f"dangling {_tag} reference"
                        if _dlbl not in sheet.unread_parts:
                            sheet.unread_parts.append(_dlbl)
            elif _tag == "headerFooter":
                for _sub in _elem:
                    _txt = "".join(_sub.itertext())
                    _txt = re.sub(r"&[A-Za-z0-9]", "", _txt)
                    if (re.search(r"\d", _txt)
                            or is_total_label(_txt.strip())) \
                            and \
                            "header/footer text" not in \
                            sheet.unread_parts:
                        sheet.unread_parts.append(
                            "header/footer text")
            elif _tag == "sheetView":
                _zoom = _elem.get("zoomScale")
                try:
                    _tiny_zoom = _zoom is not None and \
                        float(_zoom) <= 30
                except ValueError:
                    _tiny_zoom = False
                _tl = _elem.get("topLeftCell") or ""
                _tlm = re.fullmatch(
                    r"\$?([A-Za-z]{1,3})\$?(\d+)", _tl)
                _far = bool(_tlm) and (
                    int(_tlm.group(2)) >= 10000
                    or col_to_num(_tlm.group(1)) >= 100)
                if (_elem.get("showFormulas") in ("1", "true")
                        or _tiny_zoom or _far) and \
                        "sheet view hides the data area" \
                        not in sheet.unread_parts:
                    sheet.unread_parts.append(
                        "sheet view hides the data area")
            elif _tag == "pageSetup":
                _scale = _elem.get("scale")
                try:
                    _tiny_scale = _scale is not None and \
                        float(_scale) <= 30
                except ValueError:
                    _tiny_scale = False
                if _tiny_scale and "print scale shrinks " \
                        "the sheet" not in sheet.unread_parts:
                    sheet.unread_parts.append(
                        "print scale shrinks the sheet")
            elif _tag == "row" and \
                    _elem.get("customFormat") in ("1", "true") \
                    and (_elem.get("s") or "").isdigit() \
                    and (_elem.get("r") or "").isdigit():
                _row_styles[int(_elem.get("r"))] = \
                    int(_elem.get("s"))
        cols = _find(root, "cols")
        if cols is not None:
            for col in _children(cols, "col"):
                if (col.get("style") or "").isdigit():
                    _lo = max(1, int(col.get("min", 1)))
                    _hi = min(16384, int(col.get("max", 1)))
                    _col_style_segs.append(
                        (_lo, _hi, int(col.get("style"))))
                width = col.get("width")
                zero_width = False
                if width is not None:
                    try:
                        zero_width = float(width) <= 0.5
                    except ValueError:
                        zero_width = False
                # width="0" without hidden="1" is just as invisible.
                if col.get("hidden") in ("1", "true") or zero_width:
                    lo = max(1, int(col.get("min", 1)))
                    hi = min(16384, int(col.get("max", 1)))
                    sheet.hidden_cols.add_range(lo, hi)
        for elem in root.iter():
            if _local(elem.tag) in ("autoFilter", "sortState"):
                _af_ref = elem.get("ref")
                _af_b = _range_bounds(_af_ref) if _af_ref \
                    else None
                if _af_ref is not None and _af_b is None:
                    _m = _REF_TOKEN.fullmatch(_af_ref)
                    _af_b = _ref_bounds(_m) if _m else None
                if _af_b is None or not (
                        1 <= _af_b[0] and _af_b[1] <= 1048576
                        and 1 <= _af_b[2] and _af_b[3] <= 16384):
                    _lbl = f"{_local(elem.tag)} range"
                    if _lbl not in sheet.unread_parts:
                        sheet.unread_parts.append(_lbl)
                elif _local(elem.tag) == "autoFilter":
                    for _fc in _children(elem, "filterColumn"):
                        _cid = _fc.get("colId")
                        if not (_cid or "").isdigit() or \
                                int(_cid) > _af_b[3] - _af_b[2]:
                            if "autoFilter colId" not in \
                                    sheet.unread_parts:
                                sheet.unread_parts.append(
                                    "autoFilter colId")
                else:
                    for _sc in _children(elem, "sortCondition"):
                        _sc_ref = _sc.get("ref") or ""
                        _sc_b = _range_bounds(_sc_ref)
                        if _sc_b is None:
                            _m = _REF_TOKEN.fullmatch(_sc_ref)
                            _sc_b = _ref_bounds(_m) if _m \
                                else None
                        if _sc_b is None or not (
                                _af_b[0] <= _sc_b[0]
                                and _sc_b[1] <= _af_b[1]
                                and _af_b[2] <= _sc_b[2]
                                and _sc_b[3] <= _af_b[3]):
                            if "sortState condition range" \
                                    not in sheet.unread_parts:
                                sheet.unread_parts.append(
                                    "sortState condition range")
            if _local(elem.tag) == "autoFilter":
                # Dropdowns alone hide nothing; criteria do. Rows
                # a filter excludes are normally marked hidden,
                # but generated files may carry criteria without
                # the hidden flags, so SUM silently includes them.
                if _filter_has_criteria(elem):
                    sheet.has_active_filter = True
        # (bounds, operator, threshold) — a conditional format
        # only hides cells that meet its condition. cellIs
        # rules are evaluated per cell; other rule types are
        # not guessed at.
        cf_hidden_ranges = []
        for elem in root.iter():
            if _local(elem.tag) == "conditionalFormatting":
                _cf_sqref = elem.get("sqref") or " ".join(
                    (_e.text or "") for _e in elem.iter()
                    if _local(_e.tag) == "sqref")
                if not _cf_sqref.split() or not _children(
                        elem, "cfRule"):
                    if "conditional-format range" not in \
                            sheet.unread_parts:
                        sheet.unread_parts.append(
                            "conditional-format range")
                for _ref in _cf_sqref.split():
                    _qm = re.match(
                        r"(?:'((?:[^']|'')+)'|([^\s!]+))!(.+)$",
                        _ref)
                    if _qm and (_qm.group(1)
                                or _qm.group(2)).replace(
                                    "''", "'").casefold() not in \
                            {n.casefold() for n, _p, _st
                             in sheets_meta}:
                        if "conditional-format range" not in \
                                sheet.unread_parts:
                            sheet.unread_parts.append(
                                "conditional-format range")
                for rule in _children(elem, "cfRule"):
                    # A broken CF formula is workbook rot even
                    # when its format does not hide values, and
                    # a dxfId pointing nowhere means the rule's
                    # effect cannot be told: neither is clean.
                    _cf_formulas = [
                        (_f.text or "").strip()
                        for _f in rule.iter()
                        if _local(_f.tag) in ("formula", "f")
                        and _f.text]
                    _cf_formulas += [
                        _e.get("val") for _e in rule.iter()
                        if _local(_e.tag) == "cfvo"
                        and _e.get("type") == "formula"
                        and _e.get("val")]
                    sheet.cf_dv_formulas.extend(_cf_formulas)
                    for _ft in _cf_formulas:
                        _scrub = _scrub_strings(_ft)
                        if _formula_rot(
                                _ft, sheet.defined_names,
                                sheet.tables,
                                qualified=sheet.qualified_names,
                                qualified_targets=sheet.qualified_targets) or \
                                _volatile_via_names(
                                    _ft, sheet.defined_names,
                                    sheet.qualified_targets) or \
                                _unguarded_fault(_scrub) \
                                or any(
                                (q.group(1) or q.group(2)
                                 ).replace("''", "'").casefold()
                                not in {n.casefold()
                                        for n, _p, _s
                                        in sheets_meta}
                                for q in re.finditer(
                                    r"(?:'((?:[^']|'')+)'|"
                                    r"([A-Za-z_\u4e00-\u9fff]"
                                    r"[A-Za-z0-9_.\u4e00-\u9fff]*))!",
                                    _scrub)):
                            if "conditional-format formula" \
                                    not in sheet.unread_parts:
                                sheet.unread_parts.append(
                                    "conditional-format formula")
                    _op = rule.get("operator")
                    _n_formulas = len([
                        _f for _f in rule.iter()
                        if _local(_f.tag) in ("formula", "f")
                        and _f.text])
                    if rule.get("type") in (None, "cellIs") and (
                            _op not in (None, "lessThan",
                                        "lessThanOrEqual",
                                        "equal", "notEqual",
                                        "greaterThanOrEqual",
                                        "greaterThan", "between",
                                        "notBetween")
                            or (_op in ("between", "notBetween")
                                and _n_formulas < 2)):
                        if "conditional-format operator" \
                                not in sheet.unread_parts:
                            sheet.unread_parts.append(
                                "conditional-format operator")
                    if rule.get("stopIfTrue") in ("1", "true"):
                        if "conditional-format stopIfTrue" \
                                not in sheet.unread_parts:
                            sheet.unread_parts.append(
                                "conditional-format stopIfTrue")
                    _sqref = elem.get("sqref") or " ".join(
                        (_e.text or "") for _e in elem.iter()
                        if _local(_e.tag) == "sqref")
                    for _ref in _sqref.split():
                        _b = _range_bounds(_ref)
                        if _b is None:
                            _m = _REF_TOKEN.fullmatch(_ref)
                            _b = _ref_bounds(_m) if _m else None
                        if _b is None or not (
                                1 <= _b[0] and _b[1] <= 1048576
                                and 1 <= _b[2]
                                and _b[3] <= 16384):
                            if "conditional-format range" \
                                    not in sheet.unread_parts:
                                sheet.unread_parts.append(
                                    "conditional-format range")
                    if rule.get("type") in ("dataBar", "iconSet"):
                        for _sub in rule.iter():
                            if _local(_sub.tag) in (
                                    "dataBar", "iconSet") and \
                                    _sub.get("showValue") in (
                                        "0", "false"):
                                _lbl = ("conditional-format "
                                        + str(rule.get("type"))
                                        + " showValue=0 hides "
                                        "the value")
                                if _lbl not in sheet.unread_parts:
                                    sheet.unread_parts.append(_lbl)
                    dxf_id = rule.get("dxfId", "")
                    if dxf_id and not (
                            dxf_id.isdigit()
                            and int(dxf_id) < _dxf_count):
                        if "conditional-format style" \
                                not in sheet.unread_parts:
                            sheet.unread_parts.append(
                                "conditional-format style")
                        continue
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
                    for ref in _sqref.split():
                        bounds = _range_bounds(ref)
                        if bounds is None:
                            m = _REF_TOKEN.fullmatch(ref)
                            bounds = _ref_bounds(m) if m else None
                        if bounds:
                            cf_hidden_ranges.append(
                                (bounds, operator, threshold,
                                 dxf_hidden_formats.get(
                                     int(dxf_id))))
                        elif "conditional-format range" \
                                not in sheet.unread_parts:
                            sheet.unread_parts.append(
                                "conditional-format range")
        _wb_sheet_names = {n.casefold()
                           for n, _p, _st in sheets_meta}
        sheet.workbook_sheets = _wb_sheet_names
        sheet.qualified_names = {
            sheets_meta[i][0].casefold(): set(names_)
            for i, names_ in local_names.items()
            if i < len(sheets_meta)}
        sheet.qualified_targets = {
            sheets_meta[i][0].casefold(): dict(names_)
            for i, names_ in local_names.items()
            if i < len(sheets_meta)}
        sheet.global_names = dict(global_names)
        _xml_values = {}
        _sheet_data = _find(root, "sheetData")
        _dv_next_row = 1
        for _row_elem in (_children(_sheet_data, "row")
                          if _sheet_data is not None else ()):
            try:
                _row_no = int(_row_elem.get("r", _dv_next_row))
            except ValueError:
                _row_no = _dv_next_row
            _dv_next_row = _row_no + 1
            _next_col = 1
            for _ce in _children(_row_elem, "c"):
                _cm = _REF_TOKEN.fullmatch(_ce.get("r") or "")
                _cb = _ref_bounds(_cm) if _cm else None
                if _cb:
                    _next_col = _cb[2] + 1
                else:
                    # No r attribute: position is the order
                    # within the row, as the main parse
                    # infers; skipping it exempts the cell
                    # from DV value checks.
                    _cb = (_row_no, _row_no, _next_col,
                           _next_col)
                    _next_col += 1
                if _ce.get("t") == "inlineStr":
                    # Same value the main parse reads: the
                    # <is> rich text (phonetic rPh excluded),
                    # never a stray <v> beside it.
                    _is = next((e for e in _ce
                                if _local(e.tag) == "is"), None)
                    _xml_values[(_cb[0], _cb[2])] = \
                        _rich_text(_is) if _is is not None \
                        else ""
                    continue
                _ve = next((e for e in _ce
                            if _local(e.tag) == "v"), None)
                if _ve is not None and _ve.text:
                    _raw_v = _ve.text
                    if _ce.get("t") == "s" and \
                            _raw_v.strip().isdigit() and \
                            int(_raw_v) < len(shared):
                        _raw_v = shared[int(_raw_v)]
                    _xml_values[(_cb[0], _cb[2])] = _raw_v
        # Actual cells by column for DV value checks: a
        # sqref of A1:XFD1000 must not enumerate 16M
        # coordinates per rule (and the old 1000-row cap
        # silently skipped violations below it).
        _xml_by_col = {}
        for (_r, _c), _v in _xml_values.items():
            _xml_by_col.setdefault(_c, []).append((_r, _v))
        for _lst in _xml_by_col.values():
            _lst.sort()
        _xml_col_rows = {
            c: [r for r, _v in lst]
            for c, lst in _xml_by_col.items()}
        for elem in root.iter():
            if _local(elem.tag) == "dataValidation":
                # Structure: sqref (attr or x14 xm:sqref
                # child), type/operator, required formulas.
                _dv_sqref = elem.get("sqref") or " ".join(
                    (_e.text or "") for _e in elem.iter()
                    if _local(_e.tag) == "sqref")
                _dv_type = elem.get("type")
                _dv_op = elem.get("operator")
                _f1 = _children(elem, "formula1") + [
                    _e for _e in elem.iter()
                    if _local(_e.tag) == "f"]
                _f2 = _children(elem, "formula2")
                _dv_bad_struct = (
                    not _dv_sqref.split()
                    or _dv_type not in (
                        None, "whole", "decimal", "list", "date",
                        "time", "textLength", "custom", "any")
                    or _dv_op not in (
                        None, "between", "notBetween", "equal",
                        "notEqual", "lessThan", "lessThanOrEqual",
                        "greaterThan", "greaterThanOrEqual")
                    or (_dv_op in ("between", "notBetween")
                        and not _f2)
                    or (_dv_type in ("whole", "decimal", "list",
                                     "date", "time",
                                     "textLength", "custom")
                        and not _f1))
                for _ref in _dv_sqref.split():
                    _b = _range_bounds(_ref)
                    if _b is None:
                        _m = _REF_TOKEN.fullmatch(_ref)
                        _b = _ref_bounds(_m) if _m else None
                    if _b is None or not (
                            1 <= _b[0] and _b[1] <= 1048576
                            and 1 <= _b[2] and _b[3] <= 16384):
                        _dv_bad_struct = True
                if _dv_bad_struct and \
                        "data-validation structure" \
                        not in sheet.unread_parts:
                    sheet.unread_parts.append(
                        "data-validation structure")
                # Current values violating a literal DV rule.
                def _dv_text(_elems):
                    # x14 wraps the formula:
                    # <formula1><xm:f>..</xm:f></formula1>;
                    # the wrapper's own text is empty.
                    for _e in _elems:
                        if (_e.text or "").strip():
                            return _e.text.strip()
                        for _sub in _e.iter():
                            if _local(_sub.tag) == "f" and \
                                    (_sub.text or "").strip():
                                return _sub.text.strip()
                    return ""
                _dv_f1 = _dv_text(_f1)
                _dv_f2 = _dv_text(_f2)
                _dv_lo = parse_number(_dv_f1)
                _dv_hi = parse_number(_dv_f2)
                # A defined-name threshold resolves to its
                # constant; DATE(y,m,d)/TIME(h,m,s) thresholds
                # resolve to serials.
                for _attr in ("lo", "hi"):
                    _txt = _dv_f1 if _attr == "lo" else _dv_f2
                    _val = _dv_lo if _attr == "lo" else _dv_hi
                    if _val is None and _txt:
                        _tgt = sheet.defined_names.get(
                            _txt.casefold())
                        if _tgt is not None:
                            _val = parse_number(
                                _tgt.strip().lstrip("="))
                        _dm = re.fullmatch(
                            r"DATE\((\d+),(\d+),(\d+)\)",
                            _txt, re.I)
                        if _dm:
                            import datetime as _dt
                            _val = (_dt.date(
                                int(_dm.group(1)),
                                int(_dm.group(2)),
                                int(_dm.group(3)))
                                - _dt.date(1899, 12, 30)).days
                        _tm = re.fullmatch(
                            r"TIME\((\d+),(\d+),(\d+)\)",
                            _txt, re.I)
                        if _tm:
                            _val = (int(_tm.group(1)) * 3600
                                    + int(_tm.group(2)) * 60
                                    + int(_tm.group(3))) / 86400
                    if _attr == "lo":
                        _dv_lo = _val
                    else:
                        _dv_hi = _val
                _dv_list = None
                if _dv_type == "list" and len(_dv_f1) >= 2 \
                        and _dv_f1[0] == '"' \
                        and _dv_f1[-1] == '"':
                    _dv_list = [x.strip() for x in
                                _dv_f1[1:-1].split(",")]
                elif _dv_type == "list" and _dv_f1:
                    # Range or defined-name list: resolve
                    # same-sheet values; anything else is
                    # disclosed below, never silently clean.
                    _list_ref = _dv_f1
                    _tgt = sheet.defined_names.get(
                        _list_ref.casefold())
                    if _tgt:
                        _list_ref = _tgt.strip().lstrip("=")
                    _qm = re.match(
                        r"(?:'((?:[^']|'')+)'|([^\s!]+))!(.+)$",
                        _list_ref)
                    if _qm and (_qm.group(1)
                                or _qm.group(2)).replace(
                                    "''", "'").casefold() == \
                            name.casefold():
                        _list_ref = _qm.group(3)
                    _lb = _range_bounds(
                        _list_ref.replace("$", ""))
                    if _lb is None:
                        _srefs = _structured_refs(_list_ref)
                        if len(_srefs) == 1 and \
                                _srefs[0][0] == 0 and \
                                _srefs[0][1] == len(_list_ref) \
                                and _srefs[0][2] is not None:
                            _entry = sheet.tables.get(
                                _srefs[0][2].casefold())
                            if _entry is not None and (
                                    len(_entry) <= 4 or
                                    _entry[4].casefold()
                                    == name.casefold()):
                                _lb = _structured_bounds(
                                    _srefs[0][3], _entry)
                                _qm = None
                        elif _list_ref.casefold() \
                                in sheet.tables:
                            _entry = sheet.tables[
                                _list_ref.casefold()]
                            if len(_entry) <= 4 or \
                                    _entry[4].casefold() \
                                    == name.casefold():
                                _lb = _structured_bounds(
                                    "#Data", _entry)
                                _qm = None
                    if _lb is not None and not _qm or (
                            _lb is not None and _qm and
                            (_qm.group(1) or _qm.group(2))
                            .replace("''", "'").casefold()
                            == name.casefold()):
                        _dv_list = [
                            str(_xml_values[(_r, _c)]).strip()
                            for _r in range(_lb[0], _lb[1] + 1)
                            for _c in range(_lb[2], _lb[3] + 1)
                            if (_r, _c) in _xml_values]
                # Rules this checker cannot re-evaluate are
                # disclosed, not silently clean.
                _dv_evaluable = (
                    _dv_type in (None, "any")
                    or _dv_list is not None
                    or (_dv_type in ("whole", "decimal",
                                     "date", "time",
                                     "textLength")
                        and _dv_lo is not None
                        and ((_dv_op or "between") not in
                             ("between", "notBetween")
                             or _dv_hi is not None)))
                if _dv_type in ("whole", "decimal", "list",
                                "date", "time", "textLength",
                                "custom") and \
                        not _dv_evaluable and \
                        "data-validation rule" not in \
                        sheet.unread_parts:
                    sheet.unread_parts.append(
                        "data-validation rule")
                if _dv_type in ("whole", "decimal", "list",
                                "date", "time",
                                "textLength") and (
                        _dv_list is not None
                        or _dv_lo is not None):
                    _dv_bad_value = False
                    _dv_checked = 0
                    for _ref in _dv_sqref.split():
                        _b = _range_bounds(_ref)
                        if _b is None:
                            _m = _REF_TOKEN.fullmatch(_ref)
                            _b = _ref_bounds(_m) if _m else None
                        if _b is None:
                            continue
                        for _c in range(_b[2], _b[3] + 1):
                            _lst = _xml_by_col.get(_c, ())
                            _rows = _xml_col_rows.get(_c, ())
                            for _r, _raw in _lst[
                                    bisect.bisect_left(
                                        _rows, _b[0]):
                                    bisect.bisect_right(
                                        _rows, _b[1])]:
                                _dv_checked += 1
                                if _dv_checked % 1024 == 0:
                                    _check_deadline()
                                if _dv_bad_value:
                                    break
                                if _dv_list is not None:
                                    _v = str(_raw).strip()
                                    if parse_number(_raw) \
                                            is not None \
                                            and _v.endswith(".0"):
                                        _v = _v[:-2]
                                    if _v not in _dv_list:
                                        _dv_bad_value = True
                                    continue
                                _v = parse_number(_raw)
                                if _dv_type == "textLength":
                                    _v = len(str(_raw))
                                if _v is None:
                                    # Text in a numeric/date
                                    # DV range violates it.
                                    if str(_raw).strip():
                                        _dv_bad_value = True
                                    continue
                                _op = _dv_op or "between"
                                if _op == "between" and _dv_hi \
                                        is not None and not \
                                        _dv_lo <= _v <= _dv_hi:
                                    _dv_bad_value = True
                                elif _op == "notBetween" and \
                                        _dv_hi is not None and \
                                        _dv_lo <= _v <= _dv_hi:
                                    _dv_bad_value = True
                                elif _op == "equal" and _v != _dv_lo:
                                    _dv_bad_value = True
                                elif _op == "notEqual" and \
                                        _v == _dv_lo:
                                    _dv_bad_value = True
                                elif _op == "lessThan" and \
                                        not _v < _dv_lo:
                                    _dv_bad_value = True
                                elif _op == "lessThanOrEqual" \
                                        and not _v <= _dv_lo:
                                    _dv_bad_value = True
                                elif _op == "greaterThan" and \
                                        not _v > _dv_lo:
                                    _dv_bad_value = True
                                elif _op == "greaterThanOrEqual" \
                                        and not _v >= _dv_lo:
                                    _dv_bad_value = True
                                _pn = parse_number(_raw)
                                if _dv_type == "whole" and \
                                        _pn is not None \
                                        and _pn != int(_pn):
                                    _dv_bad_value = True
                    if _dv_bad_value and \
                            "data-validation value" \
                            not in sheet.unread_parts:
                        sheet.unread_parts.append(
                            "data-validation value")
                for f_elem in (_children(elem, "formula1")
                               + _children(elem, "formula2")
                               + [ _e for _e in elem.iter()
                                   if _local(_e.tag) == "f"]):
                    text = (f_elem.text or "").strip()
                    sheet.cf_dv_formulas.append(text)
                    _tbl = re.match(
                        r"([A-Za-z_\u4e00-\u9fff]"
                        r"[A-Za-z0-9_.\u4e00-\u9fff]*)\[", text)
                    _scrub = _scrub_strings(text)
                    bad = _formula_rot(
                        text, sheet.defined_names,
                        sheet.tables,
                        qualified=sheet.qualified_names,
                                qualified_targets=sheet.qualified_targets) \
                        or _volatile_via_names(
                        text, sheet.defined_names,
                        sheet.qualified_targets) \
                        or _unguarded_fault(_scrub) \
                        or re.search(
                        r"\b(?:INDIRECT|OFFSET)\s*\(|"
                        r"\[(?:\d+|[^\]]*\."
                        r"(?:xlsx|xlsm|xlsb|xls|csv|xltx|xltm|"
                        r"xlam))\]",
                        _scrub, re.IGNORECASE)
                    if not bad and text and not text.startswith('"'):
                        # SUM(Missing!A1:A3) is as broken as a
                        # bare Missing!A1: scan every qualifier,
                        # not only a leading one.
                        for qual in re.finditer(
                                r"(?:'((?:[^']|'')+)'|"
                                r"([A-Za-z_\u4e00-\u9fff]"
                                r"[A-Za-z0-9_.\u4e00-\u9fff]*))!",
                                text):
                            qname = (qual.group(1)
                                     or qual.group(2)
                                     ).replace("''", "'")
                            if qname.casefold() \
                                    not in _wb_sheet_names:
                                bad = True
                                break
                        if not bad:
                            # SUM(UndefinedName) and a defined
                            # name pointing at a missing sheet
                            # or INDIRECT are broken too.
                            def _dv_qual(_m):
                                _sh = (_m.group(1)
                                       or _m.group(2)).replace(
                                           "''", "'").casefold()
                                return " " if _m.group(3) \
                                    .casefold() in \
                                    sheet.qualified_names.get(
                                        _sh, ()) else _m.group(0)
                            _scan_dv = re.sub(
                                r"(?:'((?:[^']|'')+)'|"
                                r"([A-Za-z_\u4e00-\u9fff]"
                                r"[A-Za-z0-9_.\u4e00-\u9fff]*))!"
                                r"([A-Za-z_\u4e00-\u9fff]"
                                r"[A-Za-z0-9_.\u4e00-\u9fff]*)",
                                _dv_qual, _scrub)
                            _scan_dv = re.sub(
                                r"(?:'(?:[^']|'')+'|"
                                r"[A-Za-z_\u4e00-\u9fff]"
                                r"[A-Za-z0-9_.\u4e00-\u9fff]*)!",
                                " ", _scan_dv)
                            _scan_dv = _blank_structured(
                                _blank_optional_params(
                                    _scan_dv),
                                sheet.tables)[0]
                            _dv_bound = set()
                            for _lm in re.finditer(
                                    r"\b(?:LET|LAMBDA)\s*\(",
                                    _scrub, re.IGNORECASE):
                                _d, _e = 0, None
                                for _i in range(
                                        _lm.end() - 1,
                                        len(_scrub)):
                                    if _scrub[_i] == "(":
                                        _d += 1
                                    elif _scrub[_i] == ")":
                                        _d -= 1
                                        if _d == 0:
                                            _e = _i
                                            break
                                if _e is None:
                                    continue
                                _la = _split_args(
                                    _scrub[_lm.end():_e])
                                _ln = (_la[0::2][:-1]
                                       if "LET" in _lm.group(0)
                                       .upper() else _la[:-1])
                                for _nm2 in _ln:
                                    _nm2 = _nm2.strip().strip(
                                        "[]").removeprefix(
                                        "_xlpm.").strip("[]")
                                    if re.fullmatch(
                                            r"[A-Za-z_]"
                                            r"[A-Za-z0-9_.]*",
                                            _nm2):
                                        _dv_bound.add(
                                            _nm2.casefold())
                            _scan_dv = re.sub(
                                r"[A-Za-z_][A-Za-z0-9_.]*\s*\(",
                                "(", _scan_dv)
                            _scan_dv = re.sub(
                                r"\$?[A-Za-z]{1,3}\$?\d+"
                                r"(?::\$?[A-Za-z]{1,3}\$?\d+)?",
                                " ", _scan_dv)
                            for _nm in re.finditer(
                                    r"(?<![\w.!])"
                                    r"([A-Za-z_\u4e00-\u9fff]"
                                    r"[A-Za-z0-9_.\u4e00-\u9fff]*)"
                                    r"(?!\s*[(!])", _scan_dv):
                                _word = _nm.group(1)
                                if _word.casefold() in \
                                        _dv_bound or \
                                        _word.upper() in (
                                        "TRUE", "FALSE") or \
                                        re.fullmatch(
                                            r"[A-Za-z]{1,3}\d+",
                                            _word):
                                    continue
                                _tgt = sheet.defined_names.get(
                                    _word.casefold())
                                if _tgt is None and \
                                        _word.casefold() not in \
                                        sheet.tables:
                                    bad = True
                                    break
                                if _tgt and (
                                        "#REF!" in _tgt.upper()
                                        or re.search(
                                            r"\b(?:INDIRECT|"
                                            r"OFFSET)\s*\(",
                                            _tgt, re.IGNORECASE)
                                        or any(
                                            (q.group(1)
                                             or q.group(2)
                                             ).replace(
                                                 "''", "'"
                                             ).casefold()
                                            not in _wb_sheet_names
                                            for q in re.finditer(
                                                r"(?:'((?:[^']|"
                                                r"'')+)'|"
                                                r"([A-Za-z_"
                                                r"\u4e00-\u9fff]"
                                                r"[A-Za-z0-9_."
                                                r"\u4e00-\u9fff]*"
                                                r"))!", _tgt))):
                                    bad = True
                                    break
                        if not bad and re.fullmatch(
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
        if any(_local(e.tag) == "sheetProtection"
               for e in root.iter()):
            if "sheet protection" not in sheet.unread_parts:
                sheet.unread_parts.append("sheet protection")
        # Consolidation ranges and scenarios hold values /
        # external references this checker does not read;
        # their presence must not check silently clean.
        for _tag, _label in (("dataConsolidate",
                              "data-consolidation ranges"),
                             ("scenarios", "scenario manager")):
            if any(_local(e.tag) == _tag for e in root.iter()) \
                    and _label not in sheet.unread_parts:
                sheet.unread_parts.append(_label)
        merges = []
        for elem in root.iter():
            if _local(elem.tag) == "mergeCell" and elem.get("ref"):
                bounds = _range_bounds(elem.get("ref"))
                if bounds is None or not (
                        1 <= bounds[0] and bounds[1] <= 1048576
                        and 1 <= bounds[2]
                        and bounds[3] <= 16384):
                    if "invalid/overlapping merge" not in \
                            sheet.unread_parts:
                        sheet.unread_parts.append(
                            "invalid/overlapping merge")
                if bounds:
                    area = (bounds[1] - bounds[0] + 1) * \
                        (bounds[3] - bounds[2] + 1)
                    if area > MAX_CELLS or len(merges) > MAX_CELLS:
                        raise ValueError(
                            "merged range area is over the "
                            f"{MAX_CELLS}-cell resource cap; "
                            "refusing a partial reading")
                    merges.append(bounds)
        _active = []
        for _b in sorted(merges):
            _active = [m for m in _active if m[1] >= _b[0]]
            if any(_b[2] <= m[3] and m[2] <= _b[3]
                   for m in _active):
                if "invalid/overlapping merge" not in \
                        sheet.unread_parts:
                    sheet.unread_parts.append(
                        "invalid/overlapping merge")
                break
            _active.append(_b)
        _seen_coords = set()
        shared_masters: dict[str, tuple[str, int, int]] = {}
        shared_followers: list[tuple[Cell, str]] = []
        array_ranges = []
        data = _find(root, "sheetData")
        if data is None:
            sheets.append(sheet)
            continue
        _row_elems = _children(data, "row")
        if len(_row_elems) > MAX_CELLS:
            raise ValueError(
                f"more than {MAX_CELLS} row elements "
                "(including empty rows); over the "
                "resource cap")
        next_row = 1
        for row_elem in _row_elems:
            row_no = int(row_elem.get("r", next_row))
            next_row = row_no + 1
            if row_elem.get("hidden") in ("1", "true"):
                sheet.hidden_rows.add(row_no)
            else:
                ht = row_elem.get("ht")
                try:
                    if ht is not None and float(ht) <= 1.0:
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
                if (row, col) in _seen_coords:
                    raise ValueError(
                        f"duplicate cell {coord(row, col)} in sheet "
                        f"'{name}'; the file is corrupt")
                _seen_coords.add((row, col))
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
                    # A formula returning "" is cached as t="str"
                    # with an empty or absent <v>; that is the
                    # empty string, not an uncached formula
                    # (COUNTA counts it, arithmetic is #VALUE!).
                    value = raw if raw is not None else (
                        "" if formula or shared_si else None)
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
                    if when.tzinfo is not None:
                        # Convert to UTC; dropping the offset
                        # would give one instant two serials.
                        when = when.astimezone(
                            datetime.timezone.utc).replace(
                                tzinfo=None)
                    epoch = datetime.datetime(1904, 1, 1) \
                        if date1904 else datetime.datetime(
                            1899, 12, 30)
                    value = (when - epoch
                             ).total_seconds() / 86400.0
                    if not date1904 and when < \
                            datetime.datetime(1900, 3, 1):
                        value -= 1  # fictitious 1900-02-29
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
                for _attr, _lbl in (
                        ("cm", "cell metadata"),
                        ("ph", "phonetic text"),
                        ("vm", "value metadata")):
                    if c_elem.get(_attr) is not None and \
                            _lbl not in sheet.unread_parts:
                        sheet.unread_parts.append(_lbl)
                if cell_type is not None and cell_type not in (
                        "n", "s", "str", "inlineStr", "b",
                        "e", "d") and \
                        "unknown cell type" not in \
                        sheet.unread_parts:
                    sheet.unread_parts.append(
                        "unknown cell type")
                if value is None and formula is None and shared_si is None:
                    continue
                style = c_elem.get("s")
                style_idx = int(style) if style is not None \
                    and style.isdigit() else None
                if style is not None and (
                        not style.isdigit()
                        or (_cell_xf_count
                            and style_idx >= _cell_xf_count)) \
                        and "dangling cell style index" \
                        not in sheet.unread_parts:
                    sheet.unread_parts.append(
                        "dangling cell style index")
                if style_idx is None:
                    # cell > row (customFormat) > column style
                    style_idx = _row_styles.get(row)
                    if style_idx is None:
                        if col not in _col_style_cache:
                            _found = None
                            for _lo, _hi, _st in reversed(
                                    _col_style_segs):
                                if _lo <= col <= _hi:
                                    _found = _st
                                    break
                            _col_style_cache[col] = _found
                        style_idx = _col_style_cache[col]
                f_type = formula_elem.get("t") \
                    if formula_elem is not None else None
                if f_type in ("array", "dataTable") and formula_elem.get("ref"):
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
                        or (style_idx is not None
                            and _format_hides_value(
                                style_format_codes.get(
                                    style_idx, ""),
                                parse_number(value)
                                if not isinstance(value, bool)
                                else None))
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
            _cells_by_row_m = {}
            for _cell in sheet.cells.values():
                _cells_by_row_m.setdefault(
                    _cell.row, []).append(_cell)
            for _row, _row_cells in _cells_by_row_m.items():
                _row_merges = sorted(
                    _merges_by_row.get(_row, ()),
                    key=lambda b: b[2])
                if not _row_merges:
                    continue
                _mi = 0
                for _cell in sorted(
                        _row_cells, key=lambda c: c.col):
                    while _mi < len(_row_merges) and \
                            _row_merges[_mi][3] < _cell.col:
                        _mi += 1
                    if _mi < len(_row_merges) and \
                            _row_merges[_mi][2] <= _cell.col \
                            <= _row_merges[_mi][3]:
                        _cell.merged_bounds = _row_merges[_mi]
        _cells_by_row = {}
        for _cell in sheet.cells.values():
            _cells_by_row.setdefault(_cell.row, []).append(_cell)
        _sorted_cell_rows = sorted(_cells_by_row)
        import bisect as _bisect2
        for _ab, _ar, _ac in array_ranges:
            _check_deadline()
            _lo_r = _bisect2.bisect_left(
                _sorted_cell_rows, _ab[0])
            _hi_r = _bisect2.bisect_right(
                _sorted_cell_rows, _ab[1])
            for _r in _sorted_cell_rows[_lo_r:_hi_r]:
                for _cell in _cells_by_row.get(_r, ()):
                    if _ab[2] <= _cell.col <= _ab[3] and \
                            (_cell.row, _cell.col) != (_ar, _ac):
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
        for _tname, _tentry in _sh.tables.items():
            if _tname in _all_tables \
                    and _all_tables[_tname] != _tentry:
                raise ValueError(
                    f"duplicate table name {_tname!r} with "
                    "different ranges; the workbook is corrupt")
            _all_tables[_tname] = _tentry
    for _sh in sheets:
        _sh.tables = {**_all_tables, **_sh.tables}
    _all = {sh.name.casefold(): sh for sh in sheets}
    for sh in sheets:
        sh.all_sheets = _all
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
    if isinstance(numbers, _PrefixNumbers):
        if fn == "SUM":
            return numbers._sum
        if fn == "AVERAGE":
            return numbers._sum / numbers._count
        if fn == "MIN":
            return numbers._min
        if fn == "MAX":
            return numbers._max
        return None
    if fn == "SUM":
        return sum(numbers)
    if fn == "AVERAGE":
        return sum(numbers) / len(numbers)
    if fn == "MIN":
        return min(numbers)
    if fn == "MAX":
        return max(numbers)
    if fn in ("MEDIAN", "MODE", "STDEV", "STDEVP", "VAR", "VARP"):
        return _statistic(fn, numbers)
    return None


def _statistic(name: str, numbers, k=None):
    """MEDIAN/MODE/STDEV/VAR/LARGE/SMALL/PERCENTILE/QUARTILE
    over a materialised list; None means Excel error."""
    vals = sorted(numbers)
    n = len(vals)
    if not n:
        return None
    if name == "MODE":
        from collections import Counter
        counts = Counter(numbers)
        best = max(counts.values())
        if best < 2:
            return None  # #N/A
        # Tie: first occurring in the original order.
        return next(v for v in numbers if counts[v] == best)
    if name == "MEDIAN":
        mid = n // 2
        return vals[mid] if n % 2 else (vals[mid - 1] + vals[mid]) / 2
    if name in ("STDEV", "STDEVP", "VAR", "VARP"):
        if name in ("STDEV", "VAR") and n < 2:
            return None  # #DIV/0!
        mean = sum(vals) / n
        ss = sum((v - mean) ** 2 for v in vals)
        var = ss / (n - 1) if name in ("STDEV", "VAR") else ss / n
        return var ** 0.5 if name.startswith("STDEV") else var
    if name in ("LARGE", "SMALL"):
        if k is None or not 1 <= int(k) <= n:
            return None
        return vals[n - int(k)] if name == "LARGE" else vals[int(k) - 1]
    if name in ("PERCENTILE.INC", "PERCENTILE"):
        if k is None or not 0 <= k <= 1:
            return None
        rank = k * (n - 1)
        lo = int(rank)
        frac = rank - lo
        return vals[lo] + frac * (vals[min(lo + 1, n - 1)] - vals[lo])
    if name == "PERCENTILE.EXC":
        if k is None or not 0 < k < 1:
            return None
        rank = k * (n + 1)
        if rank < 1 or rank > n:
            return None
        lo = int(rank)
        frac = rank - lo
        if lo >= n:
            return vals[-1]
        return vals[lo - 1] + frac * (vals[lo] - vals[lo - 1])
    if name in ("QUARTILE.INC", "QUARTILE"):
        if k is None or not 0 <= int(k) <= 4:
            return None
        return _statistic("PERCENTILE.INC", vals, int(k) / 4)
    if name == "QUARTILE.EXC":
        if k is None or not 1 <= int(k) <= 3:
            return None
        return _statistic("PERCENTILE.EXC", vals, int(k) / 4)
    return None


def _close(a: float, b: float) -> bool:
    # Cached formula values are stored at full precision, so
    # stale detection is relative, not cent-absolute: 0.249
    # cached for 24/100 (0.24) is stale, not rounding.
    # 5.1e-7 absolute: a cache rounded to 6 decimals
    # (IRR 0.130662) is rounding, not staleness.
    return abs(a - b) <= 5.1e-7 + 1e-6 * max(abs(a), abs(b))


# Argument positions (0-based) whose numeric literal is structure,
# not a magic business number: ROUND(x, 2) places, LEFT(s, 3)
# length, INDEX(range, 2) position, DATE(2024, 1, 1) components,
# VLOOKUP(..., 2, FALSE) column index. Warning on these teaches
# users to ignore the warning that matters.
_STRUCTURAL_ARGS = {
    "ROUND": {1}, "ROUNDUP": {1}, "ROUNDDOWN": {1}, "TRUNC": {1},
    "LEFT": {1}, "RIGHT": {1}, "MID": {1, 2},
    "INDEX": {1, 2, 3}, "DATE": {0, 1, 2}, "TIME": {0, 1, 2},
    "VLOOKUP": {2}, "HLOOKUP": {2},
    "CHAR": {0}, "REPT": {1}, "WORKDAY": {1}, "NETWORKDAYS": set(),
    "XLOOKUP": {4, 5}, "MATCH": {2}, "SUBTOTAL": {0},
    "PERCENTILE": {1}, "PERCENTILE.INC": {1},
    "PERCENTILE.EXC": {1}, "FIND": {2}, "SEARCH": {2},
    "LEFT": {1}, "RIGHT": {1}, "MID": {1, 2},
    "ROUND": {1}, "ROUNDUP": {1}, "ROUNDDOWN": {1},
    "PMT": {1, 4}, "NPV": set(),
    "IRR": set(), "XIRR": set(), "PV": {1, 4},
    "FV": {1, 4}, "NPER": {4},
    "IPMT": {1, 2, 5}, "PPMT": {1, 2, 5},
    "RATE": {5}, "XNPV": set(),
    # Selector/code arguments are structure, not business
    # numbers: AGGREGATE(9,6,...) function+option codes,
    # CHOOSE(2,...) index, LARGE(...,2) k, WEEKDAY(...,2)
    # return type, ADDRESS(2,3) row/column.
    "AGGREGATE": {0, 1}, "CHOOSE": {0}, "LARGE": {1},
    "SMALL": {1}, "WEEKDAY": {1}, "ADDRESS": {0, 1, 2, 3},
    "OFFSET": {1, 2, 3, 4}, "RANK": {2}, "RANK.EQ": {2},
    "RANK.AVG": {2},
    "PERCENTRANK": {2}, "PERCENTRANK.INC": {2},
    "PERCENTRANK.EXC": {2},
    "DSUM": {1}, "DAVERAGE": {1}, "DCOUNT": {1},
    "DCOUNTA": {1}, "DMAX": {1}, "DMIN": {1},
    "DPRODUCT": {1}, "DSTDEV": {1}, "DSTDEVP": {1},
    "DVAR": {1}, "DVARP": {1}, "DGET": {1},
    "PRICE": {5, 6}, "YIELD": {5, 6}, "DURATION": {3, 4},
    "MDURATION": {3, 4}, "COUPNCD": {2, 3},
    "COUPPCD": {2, 3}, "COUPDAYBS": {2, 3},
    "COUPDAYS": {2, 3}, "COUPDAYSNC": {2, 3},
    "COUPNUM": {2, 3}, "DISC": {4}, "INTRATE": {4},
    "RECEIVED": {4}, "ACCRINT": {5, 6}, "ACCRINTM": {3},
    "EFFECT": {1}, "NOMINAL": {1}, "DOLLARDE": {1},
    "DOLLARFR": {1}, "CUMIPMT": {1, 3, 4, 5},
    "CUMPRINC": {1, 3, 4, 5}, "ISPMT": {1, 2},
    "DEC2BIN": {1}, "DEC2HEX": {1}, "DEC2OCT": {1},
    "BIN2HEX": {1}, "BIN2OCT": {1}, "HEX2BIN": {1},
    "HEX2OCT": {1}, "OCT2BIN": {1}, "OCT2HEX": {1},
    "BITLSHIFT": {1}, "BITRSHIFT": {1},
    "BESSELI": {1}, "BESSELJ": {1}, "BESSELK": {1},
    "BESSELY": {1}, "IMPOWER": {1}, "GESTEP": {1},
    "TEXTBEFORE": {2, 3, 4}, "TEXTAFTER": {2, 3, 4},
    "REGEXEXTRACT": {2, 3}, "REGEXREPLACE": {3, 4},
    "UNICHAR": {0}, "FIXED": {1}, "DOLLAR": {1},
    "LEFTB": {1}, "RIGHTB": {1}, "MIDB": {1, 2},
    "REPLACEB": {1, 2}, "YEARFRAC": {2},
    "WORKDAY.INTL": {1, 2}, "NETWORKDAYS.INTL": {2},
    "DAYS360": {2}, "TRIMMEAN": {1}, "COLUMN": set(),
    "ROW": set(), "TAKE": {1, 2}, "DROP": {1, 2},
    "POWER": {1}, "EDATE": {1}, "EOMONTH": {1},
    "QUARTILE": {1}, "QUARTILE.INC": {1}, "QUARTILE.EXC": {1},
    "WEEKNUM": {1}, "REPLACE": {1, 2}, "SUBSTITUTE": {3},
    "BASE": {1, 2}, "LOG": {1},
    "SEQUENCE": {0, 1, 2, 3}, "RANDARRAY": {0, 1, 2, 3, 4},
    "XMATCH": {2, 3}, "EXPAND": {1, 2}, "TOCOL": {1, 2},
    "TOROW": {1, 2}, "WRAPROWS": {1}, "WRAPCOLS": {1},
    "SORT": {1, 2}, "SORTBY": set(), "UNIQUE": {1, 2},
    # GROUPBY/PIVOTBY enum arguments are structure; the
    # filter_array position (6 / 9) is data, not exempt.
    "GROUPBY": {3, 4, 5, 7}, "TRIMRANGE": {1, 2}, "MAKEARRAY": {0, 1},
    "PIVOTBY": {4, 5, 6, 7, 8, 10},
}
_FUNC_CALL = re.compile(r"\b([A-Z][A-Z0-9.]*)\s*\(", re.IGNORECASE)
_SHEET_QUALIFIER = re.compile(
    r"(?:'(?:[^']|'')+'|\[[^\]]*\][\w. ]*|"
    r"[\w.:一-鿿]+)!")


def _blank_structural(formula: str) -> str:
    # INDIRECT("A"&2) / ADDRESS(ROW()+10,3) / OFFSET(A1,2*30,0):
    # row/column arithmetic inside reference builders is
    # structure, not a magic business number.
    for _m in re.finditer(
            r"\b(?:INDIRECT|ADDRESS|OFFSET)\s*\(",
            formula, re.IGNORECASE):
        _depth, _end = 0, None
        for _i in range(_m.end() - 1, len(formula)):
            if formula[_i] == "(":
                _depth += 1
            elif formula[_i] == ")":
                _depth -= 1
                if _depth == 0:
                    _end = _i
                    break
        if _end is not None:
            _seg = formula[_m.end():_end]
            _seg = re.sub(
                r"(?<![\w.])(?:\d+(?:\.\d*)?|\.\d+)",
                lambda m: " " * len(m.group(0)), _seg)
            formula = (formula[:_m.end()] + _seg
                       + formula[_end:])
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
    if re.fullmatch(
            r"\s*[+-]?(?:\d+(?:\.\d*)?|\.\d+)"
            r"(?:[eE][+-]?\d+)?%?\s*", formula):
        return []  # =1E5 is the value itself, not magic
    # A numeric string used as a number is still magic:
    # ="0.9"*A1 and =VALUE("0.9")*A1 hard-code the rate.
    _string_magic = []
    _text_spans = []
    for _tm in re.finditer(
            r"\b(?:CONCAT|CONCATENATE|TEXTJOIN|FIND|SEARCH|"
            r"SUBSTITUTE|LEFT|RIGHT|MID|UPPER|LOWER|PROPER|"
            r"TRIM|TEXT|REPLACE)\s*\(", formula,
            re.IGNORECASE):
        _depth, _end = 0, None
        for _i in range(_tm.end() - 1, len(formula)):
            if formula[_i] == "(":
                _depth += 1
            elif formula[_i] == ")":
                _depth -= 1
                if _depth == 0:
                    _end = _i
                    break
        if _end is not None:
            _text_spans.append((_tm.start(), _end))
    for _m in re.finditer(
            r'"\s*([+-]?(?:\d{1,3}(?:,\d{3})+(?:\.\d*)?|'
            r'\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?%?)\s*"',
            formula):
        if any(a <= _m.start() <= b for a, b in _text_spans):
            continue  # text argument, not a number
        _before = formula[:_m.start()].rstrip()
        _after = formula[_m.end():].lstrip()
        if _before.upper().endswith("VALUE(") or \
                _before.endswith(("*", "/", "+", "-", "^")) or \
                _after[:1] in ("*", "/", "+", "-", "^"):
            _val = float(_m.group(1).rstrip("%")
                         .replace(",", ""))
            if _val not in (0.0, 1.0):
                _string_magic.append(_m.group(1))
    scrubbed = _scrub_strings(formula)
    if decimal_comma:
        # ';' files write =B1*0,9; read the decimal comma as a
        # point or the magic number reported is "9", not "0.9".
        scrubbed = re.sub(r"(\d),(\d)", r"\1.\2", scrubbed)
    # Sheet qualifiers are names, not numbers: 'My Sheet 2024'!A1
    # and Sheet2024!A1 hard-code nothing.
    scrubbed = _SHEET_QUALIFIER.sub("", scrubbed)
    # Whole-row / whole-column references are references, not
    # literals: SUM(2:2) and INDEX(10:10,6) hard-code no
    # business number (SUM(B:B) was already clean).
    scrubbed = re.sub(r"\$?\d+\s*\.?\:\.?\s*\$?\d+", " ", scrubbed)
    scrubbed = re.sub(
        r"\$?[A-Za-z]{1,3}\s*\.?\:\.?\s*\$?[A-Za-z]{1,3}",
        " ", scrubbed)
    # Structured-reference column names and array
    # constants are structure: Table1[2024 Amount],
    # INDEX({10,20;30,40},2,1).
    scrubbed = _blank_structured(scrubbed, {})[0]
    scrubbed = re.sub(r"\[[^\]]*\]", " ", scrubbed)
    scrubbed = re.sub(r"\{[^}]*\}", " ", scrubbed)
    scrubbed = _blank_structural(scrubbed)
    # LET(name, value, ..., body): the binding value is a
    # named, auditable definition, not a magic number buried
    # in arithmetic; scaling a bound name (x*2) is structure.
    for _lm in list(re.finditer(
            r"\b(?:_xlfn\.)?LET\s*\(", scrubbed,
            re.IGNORECASE)):
        _depth, _end = 0, None
        for _i in range(_lm.end() - 1, len(scrubbed)):
            if scrubbed[_i] == "(":
                _depth += 1
            elif scrubbed[_i] == ")":
                _depth -= 1
                if _depth == 0:
                    _end = _i
                    break
        if _end is None:
            continue
        _args = _split_args(scrubbed[_lm.end():_end])
        if len(_args) < 3:
            continue
        _bound = [a.strip().removeprefix("_xlpm.")
                  for a in _args[0:-1:2]]
        _chars = list(scrubbed)
        _cursor = _lm.end()
        for _j, _arg in enumerate(_args):
            _pos = scrubbed.find(_arg, _cursor, _end) \
                if _arg else -1
            if _pos < 0:
                continue
            _cursor = _pos + len(_arg)
            if _j % 2 == 1 and _j < len(_args) - 1 and \
                    re.fullmatch(
                        r"\s*[+-]?(?:\d+(?:\.\d*)?|\.\d+)"
                        r"(?:[eE][+-]?\d+)?%?\s*|"
                        r'\s*"[^"]*"\s*', _arg):
                # Only a bare literal binding is a named
                # definition; LET(x,SUM(A1:A3)*0.9,x) still
                # buries the 0.9 in arithmetic.
                for _k in range(_pos, _pos + len(_arg)):
                    _chars[_k] = " "
        scrubbed = "".join(_chars)
        for _name in _bound:
            if not re.fullmatch(
                    r"[A-Za-z_][A-Za-z0-9_.]*", _name):
                continue
            scrubbed = re.sub(
                r"(?i)(?<![\w.])(?:_xlpm\.)?"
                + re.escape(_name) +
                r"\s*[*/]\s*(?:\d+(?:\.\d*)?|\.\d+)",
                _name, scrubbed)
            scrubbed = re.sub(
                r"(?i)(?<![\w.])(?:\d+(?:\.\d*)?|\.\d+)"
                r"\s*[*/]\s*" + re.escape(_name) +
                r"(?![\w.])", _name, scrubbed)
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
    return _string_magic + [n for n in found
                            if float(n) not in (0.0, 1.0)]

_AGG_CALL = re.compile(
    r"\b(SUMIFS|SUMIF|COUNTIFS|COUNTIF|AVERAGEIFS|AVERAGEIF|"
    r"MINIFS|MAXIFS|SUMPRODUCT|SUBTOTAL|SUM|AVERAGE|COUNTA|COUNT|"
    r"MEDIAN|STDEV\.P|STDEV\.S|STDEVA|STDEV|AGGREGATE|SUMSQ|"
    r"LARGE|SMALL|PERCENTILE\.INC|PERCENTILE\.EXC|PERCENTILE|"
    r"COUNTBLANK|AVERAGEA|MAXA|MINA|NPV|VAR\.S|VAR\.P|VAR|"
    r"MODE\.SNGL|MODE|QUARTILE\.INC|QUARTILE\.EXC|QUARTILE|"
    r"MIN|MAX|PRODUCT)\s*\(", re.IGNORECASE)
_ARG_REF = re.compile(
    r"^(?:('(?:[^']|'')+'|[^\s!]+)!)?"
    r"(\$?[A-Z]{1,3}\$?\d+"
    r"(?:\s*\.?\:\.?\s*\$?[A-Z]{1,3}\$?\d+)?"
    r"|\$?[A-Z]{1,3}\s*\.?\:\.?\s*\$?[A-Z]{1,3}"
    r"|\$?\d+\s*\.?\:\.?\s*\$?\d+)$",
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
    # Structured refs Table1[[#Data],[Amount]] and array
    # constants {1,2} contain commas that are not argument
    # separators.
    args, depth, current = [], 0, ""
    for ch in args_text:
        if ch in "([{":
            depth += 1
        elif ch in ")]}":
            depth -= 1
        if ch in ",;" and depth == 0:
            args.append(current)
            current = ""
        else:
            current += ch
    if current.strip():
        args.append(current)
    return [a.strip() for a in args]


def _arg_bounds_ex(arg: str, sheet=None, _seen=(), row=None,
                   col=None):
    """(bounds, owner_sheet_name) for one aggregate argument,
    or None.  Cross-sheet structured references and qualified
    ranges resolve to their owning sheet; callers that read
    cells must use the owner, never apply the coordinates to
    the wrong sheet.  Bare Table1 is the data body;
    unqualified [@Col] resolves against the table containing
    (row, col) on this sheet."""
    arg = (arg or "").strip().lstrip("=")
    while arg.startswith("(") and arg.endswith(")"):
        arg = arg[1:-1].strip()
    match = _ARG_REF.match(arg)
    if match:
        qualifier = match.group(1)
        owner = sheet.name if sheet is not None else None
        if qualifier:
            owner = qualifier[1:-1].replace("''", "'") \
                if qualifier.startswith("'") else qualifier
        ref = _REF_TOKEN.fullmatch(
            re.sub(r"\s+", "", match.group(2)))
        bounds = _ref_bounds(ref) if ref else None
        return (bounds, owner) if bounds else None
    if sheet is None:
        return None
    # Structured reference, qualified or unqualified.
    refs = _structured_refs(arg)
    if len(refs) == 1 and refs[0][0] == 0 \
            and refs[0][1] == len(arg):
        _start, _end, name, inner = refs[0]
        if name is not None:
            entry = sheet.tables.get(name.casefold())
            if entry is None:
                return None
            bounds = _structured_bounds(inner, entry, row=row)
            owner = entry[4] if len(entry) > 4 else sheet.name
            return (bounds, owner) if bounds else None
        # Unqualified: the containing table on this sheet.
        if row is None:
            return None
        candidates = []
        for _bounds, _cols, _tot, _hdr, _specs, _tname \
                in sheet.table_specs:
            if _bounds[0] + _hdr <= row <= _bounds[1] - _tot \
                    and (col is None
                         or _bounds[2] <= col <= _bounds[3]):
                candidates.append(
                    (_bounds, _cols, _tot, _hdr, sheet.name))
        if len(candidates) != 1:
            return None
        bounds = _structured_bounds(
            inner, candidates[0], row=row)
        return (bounds, sheet.name) if bounds else None
    # Bare table name: the data body.
    entry = sheet.tables.get(arg.casefold())
    if entry is not None and _IDENT_RE.fullmatch(arg):
        bounds = _structured_bounds("#Data", entry)
        owner = entry[4] if len(entry) > 4 else sheet.name
        return (bounds, owner) if bounds else None
    # Defined name: SUM(Sales) where Sales = Data!$A$1:$A$2
    # or Sales = Table1[[#Data],[Amount]].
    target = sheet.defined_names.get(arg.casefold())
    if target:
        if len(_seen) > 64 or arg.casefold() in _seen:
            return None  # name chain cycle
        return _arg_bounds_ex(
            target, sheet, _seen + (arg.casefold(),),
            row=row, col=col)
    return None


def _arg_bounds(arg: str, sheet=None, _seen=(), row=None,
                col=None):
    """Same-sheet bounds only: cross-sheet coordinates must
    never be read against this sheet's cells."""
    found = _arg_bounds_ex(arg, sheet, _seen, row=row, col=col)
    if not found:
        return None
    bounds, owner = found
    if sheet is not None and owner is not None and \
            owner.casefold() != sheet.name.casefold():
        return None
    return bounds


def _blank_iferror(formula: str) -> str:
    """Blank the first argument of IFERROR/IFNA: an error the
    formula explicitly handles (=IFERROR(A1/0, 0)) is not a fault.
    Errors outside the wrapper still count."""
    chars = list(formula)
    for match in re.finditer(r"\bIFERROR\s*\(", formula,
                             re.IGNORECASE):
        depth = 0
        for i in range(match.end() - 1, len(formula)):
            if formula[i] in "([{":
                depth += 1
            elif formula[i] in ")]}":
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
            if result[i] in "([{":
                depth += 1
            elif result[i] in ")]}":
                depth -= 1
                if depth == 0:
                    break
            elif depth == 1 and result[i] in ",;":
                head = re.sub(r"#N/A", "    ",
                              result[match.end():i],
                              flags=re.IGNORECASE)
                result = result[:match.end()] + head + result[i:]
                break
    # ISERROR/ISERR/ISNA/ISNUMBER/... guard their argument:
    # an error literal inside is the value being tested,
    # not a fault (#REF! keeps its broken policy).
    chars = list(result)
    for match in re.finditer(
            r"\b(?:ISERROR|ISERR|ISNA|ISNUMBER|ISTEXT|"
            r"ISBLANK|ISLOGICAL|ISREF|ISNONTEXT|ISFORMULA|ERROR\.TYPE|TYPE)"
            r"\s*\(", result, re.IGNORECASE):
        depth = 0
        for i in range(match.end() - 1, len(result)):
            if result[i] in "([{":
                depth += 1
            elif result[i] in ")]}":
                depth -= 1
                if depth == 0:
                    arg = result[match.end():i]
                    for token in ERROR_TOKENS:
                        if token == "#REF!":
                            continue
                        for tm in re.finditer(
                                re.escape(token), arg,
                                re.IGNORECASE):
                            for j in range(
                                    match.end() + tm.start(),
                                    match.end() + tm.end()):
                                chars[j] = " "
                    break
    return "".join(chars)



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
  | (?P<error>(?i:\#(?:N/A|REF!|VALUE!|DIV/0!|NUM!|NAME\?|NULL!|FIELD!|CALC!|SPILL!|BLOCKED!|CONNECT!|BUSY!|PYTHON!|UNKNOWN!|GETTING_DATA)))
  | (?P<optparam>\[(?:_xlpm\.)?[A-Za-z_][A-Za-z0-9_]*\])
  | (?P<table>[A-Za-z_\u4e00-\u9fff][A-Za-z0-9_.\u4e00-\u9fff]*\[(?:[^\[\]]|\[[^\]]*\])*\])
  | (?P<qualified>(?:'(?:[^']|'')+'|[^\s!(),;+\-*/^&=<>%]+)!
      \$?[A-Za-z]{1,3}\$?\d+(?::\$?[A-Za-z]{1,3}\$?\d+)?)
  | (?P<range>\$?[A-Za-z]{1,3}\$?\d+\s*:\s*\$?[A-Za-z]{1,3}\$?\d+
      |\$?[A-Za-z]{1,3}\s*:\s*\$?[A-Za-z]{1,3}
      |\$?\d+\s*:\s*\$?\d+)
  | (?P<number>(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?)
  | (?P<ref>\$?[A-Za-z]{1,3}\$?\d+)
  | (?P<name>_xlfn\.[A-Za-z][A-Za-z0-9_.]*|_xlpm\.(?:[^\W\d_]|_)[\w.]*|(?:[^\W\d_]|_)[\w.]*)
  | (?P<op><=|>=|<>|[-+*/^&=<>%(),;:])
""", re.VERBOSE)


def _tokenize(formula: str):
    tokens, pos = [], 0
    while pos < len(formula):
        # Structured references first: nested brackets and
        # escaped column names (X']2024) defeat the regex.
        _idm = _IDENT_RE.match(formula, pos)
        if formula[pos] == "[" or (_idm and _idm.end() < len(formula)
                                   and formula[_idm.end()] == "["):
            _all = _structured_refs(formula[pos:], first_only=True)
            if _all and _all[0][0] == 0:
                _end = _all[0][1]
                tokens.append(("table", formula[pos:pos + _end]))
                pos += _end
                continue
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
        if kind == "error":
            return ("error", text.upper())
        if kind in ("ref", "range"):
            if kind == "ref" and self.peek() == ("op", "("):
                # LOG10( is a function, not cell LOG10.
                kind, text = "name", text
            else:
                return ("ref", text.replace(" ", ""), None)
        if kind == "qualified":
            qualifier, _, ref = text.rpartition("!")
            return ("ref", ref, qualifier)
        if kind == "table":
            return ("table", text)
        if kind == "optparam":
            return ("optparam", text[1:-1].strip())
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
                    if fn.startswith("_XLWS."):
                        fn = fn[6:]
                return self._apply_suffix(("call", fn, args))
            if text.upper() in ("TRUE", "FALSE"):
                return ("bool", text.upper() == "TRUE")
            return ("name", text)
        if (kind, text) == ("op", "("):
            node = self.comparison()
            self.expect_op(")")
            return self._apply_suffix(node)
        raise _Unknown(text)

    def _apply_suffix(self, node):
        # Immediate LAMBDA call: LAMBDA(x,x+1)(5).
        while self.peek() == ("op", "("):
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
            node = ("apply", node, args)
        return node


def _normalize_double_qualified(formula: str) -> str:
    # SUM(Data!A1:Data!A2) is a same-sheet range with both
    # ends qualified, not a 3D reference.
    return re.sub(
        r"('(?:[^']|'')+'|[A-Za-z_][A-Za-z0-9_.]*)!"
        r"(\$?[A-Za-z]{1,3}\$?\d+):\1!"
        r"(\$?[A-Za-z]{1,3}\$?\d+)",
        r"\1!\2:\3", formula, flags=re.IGNORECASE)


def _parse_formula(formula: str):
    # Excel allows 64 nested function levels; a formula
    # nested hundreds deep (IFNA(IFNA(...)), (((...)))) must
    # warn unresolved, not crash the whole check with a
    # RecursionError (exit 2 for one cell, or a traceback
    # for library callers).
    formula = _normalize_double_qualified(formula)
    depth = peak = 0
    in_string = False
    i = 0
    while i < len(formula):
        ch = formula[i]
        if in_string:
            if ch == '"':
                if formula[i:i + 2] == '""':
                    i += 1
                else:
                    in_string = False
        elif ch == '"':
            in_string = True
        elif ch == "(":
            depth += 1
            peak = max(peak, depth)
        elif ch == ")":
            depth = max(0, depth - 1)
        i += 1
    if peak > 64:
        raise _Unknown("formula nested too deeply")
    try:
        return _Parser(formula).parse()
    except RecursionError:
        raise _Unknown("formula nested too deeply")


# Functions that read only a reference's coordinates, shape
# or formula text, never its value: =ROW(A1) in A1 is not
# circular, and A1=ROW(B1) / B1=A1+1 has no value cycle.
_COORD_ONLY_FNS = frozenset({
    "ROW", "COLUMN", "ROWS", "COLUMNS", "AREAS", "SHEET",
    "SHEETS", "ISFORMULA", "FORMULATEXT", "ISREF"})
# CELL info types that do not read the value ("contents" does).
_CELL_META_TYPES = frozenset({
    "address", "col", "color", "filename", "format",
    "parentheses", "prefix", "protect", "row", "width"})


def _value_ref_nodes(node):
    """Ref/name/table nodes whose VALUE a formula reads.

    A coordinate-only call with a direct ref/name/table
    argument contributes no value dependency. Anything else
    (ROW(INDEX(...)), CELL("contents",A1), a computed
    info_type) is walked normally: conservative, never hides
    a real value dependency."""
    out = []
    stack = [node]
    while stack:
        item = stack.pop()
        if isinstance(item, tuple) and item:
            if item[0] == "call":
                fn, args = item[1].upper(), item[2]
                if fn in _COORD_ONLY_FNS and len(args) <= 1 \
                        and (not args or (isinstance(args[0], tuple)
                             and args[0]
                             and args[0][0] in
                             ("ref", "name", "table"))):
                    continue
                if fn == "CELL" and len(args) == 2 \
                        and isinstance(args[0], tuple) \
                        and args[0][:1] == ("str",) \
                        and args[0][1].strip().casefold() \
                        in _CELL_META_TYPES \
                        and isinstance(args[1], tuple) \
                        and args[1] \
                        and args[1][0] in ("ref", "name", "table"):
                    continue
                stack.extend(args)
                continue
            if item[0] in ("ref", "name", "table"):
                out.append(item)
                continue
            stack.extend(item)
        elif isinstance(item, list):
            stack.extend(item)
    return out


_EMPTY = object()
_OMITTED = object()  # LAMBDA parameter not supplied


class _PrefixNumbers(list):
    """Aggregate-ready numbers without materialising a
    running-total prefix list per formula."""
    def __init__(self, total, count, lo, hi):
        super().__init__()
        self._sum, self._count = total, count
        self._lo, self._hi = lo, hi
        self._seg = None
    @property
    def _min(self):
        if getattr(self, "_parts", None) is not None:
            prefixes, numbers = self._parts
            los = [x._min for x in prefixes
                   if x._min is not None] + numbers
            his = [x._max for x in prefixes
                   if x._max is not None] + numbers
            self._lo = min(los) if los else None
            self._hi = max(his) if his else None
            self._parts = None
        if self._seg is not None:
            cells, bounds, skip_hidden, hidden, all_text = \
                self._seg
            vals = [c.number for c in cells
                    if bounds[0] <= c.row <= bounds[1]
                    and c.number is not None
                    and not isinstance(c.value, bool)
                    and (not c.is_text or all_text)
                    and not (skip_hidden and c.row in hidden)]
            if vals:
                self._lo, self._hi = min(vals), max(vals)
            else:
                # Empty segment: never leak the whole-column
                # lo/hi into MIN(A3:A4,50).
                self._lo, self._hi = None, None
            self._seg = None
        return self._lo
    @_min.setter
    def _min(self, v):
        self._lo = v
    @property
    def _max(self):
        _ = self._min
        return self._hi
    @_max.setter
    def _max(self, v):
        self._hi = v
    def __len__(self):
        return self._count
    def __bool__(self):
        return self._count > 0


class _SparseCount(list):
    """COUNTIF(A:XFD,"=") is arithmetic, not 17B items."""
    def __init__(self, extra):
        super().__init__(); self._extra = extra
    def __len__(self):
        return super().__len__() + self._extra


class _Range:
    __slots__ = ("bounds", "sheet")

    def __init__(self, bounds, sheet=None):
        self.bounds = bounds
        self.sheet = sheet


def _has_relative_ref(target) -> bool:
    """True when a defined-name target contains a cell
    reference with a relative row or column ($A1, A$1, A1)."""
    scrub = _scrub_strings(str(target))
    for _m in re.finditer(
            r"(?<![A-Za-z0-9_.])(\$?)[A-Za-z]{1,3}\s*:\s*"
            r"(\$?)[A-Za-z]{1,3}(?![A-Za-z0-9_])", scrub):
        if not (_m.group(1) and _m.group(2)):
            return True  # relative whole column
    for _m in re.finditer(
            r"(?<![A-Za-z0-9_.])(\$?)\d+\s*:\s*(\$?)\d+"
            r"(?![A-Za-z0-9_])", scrub):
        if not (_m.group(1) and _m.group(2)):
            return True  # relative whole row
    for m in re.finditer(
            r"(?<![A-Za-z0-9_.$])(\$?)([A-Za-z]{1,3})(\$?)"
            r"(\d+)(?!\s*\()(?![A-Za-z0-9_])", scrub):
        if col_to_num(m.group(2)) > 16384:
            continue
        if not (m.group(1) and m.group(3)):
            return True
    return False


class _Evaluator:
    def __init__(self, sheet, ordered, by_col, by_row, depth=0,
                 row=None, env=None, resolving=None, col=None):
        self.row = row
        self.col = col
        self.sheet = sheet
        self.ordered = ordered
        self.by_col = by_col
        self.by_row = by_row
        self.depth = depth
        self.env = env or {}
        self.resolving = resolving if resolving is not None \
            else set()

    # -- cell access -------------------------------------------------
    def resolved_value(self, cell, sheet=None):
        """Re-evaluate an uncached formula cell (CSV formulas
        never carry a cache; openpyxl-written xlsx neither).
        Memoised per sheet; cycles disclose as _Unknown."""
        src = sheet or self.sheet
        if src is not self.sheet:
            raise _Unknown("uncached formula input")
        key = (cell.row, cell.col)
        cache = src.__dict__.setdefault("_cell_value_cache", {})
        if key in cache:
            kind, val = cache[key]
            if kind == "error":
                raise _KnownError(val[0], kind=val[1])
            return val
        rkey = ("cell",) + key
        if rkey in self.resolving or len(self.resolving) > 10000 \
                or len(cell.formula or "") > MAX_FORMULA_CHARS:
            raise _Unknown("uncached formula input")
        self.resolving.add(rkey)
        try:
            sub = _Evaluator(src, self.ordered, self.by_col,
                             self.by_row, self.depth + 1,
                             row=cell.row, env=dict(self.env),
                             resolving=self.resolving,
                             col=cell.col)
            result = sub.eval(_parse_formula(cell.formula))
            if isinstance(result, _Range):
                result = sub.scalar(result)
                if result is None:
                    result = 0.0  # =B9 over a blank cell is 0
            cache[key] = ("value", result)
            return result
        except _KnownError as exc:
            cache[key] = ("error", (str(exc), exc.kind))
            raise
        finally:
            self.resolving.discard(rkey)

    def cell_scalar(self, cell):
        if cell is None:
            return 0.0
        if cell.is_error:
            raise _KnownError(
                "error value propagates",
                kind="na" if isinstance(cell.value, str)
                and cell.value.strip().upper() == "#N/A"
                else "error")
        if cell.formula and cell.value is None:
            return self.resolved_value(cell)
        if isinstance(cell.value, bool):
            return cell.value
        if cell.is_text and isinstance(cell.value, str):
            if self.sheet.all_text and cell.number is not None \
                    and re.fullmatch(
                        r"[+-]?(?:\d+(?:\.\d*)?|\.\d+)"
                        r"(?:[eE][+-]?\d+)?%?",
                        cell.value.strip()):
                return cell.number  # CSV import: number
            return cell.value  # text "5" stays text
        if cell.number is not None:
            return cell.number
        if isinstance(cell.value, str):
            return cell.value
        return 0.0

    def cell_number(self, cell, sheet=None):
        """Numeric value of a cell for aggregates, resolving
        uncached formulas; None for text/bool/blank."""
        if cell is None:
            return None
        if cell.formula and cell.value is None:
            value = self.resolved_value(cell, sheet=sheet)
            return float(value) if isinstance(
                value, (int, float)) and not isinstance(
                value, bool) else None
        if cell.number is not None and (not cell.is_text
                                        or self.sheet.all_text) \
                and not isinstance(cell.value, bool):
            return cell.number
        return None

    def range_cells(self, bounds, sheet=None):
        r_lo, r_hi, c_lo, c_hi = bounds
        if sheet is not None and sheet is not self.sheet:
            return [c for c in sheet.cells.values()
                    if r_lo <= c.row <= r_hi
                    and c_lo <= c.col <= c_hi]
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
                      skip_subtotal=False, ignore_errors=False,
                      filtered_unknown=True, sheet=None,
                      skip_aggregate=False):
        if skip_aggregate or (sheet is not None
                              and sheet is not self.sheet):
            return self._range_numbers_uncached(
                bounds, skip_hidden, skip_subtotal,
                ignore_errors, filtered_unknown, sheet=sheet,
                skip_aggregate=skip_aggregate)
        _cache = getattr(self.sheet, "_range_cache", None)
        if _cache is None:
            _cache = self.sheet._range_cache = {}
        _key = (bounds, skip_hidden, skip_subtotal,
                ignore_errors, filtered_unknown)
        if _key in _cache:
            _hit = _cache[_key]
            return _hit if isinstance(
                _hit, _PrefixNumbers) else list(_hit)
        if bounds[2] == bounds[3] and not skip_subtotal:
            _pkey = ("prefix", bounds[2], skip_hidden,
                     ignore_errors)
            if _pkey not in _cache:
                _rows, _sums, _counts = [], [], []
                _mins, _maxs, _errs = [], [], []
                _err = 0
                _total, _count = 0.0, 0
                _lo = _hi = None
                for _c in self.by_col.get(bounds[2], ()):
                    if skip_hidden and _c.row in \
                            self.sheet.hidden_rows:
                        continue
                    _num = _c.number
                    _is_err = _c.is_error
                    if _c.formula and _c.value is None:
                        try:
                            _rv = self.resolved_value(_c)
                            _num = _rv if isinstance(
                                _rv, (int, float)) and not \
                                isinstance(_rv, bool) else None
                        except _KnownError:
                            _is_err = True
                        except _Unknown:
                            _num = None
                            if not ignore_errors:
                                _err += 1  # forces fallback
                    if _is_err:
                        if ignore_errors:
                            continue
                        _err += 1
                        _rows.append(_c.row)
                        _sums.append(_total)
                        _counts.append(_count)
                        _mins.append(_lo); _maxs.append(_hi)
                        _errs.append(_err)
                        continue
                    if _num is not None and (
                            not _c.is_text
                            or self.sheet.all_text) and not \
                            isinstance(_c.value, bool):
                        _total += _num; _count += 1
                        _lo = _num if _lo is None else \
                            min(_lo, _num)
                        _hi = _num if _hi is None else \
                            max(_hi, _num)
                    _rows.append(_c.row); _sums.append(_total)
                    _counts.append(_count)
                    _mins.append(_lo); _maxs.append(_hi)
                    _errs.append(_err)
                _cache[_pkey] = (_rows, _sums, _counts,
                                 _mins, _maxs, _errs)
            import bisect as _bisect
            _rows, _sums, _counts, _mins, _maxs, _errs = \
                _cache[_pkey]
            _hi_i = _bisect.bisect_right(_rows, bounds[1]) - 1
            _lo_i = _bisect.bisect_left(_rows, bounds[0]) - 1
            if _hi_i >= 0 and _errs[_hi_i] == (
                    _errs[_lo_i] if _lo_i >= 0 else 0):
                def _at(arr, i, default):
                    return arr[i] if i >= 0 else default
                _result = _PrefixNumbers(
                    _sums[_hi_i] - _at(_sums, _lo_i, 0.0),
                    _counts[_hi_i] - _at(_counts, _lo_i, 0),
                    _mins[_hi_i], _maxs[_hi_i])
                if bounds[0] > (_rows[0] if _rows else 0):
                    _result._seg = (
                        self.by_col.get(bounds[2], ()), bounds,
                        skip_hidden, self.sheet.hidden_rows,
                        self.sheet.all_text)
                _cache[_key] = _result
                return _result
        numbers = self._range_numbers_uncached(
            bounds, skip_hidden, skip_subtotal,
            ignore_errors, filtered_unknown)
        if len(_cache) < 4096:
            _cache[_key] = list(numbers)
        return numbers

    def _range_numbers_uncached(self, bounds, skip_hidden=False,
                      skip_subtotal=False, ignore_errors=False,
                      filtered_unknown=True, sheet=None,
                      skip_aggregate=False):
        numbers = []
        _owner = sheet if sheet is not None else self.sheet
        for _i, cell in enumerate(
                self.range_cells(bounds, sheet=sheet)):
            if _i % 4096 == 0:
                _check_deadline()
            # SUBTOTAL(101-111) ignores hidden rows only;
            # hidden columns still count in Excel. Hidden/
            # filtered state is the range owner's, not the
            # formula sheet's.
            if skip_hidden and cell.row in _owner.hidden_rows:
                continue
            if filtered_unknown and skip_subtotal and \
                    cell.row in _owner.filtered_rows:
                # Filtered-out and manually hidden rows carry
                # the same hidden flag; SUBTOTAL treats them
                # differently, so do not guess.
                raise _Unknown(
                    "filtered/manual hidden rows indistinguishable")
            if skip_subtotal and cell.formula and (
                    re.match(
                        r"\s*\+?\(?\s*(?:_xlfn\.)?"
                        + ("(?:SUBTOTAL|AGGREGATE)"
                           if skip_aggregate else "SUBTOTAL")
                        + r"\s*\(",
                        cell.formula, re.IGNORECASE)
                    or re.fullmatch(
                        r"\s*\+?\(?\s*([A-Za-z_][A-Za-z0-9_.]*)"
                        r"\s*\)?\s*", cell.formula)
                    and re.match(
                        r"\s*\+?\(?\s*(?:_xlfn\.)?SUBTOTAL\s*\(",
                        _owner.defined_names.get(
                            re.fullmatch(
                                r"\s*\+?\(?\s*"
                                r"([A-Za-z_][A-Za-z0-9_.]*)"
                                r"\s*\)?\s*",
                                cell.formula).group(1).casefold(),
                            ""), re.IGNORECASE)):
                continue  # Excel SUBTOTAL ignores nested SUBTOTALs
            if cell.is_error:
                if ignore_errors:
                    continue
                raise _KnownError(
                    "error value in aggregate range",
                    kind="na" if isinstance(cell.value, str)
                    and cell.value.strip().upper() == "#N/A"
                    else "error")
            _num = self.cell_number(cell, sheet=sheet)
            if _num is not None:
                numbers.append(_num)
        return numbers

    def range_grid(self, bounds, sheet=None):
        r_lo, r_hi, c_lo, c_hi = bounds
        _src = sheet if sheet is not None else self.sheet
        # Whole-column/row references clamp to the used
        # range: A:A over 3 used rows is a 3-row grid.
        _used = _src.__dict__.get("_used_bounds")
        if _used is None:
            if _src.cells:
                _used = (min(r for r, _c in _src.cells),
                         max(r for r, _c in _src.cells),
                         min(c for _r, c in _src.cells),
                         max(c for _r, c in _src.cells))
            else:
                _used = (1, 0, 1, 0)
            _src.__dict__["_used_bounds"] = _used
        r_hi = min(r_hi, max(_used[1], r_lo))
        c_hi = min(c_hi, max(_used[3], c_lo))
        if (r_hi - r_lo + 1) * (c_hi - c_lo + 1) > 1_000_000:
            raise _Unknown("range too large to re-evaluate")
        return [[_src.cells.get((r, c))
                 for c in range(c_lo, c_hi + 1)]
                for r in range(r_lo, r_hi + 1)]

    # -- coercion ----------------------------------------------------
    def scalar(self, value):
        if isinstance(value, _Range):
            r_lo, r_hi, c_lo, c_hi = value.bounds
            if r_lo == r_hi and c_lo == c_hi:
                _src = value.sheet or self.sheet
                _cell = _src.cells.get((r_lo, c_lo))
                if _cell is None or (_cell.value is None
                                     and not _cell.formula):
                    return None  # blank, not 0/""
                return self.cell_scalar(_cell)
            raise _Unknown("range in scalar context")
        if value is None:
            return 0.0
        return value

    def number(self, value):
        value = self.scalar(value)
        if value is None:
            return 0.0  # blank cell coerces to 0 in arithmetic
        if isinstance(value, bool):
            return 1.0 if value else 0.0
        if isinstance(value, (int, float)):
            return float(value)
        if isinstance(value, str):
            # Formula coercion is strict Excel, not the lenient
            # CSV money parser: "一千"/"$5K"/"1,200*"/"1200CR"
            # are #VALUE! in arithmetic even though a labelled
            # CSV total reads them as amounts.
            parsed = _formula_number(
                value, self.sheet.decimal_comma)
            if parsed is not None:
                return parsed
            text = value.strip()
            if not text:
                raise _KnownError("empty text in arithmetic")
            # SUM("2024-01-01") coerces the date string to its
            # Excel serial; swallowing it hides a stale cache.
            date_match = re.fullmatch(
                r"(\d{4})[-/](\d{1,2})[-/](\d{1,2})", text)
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
                days = (when - epoch).days
                if not self.sheet.date1904 and when < \
                        datetime.date(1900, 3, 1):
                    days -= 1
                return float(days)
            time_match = re.fullmatch(
                r"(\d{1,2}):([0-5]\d)(?::([0-5]\d))?"
                r"\s*([AaPp][Mm])?", text)
            if time_match:
                hour = int(time_match.group(1))
                if time_match.group(4):
                    hour = hour % 12 + (
                        12 if time_match.group(4).lower() == "pm"
                        else 0)
                return (hour * 3600
                        + int(time_match.group(2)) * 60
                        + int(time_match.group(3) or 0)) / 86400.0
            if text.upper() in ("TRUE", "FALSE"):
                # "TRUE"+1 is #VALUE! in Excel (only the
                # boolean TRUE coerces to 1).
                raise _KnownError("text TRUE/FALSE in arithmetic")
            if re.search(
                    r"(?i)\b(?:jan|feb|mar|apr|may|jun|jul|aug|"
                    r"sep|sept|oct|nov|dec)[a-z]*\b", text) or \
                    re.fullmatch(r"[\d./-]+", text):
                # Locale date spellings Excel may coerce; do
                # not guess the locale, disclose unresolved.
                raise _Unknown("locale date text in arithmetic")
            raise _KnownError("text in arithmetic")
        raise _Unknown("not a number")

    def boolean(self, value):
        value = self.scalar(value)
        if value is None:
            return False  # blank is FALSE in a logical context
        if isinstance(value, bool):
            return value
        if isinstance(value, (int, float)):
            return value != 0
        if isinstance(value, str) and value.strip().upper() in (
                "TRUE", "FALSE"):
            return value.strip().upper() == "TRUE"
        if isinstance(value, str):
            raise _KnownError("text is not a boolean")
        raise _Unknown("not a boolean")

    # -- main dispatch ------------------------------------------------
    def eval(self, node):
        kind = node[0]
        if kind in ("num", "str", "bool"):
            return node[1]
        if kind == "error":
            raise _KnownError(
                f"error literal {node[1]}",
                kind="na" if node[1] == "#N/A" else "error")
        if kind == "empty":
            return None
        if kind == "pct":
            return self.number(self.eval(node[1])) / 100.0
        if kind == "un":
            value = self.number(self.eval(node[2]))
            return -value if node[1] == "-" else value
        if kind == "ref":
            qualifier = node[2]
            _target_sheet = self.sheet
            if qualifier:
                name = qualifier[1:-1].replace("''", "'") \
                    if qualifier.startswith("'") else qualifier
                if name.casefold() != self.sheet.name.casefold():
                    _target_sheet = self.sheet.all_sheets.get(
                        name.casefold())
                    if _target_sheet is None:
                        raise _Unknown(
                            "cross-sheet reference to a "
                            "missing sheet")
            bounds = _arg_bounds(node[1], _target_sheet)
            if bounds is None:
                raise _Unknown("unresolvable reference")
            return _Range(bounds, sheet=_target_sheet)
        if kind == "table":
            found = _arg_bounds_ex(node[1], self.sheet,
                                   row=self.row, col=self.col)
            if found is None:
                raise _Unknown("unresolvable table reference")
            bounds, owner = found
            owner_sheet = self.sheet
            if owner and owner.casefold() != \
                    self.sheet.name.casefold():
                owner_sheet = self.sheet.all_sheets.get(
                    owner.casefold())
                if owner_sheet is None:
                    raise _Unknown("table on a missing sheet")
            return _Range(bounds, sheet=owner_sheet)
        if kind == "name":
            key = node[1].casefold().removeprefix("_xlpm.")
            if key in self.env:
                return self.env[key]
            if key in self.sheet.tables and \
                    key not in self.sheet.defined_names:
                found = _arg_bounds_ex(node[1], self.sheet,
                                       row=self.row,
                                       col=self.col)
                if found is None:
                    raise _Unknown("empty table data body")
                bounds, owner = found
                owner_sheet = self.sheet.all_sheets.get(
                    (owner or "").casefold(), self.sheet)
                return _Range(bounds, sheet=owner_sheet)
            target = self.sheet.defined_names.get(key)
            if target is None:
                raise _Unknown("undefined name")
            if len(target) > MAX_FORMULA_CHARS:
                raise _Unknown("defined-name formula too long")
            if _has_relative_ref(target):
                # A relative defined name (Data!$A1) shifts
                # with the using cell; its anchor is not in
                # the file, so disclose instead of treating
                # it as absolute (and never memoise it).
                raise _Unknown("relative defined name")
            # Memoised per sheet: a 200-link name chain read by
            # many cells resolves once, not once per cell
            # (quadratic), and a chain longer than any fixed
            # depth cap still resolves. Cycles are caught by
            # the resolving set, not by a depth guess.
            cache = self.sheet.__dict__.setdefault(
                "_name_value_cache", {})
            _row_dep = bool(re.search(
                r"\b(?:ROW|COLUMN|OFFSET|INDIRECT)\s*\(|"
                r"\[@|#This Row",
                target, re.IGNORECASE))
            if _row_dep:
                # Value depends on the using cell: evaluate
                # fresh, never memoise across rows.
                if key in self.resolving:
                    raise _Unknown("defined-name cycle")
                self.resolving.add(key)
                try:
                    return _Evaluator(
                        self.sheet, self.ordered, self.by_col,
                        self.by_row, self.depth + 1,
                        row=self.row, env=dict(self.env),
                        resolving=self.resolving, col=self.col).eval(
                            _parse_formula(target.lstrip("=")))
                finally:
                    self.resolving.discard(key)
            if key in cache:
                return cache[key]
            if key in self.resolving or \
                    len(self.resolving) > 10000:
                raise _Unknown("defined-name cycle")
            # Walk single-reference chains iteratively and
            # evaluate tail-first: Rate0=Rate1+0, Rate1=...
            # 500 deep must not recurse 500 deep (RecursionError
            # read as "unresolved") or re-parse per cell.
            chain = []
            cur = key
            seen = set()
            while cur not in cache:
                if cur in seen or cur in self.resolving:
                    raise _Unknown("defined-name cycle")
                seen.add(cur)
                cur_target = self.sheet.defined_names.get(cur)
                if cur_target is None:
                    raise _Unknown("undefined name")
                if _has_relative_ref(cur_target):
                    raise _Unknown("relative defined name")
                found = _arg_bounds_ex(
                    cur_target, self.sheet, row=self.row,
                    col=self.col)
                if found is not None:
                    bounds, owner = found
                    owner_sheet = self.sheet.all_sheets.get(
                        (owner or "").casefold(), self.sheet)
                    cache[cur] = _Range(bounds, sheet=owner_sheet)
                    break
                scrub = _scrub_strings(cur_target)
                refs = {
                    t.casefold() for t in re.findall(
                        r"[A-Za-z_\u4e00-\u9fff]"
                        r"[A-Za-z0-9_.\u4e00-\u9fff]*"
                        r"(?!\s*\()", scrub)}
                refs &= self.sheet.defined_names.keys()
                refs -= set(self.env)
                if len(refs) != 1:
                    chain.append((cur, cur_target, None))
                    break
                ref = next(iter(refs))
                chain.append((cur, cur_target, ref))
                cur = ref
            parse_cache = self.sheet.__dict__.setdefault(
                "_name_parse_cache", {})
            for name_key, name_target, ref in reversed(chain):
                env = dict(self.env)
                if ref is not None and ref in cache:
                    env[ref] = cache[ref]
                node = parse_cache.get(name_key)
                if node is None:
                    node = _parse_formula(
                        name_target.lstrip("="))
                    parse_cache[name_key] = node
                self.resolving.add(name_key)
                try:
                    sub = _Evaluator(
                        self.sheet, self.ordered, self.by_col,
                        self.by_row, self.depth + 1,
                        row=self.row, env=env,
                        resolving=self.resolving, col=self.col)
                    cache[name_key] = sub.eval(node)
                finally:
                    self.resolving.discard(name_key)
            return cache[key]
        if kind == "bin":
            return self.binary(node[1], node[2], node[3])
        if kind == "call":
            return self.call(node[1], node[2])
        if kind == "apply":
            callee = self.eval(node[1])
            return self._apply_lambda(callee, node[2])
        raise _Unknown(kind)

    def _apply_lambda(self, callee, args):
        if not (isinstance(callee, tuple) and callee
                and callee[0] == "__lambda__"):
            raise _Unknown("apply non-lambda")
        _tag, params, body, captured = callee
        required = sum(1 for _n, opt in params if not opt)
        if len(args) > len(params):
            raise _KnownError("LAMBDA too many arguments")
        if len(args) < required:
            raise _KnownError(
                "LAMBDA missing required argument")
        if self.depth > 200:
            raise _Unknown("LAMBDA recursion too deep")
        env = dict(captured)
        for i, (name, _opt) in enumerate(params):
            if i >= len(args) or args[i][0] == "empty":
                env[name] = _OMITTED
            else:
                env[name] = self.eval(args[i])
        sub = _Evaluator(
            self.sheet, self.ordered, self.by_col,
            self.by_row, self.depth + 1, row=self.row,
            env=env, resolving=self.resolving, col=self.col)
        return sub.eval(body)

    def array_grid(self, node):
        """Elementwise grid for SUMPRODUCT array expressions
        (--(A1:A3>2), (A1:A3>2)*B1:B3): ranges, scalars
        broadcast, unary/binary/comparison operators.
        Anything else discloses as _Unknown."""
        # Shape from the first range/name-range in the tree.
        shape = []

        def find(item):
            if shape or not isinstance(item, tuple) or not item:
                return
            if item[0] in ("ref", "name", "table"):
                try:
                    value = self.eval(item)
                except _Unknown:
                    return
                if isinstance(value, _Range):
                    r_lo, r_hi, c_lo, c_hi = value.bounds
                    shape.append((r_hi - r_lo + 1,
                                  c_hi - c_lo + 1))
                    return
            for child in item[1:]:
                if isinstance(child, tuple):
                    find(child)
                elif isinstance(child, list):
                    for sub in child:
                        find(sub)
        find(node)
        if not shape:
            raise _Unknown("SUMPRODUCT array shape")
        rows, cols = shape[0]
        if rows * cols > 1_000_000:
            raise _Unknown("range too large to re-evaluate")

        def grid_of(item):
            kind = item[0]
            if kind in ("num", "str", "bool"):
                return [[item[1]] * cols for _ in range(rows)]
            if kind == "empty":
                return [[None] * cols for _ in range(rows)]
            if kind in ("ref", "name", "table"):
                value = self.eval(item)
                if isinstance(value, _Range):
                    cells = self.range_grid(value.bounds, sheet=value.sheet)
                    if len(cells) != rows or \
                            (cells and len(cells[0]) != cols):
                        raise _KnownError(
                            "SUMPRODUCT size mismatch")
                    return [[self.cell_scalar(cell)
                             if cell is not None else 0.0
                             for cell in row] for row in cells]
                return [[value] * cols for _ in range(rows)]
            if kind == "pct":
                inner = grid_of(item[1])
                return [[self.number(v) / 100.0 for v in row]
                        for row in inner]
            if kind == "un":
                inner = grid_of(item[2])
                sign = -1.0 if item[1] == "-" else 1.0
                return [[sign * self.number(v) for v in row]
                        for row in inner]
            if kind == "bin":
                op = item[1]
                left = grid_of(item[2])
                right = grid_of(item[3])
                out = []
                for r in range(rows):
                    row = []
                    for c in range(cols):
                        a, b = left[r][c], right[r][c]
                        if op in ("=", "<>", "<", ">",
                                  "<=", ">="):
                            row.append(_compare(
                                op, 0.0 if a is None else a,
                                0.0 if b is None else b))
                        elif op == "&":
                            def _gt(v):
                                if v is None:
                                    return ""
                                if isinstance(v, bool):
                                    return "TRUE" if v else "FALSE"
                                if isinstance(v, (int, float)):
                                    return _general_text(v)
                                return str(v)
                            row.append(_gt(a) + _gt(b))
                        else:
                            x, y = self.number(a), \
                                self.number(b)
                            if op == "+":
                                row.append(x + y)
                            elif op == "-":
                                row.append(x - y)
                            elif op == "*":
                                row.append(x * y)
                            elif op == "/":
                                if y == 0:
                                    raise _KnownError(
                                        "division by zero")
                                row.append(x / y)
                            elif op == "^":
                                row.append(x ** y)
                            else:
                                raise _Unknown(op)
                    out.append(row)
                return out
            raise _Unknown("SUMPRODUCT array argument")

        return grid_of(node)

    def binary(self, op, left_node, right_node):
        if op == "&":
            def text_of(node):
                value = self.scalar(self.eval(node))
                if isinstance(value, bool):
                    return "TRUE" if value else "FALSE"
                if value is None:
                    return ""
                if isinstance(value, float):
                    return _general_text(value)
                return str(value)
            _l, _r = text_of(left_node), text_of(right_node)
            if len(_l) + len(_r) > 32767:
                raise _KnownError("text over 32767 chars")
            return _l + _r
        if op in ("=", "<>", "<", ">", "<=", ">="):
            def operand(node):
                value = self.eval(node)
                if isinstance(value, _Range):
                    r_lo, r_hi, c_lo, c_hi = value.bounds
                    if r_lo == r_hi and c_lo == c_hi:
                        cell = (value.sheet or self.sheet).cells.get((r_lo, c_lo))
                        if cell is None or cell.value is None:
                            return _EMPTY
                return self.scalar(value)
            left, right = operand(left_node), operand(right_node)
            if left is _EMPTY or right is _EMPTY:
                other = right if left is _EMPTY else left
                if other is _EMPTY:
                    return op in ("=", "<=", ">=")
                # Empty equals "", 0 and FALSE in Excel.
                if other == "" or other is False or other == 0:
                    return op in ("=", "<=", ">=")
                return _compare(op, 0.0 if left is _EMPTY else left,
                                0.0 if right is _EMPTY else right) \
                    if isinstance(other, (int, float)) else \
                    op in ("<>", "<", "<=") if left is _EMPTY else \
                    op in ("<>", ">", ">=")
            return _compare(op, left, right)
        left = self.number(self.eval(left_node))
        right = self.number(self.eval(right_node))
        if op in ("+", "-", "*", "/"):
            if op == "/" and right == 0:
                raise _KnownError("division by zero")
            result = {"+" : left + right, "-": left - right,
                      "*": left * right,
                      "/": left / right if op == "/" else 0}[op]
            if not math.isfinite(result):
                raise _KnownError("arithmetic overflow")
            return result
        if op == "^":
            if left == 0 and right <= 0:
                raise _KnownError("power error")  # 0^0 is #NUM!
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
                          skip_subtotal=False,
                          ignore_errors=False, count_mode=False,
                          filtered_unknown=True,
                          materialize=False,
                          skip_aggregate=False):
        numbers = []
        prefixes = []
        for arg in args:
            if arg[0] == "empty":
                # Omitted argument is a direct 0:
                # AVERAGE(10,,20)=10, MIN=0, COUNT=3 --
                # unlike a blank reference, which is ignored.
                numbers.append(0.0)
                continue
            try:
                value = self.eval(arg)
            except _KnownError:
                if count_mode:
                    continue  # COUNT(NA()) is 0, not #N/A
                raise
            if isinstance(value, _Range):
                got = self.range_numbers(
                    value.bounds, skip_hidden=skip_hidden,
                    skip_subtotal=skip_subtotal,
                    ignore_errors=ignore_errors,
                    filtered_unknown=filtered_unknown,
                    sheet=value.sheet,
                    skip_aggregate=skip_aggregate)
                if isinstance(got, _PrefixNumbers) \
                        and not materialize:
                    prefixes.append(got)
                elif isinstance(got, _PrefixNumbers):
                    # Materialise with the same filters as the
                    # prefix path: text numbers and (when
                    # requested) hidden rows do not count.
                    numbers.extend(self._range_numbers_uncached(
                        value.bounds, skip_hidden, skip_subtotal,
                        ignore_errors, filtered_unknown,
                        sheet=value.sheet,
                        skip_aggregate=skip_aggregate))
                else:
                    numbers.extend(got)
            elif value is None and arg[0] == "call":
                # AVERAGE(IF(TRUE,A4),10): a blank returned
                # through IF/CHOOSE/LET is a direct 0, unlike
                # a blank reference argument, which is ignored.
                numbers.append(0.0)
            elif value is not None:
                if count_mode and isinstance(value, str):
                    # COUNT("a")/COUNT("") ignore direct text;
                    # COUNT("5",TRUE) counts both. SUM("a")
                    # stays #VALUE! via number().
                    parsed = _formula_number(
                        value, self.sheet.decimal_comma)
                    if parsed is not None:
                        numbers.append(parsed)
                    elif re.fullmatch(
                            r"\d{4}[-/]\d{1,2}[-/]\d{1,2}"
                            r"(?:\s+\d{1,2}:\d{2}(?::\d{2})?)?"
                            r"|\d{1,2}:\d{2}(?::\d{2})?"
                            r"\s*(?:[AaPp][Mm])?",
                            value.strip()):
                        numbers.append(0.0)  # date/time counts
                    elif value.strip().upper() in (
                            "TRUE", "FALSE"):
                        numbers.append(
                            1.0 if value.strip().upper() == "TRUE"
                            else 0.0)
                    continue
                numbers.append(self.number(value))
        if prefixes:
            if len(prefixes) == 1 and not numbers:
                return prefixes[0]
            total = sum(x._sum for x in prefixes) + sum(numbers)
            count = sum(x._count for x in prefixes) + len(numbers)
            result = _PrefixNumbers(total, count, None, None)
            result._parts = (prefixes, numbers)
            return result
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
            if criteria is None:
                # Blank criteria (direct ref, INDEX/CHOOSE/
                # LET returning a blank reference) means 0.
                criteria = 0.0
            pairs.append((crit_range.bounds, criteria,
                          crit_range.sheet))
        value_bounds = None
        if value_node is not None:
            value = self.eval(value_node)
            if not isinstance(value, _Range):
                raise _Unknown("value range")
            value_bounds = (value.bounds, value.sheet)
        return value_bounds, pairs

    def matching_values(self, value_bounds, pairs):
        """Numeric values (or count markers) where all criteria hit.

        Exact memo on the sheet: a per-row SUMIF helper column
        re-asks the same range/criteria thousands of times
        (O(n^2) rescans; 2,000 rows took ~47s). Sheet cells
        never change after load, so no invalidation is needed.
        Only successes and _KnownError are cached (_Unknown may
        depend on LET/resolving context); total cached elements
        are capped so threshold criteria cannot OOM the cache.
        """
        def _tag(criteria):
            if isinstance(criteria, (str, int, float, bool)) \
                    or criteria is None:
                return (type(criteria).__name__, repr(criteria))
            return None
        _tags = [_tag(c) for _b, c, _s in pairs]
        if any(t is None for t in _tags):
            return self._matching_values_uncached(
                value_bounds, pairs)
        cache = self.sheet.__dict__.setdefault(
            "_match_cache", {})
        _refs = tuple(
            [value_bounds[1] if value_bounds else None]
            + [ps for _b, _c, ps in pairs])
        key = (
            (value_bounds[0], id(value_bounds[1]))
            if value_bounds else None,
            tuple((b, id(ps), t)
                  for (b, _c, ps), t in zip(pairs, _tags)),
            self.sheet.date1904, self.sheet.all_text)
        hit = cache.get(key)
        if hit is not None:
            kind, payload = hit[0], hit[1]
            if kind == "error":
                raise _KnownError(payload[0], kind=payload[1])
            return list(payload)
        try:
            result = self._matching_values_grouped(
                value_bounds, pairs)
            if result is None:
                result = self._matching_values_uncached(
                    value_bounds, pairs)
        except _KnownError as exc:
            cache[key] = ("error", (str(exc), exc.kind), _refs)
            raise
        if not isinstance(result, _SparseCount):
            _elems = cache.get("_elems", 0)
            if _elems + len(result) <= 2_000_000:
                cache[key] = ("value", tuple(result), _refs)
                cache["_elems"] = _elems + len(result)
        return result

    def _matching_values_grouped(self, value_bounds, pairs):
        """Group-index fast path for single-pair equality.

        A helper column whose criteria differ per row defeats
        the exact memo (2000 distinct categories: ~42s). For
        plain-text or numeric equality criteria, index the
        criteria range once by match key and answer each row
        in O(matches). Returns None to fall back to the scan
        for anything else (operators, wildcards, dates,
        blanks, booleans, uncached formulas, shape errors --
        the scan keeps its exact semantics and exceptions).
        The index is built only on the second sighting of the
        same ranges, so one-off calls never pay for it.
        """
        if len(pairs) != 1:
            return None
        bounds, criteria, crit_sheet = pairs[0]
        area = (bounds[1] - bounds[0] + 1) * \
            (bounds[3] - bounds[2] + 1)
        if area > 1_000_000:
            return None
        if value_bounds is not None and (
                value_bounds[0][1] - value_bounds[0][0],
                value_bounds[0][3] - value_bounds[0][2]) != (
                bounds[1] - bounds[0], bounds[3] - bounds[2]):
            return None  # scan raises the shape error
        if isinstance(criteria, bool) or criteria is None:
            return None
        if isinstance(criteria, str):
            if not criteria or criteria[0] in "=<>":
                return None
            if criteria.strip().casefold() in ("true", "false"):
                return None
            if any(ch in criteria for ch in "*?~#"):
                return None
            if re.fullmatch(
                    r"\s*([+-]?)([$€£¥]?)(\d[\d,]*(?:\.\d*)?|"
                    r"\.\d+)([eE][+-]?\d+)?(%)?\s*", criteria):
                return None  # numeric-string criteria
            if re.fullmatch(
                    r"(\d{4})[-/](\d{1,2})[-/](\d{1,2})"
                    r"(\s+\d{1,2}:[0-5]\d(:[0-5]\d)?)?"
                    r"|\d{1,2}:[0-5]\d(:[0-5]\d)?",
                    criteria.strip()):
                return None  # date/time criteria
            lookup = [("t", criteria.lower())]
        elif isinstance(criteria, (int, float)):
            lookup = [("n", float(f"{float(criteria):.15g}")),
                      ("x", str(criteria).casefold())]
        else:
            return None
        cache = self.sheet.__dict__.setdefault(
            "_match_cache", {})
        _vb = value_bounds[0] if value_bounds else None
        _vs = value_bounds[1] if value_bounds else None
        ikey = ("group", bounds, id(crit_sheet), _vb, id(_vs),
                self.sheet.date1904)
        index = cache.get(ikey)
        if index is None:
            seen = cache.setdefault("_group_seen", set())
            if ikey not in seen:
                seen.add(ikey)
                return None  # first sighting: plain scan
            crit_grid = self.range_grid(bounds, sheet=crit_sheet)
            value_grid = self.range_grid(_vb, sheet=_vs) \
                if _vb is not None else None
            index = {}
            _pos = 0
            for r, row_cells in enumerate(crit_grid):
                for c, cell in enumerate(row_cells):
                    _pos += 1
                    if cell is not None and cell.formula \
                            and cell.value is None:
                        index = None
                        break
                    vcell = value_grid[r][c] \
                        if value_grid is not None else None
                    if vcell is not None and vcell.formula \
                            and vcell.value is None:
                        index = None
                        break
                    if cell is None or cell.is_error:
                        continue
                    keys = []
                    if cell.number is not None and not isinstance(
                            cell.value, bool) and not cell.is_text:
                        keys.append(
                            ("n", float(f"{cell.number:.15g}")))
                    elif isinstance(cell.value, str):
                        if cell.value == "" and cell.formula:
                            continue
                        keys.append(("t", cell.value.lower()))
                        keys.append(
                            ("x", cell.value.casefold()))
                    else:
                        continue  # blank/bool: never matches
                    if value_grid is None:
                        entry = (_pos, 1.0, None)
                    elif vcell is not None and vcell.is_error:
                        entry = (_pos, None, "na" if str(
                            vcell.value).strip().upper() == "#N/A"
                            else "error")
                    else:
                        entry = (_pos, self.cell_number(
                            vcell, sheet=_vs), None)
                    for k in keys:
                        index.setdefault(k, []).append(entry)
                if index is None:
                    break
            if index is None:
                # Uncached formula in range: never index;
                # remember so later calls skip straight to scan.
                cache[ikey] = False
                return None
            cache[ikey] = (index, (crit_sheet, _vs))
            index = cache[ikey]
        if index is False:
            return None
        groups = index[0]
        entries = []
        for k in lookup:
            entries.extend(groups.get(k, ()))
        entries.sort(key=lambda e: e[0])
        out = []
        for _pos, value, error_kind in entries:
            if error_kind is not None:
                raise _KnownError(
                    "error value in matched range",
                    kind=error_kind)
            out.append(value)
        return out

    def _matching_values_uncached(self, value_bounds, pairs):
        """Uncached matching_values body (see wrapper)."""
        # Whole-column ranges: iterate cells that exist instead
        # of materialising a million-row grid.
        _shapes = {(b[1] - b[0], b[3] - b[2])
                   for b, _, _s in pairs}
        if len(_shapes) > 1:
            raise _KnownError("criteria ranges differ in size")
        _vb = value_bounds[0] if value_bounds else None
        _vs = value_bounds[1] if value_bounds else None
        if _vb is not None and (
                _vb[1] - _vb[0], _vb[3] - _vb[2]) not in _shapes:
            raise _KnownError("value range differs in size")
        _area0 = (pairs[0][0][1] - pairs[0][0][0] + 1) * \
            (pairs[0][0][3] - pairs[0][0][2] + 1)
        if len(pairs) * _area0 > 4_000_000 and \
                _area0 <= 1_000_000:
            # Dense grids per pair would materialise
            # pairs x area cells; disclose instead.
            raise _Unknown("criteria pairs x area over cap")
        if any((b[1] - b[0] + 1) * (b[3] - b[2] + 1) > 1_000_000
               for b, _, _s in pairs):
            offsets = set()
            for bounds, _, _ps in pairs:
                for cell in self.range_cells(bounds, sheet=_ps):
                    offsets.add((cell.row - bounds[0],
                                 cell.col - bounds[2]))
            if _vb is not None:
                for cell in self.range_cells(_vb, sheet=_vs):
                    offsets.add((cell.row - _vb[0],
                                 cell.col - _vb[2]))
            out = []
            if value_bounds is None and all(
                    _criteria_match(None, criteria,
                                    self.sheet.date1904)
                    for _, criteria, _s in pairs):
                _b = pairs[0][0]
                _area = (_b[1] - _b[0] + 1) * (_b[3] - _b[2] + 1)
                _blank = max(_area - len(offsets), 0)
                if _blank > 1_000_000:
                    out = _SparseCount(_blank)
                else:
                    out.extend([1.0] * _blank)
            for dr, dc in sorted(offsets):
                if all(_criteria_match(
                        (_ps or self.sheet).cells.get(
                            (b[0] + dr, b[2] + dc)),
                        criteria, self.sheet.date1904,
                                    self.sheet.all_text)
                        for b, criteria, _ps in pairs):
                    if value_bounds is None:
                        out.append(1.0)
                    else:
                        cell = (_vs or self.sheet).cells.get(
                            (_vb[0] + dr, _vb[2] + dc))
                        if cell is not None and cell.is_error:
                            raise _KnownError(
                                "error value in matched range",
                                kind="na" if str(cell.value)
                                .strip().upper() == "#N/A"
                                else "error")
                        out.append(self.cell_number(
                            cell, sheet=_vs))
            return out
        grids = [self.range_grid(bounds, sheet=_ps)
                 for bounds, _, _ps in pairs]
        rows = len(grids[0])
        cols = len(grids[0][0]) if rows else 0
        for grid in grids:
            if len(grid) != rows or (grid and len(grid[0]) != cols):
                raise _KnownError("criteria ranges differ in size")
        value_grid = None
        if _vb is not None:
            value_grid = self.range_grid(_vb, sheet=_vs)
            if len(value_grid) != rows or \
                    (value_grid and len(value_grid[0]) != cols):
                # SUMIF allows a differently-sized sum range anchored
                # at its top-left; only honour the same-size shape
                # plus the single-column/row broadcast Excel does.
                raise _KnownError("value range differs in size")
        out = []
        for r in range(rows):
            for c in range(cols):
                if all(_criteria_match(
                        grid[r][c], criteria,
                        self.sheet.date1904)
                       for grid, (_, criteria, _s) in zip(grids, pairs)):
                    if value_grid is None:
                        out.append(1.0)
                    else:
                        cell = value_grid[r][c]
                        if cell is not None and cell.is_error:
                            raise _KnownError(
                                "error value in matched range",
                                kind="na" if str(cell.value)
                                .strip().upper() == "#N/A"
                                else "error")
                        out.append(self.cell_number(
                            cell, sheet=_vs))
        return out

    def call(self, fn, args):
        _arity = {
            "WEBSERVICE": (1, 1), "FILTERXML": (2, 2),
            "ENCODEURL": (1, 1), "CUBEMEMBER": (2, 3),
            "CUBEVALUE": (1, 255), "CUBESET": (2, 4),
            "CUBESETCOUNT": (1, 1),
            "CUBEMEMBERPROPERTY": (3, 3),
            "CUBERANKEDMEMBER": (3, 4),
            "CUBEKPIMEMBER": (3, 4)}
        if fn in _arity:
            _lo, _hi = _arity[fn]
            if not _lo <= len(args) <= _hi:
                raise _KnownError(f"{fn} arity")
            raise _Unknown(fn + " external")
        if fn == "GETPIVOTDATA":
            if len(args) < 2 or len(args) % 2:
                raise _KnownError("GETPIVOTDATA arity")
            raise _Unknown("GETPIVOTDATA")
        if fn == "LET":
            if len(args) < 3 or len(args) % 2 == 0:
                raise _KnownError("LET arity")
            env = dict(self.env)
            bindings = []
            for i in range(0, len(args) - 1, 2):
                if args[i][0] != "name":
                    raise _Unknown("LET binding name")
                bindings.append((
                    args[i][1].casefold().removeprefix("_xlpm."),
                    args[i + 1]))
            # Excel evaluates LET bindings eagerly: an
            # unused LET(x,1/0,5) is still an error. LAMBDA
            # values are the exception (not called).
            def _names_in(item):
                found = set()
                if isinstance(item, tuple):
                    if item and item[0] == "name":
                        found.add(item[1].casefold()
                                  .removeprefix("_xlpm."))
                    for child in item[1:]:
                        found |= _names_in(child)
                elif isinstance(item, list):
                    for child in item:
                        found |= _names_in(child)
                return found
            needed = _names_in(args[-1])
            changed = True
            while changed:
                changed = False
                for _name, _value_node in bindings:
                    if _name in needed:
                        for dep in _names_in(_value_node):
                            if dep not in needed:
                                needed.add(dep)
                                changed = True
            for _name, _value_node in bindings:
                if isinstance(_value_node, tuple) and \
                        _value_node and \
                        _value_node[0] == "call" and \
                        str(_value_node[1]).upper() \
                        .removeprefix("_XLFN.") == "LAMBDA":
                    env[_name] = _Evaluator(
                        self.sheet, self.ordered,
                        self.by_col, self.by_row,
                        self.depth + 1, row=self.row,
                        env=dict(env),
                        resolving=self.resolving).eval(
                            _value_node)
                    continue
                sub = _Evaluator(
                    self.sheet, self.ordered, self.by_col,
                    self.by_row, self.depth + 1, row=self.row,
                    env=env, resolving=self.resolving)
                env[_name] = sub.eval(_value_node)
            sub = _Evaluator(
                self.sheet, self.ordered, self.by_col,
                self.by_row, self.depth + 1, row=self.row,
                env=env, resolving=self.resolving)
            return sub.eval(args[-1])
        if fn == "LAMBDA":
            if not args:
                raise _KnownError("LAMBDA arity")
            params = []
            seen_optional = False
            for node in args[:-1]:
                optional = False
                if node[0] == "name":
                    name = node[1]
                elif node[0] == "optparam":
                    name = node[1]
                    optional = True
                else:
                    raise _KnownError(
                        "LAMBDA parameter shape")
                name = name.casefold().removeprefix(
                    "_xlpm.")
                if optional:
                    seen_optional = True
                elif seen_optional:
                    raise _KnownError(
                        "LAMBDA optional before required")
                params.append((name, optional))
            return ("__lambda__", params, args[-1],
                    dict(self.env))
        if fn == "ISOMITTED":
            if len(args) != 1:
                raise _KnownError("ISOMITTED arity")
            node = args[0]
            if node[0] == "name":
                key = node[1].casefold().removeprefix(
                    "_xlpm.")
                if key in self.env:
                    return self.env[key] is _OMITTED
                if key in self.sheet.defined_names:
                    return False
                raise _Unknown("ISOMITTED undefined name")
            return False
        if fn.casefold() in self.env and isinstance(
                self.env[fn.casefold()], tuple) and \
                self.env[fn.casefold()] and \
                self.env[fn.casefold()][0] == "__lambda__":
            return self._apply_lambda(
                self.env[fn.casefold()], args)
        if fn.casefold() in self.sheet.defined_names and \
                fn not in _EXCEL_FUNCTIONS:
            target = self.sheet.defined_names[
                fn.casefold()]
            if re.match(
                    r"\s*(?:_xlfn\.)?(?:_xlws\.)?LAMBDA\s*\(",
                    target, re.IGNORECASE):
                callee = _Evaluator(
                    self.sheet, self.ordered, self.by_col,
                    self.by_row, self.depth + 1,
                    row=self.row, env=dict(self.env),
                    resolving=self.resolving,
                    col=self.col).eval(
                        _parse_formula(target.lstrip("=")))
                return self._apply_lambda(callee, args)
        if fn == "NA":
            if args:
                raise _Unknown("NA arity")
            raise _KnownError("#N/A", kind="na")
        if fn in ("TRUE", "FALSE"):
            if args:
                raise _KnownError(f"{fn} arity")
            return fn == "TRUE"
        if fn in ("ISERROR", "ISERR", "ISNA", "ISBLANK",
                  "ISNUMBER", "ISTEXT", "ISLOGICAL",
                  "ISNONTEXT"):
            if len(args) != 1:
                raise _KnownError(f"{fn} arity")
            try:
                value = self.scalar(self.eval(args[0]))
            except _KnownError as exc:
                if fn == "ISERROR":
                    return True
                if fn == "ISERR":
                    return exc.kind != "na"
                if fn == "ISNA":
                    return exc.kind == "na"
                # ISNONTEXT of an error is TRUE; the rest
                # are FALSE.
                return fn == "ISNONTEXT"
            return {
                "ISERROR": False, "ISERR": False, "ISNA": False,
                "ISBLANK": value is None,
                "ISNUMBER": isinstance(value, (int, float))
                and not isinstance(value, bool),
                "ISTEXT": isinstance(value, str),
                "ISLOGICAL": isinstance(value, bool),
                "ISNONTEXT": not isinstance(value, str)}[fn]
        if fn == "ISFORMULA":
            if len(args) != 1:
                raise _KnownError("ISFORMULA arity")
            try:
                raw = self.eval(args[0])
            except _KnownError:
                return False
            if isinstance(raw, _Range):
                r1, r2, c1, c2 = raw.bounds
                if r1 != r2 or c1 != c2:
                    return False
                cell = self.sheet.cells.get((r1, c1))
                return bool(cell is not None and cell.formula)
            return False
        if fn == "T":
            if len(args) != 1:
                raise _KnownError("T arity")
            value = self.scalar(self.eval(args[0]))
            return value if isinstance(value, str) else ""
        if fn in ("TYPE", "ERROR.TYPE", "ISREF", "N"):
            if len(args) != 1:
                raise _KnownError(f"{fn} arity")
            if fn == "ISREF":
                # Only a reference node (or INDEX/OFFSET/
                # INDIRECT result) is a reference; a value
                # expression, even an erroring one, is not.
                try:
                    return isinstance(self.eval(args[0]), _Range)
                except _KnownError:
                    return False
            try:
                raw = self.eval(args[0])
                value = self.scalar(raw)
            except _KnownError as exc:
                if fn == "TYPE":
                    return 16.0
                if fn == "ERROR.TYPE":
                    codes = {"#NULL!": 1, "#DIV/0!": 2,
                             "#VALUE!": 3, "#REF!": 4,
                             "#NAME?": 5, "#NUM!": 6,
                             "#N/A": 7, "#GETTING_DATA": 8}
                    msg = str(exc).upper()
                    for token, code in codes.items():
                        if token in msg:
                            return float(code)
                    if exc.kind == "na":
                        return 7.0
                    if exc.kind == "ref":
                        return 4.0
                    if "division by zero" in str(exc):
                        return 2.0
                    raise _Unknown("error kind not modelled")
                raise  # N(error) propagates
            if fn == "ERROR.TYPE":
                raise _KnownError("#N/A", kind="na")
            if fn == "TYPE":
                if isinstance(raw, _Range) and (
                        raw.bounds[0] != raw.bounds[1]
                        or raw.bounds[2] != raw.bounds[3]):
                    return 64.0
                if isinstance(value, bool):
                    return 4.0
                if isinstance(value, str):
                    return 2.0
                return 1.0  # number or blank
            # N: number itself, TRUE 1, FALSE/text/blank 0,
            # dates are numbers already.
            if isinstance(value, bool):
                return 1.0 if value else 0.0
            if isinstance(value, (int, float)):
                return float(value)
            return 0.0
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
        if fn == "CHOOSE":
            if len(args) < 2:
                raise _KnownError("CHOOSE arity")
            index = int(self.number(self.eval(args[0])))
            if not 1 <= index < len(args):
                raise _KnownError("CHOOSE index out of range")
            # CHOOSE returns the reference itself: a blank
            # chosen cell stays blank (ISBLANK/COUNT see it),
            # and a chosen range feeds aggregates.
            return self.eval(args[index])
        if fn == "IFS":
            if len(args) < 2 or len(args) % 2:
                raise _KnownError("IFS arity")
            for i in range(0, len(args), 2):
                if self.boolean(self.eval(args[i])):
                    return self.scalar(self.eval(args[i + 1]))
            raise _KnownError("IFS no true condition", kind="na")
        if fn == "SWITCH":
            if len(args) < 3:
                raise _KnownError("SWITCH arity")
            probe = self.scalar(self.eval(args[0]))
            if probe is None:
                probe = 0.0  # blank coerces to 0
            pairs = args[1:]
            default = pairs[-1] if len(pairs) % 2 else None
            if default is not None:
                pairs = pairs[:-1]
            for i in range(0, len(pairs), 2):
                candidate = self.scalar(self.eval(pairs[i]))
                if candidate is None:
                    candidate = 0.0
                if type(candidate) is type(probe) and \
                        candidate == probe or (
                        isinstance(candidate, (int, float))
                        and isinstance(probe, (int, float))
                        and not isinstance(candidate, bool)
                        and not isinstance(probe, bool)
                        and candidate == probe) or (
                        isinstance(candidate, str)
                        and isinstance(probe, str)
                        and candidate.casefold()
                        == probe.casefold()):
                    return self.scalar(self.eval(pairs[i + 1]))
            if default is not None:
                return self.scalar(self.eval(default))
            raise _KnownError("SWITCH no match", kind="na")
        if fn in ("SUM", "AVERAGE", "COUNT", "MIN", "MAX", "PRODUCT",
                  "COUNTA"):
            if not args:
                # SUM()/COUNT() with a stored 0 is a corrupt
                # formula Excel would not write, not a clean 0.
                raise _KnownError(f"{fn} with no arguments")
            if fn == "COUNTA":
                count = 0
                for arg in args:
                    try:
                        value = self.eval(arg)
                    except _KnownError:
                        count += 1  # COUNTA(NA()) counts it
                        continue
                    if isinstance(value, _Range):
                        count += sum(
                            1 for cell in self.range_cells(value.bounds, sheet=value.sheet)
                            if cell.value is not None or cell.formula)
                    elif value is not None or arg[0] in (
                            "empty", "call"):
                        count += 1
                return float(count)
            numbers = self.aggregate_numbers(
                args, ignore_errors=(fn == "COUNT"),
                count_mode=(fn == "COUNT"),
                materialize=(fn == "PRODUCT"))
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
        if fn in ("MEDIAN", "MODE", "MODE.SNGL", "MODE.MULT",
                  "STDEV", "STDEVP", "STDEVA", "STDEVPA",
                  "STDEV.S", "STDEV.P", "VAR", "VARP", "VARA",
                  "VARPA", "VAR.S", "VAR.P", "AVERAGEA",
                  "LARGE", "SMALL", "PERCENTILE",
                  "PERCENTILE.INC", "PERCENTILE.EXC",
                  "QUARTILE", "QUARTILE.INC", "QUARTILE.EXC"):
            _k_fns = ("LARGE", "SMALL", "PERCENTILE",
                      "PERCENTILE.INC", "PERCENTILE.EXC",
                      "QUARTILE", "QUARTILE.INC", "QUARTILE.EXC")
            if fn in _k_fns:
                if len(args) != 2:
                    raise _Unknown(f"{fn} arity")
                k = self.number(self.eval(args[1]))
                numbers = self.aggregate_numbers(
                    args[:1], materialize=True)
            else:
                if not args:
                    raise _KnownError(f"{fn} with no arguments")
                k = None
                if fn in ("AVERAGEA", "STDEVA", "STDEVPA",
                          "VARA", "VARPA"):
                    # A variants: text counts 0, TRUE 1,
                    # FALSE 0 in ranges; blanks skipped.
                    numbers = []
                    for _arg in args:
                        _v = self.eval(_arg)
                        if isinstance(_v, _Range):
                            for _c in self.range_cells(
                                    _v.bounds,
                                    sheet=_v.sheet):
                                if _c.is_error:
                                    raise _KnownError(
                                        f"{fn} error input")
                                if isinstance(
                                        _c.value, bool):
                                    numbers.append(
                                        1.0 if _c.value
                                        else 0.0)
                                elif _c.number is not None \
                                        and not _c.is_text:
                                    numbers.append(_c.number)
                                elif isinstance(
                                        _c.value, str):
                                    numbers.append(0.0)
                        elif isinstance(_v, bool):
                            numbers.append(
                                1.0 if _v else 0.0)
                        elif isinstance(_v, (int, float)):
                            numbers.append(float(_v))
                        elif isinstance(_v, str):
                            numbers.append(0.0)
                else:
                    numbers = self.aggregate_numbers(
                        args, materialize=True)
            if isinstance(numbers, _PrefixNumbers):
                numbers = list(numbers._parts[1]) if hasattr(
                    numbers, "_parts") else []
            _name = {"MODE.SNGL": "MODE", "MODE.MULT": "MODE",
                     "STDEV.S": "STDEV", "STDEVA": "STDEV",
                     "STDEVPA": "STDEVP",
                     "STDEV.P": "STDEVP", "VAR.S": "VAR",
                     "VARA": "VAR", "VARPA": "VARP",
                     "VAR.P": "VARP"}.get(fn, fn)
            if fn == "AVERAGEA":
                if not numbers:
                    raise _KnownError("AVERAGEA of no values")
                return sum(numbers) / len(numbers)
            result = _statistic(_name, list(numbers), k)
            if result is None:
                raise _KnownError(
                    f"{fn} undefined for these inputs",
                    kind="na" if _name == "MODE" else "error")
            return result
        if fn in ("DSUM", "DAVERAGE", "DCOUNT", "DCOUNTA",
                  "DMAX", "DMIN", "DPRODUCT", "DSTDEV",
                  "DSTDEVP", "DVAR", "DVARP", "DGET"):
            if len(args) != 3:
                raise _Unknown(f"{fn} arity")
            db = self.eval(args[0])
            crit = self.eval(args[2])
            if not isinstance(db, _Range) or \
                    not isinstance(crit, _Range):
                raise _Unknown(f"{fn} range")
            field = self.scalar(self.eval(args[1]))
            grid = self.range_grid(db.bounds, sheet=db.sheet)
            cgrid = self.range_grid(crit.bounds,
                                    sheet=crit.sheet)
            if not grid or not cgrid:
                raise _Unknown(f"{fn} empty range")
            def _hdr(cell):
                if cell is None:
                    return ""
                v = self.cell_scalar(cell) if not (
                    cell.formula and cell.value is None) \
                    else None
                return str(v).strip().casefold() \
                    if v is not None else ""
            headers = [_hdr(c) for c in grid[0]]
            if isinstance(field, (int, float)) and \
                    not isinstance(field, bool):
                fidx = int(field) - 1
                if not 0 <= fidx < len(headers):
                    raise _KnownError(f"{fn} field index")
            elif isinstance(field, str) and \
                    field.strip().casefold() in headers:
                fidx = headers.index(field.strip().casefold())
            else:
                raise _KnownError(f"{fn} field label")
            crit_cols = []
            for j, cell in enumerate(cgrid[0]):
                label = _hdr(cell)
                if not label:
                    # Computed criteria (blank header +
                    # formula) are disclosed, not guessed.
                    if any(r[j] is not None and r[j].formula
                           for r in cgrid[1:]):
                        raise _Unknown(
                            f"{fn} computed criteria")
                    continue
                if label not in headers:
                    raise _KnownError(
                        f"{fn} criteria label")
                crit_cols.append((j, headers.index(label)))
            matched = []
            for row in grid[1:]:
                for crow in cgrid[1:]:
                    ok = True
                    for j, di in crit_cols:
                        ccell = crow[j] if j < len(crow) \
                            else None
                        if ccell is None or (
                                ccell.value is None
                                and not ccell.formula):
                            continue  # blank criteria: any
                        criteria = self.cell_scalar(ccell)
                        dcell = row[di] if di < len(row) \
                            else None
                        try:
                            hit = _criteria_match(
                                dcell, criteria,
                                self.sheet.date1904)
                        except _Unknown:
                            # Uncached formula input: resolve.
                            if dcell is not None and \
                                    dcell.formula:
                                _v = self.resolved_value(dcell)
                                hit = _criteria_match(
                                    Cell(dcell.row, dcell.col,
                                         _v), criteria,
                                    self.sheet.date1904)
                            else:
                                raise
                        if not hit:
                            ok = False
                            break
                    if ok:
                        matched.append(row)
                        break
            cells = [r[fidx] if fidx < len(r) else None
                     for r in matched]
            if fn == "DGET":
                if not cells:
                    raise _KnownError("DGET no match")
                if len(cells) > 1:
                    raise _KnownError("DGET multiple matches",
                                      kind="num")
                return self.cell_scalar(cells[0]) \
                    if cells[0] is not None else None
            if fn == "DCOUNTA":
                return float(sum(
                    1 for c in cells if c is not None and (
                        c.value is not None or c.formula)))
            numbers = []
            for c in cells:
                if c is None:
                    continue
                if c.is_error:
                    raise _KnownError(f"{fn} error input")
                n = self.cell_number(c)
                if n is not None:
                    numbers.append(n)
            if fn == "DCOUNT":
                return float(len(numbers))
            if not numbers:
                if fn in ("DSUM", "DPRODUCT"):
                    return 0.0
                raise _KnownError(f"{fn} of no numbers")
            _map = {"DSUM": "SUM", "DAVERAGE": "AVERAGE",
                    "DMAX": "MAX", "DMIN": "MIN",
                    "DSTDEV": "STDEV", "DSTDEVP": "STDEVP",
                    "DVAR": "VAR", "DVARP": "VARP"}
            if fn == "DPRODUCT":
                result = 1.0
                for n in numbers:
                    result *= n
                return result
            result = _aggregate(_map[fn], numbers)
            if result is None:
                raise _KnownError(f"{fn} undefined")
            return result
        if fn == "SUMPRODUCT":
            grids = []
            for arg in args:
                try:
                    value = self.eval(arg)
                except _Unknown:
                    value = None
                if isinstance(value, _Range):
                    grid = []
                    for row in self.range_grid(value.bounds, sheet=value.sheet):
                        values = []
                        for cell in row:
                            if cell is not None and cell.is_error:
                                raise _KnownError(
                                    "error value in SUMPRODUCT",
                                    kind="na" if str(cell.value)
                                    .strip().upper() == "#N/A"
                                    else "error")
                            _num = self.cell_number(
                                cell, sheet=value.sheet)
                            values.append(
                                _num if _num is not None else 0.0)
                        grid.append(values)
                    grids.append(grid)
                else:
                    # Array condition: --(A1:A3>2),
                    # (A1:A3>2)*B1:B3, (A1:A3="x")*1 ...
                    grid = self.array_grid(arg)
                    grids.append([[
                        0.0 if isinstance(v, bool) or
                        v is None or isinstance(v, str)
                        else float(v)
                        for v in row] for row in grid])
            if not grids:
                raise _Unknown("SUMPRODUCT arity")
            rows = len(grids[0])
            cols = len(grids[0][0]) if grids[0] else 0
            total = 0.0
            for r in range(rows):
                for c in range(cols):
                    product = 1.0
                    for grid in grids:
                        if len(grid) != rows or \
                                len(grid[r]) != cols:
                            raise _KnownError(
                                "SUMPRODUCT size mismatch")
                        product *= grid[r][c]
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
            if criteria is None:
                criteria = 0.0  # blank criteria means 0
            value_bounds = (crit.bounds, crit.sheet)
            if len(args) == 3:
                value = self.eval(args[2])
                if not isinstance(value, _Range):
                    raise _Unknown("SUMIF sum range")
                # Excel anchors the sum range at its top-left and
                # takes the criteria range's shape from there.
                r_lo, _, c_lo, _ = value.bounds
                cr_lo, cr_hi, cc_lo, cc_hi = crit.bounds
                value_bounds = ((r_lo, r_lo + (cr_hi - cr_lo),
                                 c_lo, c_lo + (cc_hi - cc_lo)),
                                value.sheet)
            values = [v for v in self.matching_values(
                value_bounds, [(crit.bounds, criteria,
                                crit.sheet)])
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
            grid = self.range_grid(table.bounds, sheet=table.sheet)
            if fn == "HLOOKUP":
                grid = [list(row) for row in zip(*grid)] if grid else []
            if not exact:
                # Approximate lookup: a blank lookup value
                # and blank keys are the number 0 (exact mode
                # keeps blank distinct). Excel binary-searches
                # assuming ascending keys; on unsorted keys
                # its result is an artefact of the search, so
                # disclose instead of asserting either way.
                if lookup is None:
                    lookup = 0.0
                _keys = []
                for row in grid:
                    _kc = row[0] if row else None
                    if _kc is not None and _kc.is_error:
                        raise _KnownError(
                            "error in lookup table")
                    _keys.append(self.cell_scalar(_kc))
                if not _keys_monotonic(_keys):
                    raise _Unknown(
                        "approximate lookup on unsorted keys")
            chosen = None
            for row in grid:
                key_cell = row[0] if row else None
                if key_cell is not None and key_cell.is_error:
                    if exact:
                        continue
                    raise _KnownError("error in lookup table")
                key = self.cell_scalar(key_cell)
                if exact:
                    if _exact_match(key_cell, lookup, self.sheet.all_text,
                                 self.cell_scalar(key_cell)):
                        chosen = row
                        break
                elif _compare("<=", key, lookup):
                    chosen = row
                else:
                    break
            if index < 1:
                # Excel: index < 1 is #VALUE!, index past the
                # table is #REF! -- neither is #N/A, so IFNA
                # must not swallow them.
                raise _KnownError("lookup index below 1")
            width = len(grid[0]) if grid else 0
            if index > width:
                raise _KnownError(
                    "lookup index past table", kind="ref")
            if chosen is None:
                raise _KnownError("lookup not found", kind="na")
            return self.cell_scalar(chosen[index - 1])
        if fn == "INDEX":
            if len(args) not in (2, 3):
                raise _Unknown("INDEX arity")
            table = self.eval(args[0])
            if not isinstance(table, _Range):
                raise _Unknown("INDEX range")
            grid = self.range_grid(table.bounds, sheet=table.sheet)
            r_lo, r_hi, c_lo, c_hi = table.bounds
            def _index_arg(arg):
                if arg[0] == "empty":
                    return 0
                return int(self.number(self.eval(arg)))
            row_no = _index_arg(args[1])
            if len(args) == 2:
                if len(grid) == 1 or len(grid[0]) == 1:
                    # 1-D range: the single index walks it.
                    pos = row_no
                    if pos == 0:
                        return _Range(table.bounds, sheet=table.sheet)
                    if not 1 <= pos <= max(len(grid),
                                           len(grid[0])):
                        raise _KnownError("INDEX out of range")
                    if len(grid) == 1:
                        return _Range(
                            (r_lo, r_lo, c_lo + pos - 1,
                             c_lo + pos - 1), sheet=table.sheet)
                    return _Range(
                        (r_lo + pos - 1, r_lo + pos - 1,
                         c_lo, c_lo), sheet=table.sheet)
                # 2-D range with column_num omitted returns
                # the whole row, not its first cell:
                # SUM(INDEX(A1:B2,2)) sums the row.
                col_no = 0
            else:
                col_no = _index_arg(args[2])
            if row_no < 0 or col_no < 0 or \
                    row_no > len(grid) or col_no > len(grid[0]):
                raise _KnownError("INDEX out of range")
            if row_no == 0 and col_no == 0:
                return _Range(table.bounds, sheet=table.sheet)
            if row_no == 0:
                return _Range((r_lo, r_hi,
                               c_lo + col_no - 1,
                               c_lo + col_no - 1),
                              sheet=table.sheet)
            if col_no == 0:
                return _Range((r_lo + row_no - 1,
                               r_lo + row_no - 1, c_lo, c_hi),
                              sheet=table.sheet)
            return _Range(
                (r_lo + row_no - 1, r_lo + row_no - 1,
                 c_lo + col_no - 1, c_lo + col_no - 1),
                sheet=table.sheet)
        if fn == "MATCH":
            if len(args) not in (2, 3):
                raise _Unknown("MATCH arity")
            lookup = self.scalar(self.eval(args[0]))
            table = self.eval(args[1])
            if not isinstance(table, _Range):
                raise _Unknown("MATCH range")
            match_type = int(self.number(self.eval(args[2]))) \
                if len(args) == 3 else 1
            grid = self.range_grid(table.bounds, sheet=table.sheet)
            if len(grid) > 1 and len(grid[0]) > 1:
                # MATCH's lookup array is one row or one
                # column; a 2-D range is #N/A in Excel, never
                # a silent search of its first row.
                raise _KnownError(
                    "MATCH 2-D lookup array", kind="na")
            cells = [row[0] for row in grid] if len(grid[0]) == 1 \
                else list(grid[0])
            if match_type != 0:
                if lookup is None:
                    lookup = 0.0
                _keys = [self.cell_scalar(c) for c in cells]
                if not _keys_monotonic(
                        _keys, descending=match_type < 0):
                    raise _Unknown(
                        "approximate MATCH on unsorted keys")
            chosen = None
            for i, cell in enumerate(cells, start=1):
                if match_type == 0:
                    if _exact_match(cell, lookup, self.sheet.all_text,
                                 self.cell_scalar(cell)):
                        return float(i)
                elif match_type > 0:
                    key = self.cell_scalar(cell)
                    if _compare("<=", key, lookup):
                        chosen = i
                    else:
                        break
                else:
                    key = self.cell_scalar(cell)
                    if _compare(">=", key, lookup):
                        chosen = i
                    else:
                        break
            if chosen is None:
                raise _KnownError("MATCH not found", kind="na")
            return float(chosen)
        if fn == "AGGREGATE":
            if len(args) < 3:
                raise _Unknown("AGGREGATE arity")
            code = int(self.number(self.eval(args[0])))
            option = int(self.number(self.eval(args[1])))
            names = {1: "AVERAGE", 2: "COUNT", 3: "COUNTA",
                     4: "MAX", 5: "MIN", 6: "PRODUCT",
                     7: "STDEV", 8: "STDEVP", 9: "SUM",
                     10: "VAR", 11: "VARP", 12: "MEDIAN",
                     13: "MODE", 14: "LARGE", 15: "SMALL",
                     16: "PERCENTILE.INC", 17: "QUARTILE.INC",
                     18: "PERCENTILE.EXC", 19: "QUARTILE.EXC"}
            if code not in names or not 0 <= option <= 7:
                raise _Unknown("AGGREGATE code/option")
            if names[code] == "COUNTA":
                count = 0
                for arg in args[2:]:
                    value = self.eval(arg)
                    if isinstance(value, _Range):
                        for c in self.range_cells(value.bounds, sheet=value.sheet):
                            if option in (1, 3, 5, 7) and \
                                    c.row in \
                                    self.sheet.hidden_rows:
                                continue
                            if option <= 3 and c.formula and \
                                    re.match(
                                        r"\s*\+?\(?\s*"
                                        r"(?:_xlfn\.)?"
                                        r"(?:SUBTOTAL|AGGREGATE)"
                                        r"\s*\(", c.formula,
                                        re.IGNORECASE):
                                continue
                            if option in (2, 3, 6, 7) and (
                                    c.is_error or (
                                        c.formula
                                        and c.value is None
                                        and isinstance(
                                            self.cell_scalar(c),
                                            _KnownError))):
                                continue
                            if c.value is not None or c.formula:
                                count += 1
                    elif value is not None:
                        count += 1
                return float(count)
            _agg_k = None
            _agg_args = args[2:]
            if names[code] in ("LARGE", "SMALL",
                               "PERCENTILE.INC",
                               "QUARTILE.INC",
                               "PERCENTILE.EXC",
                               "QUARTILE.EXC"):
                if len(args) < 4:
                    raise _Unknown("AGGREGATE k arity")
                _agg_k = self.number(self.eval(args[-1]))
                _agg_args = args[2:-1]
            numbers = self.aggregate_numbers(
                _agg_args,
                skip_hidden=option in (1, 3, 5, 7),
                skip_subtotal=option <= 3,
                skip_aggregate=option <= 3,
                ignore_errors=option in (2, 3, 6, 7),
                count_mode=(names[code] == "COUNT"),
                filtered_unknown=False,
                materialize=names[code] not in (
                    "SUM", "AVERAGE", "COUNT", "MIN", "MAX"))
            if names[code] == "PRODUCT":
                result = 1.0
                for n in numbers:
                    result *= n
                return result if numbers else 0.0
            if _agg_k is not None or names[code] in (
                    "MEDIAN", "MODE", "STDEV", "STDEVP",
                    "VAR", "VARP"):
                if isinstance(numbers, _PrefixNumbers):
                    raise _Unknown("AGGREGATE statistic prefix")
                result = _statistic(names[code],
                                    list(numbers), _agg_k)
            else:
                result = _aggregate(names[code], numbers)
            if result is None:
                raise _KnownError("aggregate of no numbers",
                                 kind="na" if names[code] == "MODE"
                                 else "error")
            return result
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
            if names[base] == "COUNTA":
                count = 0
                for arg in args[1:]:
                    value = self.eval(arg)
                    if isinstance(value, _Range):
                        for c in self.range_cells(value.bounds, sheet=value.sheet):
                            if c.row in \
                                    self.sheet.filtered_rows:
                                raise _Unknown(
                                    "filtered/manual hidden rows "
                                    "indistinguishable")
                            if code > 100 and c.row in \
                                    self.sheet.hidden_rows:
                                continue
                            if c.formula and (
                                    re.match(
                                        r"\s*\+?\(?\s*"
                                        r"(?:_xlfn\.)?SUBTOTAL\s*\(",
                                        c.formula, re.IGNORECASE)
                                    or _nested_subtotal_name(
                                        c, self.sheet)):
                                continue
                            if c.value is not None or c.formula:
                                count += 1
                    elif value is not None:
                        count += 1
                return float(count)
            numbers = self.aggregate_numbers(
                args[1:], skip_hidden=code > 100,
                skip_subtotal=True,
                ignore_errors=base in (2, 3),
                count_mode=(names[base] == "COUNT"),
                materialize=names[base] not in (
                    "SUM", "AVERAGE", "COUNT", "MIN", "MAX"))
            if names[base] == "PRODUCT":
                result = 1.0
                for n in numbers:
                    result *= n
                return result if numbers else 0.0
            result = _aggregate(names[base], numbers)
            if result is None:
                raise _KnownError("subtotal of no numbers")
            return result
        if fn in ("AND", "OR", "XOR"):
            values = []
            for arg in args:
                value = self.eval(arg)
                if isinstance(value, _Range):
                    # Excel ignores text and empty cells in a
                    # reference; only logicals/numbers count.
                    # Error cells still propagate (#DIV/0! in
                    # AND/OR is an error, IFERROR catches it).
                    for cell in self.range_cells(
                            value.bounds, sheet=value.sheet):
                        if cell.is_error:
                            raise _KnownError(
                                "error value in AND/OR range",
                                kind="na" if isinstance(
                                    cell.value, str)
                                and cell.value.strip().upper()
                                == "#N/A" else "error")
                        _v = self.cell_scalar(cell) \
                            if cell.formula and \
                            cell.value is None else cell.value
                        if isinstance(_v, bool) or (
                                isinstance(_v, (int, float))
                                and not cell.is_text):
                            values.append(self.boolean(_v))
                else:
                    values.append(self.boolean(value))
            if not values:
                raise _KnownError("AND/OR of nothing")
            if fn == "XOR":
                return sum(1 for v in values if v) % 2 == 1
            return all(values) if fn == "AND" else any(values)
        if fn == "NOT":
            if len(args) != 1:
                raise _Unknown("NOT arity")
            return not self.boolean(self.eval(args[0]))
        if fn in ("ROUND", "ROUNDUP", "ROUNDDOWN", "TRUNC", "ABS",
                  "INT", "SQRT", "SIGN", "POWER", "MOD", "LEN",
                  "VALUE", "DATE", "TIME", "YEAR", "MONTH", "DAY",
                  "WEEKDAY", "EDATE", "EOMONTH", "NETWORKDAYS",
                  "DATEDIF", "WORKDAY", "CHAR", "CODE", "TEXT",
                  "PMT", "PV", "FV", "NPER", "IPMT", "PPMT",
                  "NPV", "IRR", "XNPV", "RATE", "DAYS", "SIN", "COS", "TAN", "ASIN", "ACOS",
                  "ATAN", "ATAN2", "SINH", "COSH", "TANH",
                  "ASINH", "ACOSH", "ATANH", "PI", "RADIANS",
                  "DEGREES", "LOG", "LN", "LOG10", "EXP",
                  "FACT", "FACTDOUBLE", "COMBIN", "COMBINA",
                  "PERMUT", "PERMUTATIONA", "GCD", "LCM",
                  "EVEN", "ODD", "SQRTPI", "QUOTIENT", "SUMSQ",
                  "SERIESSUM", "MULTINOMIAL",
                  "LEFT", "RIGHT", "MID", "UPPER", "LOWER",
                  "PROPER", "TRIM", "SUBSTITUTE", "REPLACE",
                  "CONCATENATE", "CONCAT", "TEXTJOIN",
                  "FIND", "SEARCH", "HOUR", "MINUTE",
                  "SECOND", "WEEKNUM", "YEARFRAC",
                  "ISOWEEKNUM", "DAYS360", "WORKDAY.INTL",
                  "NETWORKDAYS.INTL", "DATEVALUE",
                  "TIMEVALUE",
                  "MROUND", "CEILING", "FLOOR",
                  "CEILING.MATH", "FLOOR.MATH",
                  "CEILING.PRECISE", "FLOOR.PRECISE",
                  "ISO.CEILING"):
            return self.scalar_function(fn, args)
        if fn in ("XMATCH", "LOOKUP"):
            lookup = self.scalar(self.eval(args[0]))
            table = self.eval(args[1])
            if not isinstance(table, _Range):
                raise _Unknown(f"{fn} range")
            grid = self.range_grid(table.bounds,
                                   sheet=table.sheet)
            if fn == "LOOKUP" and len(args) == 2:
                # Array form: search first row/column,
                # return last row/column (wider than tall
                # searches the first row).
                if len(grid[0]) > len(grid):
                    keys = list(grid[0])
                    values = list(grid[-1])
                else:
                    keys = [row[0] for row in grid]
                    values = [row[-1] for row in grid]
                if lookup is None:
                    lookup = 0.0
                _keys = [self.cell_scalar(c) for c in keys]
                if not _keys_monotonic(_keys):
                    raise _Unknown(
                        "LOOKUP on unsorted keys")
                chosen = None
                for i, key in enumerate(_keys):
                    if _compare("<=", key, lookup):
                        chosen = i
                    else:
                        break
                if chosen is None:
                    raise _KnownError("LOOKUP not found",
                                      kind="na")
                return self.cell_scalar(values[chosen])
            if len(grid) > 1 and len(grid[0]) > 1:
                raise _KnownError(f"{fn} 2-D lookup array",
                                  kind="na")
            cells = [row[0] for row in grid] \
                if len(grid[0]) == 1 else list(grid[0])
            if fn == "LOOKUP":
                if len(args) != 3:
                    raise _Unknown("LOOKUP arity")
                result = self.eval(args[2])
                if not isinstance(result, _Range):
                    raise _Unknown("LOOKUP result range")
                rgrid = self.range_grid(result.bounds,
                                        sheet=result.sheet)
                values = [row[0] for row in rgrid] \
                    if len(rgrid[0]) == 1 else list(rgrid[0])
                if lookup is None:
                    lookup = 0.0
                _keys = [self.cell_scalar(c) for c in cells]
                if not _keys_monotonic(_keys):
                    raise _Unknown("LOOKUP on unsorted keys")
                chosen = None
                for i, key in enumerate(_keys):
                    if _compare("<=", key, lookup):
                        chosen = i
                    else:
                        break
                if chosen is None or chosen >= len(values):
                    raise _KnownError("LOOKUP not found",
                                      kind="na")
                return self.cell_scalar(values[chosen])
            # XMATCH(lookup, array, [match_mode], [search_mode])
            match_mode = int(self.number(self.eval(args[2]))) \
                if len(args) >= 3 else 0
            search_mode = int(self.number(self.eval(args[3]))) \
                if len(args) >= 4 else 1
            pairs = list(enumerate(cells, start=1))
            if search_mode == -1:
                pairs.reverse()
            elif search_mode in (2, -2):
                _keys = [self.cell_scalar(c) for c in cells]
                if not _keys_monotonic(
                        _keys, descending=search_mode == -2):
                    raise _Unknown(
                        "binary XMATCH on unsorted keys")
            elif search_mode != 1:
                raise _Unknown("XMATCH search_mode")
            if match_mode in (0, 2):
                for i, cell in pairs:
                    if match_mode == 0:
                        criteria = lookup.replace(
                            "~", "~~").replace(
                            "*", "~*").replace("?", "~?") \
                            if isinstance(lookup, str) \
                            else lookup
                        matched = _exact_match(cell, criteria, self.sheet.all_text,
                                     self.cell_scalar(cell))
                    else:
                        matched = isinstance(lookup, str) and \
                            cell is not None and isinstance(
                                cell.value, str) and \
                            _wildcard_match(lookup, cell.value)
                    if matched:
                        return float(i)
                raise _KnownError("XMATCH not found", kind="na")
            if match_mode in (-1, 1):
                probe = 0.0 if lookup is None else lookup
                best = None
                for i, cell in pairs:
                    key = self.cell_scalar(cell)
                    if match_mode == -1 and _compare(
                            "<=", key, probe):
                        if best is None or _compare(
                                ">", key, best[1]):
                            best = (i, key)
                    if match_mode == 1 and _compare(
                            ">=", key, probe):
                        if best is None or _compare(
                                "<", key, best[1]):
                            best = (i, key)
                if best is None:
                    raise _KnownError("XMATCH not found",
                                      kind="na")
                return float(best[0])
            raise _Unknown("XMATCH match_mode")
        if fn == "XLOOKUP":
            if len(args) < 3:
                raise _Unknown("XLOOKUP arity")
            lookup = self.scalar(self.eval(args[0]))
            keys = self.eval(args[1])
            values = self.eval(args[2])
            if not isinstance(keys, _Range) \
                    or not isinstance(values, _Range):
                raise _Unknown("XLOOKUP range")
            key_grid = self.range_grid(keys.bounds, sheet=keys.sheet)
            value_grid = self.range_grid(values.bounds, sheet=values.sheet)
            if len(key_grid) > 1 and len(key_grid[0]) > 1:
                # Lookup array must be one row or column;
                # a 2-D range is #VALUE!, not its first row.
                raise _KnownError("XLOOKUP 2-D lookup array")
            vertical = len(key_grid[0]) == 1
            key_cells = [row[0] for row in key_grid] \
                if vertical else list(key_grid[0])
            # Return array may be wider/taller than the keys:
            # XLOOKUP over B1:C2 returns the whole matched
            # row, not just its first column.
            if vertical:
                if len(value_grid) != len(key_cells):
                    raise _KnownError("XLOOKUP size mismatch")
                value_cells = [row[0] for row in value_grid]
            else:
                if len(value_grid[0]) != len(key_cells):
                    raise _KnownError("XLOOKUP size mismatch")
                value_cells = list(value_grid[0])
            def _xlookup_return(index):
                vr_lo, vr_hi, vc_lo, vc_hi = values.bounds
                if vertical and vc_hi > vc_lo:
                    return _Range((vr_lo + index, vr_lo + index,
                                   vc_lo, vc_hi),
                                  sheet=values.sheet)
                if not vertical and vr_hi > vr_lo:
                    return _Range((vr_lo, vr_hi,
                                   vc_lo + index, vc_lo + index),
                                  sheet=values.sheet)
                return self.cell_scalar(value_cells[index])
            match_mode = int(self.number(self.eval(args[4]))) \
                if len(args) >= 5 else 0
            search_mode = int(self.number(self.eval(args[5]))) \
                if len(args) >= 6 else 1
            if len(key_cells) != len(value_cells):
                raise _KnownError("XLOOKUP size mismatch")
            pairs = list(enumerate(key_cells))
            if search_mode == -1:
                pairs.reverse()
            elif search_mode in (2, -2):
                # Binary search assumes sorted keys (2
                # ascending, -2 descending); on unsorted
                # keys Excel's hit/miss is a search artefact,
                # so disclose rather than linear-scan a
                # confident answer.
                if any(c is not None and c.is_error
                       for c in key_cells):
                    raise _Unknown(
                        "binary XLOOKUP with error keys")
                _keys = [self.cell_scalar(c)
                         for c in key_cells]
                if not _keys_monotonic(
                        _keys, descending=search_mode == -2):
                    raise _Unknown(
                        "binary XLOOKUP on unsorted keys")
            elif search_mode != 1:
                raise _Unknown("XLOOKUP search_mode")
            if match_mode in (0, 2):
                for _idx, key_cell in pairs:
                    criteria = lookup
                    if match_mode == 0 and isinstance(lookup, str):
                        criteria = lookup.replace("~", "~~") \
                            .replace("*", "~*") \
                            .replace("?", "~?")
                    if match_mode == 0:
                        # XLOOKUP exact mode has no wildcards:
                        # pass the escaped criteria so a literal
                        # * in the lookup stays literal.
                        matched = _exact_match(key_cell, criteria, self.sheet.all_text,
                                     self.cell_scalar(key_cell))
                    else:
                        # Wildcard mode: the lookup is a text
                        # pattern, never a criteria operator
                        # (">=5" matches the text ">=5").
                        matched = isinstance(lookup, str) and \
                            key_cell is not None and \
                            not key_cell.is_error and \
                            isinstance(key_cell.value, str) and \
                            _wildcard_match(
                                lookup, key_cell.value)
                    if matched:
                        return _xlookup_return(_idx)
            elif match_mode in (-1, 1):
                # Exact or next smaller (-1) / larger (1)
                # under Excel's total order (numbers < text
                # < FALSE < TRUE), blank lookup/key = 0.
                # Skipping blank/bool/cross-type keys made a
                # blank key invisible to next-smaller.
                cmp_lookup = _order_key(lookup)
                best = None
                for _idx, key_cell in pairs:
                    if key_cell is not None \
                            and key_cell.is_error:
                        raise _KnownError(
                            "error in XLOOKUP keys")
                    cmp_key = _order_key(
                        self.cell_scalar(key_cell))
                    if match_mode == -1 and \
                            cmp_key <= cmp_lookup and \
                            (best is None or cmp_key > best[0]):
                        best = (cmp_key, _idx)
                    if match_mode == 1 and \
                            cmp_key >= cmp_lookup and \
                            (best is None or cmp_key < best[0]):
                        best = (cmp_key, _idx)
                if best is not None:
                    return _xlookup_return(best[1])
            else:
                raise _Unknown("XLOOKUP match_mode")
            if len(args) >= 4:
                return self.scalar(self.eval(args[3]))
            raise _KnownError("XLOOKUP not found", kind="na")
        raise _Unknown(f"function {fn}")

    def _finance(self, fn, args):
        """Closed-form finance: PMT/PV/FV/NPER/IPMT/PPMT/NPV.
        IRR/XNPV/RATE stay disclosed unresolved."""
        def num(i, default=0.0):
            if i >= len(args) or args[i][0] == "empty":
                return default
            return self.number(self.eval(args[i]))
        if fn == "NPV":
            if len(args) < 2:
                raise _KnownError("NPV arity")
            rate = num(0)
            if rate <= -1:
                raise _KnownError("NPV rate domain")
            values = self.aggregate_numbers(
                args[1:], materialize=True)
            return sum(v / (1 + rate) ** (i + 1)
                       for i, v in enumerate(values))
        if fn == "IRR":
            if not 1 <= len(args) <= 2:
                raise _KnownError("IRR arity")
            values = self.aggregate_numbers(
                args[:1], materialize=True)
            if len(values) < 2 or not (
                    any(v > 0 for v in values)
                    and any(v < 0 for v in values)):
                raise _KnownError("IRR needs sign change")
            guess = num(1, 0.1)
            def npv(r):
                return sum(v / (1 + r) ** i
                           for i, v in enumerate(values))
            lo, hi = -0.999999, 10.0
            if npv(lo) * npv(hi) > 0:
                raise _KnownError("IRR no root in range")
            for _ in range(200):
                mid = (lo + hi) / 2
                if npv(lo) * npv(mid) <= 0:
                    hi = mid
                else:
                    lo = mid
            return (lo + hi) / 2
        if fn == "XNPV":
            if len(args) != 3:
                raise _KnownError("XNPV arity")
            rate = num(0)
            if rate <= -1:
                raise _KnownError("XNPV rate domain")
            values = self.aggregate_numbers(
                args[1:2], materialize=True)
            dates = self.aggregate_numbers(
                args[2:3], materialize=True)
            if not values or len(values) != len(dates):
                raise _KnownError("XNPV shape")
            d0 = dates[0]
            if any(d < d0 for d in dates):
                raise _KnownError("XNPV date before first")
            return sum(v / (1 + rate) ** ((d - d0) / 365)
                       for v, d in zip(values, dates))
        if fn == "RATE":
            if not 3 <= len(args) <= 6:
                raise _KnownError("RATE arity")
            nper, pmt, pv = num(0), num(1), num(2)
            fv, typ = num(3), num(4)
            if nper <= 0:
                raise _KnownError("RATE nper domain")
            def resid(r):
                if r == 0:
                    return pv + pmt * nper + fv
                return pv * (1 + r) ** nper + pmt * (
                    1 + r * typ) * ((1 + r) ** nper - 1) / r + fv
            lo, hi = -0.999999, 10.0
            if resid(lo) * resid(hi) > 0:
                # Try the guess neighbourhood before giving up
                raise _KnownError("RATE no root in range")
            for _ in range(200):
                mid = (lo + hi) / 2
                if resid(lo) * resid(mid) <= 0:
                    hi = mid
                else:
                    lo = mid
            return (lo + hi) / 2
        _arity = {"PMT": (3, 5), "PV": (3, 5), "FV": (3, 5),
                  "NPER": (3, 5), "IPMT": (4, 6),
                  "PPMT": (4, 6)}
        if fn in _arity and not _arity[fn][0] <= len(args) \
                <= _arity[fn][1]:
            raise _KnownError(f"{fn} arity")
        rate, nper = num(0), num(1)
        if rate <= -1:
            raise _KnownError(f"{fn} rate domain")
        if fn in ("IPMT", "PPMT"):
            per, pv = num(1), num(3)
            nper = num(2)
            fv, typ = num(4), num(5)
            if not 1 <= per <= nper:
                raise _KnownError("IPMT period out of range")
            pmt = self._finance_pmt(rate, nper, pv, fv, typ)
            if rate == 0:
                return 0.0 if fn == "IPMT" else pmt
            # Balance before period per.
            bal = pv * (1 + rate) ** (per - 1) + pmt * (
                (1 + rate * typ)
                * ((1 + rate) ** (per - 1) - 1) / rate)
            interest = -bal * rate if typ == 0 else \
                -(bal - pmt) * rate if per > 1 else 0.0
            return interest if fn == "IPMT" else pmt - interest
        if fn == "NPER":
            pmt, pv = num(1), num(2)
            fv, typ = num(3), num(4)
            if rate == 0:
                if pmt == 0:
                    raise _KnownError("NPER undefined")
                return -(pv + fv) / pmt
            arg = (pmt * (1 + rate * typ) / rate - fv) / (
                pv + pmt * (1 + rate * typ) / rate)
            if arg <= 0:
                raise _KnownError("NPER undefined")
            return math.log(arg) / math.log(1 + rate)
        pv, fv, typ = num(2), num(3), num(4)
        if fn == "PMT":
            return self._finance_pmt(rate, nper, pv, fv, typ)
        if fn == "PV":
            pmt = num(2)
            fv, typ = num(3), num(4)
            if rate == 0:
                return -(fv + pmt * nper)
            return -(fv + pmt * (1 + rate * typ)
                     * ((1 + rate) ** nper - 1) / rate) \
                / (1 + rate) ** nper
        # FV
        pmt = num(2)
        pv, typ = num(3), num(4)
        if rate == 0:
            return -(pv + pmt * nper)
        return -(pv * (1 + rate) ** nper + pmt
                 * (1 + rate * typ)
                 * ((1 + rate) ** nper - 1) / rate)

    @staticmethod
    def _finance_pmt(rate, nper, pv, fv, typ):
        if nper == 0:
            raise _KnownError("PMT nper is zero")
        if rate == 0:
            return -(pv + fv) / nper
        return -(rate * (fv + pv * (1 + rate) ** nper)) / (
            (1 + rate * typ) * ((1 + rate) ** nper - 1))

    def _math_fn(self, fn, args):
        def num(i):
            return self.number(self.eval(args[i]))
        def arity(lo, hi=None):
            if not lo <= len(args) <= (hi or lo):
                raise _Unknown(f"{fn} arity")
        try:
            if fn == "PI":
                arity(0)
                return math.pi
            if fn == "ATAN2":
                arity(2)
                x, y = num(0), num(1)
                if x == 0 and y == 0:
                    raise _KnownError("ATAN2(0,0)")
                return math.atan2(y, x)
            if fn in ("LOG",):
                arity(1, 2)
                x = num(0)
                base = num(1) if len(args) > 1 else 10.0
                if x <= 0 or base <= 0 or base == 1:
                    raise _KnownError("LOG domain")
                return math.log(x, base)
            if fn == "QUOTIENT":
                arity(2)
                if num(1) == 0:
                    raise _KnownError("QUOTIENT by zero")
                return float(int(float(
                    f"{num(0) / num(1):.15g}")))
            if fn == "SUMSQ":
                total = 0.0
                for a in args:
                    v = self.eval(a)
                    if isinstance(v, _Range):
                        for c in self.range_cells(v.bounds,
                                                  sheet=v.sheet):
                            n = self.cell_number(c)
                            if n is not None:
                                total += n * n
                    else:
                        n = self.number(v)
                        total += n * n
                return total
            if fn == "MULTINOMIAL":
                vals = []
                for a in args:
                    v = self.eval(a)
                    if isinstance(v, _Range):
                        vals += [self.cell_number(c)
                                 for c in self.range_cells(
                                     v.bounds, sheet=v.sheet)]
                    else:
                        vals.append(self.number(v))
                vals = [int(float(f"{v:.15g}")) for v in vals
                        if v is not None]
                if any(v < 0 for v in vals):
                    raise _KnownError("MULTINOMIAL domain")
                total_n = sum(vals)
                if total_n > 170:
                    raise _KnownError("MULTINOMIAL overflow")
                result = math.factorial(total_n)
                for v in vals:
                    result //= math.factorial(v)
                return float(result)
            if fn == "SERIESSUM":
                arity(4)
                x, n0, m = num(0), num(1), num(2)
                coeffs = self.eval(args[3])
                if isinstance(coeffs, _Range):
                    cs_ = [self.cell_number(c) for c in
                           self.range_cells(coeffs.bounds,
                                            sheet=coeffs.sheet)]
                else:
                    cs_ = [self.number(coeffs)]
                return sum((c or 0.0) * x ** (n0 + i * m)
                           for i, c in enumerate(cs_))
            if fn in ("COMBIN", "COMBINA", "PERMUT",
                      "PERMUTATIONA", "GCD", "LCM"):
                arity(2) if fn != "GCD" and fn != "LCM" \
                    else arity(1, 255)
                if fn in ("GCD", "LCM"):
                    vals = []
                    for a in args:
                        v = self.eval(a)
                        if isinstance(v, _Range):
                            vals += [
                                int(float(f"{n:.15g}"))
                                for c in self.range_cells(
                                    v.bounds, sheet=v.sheet)
                                if (n := self.cell_number(c))
                                is not None]
                        else:
                            vals.append(int(float(
                                f"{self.number(v):.15g}")))
                    if any(v < 0 for v in vals):
                        raise _KnownError(f"{fn} domain")
                    if fn == "GCD":
                        return float(math.gcd(*vals))
                    result = 1
                    for v in vals:
                        if v == 0:
                            return 0.0
                        result = result // math.gcd(result, v) * v
                        if result > 2 ** 1024:
                            raise _KnownError("LCM overflow")
                    return float(result)
                if num(0) < 0 or num(1) < 0:
                    raise _KnownError(f"{fn} domain")
                n = int(float(f"{num(0):.15g}"))
                k = int(float(f"{num(1):.15g}"))
                if fn not in ("COMBINA", "PERMUTATIONA") \
                        and k > n:
                    raise _KnownError(f"{fn} domain")
                if fn == "COMBIN" and k in (0, n):
                    return 1.0
                if fn == "COMBIN" and k == 1:
                    return float(n)
                # Bound before building big integers: a tiny
                # CSV must not hang the checker (FACT(1e7)).
                if fn == "PERMUTATIONA":
                    if n > 1 and k * math.log10(n) > 308.25:
                        raise _KnownError(f"{fn} overflow")
                    return float(n) ** k
                _top = n + k - 1 if fn == "COMBINA" else n
                _log10 = (math.lgamma(_top + 1)
                          - math.lgamma(k + 1)
                          - (math.lgamma(_top - k + 1)
                             if fn != "PERMUT" else 0.0)
                          ) / math.log(10)
                if _log10 > 308.25:
                    raise _KnownError(f"{fn} overflow")
                if fn == "COMBIN":
                    return float(math.comb(n, k))
                if fn == "COMBINA":
                    return float(math.comb(n + k - 1, k)) \
                        if n else float(k == 0)
                return float(math.perm(n, k))
            arity(1)
            x = num(0)
            if fn in ("ASIN", "ACOS") and not -1 <= x <= 1:
                raise _KnownError(f"{fn} domain")
            if fn == "ACOSH" and x < 1:
                raise _KnownError("ACOSH domain")
            if fn == "ATANH" and not -1 < x < 1:
                raise _KnownError("ATANH domain")
            if fn in ("LN", "LOG10") and x <= 0:
                raise _KnownError(f"{fn} domain")
            if fn == "EXP":
                if x > 709.782712893384:
                    raise _KnownError("EXP overflow")
                return math.exp(x)
            if fn in ("FACT", "FACTDOUBLE"):
                if x < 0:
                    raise _KnownError("FACT domain")
                n = int(float(f"{x:.15g}"))
                if fn == "FACT":
                    if n > 170:
                        raise _KnownError("FACT overflow")
                    return float(math.factorial(n))
                if n > 300:
                    raise _KnownError("FACTDOUBLE overflow")
                result = 1
                for i in range(n, 0, -2):
                    result *= i
                return float(result)
            if fn == "EVEN":
                return float(math.ceil(x / 2) * 2) if x >= 0 \
                    else float(math.floor(x / 2) * 2)
            if fn == "ODD":
                v = math.ceil(abs(x))
                if v % 2 == 0:
                    v += 1
                return float(v if x >= 0 else -v)
            if fn == "SQRTPI":
                if x < 0:
                    raise _KnownError("SQRTPI domain")
                return math.sqrt(x * math.pi)
            if fn == "RADIANS":
                return math.radians(x)
            if fn == "DEGREES":
                return math.degrees(x)
            return getattr(math, fn.lower())(x)
        except OverflowError:
            raise _KnownError(f"{fn} overflow")
        except ValueError:
            raise _KnownError(f"{fn} domain")

    def scalar_function(self, fn, args):
        _arity = {"LEN": (1, 1), "VALUE": (1, 1), "DATE": (3, 3),
                  "TIME": (3, 3), "YEAR": (1, 1), "MONTH": (1, 1),
                  "DAY": (1, 1), "WEEKDAY": (1, 2),
                  "EDATE": (2, 2), "EOMONTH": (2, 2),
                  "NETWORKDAYS": (2, 3), "DATEDIF": (3, 3),
                  "WORKDAY": (2, 3), "CHAR": (1, 1),
                  "CODE": (1, 1), "ABS": (1, 1), "INT": (1, 1),
                  "SIGN": (1, 1), "SQRT": (1, 1),
                  "POWER": (2, 2), "MOD": (2, 2),
                  "ROUND": (2, 2), "ROUNDUP": (2, 2),
                  "ROUNDDOWN": (2, 2), "TRUNC": (1, 2),
                  "TEXT": (2, 2), "LEFT": (1, 2),
                  "RIGHT": (1, 2), "MID": (3, 3),
                  "UPPER": (1, 1), "LOWER": (1, 1),
                  "PROPER": (1, 1), "TRIM": (1, 1),
                  "SUBSTITUTE": (3, 4), "REPLACE": (4, 4),
                  "FIND": (2, 3), "SEARCH": (2, 3),
                  "MROUND": (2, 2), "CEILING": (2, 3),
                  "FLOOR": (2, 3), "CEILING.MATH": (1, 3),
                  "FLOOR.MATH": (1, 3),
                  "CEILING.PRECISE": (1, 2),
                  "FLOOR.PRECISE": (1, 2),
                  "ISO.CEILING": (1, 2),
                  "HOUR": (1, 1), "MINUTE": (1, 1),
                  "SECOND": (1, 1), "WEEKNUM": (1, 2),
                  "YEARFRAC": (2, 3), "ISOWEEKNUM": (1, 1),
                  "DAYS360": (2, 3), "DAYS": (2, 2),
                  "WORKDAY.INTL": (2, 4),
                  "NETWORKDAYS.INTL": (2, 4),
                  "DATEVALUE": (1, 1), "TIMEVALUE": (1, 1)}
        if fn in _arity and not (
                _arity[fn][0] <= len(args) <= _arity[fn][1]):
            raise _KnownError(f"{fn} arity")
        if fn in ("PMT", "PV", "FV", "NPER", "IPMT",
                  "PPMT", "NPV", "IRR", "XNPV", "RATE"):
            return self._finance(fn, args)
        if fn in ("SIN", "COS", "TAN", "ASIN", "ACOS",
                  "ATAN", "ATAN2", "SINH", "COSH", "TANH",
                  "ASINH", "ACOSH", "ATANH", "PI", "RADIANS",
                  "DEGREES", "LOG", "LN", "LOG10", "EXP",
                  "FACT", "FACTDOUBLE", "COMBIN", "COMBINA",
                  "PERMUT", "PERMUTATIONA", "GCD", "LCM",
                  "EVEN", "ODD", "SQRTPI", "QUOTIENT",
                  "SUMSQ", "SERIESSUM", "MULTINOMIAL"):
            return self._math_fn(fn, args)
        if fn == "TEXT":
            value = self.scalar(self.eval(args[0]))
            fmt = self.scalar(self.eval(args[1]))
            rendered = _text_format(
                value, fmt, self.sheet.date1904)
            if rendered is None:
                raise _Unknown("TEXT format shape")
            return rendered
        if fn in ("LEFT", "RIGHT", "MID", "UPPER", "LOWER",
                  "PROPER", "TRIM", "SUBSTITUTE", "REPLACE",
                  "CONCATENATE", "CONCAT", "TEXTJOIN",
                  "FIND", "SEARCH"):
            def text_of(value):
                if value is None:
                    return ""  # blank cell, not 0
                value = self.scalar(value)
                if value is None:
                    return ""
                if isinstance(value, bool):
                    return "TRUE" if value else "FALSE"
                if isinstance(value, (int, float)):
                    return _general_text(value)
                return str(value)

            def arg_text(i):
                return text_of(self.eval(args[i]))

            def units(text):
                raw = text.encode("utf-16-le")
                return [raw[i:i + 2]
                        for i in range(0, len(raw), 2)]

            def from_units(parts):
                result = b"".join(parts).decode(
                    "utf-16-le", "surrogatepass")
                if any(0xD800 <= ord(ch) <= 0xDFFF
                       for ch in result):
                    raise _Unknown(
                        "slice splits a surrogate pair")
                return result

            def checked(result):
                if len(result) > 32767 or (
                        len(result) > 16383 and
                        len(result.encode("utf-16-le")) // 2
                        > 32767):
                    raise _KnownError("text over 32767 chars")
                return result

            if fn in ("LEFT", "RIGHT", "MID"):
                text = arg_text(0)
                parts = units(text)
                if fn == "MID":
                    start = int(self.number(self.eval(args[1])))
                    count = int(self.number(self.eval(args[2])))
                    if start < 1 or count < 0:
                        raise _KnownError("MID domain")
                    return checked(from_units(
                        parts[start - 1:start - 1 + count]))
                count = int(self.number(self.eval(args[1]))) \
                    if len(args) > 1 else 1
                if count < 0:
                    raise _KnownError(f"{fn} domain")
                return checked(from_units(
                    parts[:count] if fn == "LEFT"
                    else parts[max(0, len(parts) - count):]
                    if count else []))
            if fn in ("UPPER", "LOWER", "PROPER", "TRIM"):
                text = arg_text(0)
                if fn in ("UPPER", "LOWER"):
                    _mapped = text.upper() if fn == "UPPER" \
                        else text.lower()
                    if len(_mapped) != len(text) or any(
                            len(ch.upper()) != 1
                            or len(ch.lower()) != 1
                            for ch in text):
                        # Excel maps 1:1 (ß stays ß); Python
                        # full mapping expands. Disclose.
                        raise _Unknown(
                            f"{fn} full case mapping")
                    return checked(_mapped)
                if fn == "TRIM":
                    # Excel TRIM: ASCII spaces only.
                    return checked(re.sub(
                        r" +", " ", text.strip(" ")))
                return checked(re.sub(
                    r"[^\W\d_]+",
                    lambda m: m.group(0).capitalize(),
                    text, flags=re.UNICODE))
            if fn == "SUBSTITUTE":
                text, old_t, new_t = (arg_text(0), arg_text(1),
                                      arg_text(2))
                if len(args) > 3:
                    instance = int(self.number(
                        self.eval(args[3])))
                    if instance < 1:
                        raise _KnownError("SUBSTITUTE instance")
                if not old_t:
                    return checked(text)
                if len(args) > 3:
                    seen = [0]

                    def _sub(m):
                        seen[0] += 1
                        return new_t if seen[0] == instance \
                            else m.group(0)
                    return checked(re.sub(
                        re.escape(old_t), _sub, text))
                _occ = text.count(old_t)
                if len(text) + _occ * max(
                        0, len(new_t) - len(old_t)) > 32767:
                    raise _KnownError(
                        "text over 32767 chars")
                return checked(text.replace(old_t, new_t))
            if fn == "REPLACE":
                text = arg_text(0)
                start = int(self.number(self.eval(args[1])))
                count = int(self.number(self.eval(args[2])))
                if start < 1 or count < 0:
                    raise _KnownError("REPLACE domain")
                _new = arg_text(3)
                if len(text) - count + len(_new) > 32767:
                    raise _KnownError(
                        "text over 32767 chars")
                parts = units(text)
                return checked(from_units(
                    parts[:start - 1]
                    + units(_new)
                    + parts[start - 1 + count:]))
            if fn in ("FIND", "SEARCH"):
                needle, hay = arg_text(0), arg_text(1)
                start = int(self.number(self.eval(args[2]))) \
                    if len(args) > 2 else 1
                if start < 1 or start > len(units(hay)) + 1:
                    raise _KnownError(f"{fn} start")
                # Work in UTF-16 units via a latin-1 view of
                # the unit bytes is unsafe; positions in
                # code points equal units except astral
                # chars, whose offset we add back.
                def unit_pos(pos):
                    return len(hay[:pos].encode(
                        "utf-16-le")) // 2 + 1
                offset = 0
                # Convert unit start to code-point start.
                acc = 0
                for i, ch in enumerate(hay):
                    if acc >= start - 1:
                        offset = i
                        break
                    acc += len(ch.encode("utf-16-le")) // 2
                else:
                    offset = len(hay)
                if fn == "FIND":
                    found = hay.find(needle, offset)
                    if found < 0:
                        raise _KnownError("FIND not found")
                    return float(unit_pos(found))
                pattern = ""
                i = 0
                while i < len(needle):
                    ch = needle[i]
                    if ch == "~" and i + 1 < len(needle) \
                            and needle[i + 1] in "*?~":
                        pattern += re.escape(needle[i + 1])
                        i += 2
                    elif ch == "*":
                        pattern += ".*"
                        i += 1
                    elif ch == "?":
                        pattern += "."
                        i += 1
                    else:
                        pattern += re.escape(ch)
                        i += 1
                match = re.search(pattern, hay[offset:],
                                  re.IGNORECASE | re.DOTALL)
                if not match:
                    raise _KnownError("SEARCH not found")
                return float(unit_pos(offset + match.start()))
            # CONCATENATE / CONCAT / TEXTJOIN
            if fn == "TEXTJOIN":
                if len(args) < 3:
                    raise _KnownError("TEXTJOIN arity")
                delim = arg_text(0)
                ignore = self.boolean(self.eval(args[1]))
                values = []
                for arg in args[2:]:
                    value = self.eval(arg)
                    if isinstance(value, _Range):
                        for row in self.range_grid(
                                value.bounds, sheet=value.sheet):
                            for cell in row:
                                values.append(text_of(
                                    self.cell_scalar(cell)
                                    if cell is not None
                                    else None))
                    else:
                        values.append(text_of(value))
                if ignore:
                    values = [v for v in values if v != ""]
                if sum(len(v) for v in values) + \
                        len(delim) * max(0, len(values) - 1) \
                        > 32767:
                    raise _KnownError(
                        "text over 32767 chars")
                return checked(delim.join(values))
            values = []
            for arg in args:
                value = self.eval(arg)
                if fn == "CONCAT" and isinstance(value, _Range):
                    for row in self.range_grid(
                            value.bounds, sheet=value.sheet):
                        for cell in row:
                            values.append(text_of(
                                self.cell_scalar(cell)
                                if cell is not None else None))
                elif isinstance(value, _Range):
                    raise _Unknown(
                        "CONCATENATE of a range is #VALUE! "
                        "in older Excel; disclose")
                else:
                    values.append(text_of(value))
            if sum(len(v) for v in values) > 32767:
                raise _KnownError("text over 32767 chars")
            return checked("".join(values))
        if fn == "LEN":
            value = self.scalar(self.eval(args[0]))
            if value is None:
                return 0.0
            if isinstance(value, bool):
                return 4.0 if value else 5.0
            if isinstance(value, (int, float)):
                return float(len(_general_text(value)))
            return float(len(str(value).encode(
                "utf-16-le")) // 2)  # Excel: UTF-16 units
        if fn == "VALUE":
            value = self.scalar(self.eval(args[0]))
            if value is None:
                return 0.0  # VALUE(blank)
            text = str(value).strip()
            # Excel VALUE is stricter than the CSV money
            # parser: no K/M suffixes, no Chinese numerals.
            _time = re.fullmatch(
                r"(\d{1,2}):([0-5]\d)(?::([0-5]\d))?"
                r"\s*([AaPp][Mm])?", text)
            if _time:
                hour = int(_time.group(1))
                if _time.group(4):
                    hour = hour % 12 + (
                        12 if _time.group(4).lower() == "pm"
                        else 0)
                return (hour * 3600 + int(_time.group(2)) * 60
                        + int(_time.group(3) or 0)) / 86400.0
            _date = re.fullmatch(
                r"(\d{4})[-/](\d{1,2})[-/](\d{1,2})"
                r"(?:\s+(\d{1,2}):([0-5]\d)"
                r"(?::([0-5]\d))?)?", text)
            if _date:
                import datetime
                parts = tuple(int(g) for g in _date.groups()[:3])
                if not self.sheet.date1904 and \
                        parts == (1900, 2, 29):
                    return 60.0  # fictitious leap day
                try:
                    when = datetime.date(*parts)
                except ValueError:
                    raise _KnownError("VALUE of non-number")
                epoch = datetime.date(1904, 1, 1) \
                    if self.sheet.date1904 \
                    else datetime.date(1899, 12, 30)
                days = (when - epoch).days
                if not self.sheet.date1904 and when < \
                        datetime.date(1900, 3, 1):
                    days -= 1
                if _date.group(4):
                    days += (int(_date.group(4)) * 3600
                             + int(_date.group(5)) * 60
                             + int(_date.group(6) or 0)) / 86400.0
                return float(days)
            parsed = _formula_number(
                text, self.sheet.decimal_comma)
            if parsed is None:
                if re.search(
                        r"\b(?:jan|feb|mar|apr|may|jun|jul|aug|"
                        r"sep|sept|oct|nov|dec)[a-z]*\b",
                        text, re.IGNORECASE) or re.fullmatch(
                        r"\d{1,4}[-/]\d{1,2}[-/]\d{1,4}"
                        r"(?:\s+.*)?", text):
                    # Locale date shape (1/5/2027,
                    # 01-Jan-2024): Excel parses it by
                    # locale; disclose, never hard-judge.
                    raise _Unknown("VALUE locale date")
                raise _KnownError("VALUE of non-number")
            return parsed
        if fn == "DATE":
            import datetime
            year, month, day = (int(self.number(self.eval(a)))
                                for a in args[:3])
            if year < 0 or year > 9999:
                # DATE(10000,-11,1) is #NUM! even though
                # normalisation would pull it back in range.
                raise _KnownError("DATE out of range")
            if year <= 1899:
                year += 1900  # DATE(99,1,1) is 1999-01-01
            # Excel normalises overflow in its own calendar,
            # where Feb 1900 has 29 days: DATE(1900,1,60) is
            # the fictitious 1900-02-29 (serial 60),
            # DATE(1900,2,30) is 1900-03-01 (61) and
            # DATE(1900,3,0) is serial 60 again. Anchor on
            # the first of the normalised month and add the
            # day offset in serial space, never via a real
            # date that has no 1900-02-29.
            total_months = year * 12 + (month - 1)
            norm_year, norm_month = divmod(total_months, 12)
            norm_month += 1
            try:
                first = datetime.date(norm_year, norm_month, 1)
            except ValueError:
                raise _KnownError("DATE out of range")
            epoch = datetime.date(1904, 1, 1) \
                if self.sheet.date1904 \
                else datetime.date(1899, 12, 30)
            serial = (first - epoch).days + (day - 1)
            if not self.sheet.date1904 and \
                    first < datetime.date(1900, 3, 1):
                serial -= 1
            max_serial = 2957003 if self.sheet.date1904 \
                else 2958465
            if serial < 0 or serial > max_serial:
                raise _KnownError("DATE out of range")
            return float(serial)
        if fn == "TIME":
            hour, minute, second = (
                int(self.number(self.eval(a)))
                for a in args[:3])  # Excel truncates
            if max(hour, minute, second) > 32767:
                # Excel caps each TIME argument at 32767
                # (#NUM! above), even when the wrapped
                # total would look like a valid time.
                raise _KnownError("TIME argument over 32767")
            total = hour * 3600 + minute * 60 + second
            if total < 0:
                raise _KnownError("TIME out of range")
            return (total % 86400) / 86400.0
        if fn in ("YEAR", "MONTH", "DAY", "WEEKDAY", "EDATE",
                  "EOMONTH", "NETWORKDAYS", "DATEDIF", "WORKDAY",
                  "HOUR", "MINUTE", "SECOND", "WEEKNUM",
                  "YEARFRAC", "ISOWEEKNUM", "DAYS360", "DAYS",
                  "WORKDAY.INTL", "NETWORKDAYS.INTL",
                  "DATEVALUE", "TIMEVALUE"):
            import calendar
            import datetime
            epoch = datetime.date(1904, 1, 1) \
                if self.sheet.date1904 \
                else datetime.date(1899, 12, 30)
            fictitious = not self.sheet.date1904

            max_serial = 2957003 if self.sheet.date1904 \
                else 2958465

            def serial_of(value):
                raw = self.number(value)
                if raw < 0:
                    # YEAR(-0.5) is #NUM!: truncating first
                    # would silently read serial 0.
                    raise _KnownError("date serial out of range")
                serial = int(raw)
                if serial < 0 or serial > max_serial:
                    # Negative/over-max serials are #NUM!,
                    # never a pre-epoch calendar date.
                    raise _KnownError("date serial out of range")
                return serial

            def ymd(serial):
                # Excel serial 60 is the fictitious
                # 1900-02-29; keep it as a (y, m, d) tuple
                # so month arithmetic sees day 29. Serial 0
                # in the 1900 system is 1900-01-00, so
                # YEAR(0)=1900, MONTH(0)=1, DAY(0)=0.
                if fictitious and serial == 0:
                    return (1900, 1, 0)
                if fictitious and serial == 60:
                    return (1900, 2, 29)
                when = epoch + datetime.timedelta(days=serial)
                if fictitious and serial < 60:
                    when += datetime.timedelta(days=1)
                return (when.year, when.month, when.day)

            def serial_ymd(year, month, day):
                if fictitious and (year, month, day) == \
                        (1900, 2, 29):
                    return 60.0
                try:
                    first = datetime.date(year, month, 1)
                except ValueError:
                    raise _KnownError("date out of range")
                days = (first - epoch).days + (day - 1)
                if fictitious and first < datetime.date(
                        1900, 3, 1):
                    days -= 1
                if days < 0 or days > max_serial:
                    raise _KnownError("date out of range")
                return float(days)

            def month_last(year, month):
                if fictitious and (year, month) == (1900, 2):
                    return 29
                return calendar.monthrange(year, month)[1]

            def iso_weekday(serial):
                # Excel's calendar: serial 1 (1900-01-01)
                # is a Sunday, serial 60 (fictitious
                # 1900-02-29) a Wednesday, serial 61
                # (1900-03-01) a Thursday. Serial
                # arithmetic keeps all three true, unlike
                # real-date conversion around the leap bug.
                if self.sheet.date1904:
                    return (serial + 4) % 7 + 1
                return (serial + 5) % 7 + 1

            if fn in ("HOUR", "MINUTE", "SECOND"):
                raw = self.number(self.eval(args[0]))
                if raw < 0:
                    raise _KnownError("time serial negative")
                total = int(round((raw % 1) * 86400))
                if total >= 86400:
                    total -= 86400
                if fn == "HOUR":
                    return float(total // 3600)
                if fn == "MINUTE":
                    return float(total % 3600 // 60)
                return float(total % 60)
            if fn in ("DATEVALUE", "TIMEVALUE"):
                text = str(self.scalar(
                    self.eval(args[0]))).strip()
                if fn == "TIMEVALUE":
                    m = re.fullmatch(
                        r"(\d{1,2}):(\d{2})(?::(\d{2}))?"
                        r"\s*([AaPp][Mm])?", text)
                    if not m:
                        if re.search(r"[A-Za-z]{3,}", text):
                            raise _Unknown(
                                "TIMEVALUE locale")
                        raise _KnownError("TIMEVALUE parse")
                    hh, mm, ss = (int(m.group(1)),
                                  int(m.group(2)),
                                  int(m.group(3) or 0))
                    if m.group(4):
                        if hh == 12:
                            hh = 0
                        if m.group(4).casefold() == "pm":
                            hh += 12
                    if hh > 23 or mm > 59 or ss > 59:
                        raise _KnownError("TIMEVALUE range")
                    return (hh * 3600 + mm * 60 + ss) / 86400
                m = re.fullmatch(
                    r"(\d{4})[-/](\d{1,2})[-/](\d{1,2})"
                    r"(?:\s+\d{1,2}:\d{2}(?::\d{2})?)?", text)
                if not m:
                    if re.search(r"[A-Za-z]{3,}|\d{1,2}/\d{1,2}/",
                                 text):
                        raise _Unknown("DATEVALUE locale")
                    raise _KnownError("DATEVALUE parse")
                return serial_ymd(int(m.group(1)),
                                  int(m.group(2)),
                                  int(m.group(3)))
            if fn == "ISOWEEKNUM":
                serial = serial_of(self.eval(args[0]))
                if fictitious and serial <= 60:
                    raise _Unknown("ISO week at leap bug")
                when = epoch + datetime.timedelta(days=serial)
                return float(when.isocalendar()[1])
            if fn == "DAYS":
                # DAYS(end, start): whole days between, time
                # parts truncated (Excel serial subtraction).
                return float(
                    serial_of(self.eval(args[0]))
                    - serial_of(self.eval(args[1])))
            if fn == "DAYS360":
                start = serial_of(self.eval(args[0]))
                end = serial_of(self.eval(args[1]))
                european = bool(self.boolean(
                    self.eval(args[2]))) if len(args) > 2 \
                    else False
                y1, m1, d1 = ymd(start)
                y2, m2, d2 = ymd(end)
                if european:
                    d1 = min(d1, 30)
                    d2 = min(d2, 30)
                else:
                    if d1 == 31:
                        d1 = 30
                    if d2 == 31 and d1 >= 30:
                        d2 = 30
                    if m1 == 2 and d1 == month_last(y1, 2):
                        d1 = 30
                    if m2 == 2 and d2 == month_last(y2, 2) \
                            and m1 == 2 and d1 == 30:
                        d2 = 30
                return float((y2 - y1) * 360
                             + (m2 - m1) * 30 + (d2 - d1))
            if fn == "WEEKNUM":
                serial = serial_of(self.eval(args[0]))
                return_type = int(self.number(
                    self.eval(args[1]))) if len(args) > 1 else 1
                year, month, day = ymd(serial)
                if return_type == 21:
                    if fictitious and serial <= 60:
                        raise _Unknown("ISO week at leap bug")
                    when = epoch + datetime.timedelta(
                        days=serial)
                    return float(when.isocalendar()[1])
                if return_type == 1:
                    start_iso = 7  # weeks start Sunday
                elif return_type == 2:
                    start_iso = 1  # Monday
                elif 11 <= return_type <= 17:
                    start_iso = return_type - 10
                else:
                    raise _KnownError("WEEKNUM return_type")
                jan1 = serial_ymd(year, 1, 1)
                jan1_iso = iso_weekday(int(jan1))
                # Week 1 contains Jan 1; it starts on the
                # most recent start weekday on/before Jan 1.
                week1_start = jan1 - (jan1_iso - start_iso) % 7
                return float(int((serial - week1_start) // 7)
                             + 1)
            if fn == "YEARFRAC":
                start = serial_of(self.eval(args[0]))
                end = serial_of(self.eval(args[1]))
                basis = int(self.number(self.eval(args[2]))) \
                    if len(args) > 2 else 0
                if basis not in (0, 1, 2, 3, 4):
                    raise _KnownError("YEARFRAC basis")
                if start > end:
                    start, end = end, start
                y1, m1, d1 = ymd(start)
                y2, m2, d2 = ymd(end)
                if basis == 2:
                    return (end - start) / 360.0
                if basis == 3:
                    return (end - start) / 365.0
                if basis == 1:
                    # Actual/actual: average year length
                    # over the span (Excel's method).
                    years = []
                    for y in range(y1, y2 + 1):
                        years.append(366 if calendar.isleap(y)
                                     else 365)
                    return (end - start) / (
                        sum(years) / len(years))
                # 30/360: US (0) and European (4).
                dd1, dd2 = d1, d2
                if basis == 0:
                    if dd1 == 31:
                        dd1 = 30
                    if dd2 == 31 and dd1 >= 30:
                        dd2 = 30
                    # February end-of-month rules.
                    if m1 == 2 and d1 == month_last(y1, 2):
                        dd1 = 30
                    if m2 == 2 and d2 == month_last(y2, 2) \
                            and not (m1 == 2 and d1 == month_last(
                                y1, 2)):
                        dd2 = d2
                    elif m2 == 2 and d2 == month_last(y2, 2):
                        dd2 = 30
                else:
                    dd1 = min(dd1, 30)
                    dd2 = min(dd2, 30)
                return ((y2 - y1) * 360 + (m2 - m1) * 30
                        + (dd2 - dd1)) / 360.0
            if fn in ("YEAR", "MONTH", "DAY", "WEEKDAY"):
                serial = serial_of(self.eval(args[0]))
                year, month, day = ymd(serial)
                if fn == "YEAR":
                    return float(year)
                if fn == "MONTH":
                    return float(month)
                if fn == "DAY":
                    return float(day)
                return_type = int(self.number(
                    self.eval(args[1]))) if len(args) > 1 else 1
                iso = iso_weekday(serial)
                if return_type == 1:
                    return float(iso % 7 + 1)
                if return_type == 2:
                    return float(iso)
                if return_type == 3:
                    return float(iso - 1)
                if 11 <= return_type <= 17:
                    start_day = return_type - 10
                    return float((iso - start_day) % 7 + 1)
                raise _KnownError("WEEKDAY return_type")
            if fn in ("EDATE", "EOMONTH"):
                serial = serial_of(self.eval(args[0]))
                months = int(self.number(self.eval(args[1])))
                year, month, day = ymd(serial)
                total = year * 12 + (month - 1) + months
                year, month = divmod(total, 12)
                month += 1
                day = month_last(year, month) \
                    if fn == "EOMONTH" else min(
                        day, month_last(year, month))
                return serial_ymd(year, month, day)
            start_serial = serial_of(self.eval(args[0]))

            def holiday_serials(index):
                if len(args) <= index:
                    return set()
                value = self.eval(args[index])
                if isinstance(value, _Range):
                    serials = set()
                    for c in self.range_cells(
                            value.bounds, sheet=value.sheet):
                        if c is None or isinstance(
                                c.value, bool):
                            continue  # blank/bool ignored
                        if c.value is None and not c.formula:
                            continue  # blank ignored
                        if c.is_error:
                            raise _KnownError(
                                "error in holidays")
                        if c.is_text or isinstance(
                                c.value, str):
                            # A text header/date in the
                            # holiday range is #VALUE! in
                            # Excel, not a skipped holiday.
                            raise _KnownError(
                                "text in holidays")
                        serials.add(serial_of(
                            self.cell_scalar(c)))
                    return serials
                return {serial_of(value)}

            def weekend_set(index):
                if fn in ("WORKDAY", "NETWORKDAYS"):
                    return {6, 7}
                if len(args) <= index:
                    return {6, 7}
                value = self.scalar(self.eval(args[index]))
                if isinstance(value, str) and re.fullmatch(
                        r"[01]{7}", value.strip()):
                    days_off = {i + 1 for i, ch in enumerate(
                        value.strip()) if ch == "1"}
                    if len(days_off) == 7:
                        raise _KnownError(
                            "weekend is every day")
                    return days_off
                code = int(self.number(value))
                table = {1: {6, 7}, 2: {7, 1}, 3: {1, 2},
                         4: {2, 3}, 5: {3, 4}, 6: {4, 5},
                         7: {5, 6}, 11: {7}, 12: {1},
                         13: {2}, 14: {3}, 15: {4},
                         16: {5}, 17: {6}}
                if code not in table:
                    raise _KnownError("weekend code")
                return table[code]

            if fn in ("WORKDAY", "WORKDAY.INTL"):
                days = int(self.number(self.eval(args[1])))
                if abs(days) > 36500:
                    raise _Unknown("WORKDAY offset too large")
                hol = holiday_serials(
                    3 if fn == "WORKDAY.INTL" else 2)
                weekend = weekend_set(2)
                step = 1 if days >= 0 else -1
                remaining = abs(days)
                serial = start_serial
                while remaining:
                    serial += step
                    if serial < 0 or serial > max_serial:
                        raise _KnownError(
                            "WORKDAY out of range")
                    if iso_weekday(serial) not in weekend \
                            and serial not in hol:
                        remaining -= 1
                if serial < 0 or serial > max_serial:
                    raise _KnownError("WORKDAY out of range")
                return float(serial)
            end_serial = serial_of(self.eval(args[1]))
            if fn in ("NETWORKDAYS", "NETWORKDAYS.INTL"):
                if abs(end_serial - start_serial) > 36500:
                    raise _Unknown("NETWORKDAYS span too large")
                lo, hi = sorted((start_serial, end_serial))
                sign = -1 if end_serial < start_serial else 1
                hol = holiday_serials(
                    3 if fn == "NETWORKDAYS.INTL" else 2)
                weekend = weekend_set(2)
                count = sum(
                    1 for serial in range(lo, hi + 1)
                    if iso_weekday(serial) not in weekend
                    and serial not in hol)
                return float(sign * count)
            # DATEDIF
            if end_serial < start_serial:
                raise _KnownError("DATEDIF end before start")
            unit = str(self.scalar(self.eval(args[2]))).upper()
            if unit == "D":
                return float(end_serial - start_serial)
            s_year, s_month, s_day = ymd(start_serial)
            e_year, e_month, e_day = ymd(end_serial)
            months = (e_year - s_year) * 12 \
                + e_month - s_month \
                - (1 if e_day < s_day else 0)
            if unit == "M":
                return float(months)
            if unit == "Y":
                return float(months // 12)
            if unit == "YM":
                return float(months % 12)
            if unit == "YD":
                # Excel's YD anchor (start-year calendar,
                # leap quirks) is not modelled: disclose
                # instead of asserting a wrong day count.
                raise _Unknown("DATEDIF YD")
            if unit == "MD":
                # Excel MD anchor: start day in the end
                # month (previous month when end day is
                # smaller), overflowing past month end
                # (Jan 31 -> Mar 1 anchors on Feb 31 =
                # Mar 3, MD = -2), never clamped.
                total = e_year * 12 + (e_month - 1) - (
                    1 if e_day < s_day else 0)
                anchor_year, anchor_month = divmod(total, 12)
                anchor_month += 1
                anchor = serial_ymd(anchor_year, anchor_month,
                                    s_day)
                return float(end_serial - anchor)
            raise _KnownError("DATEDIF unit")
        if fn == "CHAR":
            code = int(self.number(self.eval(args[0])))
            if not 1 <= code <= 255:
                raise _KnownError("CHAR out of range")
            if code > 127:
                # CHAR is locale charset (ANSI/Big5...):
                # CHAR(150) is an en dash under cp1252,
                # not U+0096. Disclose, never hard-judge.
                raise _Unknown("CHAR locale charset")
            return chr(code)
        if fn == "CODE":
            value = self.scalar(self.eval(args[0]))
            if value is None:
                # CODE(blank) is #VALUE!, not CODE("None").
                raise _KnownError("CODE of blank")
            if isinstance(value, bool):
                text = "TRUE" if value else "FALSE"
            elif isinstance(value, (int, float)):
                text = _general_text(value)
            else:
                text = str(value)
            if not text:
                raise _KnownError("CODE of empty text")
            if ord(text[0]) > 127:
                raise _Unknown("CODE locale charset")
            return float(ord(text[0]))
        if fn in ("MROUND", "CEILING", "FLOOR",
                  "CEILING.MATH", "FLOOR.MATH",
                  "CEILING.PRECISE", "FLOOR.PRECISE",
                  "ISO.CEILING"):
            x = self.number(self.eval(args[0]))
            sig = self.number(self.eval(args[1])) \
                if len(args) > 1 else 1.0
            if sig == 0:
                if fn == "FLOOR":
                    raise _KnownError("FLOOR significance zero")
                return 0.0
            legacy = fn in ("CEILING", "FLOOR", "MROUND")
            if legacy and x != 0 and sig < 0 and x > 0:
                raise _KnownError(
                    f"{fn} sign mismatch")
            if fn == "MROUND" and x != 0 and \
                    (x < 0) != (sig < 0):
                raise _KnownError("MROUND sign mismatch")
            step = abs(sig)
            quotient = float(f"{x / step:.15g}")
            if fn == "MROUND":
                # Half away from zero.
                rounded = math.floor(abs(quotient) + 0.5)
                if quotient < 0:
                    rounded = -rounded
            elif fn.startswith("CEILING") or \
                    fn == "ISO.CEILING":
                mode = self.number(self.eval(args[2])) \
                    if len(args) > 2 else 0
                if x < 0 and (mode or (fn == "CEILING"
                                       and sig < 0)):
                    # Legacy CEILING with both negative
                    # rounds away from zero.
                    rounded = math.floor(quotient)
                else:
                    rounded = math.ceil(quotient)
            else:
                mode = self.number(self.eval(args[2])) \
                    if len(args) > 2 else 0
                if x < 0 and (mode or (fn == "FLOOR"
                                       and sig < 0)):
                    # Legacy FLOOR with both negative
                    # rounds toward zero.
                    rounded = math.ceil(quotient)
                else:
                    rounded = math.floor(quotient)
            result = rounded * step
            if not math.isfinite(result):
                raise _KnownError(f"{fn} overflow")
            return float(f"{result:.15g}")
        numbers = [self.number(self.eval(a)) for a in args]
        if fn == "ABS":
            return abs(numbers[0])
        if fn == "INT":
            # Excel snaps the quotient to 15 significant
            # digits: INT(4.35/0.05) is 87, not 86, while a
            # genuine 86.9999999999 stays 86.
            return float(math.floor(
                float(f"{numbers[0]:.15g}")))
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
            # Excel: n - d*INT(n/d) with the quotient
            # snapped to 15 significant digits, so
            # MOD(3,0.1) is 0, not 0.1.
            quotient = float(
                f"{numbers[0] / numbers[1]:.15g}")
            result = numbers[0] - numbers[1] * math.floor(
                quotient)
            return float(f"{result:.15g}")
        places = int(numbers[1]) if len(numbers) > 1 else 0
        from decimal import Decimal, ROUND_HALF_UP, \
            ROUND_UP, ROUND_DOWN, localcontext
        # Same 15-digit snap as INT for the whole family:
        # ROUNDDOWN(4.35/0.05,0) is 87 and
        # ROUNDUP(0.07/0.01,0) is 7, while a genuine
        # 86.9999999999 stays below 87.
        numbers[0] = float(f"{numbers[0]:.15g}")
        if places > 60:
            # Beyond float precision the value is unchanged;
            # Decimal's default 28-digit context would raise
            # InvalidOperation and crash the whole check.
            return float(numbers[0])
        if places < -400:
            if numbers[0] == 0 or fn in (
                    "ROUND", "ROUNDDOWN", "TRUNC"):
                return 0.0
            raise _KnownError("ROUND out of range")
        if places >= 0 and abs(numbers[0]) >= 10 ** 15:
            return float(numbers[0])
        with localcontext() as ctx:
            ctx.prec = abs(places) + 60 + max(
                0, int(math.log10(abs(numbers[0]))) + 1
                if numbers[0] else 0)
            scaled = Decimal(repr(numbers[0])).scaleb(places)
            mode = {"ROUND": ROUND_HALF_UP,
                    "ROUNDUP": ROUND_UP}.get(fn, ROUND_DOWN)
            rounded = scaled.quantize(Decimal(1), rounding=mode)
            try:
                result = float(rounded.scaleb(-places))
            except OverflowError:
                raise _KnownError("ROUND out of range")
            if not math.isfinite(result):
                raise _KnownError("ROUND out of range")
            return result


def _order_key(value):
    """Excel total order: numbers < text < FALSE < TRUE.
    Blank (None) is the number 0 in approximate lookups."""
    if value is None:
        value = 0.0
    if isinstance(value, bool):
        return (2, int(value))
    if isinstance(value, (int, float)):
        return (0, float(f"{float(value):.15g}"))
    text = str(value)
    return (1, "".join(
        ch.casefold() if len(ch.casefold()) == 1 else ch
        for ch in text))


def _keys_monotonic(keys, descending=False) -> bool:
    ordered = [_order_key(k) for k in keys]
    pairs = zip(ordered, ordered[1:])
    if descending:
        return all(a >= b for a, b in pairs)
    return all(a <= b for a, b in pairs)


def _compare(op, left, right) -> bool:
    # Blank compares as 0, never as text: a blank lookup
    # value in an approximate VLOOKUP/MATCH is 0, so it is
    # below a text first key (#N/A), not above every number.
    if left is None:
        left = 0.0
    if right is None:
        right = 0.0

    def rank(value):
        if isinstance(value, bool):
            return 2
        if isinstance(value, (int, float)):
            return 0
        return 1

    if isinstance(left, str) and isinstance(right, str):
        # Simple per-character fold: casefold expands
        # ß->ss, which Excel comparison does not.
        def _fold(text):
            return "".join(
                ch.casefold() if len(ch.casefold()) == 1
                else ch for ch in text)
        left, right = _fold(left), _fold(right)
    elif rank(left) != rank(right):
        left, right = rank(left), rank(right)
    elif isinstance(left, bool):
        left, right = int(left), int(right)
    elif isinstance(left, (int, float)):
        # Excel snaps to 15 significant digits: 0.1+0.2 = 0.3.
        left = float(f"{left:.15g}")
        right = float(f"{right:.15g}")
    return {"=": left == right, "<>": left != right,
            "<": left < right, ">": left > right,
            "<=": left <= right, ">=": left >= right}[op]


def _wildcard_match(pattern: str, value: str) -> bool:
    """Excel wildcard match (* ? with ~ escapes), case-insensitive.

    Greedy two-pointer with star backtracking: the regex
    translation (.*a.*a.*b against aaaa...) backtracks
    catastrophically and one crafted COUNTIF cell could burn
    the whole time budget. This never does worse than
    O(len(pattern) * len(value)) and in practice is linear.
    """
    # Tokens are ("*",) / ("?",) wildcards or ("=", ch)
    # literals: a ~*-escaped star is a literal, and a literal
    # * or ? in the value must not consume a wildcard token
    # as if it matched itself (a* must match a*b).
    tokens = []
    i = 0
    while i < len(pattern):
        ch = pattern[i]
        if ch == "~" and i + 1 < len(pattern) \
                and pattern[i + 1] in "*?~":
            tokens.append(("=", pattern[i + 1].lower()))
            i += 2
        elif ch in "*?":
            tokens.append((ch,))
            i += 1
        else:
            tokens.append(("=", ch.lower()))
            i += 1
    text = [c.lower() for c in value]
    p = t = 0
    star_p = star_t = -1
    while t < len(text):
        if p < len(tokens) and (tokens[p] == ("?",)
                                or tokens[p] == ("=", text[t])):
            p += 1
            t += 1
        elif p < len(tokens) and tokens[p] == ("*",):
            star_p, star_t = p, t
            p += 1
        elif star_p >= 0:
            p = star_p + 1
            star_t += 1
            t = star_t
        else:
            return False
    while p < len(tokens) and tokens[p] == ("*",):
        p += 1
    return p == len(tokens)


_UNSET = object()


def _exact_match(cell, criteria, csv=False,
                 resolved=_UNSET) -> bool:
    """Exact lookup (VLOOKUP/MATCH/XLOOKUP mode 0) does not
    coerce types: text "5" does not match number 5.
    COUNTIF criteria do coerce and keep _criteria_match."""
    if cell is None:
        return criteria is None
    if cell.is_error:
        return False  # error cells are not text matches
    value = cell.value
    if value is None and cell.formula and resolved is not _UNSET:
        # Uncached formula key: match on its re-evaluated
        # value, not on the missing cache (which would
        # also make a blank lookup hit it).
        value = resolved
    if isinstance(criteria, bool) or isinstance(value, bool):
        return type(value) is type(criteria) and value == criteria
    if isinstance(criteria, (int, float)):
        if csv and isinstance(value, str):
            # CSV numeric cells are stored as text; Excel
            # imports them as numbers, so exact lookup hits.
            return cell.number is not None and \
                float(f"{cell.number:.15g}") == \
                float(f"{float(criteria):.15g}")
        return isinstance(value, (int, float)) and \
            not cell.is_text and \
            float(f"{float(value):.15g}") == \
            float(f"{float(criteria):.15g}")
    if isinstance(criteria, str):
        if not isinstance(value, str):
            return False
        # VLOOKUP/MATCH exact mode still honours wildcards in a
        # text lookup (a* finds apple; a~* finds the literal
        # a*). XLOOKUP mode 0 passes an escaped criteria, so
        # its * stays literal through the same path.
        return _wildcard_match(criteria, value)
    return value == criteria


def _dc_criteria_excluded(formula, fn, sheet, ordered,
                          total_label_rows, bounds):
    """SUMIF/SUMIFS criteria (evaluated on the criteria
    range, aligned by row) exclude the subtotal or all its
    inputs: no double count. Non-literal criteria do not
    exclude."""
    try:
        ast = _parse_formula(formula)
    except _Unknown:
        return False
    calls = []
    stack = [ast]
    while stack:
        node = stack.pop()
        if isinstance(node, tuple):
            if node and node[0] == "call" and node[1] == fn:
                calls.append(node)
            stack.extend(node)
        elif isinstance(node, list):
            stack.extend(node)
    if not calls:
        return False
    if len(calls) > 1:
        # Excluded only when every matching call excludes;
        # one including call double-counts regardless of
        # order. Recurse per call via a synthetic formula
        # is fragile, so evaluate each call node directly.
        return all(_dc_call_excluded(
            c, fn, sheet, ordered, total_label_rows, bounds)
            for c in calls)
    return _dc_call_excluded(
        calls[0], fn, sheet, ordered, total_label_rows,
        bounds)


def _node_literal(node, sheet, ordered, _seen=None):
    if not isinstance(node, tuple) or not node:
        return None
    if node[0] in ("str", "num"):
        return node[1]
    if node[0] == "un" and node[1] in "+-":
        v = _node_literal(node[2], sheet, ordered, _seen)
        return -v if isinstance(v, (int, float)) and \
            node[1] == "-" else v
    if node[0] == "bin" and node[1] in ("&", "+", "-", "*"):
        a = _node_literal(node[2], sheet, ordered, _seen)
        b = _node_literal(node[3], sheet, ordered, _seen)
        if a is None or b is None:
            return None
        if node[1] == "&":
            def _txt(v):
                if isinstance(v, bool):
                    return "TRUE" if v else "FALSE"
                if isinstance(v, float):
                    return _general_text(v)
                return str(v)
            return _txt(a) + _txt(b)
        if isinstance(a, (int, float)) and \
                isinstance(b, (int, float)):
            return {"+": a + b, "-": a - b, "*": a * b}[node[1]]
        return None
    if node[0] == "ref":
        b = _arg_bounds(node[1], sheet)
        if b and b[0] == b[1] and b[2] == b[3]:
            cell = sheet.cells.get((b[0], b[2]))
            return cell.value if cell else None
    if node[0] == "name":
        key = node[1].casefold()
        _seen = _seen or set()
        if key in _seen or len(_seen) > 100:
            return None  # defined-name cycle: not a literal
        target = sheet.defined_names.get(key)
        if target:
            try:
                return _node_literal(
                    _parse_formula(target.lstrip("=")),
                    sheet, ordered, _seen | {key})
            except (_Unknown, RecursionError):
                return None
    return None


def _dc_call_excluded(call, fn, sheet, ordered,
                      total_label_rows, bounds):
    args = call[2]
    if fn == "SUMIF":
        if len(args) < 2:
            return False
        pairs = [(args[0], args[1])]
    else:
        pairs = [(args[i], args[i + 1])
                 for i in range(1, len(args) - 1, 2)]
    crit = []
    for rng, c in pairs:
        value = _node_literal(c, sheet, ordered)
        if value is None or rng[0] != "ref":
            return False
        b = _arg_bounds(rng[1], sheet)
        if b is None:
            return False
        crit.append((b, value))
    if not crit:
        return False
    # Per-row SUMIF helpers re-ask this for every formula:
    # cache the result, the subs/ins partition and the
    # criteria-row lookup on the sheet (cells never change
    # after load; total_label_rows identity guards the key).
    _cache = sheet.__dict__.setdefault("_dc_cache", {})
    _key = (fn, bounds, tuple(
        (b, type(v).__name__, repr(v)) for b, v in crit),
        id(total_label_rows))
    _hit = _cache.get(_key)
    if _hit is not None and _hit[0] is total_label_rows:
        return _hit[1]
    r_lo, r_hi, c_lo, c_hi = bounds
    _part_key = ("partition", bounds, id(total_label_rows))
    _part = _cache.get(_part_key)
    if _part is None or _part[0] is not total_label_rows:
        subs = [o for o in ordered
                if r_lo <= o.row <= r_hi
                and c_lo <= o.col <= c_hi
                and o.number is not None
                and (o.row in total_label_rows or o.formula)]
        if subs:
            _sub_ids = {id(o) for o in subs}
            ins = [o for o in ordered
                   if r_lo <= o.row <= r_hi
                   and c_lo <= o.col <= c_hi
                   and o.number is not None
                   and id(o) not in _sub_ids]
        else:
            ins = []
        _part = (total_label_rows, subs, ins)
        _cache[_part_key] = _part
    _tlr, subs, ins = _part
    if not subs:
        _cache[_key] = (total_label_rows, False)
        return False
    def _crit_cell(b, row):
        _ck = ("crit-cell", b)
        _map = _cache.get(_ck)
        if _map is None:
            _map = {}
            for o in ordered:
                if b[0] <= o.row <= b[1] and \
                        b[2] <= o.col <= b[3]:
                    _map.setdefault(
                        o.row if b[0] != b[1] else None, o)
            _cache[_ck] = _map
        return _map.get(row if b[0] != b[1] else None)
    def row_matches(row):
        for (b, c) in crit:
            # criteria cell aligned by row (or column for
            # horizontal ranges)
            cell = _crit_cell(b, row)
            try:
                if not _criteria_match(cell, c):
                    return False
            except _Unknown:
                return True
        return True
    result = not (any(row_matches(o.row) for o in subs)
                  and any(row_matches(o.row) for o in ins))
    _cache[_key] = (total_label_rows, result)
    return result


def _criteria_match(cell, criteria, date1904=False,
                    all_text=False) -> bool:
    """Excel *IF criteria: ">=10", "<>x", "=x", wildcards, blanks."""
    if cell is not None and cell.formula and cell.value is None:
        raise _Unknown("uncached formula input")
    if criteria is None:
        return cell is None or (
            cell.value is None and not cell.formula)
    if cell is not None and cell.is_error:
        # Error cells are not text: "*" / "<>x" skip them;
        # only an exact error-token criteria matches.
        return isinstance(criteria, str) and \
            criteria.strip().casefold() == \
            str(cell.value).strip().casefold()
    value = None
    if cell is not None:
        if cell.number is not None and not isinstance(
                cell.value, bool) and (
                not cell.is_text or all_text):
            value = cell.number
        elif isinstance(cell.value, str):
            # "" and " " are text values: COUNTIF "*" counts
            # them; only a truly blank cell is None.
            value = cell.value
        elif isinstance(cell.value, bool):
            value = cell.value
    if isinstance(criteria, str):
        match = re.match(r"^(>=|<=|<>|>|<|=)(.*)$", criteria,
                         re.DOTALL)
        op, rest = (match.group(1), match.group(2)) if match \
            else ("=", criteria)
        if rest == "":
            _blank = cell is None or (
                cell.value is None and not cell.formula)
            _empty_str = cell is not None and cell.value == ""
            if criteria == "":
                return _blank or _empty_str
            if op == "=":
                return _blank
            if op == "<>":
                return not _blank
            return value is not None
        if rest.strip().casefold() in ("true", "false"):
            # String criteria "TRUE" matches the boolean TRUE
            # and the text "TRUE" (LibreOffice/Excel *IF);
            # a boolean criteria TRUE matches booleans only
            # (handled below). Wildcard branch would miss the
            # boolean cell entirely.
            _target = rest.strip().casefold() == "true"
            matched = (value is _target) or (
                isinstance(value, str)
                and value.strip().casefold()
                == rest.strip().casefold())
            if op == "=":
                return matched
            if op == "<>":
                return not matched
            return _compare(op, str(value).casefold(),
                            rest.casefold())
        # Strict numeric criteria only: "一千"/"$1.2K" are
        # text criteria, never coerced amounts.
        _num_m = None if re.search(r"(?<!~)[*?]", rest) else \
            re.fullmatch(
                r"\s*([+-]?)([$€£¥]?)(\d[\d,]*(?:\.\d*)?|"
                r"\.\d+)([eE][+-]?\d+)?(%)?\s*", rest)
        numeric = None
        if _num_m:
            numeric = float(_num_m.group(3).replace(",", ""))
            if _num_m.group(4):
                numeric *= 10 ** int(_num_m.group(4)[1:])
            if _num_m.group(1) == "-":
                numeric = -numeric
            if _num_m.group(5):
                numeric /= 100.0
        if numeric is None:
            _tm = re.fullmatch(
                r"(?:(\d{4})[-/](\d{1,2})[-/](\d{1,2})\s+)?"
                r"(\d{1,2}):([0-5]\d)(?::([0-5]\d))?",
                rest.strip())
            if _tm:
                numeric = (int(_tm.group(4)) * 3600
                           + int(_tm.group(5)) * 60
                           + int(_tm.group(6) or 0)) / 86400.0
                if _tm.group(1):
                    import datetime
                    try:
                        _when = datetime.date(
                            int(_tm.group(1)), int(_tm.group(2)),
                            int(_tm.group(3)))
                    except ValueError:
                        numeric = None
                    else:
                        _epoch = datetime.date(1904, 1, 1) \
                            if date1904 else datetime.date(
                                1899, 12, 30)
                        numeric += float((_when - _epoch).days)
                        if not date1904 and _when < \
                                datetime.date(1900, 3, 1):
                            numeric -= 1
            _dm = None if numeric is not None else re.fullmatch(
                r"(\d{4})[-/](\d{1,2})[-/](\d{1,2})",
                rest.strip())
            if _dm:
                import datetime
                _parts = tuple(int(g) for g in _dm.groups())
                if _parts == (1900, 2, 29):
                    numeric = None if date1904 else 60.0
                else:
                    try:
                        _when = datetime.date(*_parts)
                        _epoch = datetime.date(1904, 1, 1) \
                            if date1904 else datetime.date(
                                1899, 12, 30)
                        numeric = float((_when - _epoch).days)
                        if not date1904 and _when < \
                                datetime.date(1900, 3, 1):
                            numeric -= 1
                    except ValueError:
                        numeric = None
        if numeric is not None and op != "=" or \
                (numeric is not None and isinstance(value, float)):
            if value is None:
                return op == "<>"
            if not isinstance(value, float):
                # Numeric comparison criteria match numbers
                # only; text/booleans are not ">5".
                return op == "<>"
            return _compare(op, value, numeric)
        if value is None:
            return op == "<>"
        # Excel wildcard criteria match text only: COUNTIF
        # "5*" counts text "5x" (and CSV cells, which are
        # text) but never the number 55. LibreOffice counts
        # the number too; this checker follows Excel.
        _text_cell = cell is not None and (
            cell.is_text or isinstance(cell.value, str))
        matched = _text_cell and not (
            cell.value == "" and cell.formula) and \
            _wildcard_match(rest, str(cell.value))
        if op == "=":
            return matched
        if op == "<>":
            return not matched
        if not isinstance(value, str):
            # Text comparison criteria ("<m") match text
            # cells only; numbers/booleans are not "<m"
            # by dictionary order of their string form.
            return False
        return _compare(op, value.casefold(), rest.casefold())
    if value is None:
        return False
    if isinstance(criteria, bool) or isinstance(value, bool):
        return value is criteria
    if isinstance(criteria, (int, float)) and isinstance(value, float):
        return float(f"{value:.15g}") == float(f"{float(criteria):.15g}")
    return str(value).casefold() == str(criteria).casefold()


def _fmt_segments(sec):
    """[(is_quoted, text)] for a format section: quoted
    literals (and \\x escapes) are never format tokens."""
    parts, buf, i = [], [], 0
    while i < len(sec):
        ch = sec[i]
        if ch == '"':
            if buf:
                parts.append((False, "".join(buf)))
                buf = []
            j = sec.find('"', i + 1)
            if j < 0:
                parts.append((True, sec[i + 1:]))
                return parts
            parts.append((True, sec[i + 1:j]))
            i = j + 1
        elif ch == "\\" and i + 1 < len(sec):
            if buf:
                parts.append((False, "".join(buf)))
                buf = []
            parts.append((True, sec[i + 1]))
            i += 2
        else:
            buf.append(ch)
            i += 1
    if buf:
        parts.append((False, "".join(buf)))
    return parts


def _fmt_template(sec):
    """Section with quoted literals as \x01N\x01 placeholders
    plus the literal list, so token logic never sees them."""
    literals, out = [], []
    for quoted, text in _fmt_segments(sec):
        if quoted:
            out.append(f"\x01{chr(0xE000 + len(literals))}\x01")
            literals.append(text)
        else:
            out.append(text)
    return "".join(out), literals


def _fmt_restore(text, literals):
    for i, literal in enumerate(literals):
        text = text.replace(
            f"\x01{chr(0xE000 + i)}\x01", literal)
    return text


def _general_text(number):
    # Excel General text conversion (& concatenation) keeps
    # 15 significant digits: "Rate:"&1/3 is
    # Rate:0.333333333333333, not the 10-digit display form.
    if float(number).is_integer() and abs(number) < 10 ** 15:
        return str(int(number))
    text = f"{number:.15g}"
    if "e" in text:
        mantissa, exponent = text.split("e")
        text = f"{mantissa}E{int(exponent):+03d}"
    return text


def _text_format(value, fmt, date1904=False):
    """TEXT(value, format) for common numeric/date formats.
    Returns None for a format shape not re-evaluated here, so
    the caller discloses instead of guessing."""
    if not isinstance(fmt, str) or not fmt:
        return None
    sections = _split_format_sections(fmt)
    _first_unquoted = "".join(
        t for q, t in _fmt_segments(sections[0]) if not q)
    if isinstance(value, str):
        # A strictly numeric string coerces (TEXT("5","000")
        # is "005"); 一千二百/$1.2K/1200CR do not -- they are
        # text and pass through / use the text section.
        _m = re.fullmatch(
            r"\s*([+-]?)([$€£¥]?)(\d[\d,]*(?:\.\d*)?|"
            r"\.\d+)([eE][+-]?\d+)?(%)?\s*", value)
        if _m and "@" not in _first_unquoted and \
                _first_unquoted.strip().casefold() != "general" \
                and len(sections) < 4:
            number = float(_m.group(3).replace(",", ""))
            if _m.group(4):
                number *= 10 ** int(_m.group(4)[1:])
            if _m.group(1) == "-":
                number = -number
            if _m.group(5):
                number /= 100.0
        else:
            # Text section is the 4th; an unquoted @ in the
            # first section substitutes the text in place
            # (quoted "@" stays literal); otherwise text
            # passes through unchanged.
            if len(sections) >= 4:
                template, literals = _fmt_template(sections[3])
                return _fmt_restore(
                    template.replace("@", value), literals)
            if "@" in _first_unquoted:
                template, literals = _fmt_template(sections[0])
                return _fmt_restore(
                    template.replace("@", value), literals)
            if not _first_unquoted.strip():
                template, literals = _fmt_template(sections[0])
                return _fmt_restore(template, literals)
            return value
    elif isinstance(value, bool):
        if "@" in _first_unquoted or \
                _first_unquoted.strip().casefold() == "general":
            template, literals = _fmt_template(sections[0])
            rendered = template.replace(
                "@", "TRUE" if value else "FALSE")
            if rendered.strip().casefold() == "general":
                rendered = "TRUE" if value else "FALSE"
            return _fmt_restore(rendered, literals)
        number = 1.0 if value else 0.0
    elif value is None:
        number = 0.0  # TEXT(blank, "0.00") is "0.00"
    else:
        number = float(value)
    if len(sections) >= 3:
        sec = sections[0] if number > 0 else \
            sections[1] if number < 0 else sections[2]
    elif len(sections) == 2:
        sec = sections[0] if number >= 0 else sections[1]
    else:
        sec = sections[0]
    template, literals = _fmt_template(sec)
    # Colour brackets ([Red]0.00) do not change the text;
    # locale/currency brackets ([$$-409]) still disclose.
    template = re.sub(
        r"\[(?:black|blue|cyan|green|magenta|red|white|"
        r"yellow|colou?r\s*\d+)\]", "", template,
        flags=re.IGNORECASE)
    unquoted = re.sub(r"\x01.\x01", "", template)
    if unquoted.strip().casefold() == "general":
        return _fmt_restore(
            template.replace(
                unquoted.strip(), _general_text(number), 1)
            if unquoted.strip() in template
            else _general_text(number), literals)
    if "@" in unquoted and not re.search(r"[#0]", unquoted):
        return _fmt_restore(
            template.replace("@", _general_text(number)),
            literals)
    _time_m = re.fullmatch(
        r"\s*(h{1,2}):(mm)(?::(ss))?\s*",
        unquoted, re.IGNORECASE)
    if _time_m:
        if number < 0:
            return "########"  # negative time display
        _secs = int(round((number % 1) * 86400)) % 86400
        _h, _rem = divmod(_secs, 3600)
        _min, _sec = divmod(_rem, 60)
        _h_text = f"{_h:02d}" if len(_time_m.group(1)) == 2 \
            else str(_h)
        rendered = f"{_h_text}:{_min:02d}"
        if _time_m.group(3):
            rendered += f":{_sec:02d}"
        return _fmt_restore(
            template.replace(unquoted.strip(), rendered, 1)
            if unquoted.strip() in template else rendered,
            literals)

    # Fraction (?/?), scaling commas (0.0,, / 0,), locale or
    # currency brackets ([$$-409]), zero-padding ?s, _) paren
    # alignment, sysdate/DBNum and similar shapes are not
    # re-evaluated here: disclose, never hard-judge stale.
    # (A slash between date tokens, yyyy/mm/dd, is a date.)
    if re.search(r"_\)", unquoted):
        return None  # _) paren alignment: disclose
    template = re.sub(r"_.", " ", template)
    unquoted = re.sub(r"\x01.\x01", "", template)
    if re.search(r"\?|\[|\]|\*.|sysdate|dbnum|"
                 r"[#0]\s*,+(?:\s*$|\s*[);])|"
                 r",\s*(?:$|[);])|"
                 r"(?<![ymd])\s*/\s*(?![ymd])",
                 unquoted, re.IGNORECASE):
        return None
    if re.search(r"yyyy|yy|mmm|ddd", unquoted.lower()) and \
            re.search(r"h|am/pm|a/p|:s|\bs\b",
                      unquoted.lower()):
        return None  # date+time: hh/mm not re-evaluated
    # Date/time formats: y/m/d tokens with separators.
    # mmm/mmmm and ddd/dddd are English month/weekday names
    # (never a guessed number); other letter shapes return
    # None so the caller discloses instead of guessing.
    if re.search(r"yyyy|yy|mmm|ddd|dd|d/m|m/d",
                 unquoted.lower()) \
            and not re.search(r"[#0]", unquoted):
        import datetime
        months = ("January", "February", "March", "April",
                  "May", "June", "July", "August",
                  "September", "October", "November",
                  "December")
        weekdays = ("Monday", "Tuesday", "Wednesday",
                    "Thursday", "Friday", "Saturday",
                    "Sunday")
        if number < 0:
            return None  # Excel renders ########: disclose
        if not date1904 and number < 1:
            # Serial 0 is the fictitious 1900-01-00.
            year, month, day, iso = 1900, 1, 0, 7
        elif not date1904 and 60 <= number < 61:
            year, month, day, iso = 1900, 2, 29, 3
        else:
            epoch = datetime.datetime(1904, 1, 1) \
                if date1904 else datetime.datetime(1899, 12, 30)
            when = epoch + datetime.timedelta(days=number)
            if not date1904 and number < 60:
                when += datetime.timedelta(days=1)
            year, month, day = when.year, when.month, when.day
            serial = int(number)
            iso = (serial + 4) % 7 + 1 if date1904 \
                else (serial + 5) % 7 + 1
        out = template
        # Longest tokens first, via placeholders so a month
        # name containing 'm'/'d' is never re-substituted.
        subs = [
            (r"mmmm", months[month - 1]),
            (r"mmm", months[month - 1][:3]),
            (r"dddd", weekdays[iso - 1]),
            (r"ddd", weekdays[iso - 1][:3]),
            (r"yyyy", f"{year:04d}"),
            (r"yy", f"{year % 100:02d}"),
            (r"mm", f"{month:02d}"),
            (r"m", str(month)),
            (r"dd", f"{day:02d}"),
            (r"d", str(day)),
        ]
        for i, (pattern, replacement) in enumerate(subs):
            out = re.sub(pattern, f"\x00{i}\x00", out,
                         flags=re.IGNORECASE)
        for i, (_pattern, replacement) in enumerate(subs):
            out = out.replace(f"\x00{i}\x00", replacement)
        return _fmt_restore(out, literals)
    core = re.search(r"[#0][#0,]*(?:\.[#0]+)?(?:[eE][+-]0+)?%?",
                     template)
    if not core:
        if not unquoted.strip(" \t"):
            return _fmt_restore(template, literals)
        return None
    pattern = core.group(0)
    prefix = template[:core.start()]
    suffix = template[core.end():]
    _affix = re.sub(r"\x01.\x01", "", prefix + suffix)
    if re.search(r"[A-Za-z]", _affix) and not re.search(
            r"^(?:USD|EUR|GBP|JPY|TWD|CNY|HKD|NT\$|HK\$|US\$)?"
            r"[\s$€£¥￥₹₩()-]*$", _affix):
        return None
    magnitude = abs(number) if len(sections) >= 2 else number
    if "%" in pattern:
        magnitude *= 100
    decimals = 0
    if "." in pattern:
        decimals = len(re.split(r"[eE%]", pattern.split(".", 1)[1])[0])
    if re.search(r"[eE][+-]0+", pattern):
        text = f"{magnitude:.{decimals}E}"
    else:
        int_part = pattern.split(".")[0]
        grouping = "," in int_part
        width = int_part.count("0")
        from decimal import Decimal, ROUND_HALF_UP
        _dec = Decimal(repr(magnitude)).quantize(
            Decimal(1).scaleb(-decimals),
            rounding=ROUND_HALF_UP)
        text = f"{_dec:,.{decimals}f}" if grouping \
            else f"{_dec:.{decimals}f}"
        if "#" in pattern:
            # # shows no insignificant zero: trim trailing
            # fraction zeros past the required 0 places,
            # and suppress a rounded-to-zero integer part
            # with no 0 placeholder (#.## of 0.5 is .5,
            # #,### of 0 is empty, 0.999 rounds to 1).
            _frac_pat = pattern.split(".", 1)[1] \
                if "." in pattern else ""
            _frac_pat = re.split(r"[eE%]", _frac_pat)[0]
            # Required places are the 0s before any #.
            _required = 0
            for _ch in _frac_pat:
                if _ch == "0":
                    _required += 1
                else:
                    break
            whole, dot, frac = text.partition(".")
            frac = frac.rstrip("0")
            if len(frac) < _required:
                frac = frac.ljust(_required, "0")
            if width == 0 and whole.lstrip("-") \
                    .replace(",", "") in ("0", ""):
                whole = "-" if whole.startswith("-") \
                    and frac.strip("0") else ""
            text = whole + (dot + frac if frac else "")
        if width:
            whole, dot, frac = text.partition(".")
            sign = "-" if whole.startswith("-") else ""
            digits = whole.lstrip("-").replace(",", "")
            if len(digits) < width:
                digits = digits.rjust(width, "0")
                if grouping:
                    digits = f"{int(digits):,}"
                text = sign + digits + (dot + frac if dot else "")
    if "%" in pattern:
        text += "%"
    # Quoted literals keep their exact place ($"x"0, 0" kg"):
    # prefix/suffix are the template around the numeric core
    # with literal placeholders restored.
    return _fmt_restore(prefix + text + suffix, literals)


_EVAL_COUNT = [0]


def _eval_formula(formula, sheet, ordered, by_col, by_row, row=None, col=None):
    """(value, known_error): value None when not re-evaluable."""
    _EVAL_COUNT[0] += 1
    if _EVAL_COUNT[0] % 512 == 0:
        _check_deadline()
    if len(formula) > MAX_FORMULA_CHARS:
        return None, False
    try:
        node = _parse_formula(formula)
        result = _Evaluator(sheet, ordered, by_col, by_row, row=row, col=col).eval(node)
        if isinstance(result, _Range):
            result = _Evaluator(sheet, ordered, by_col,
                                by_row, row=row, col=col).scalar(result)
            if result is None:
                result = 0.0  # =B9 over a blank cell is 0
        if result is None:
            return 0.0, False  # IF/CHOOSE over a blank is 0
        if isinstance(result, bool):
            return result, False
        if isinstance(result, (int, float)) and math.isfinite(result):
            return float(result), False
        if isinstance(result, str):
            return result, False
        return None, False
    except _KnownError:
        return None, True
    except _BudgetExceeded:
        raise
    except (_Unknown, RecursionError, ValueError, OverflowError,
            ZeroDivisionError, IndexError, ArithmeticError,
            TypeError):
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
    # Iterative: a flat A1+A1+... (1000 terms) tree is 1000
    # deep and recursive walking crashed the whole check
    # (exit 2) instead of disclosing one cell.
    stack = [node]
    try:
        while stack:
            item = stack.pop()
            if isinstance(item, tuple):
                if item and item[0] == "ref":
                    if item[2]:
                        name = item[2][1:-1].replace(
                            "''", "'") if item[2].startswith(
                                "'") else item[2]
                        if name.casefold() != \
                                sheet.name.casefold():
                            raise _Unknown("cross-sheet")
                    found = _arg_bounds(item[1], sheet)
                    if found is None:
                        raise _Unknown("ref")
                    bounds.append(found)
                    continue
                if item and item[0] in ("name", "table"):
                    raise _Unknown(item[0])
                stack.extend(reversed(item))
            elif isinstance(item, list):
                stack.extend(reversed(item))
    except _Unknown:
        return None
    return bounds


def _check_table_specs(sheet, add, ordered, by_col, by_row):
    """Excel table metadata claims: totalsRowFunction,
    totalsRowFormula and calculatedColumnFormula. A totals
    cell that disagrees with its declared function, or a
    data cell overriding its calculated column with a
    different value, is a wrong total even when no Total
    label is present to catch it."""
    import statistics
    for bounds, columns, totals, headers, col_specs, name \
            in sheet.table_specs:
        r_lo, r_hi, c_lo, c_hi = bounds
        data_lo, data_hi = r_lo + headers, r_hi - totals
        for idx, (fn, label, calc, totals_formula) in enumerate(
                col_specs):
            col = c_lo + idx
            col_name = columns[idx] if idx < len(columns) else ""
            if fn != "none" and totals < 1:
                add("warning", "unread-content",
                    coord(r_hi, col),
                    f"table {name} column {col_name!r} declares "
                    f"totalsRowFunction={fn} but the table has "
                    "no totals row; the declared total was not "
                    "verified")
            _entry = (bounds, columns, totals, headers,
                      sheet.name)
            for _meta_formula, _meta_row in (
                    (calc, data_lo),
                    (totals_formula, r_hi)):
                if _meta_formula:
                    _magic = _magic_numbers(
                        _meta_formula.lstrip("="),
                        sheet.decimal_comma)
                    if _magic:
                        add("warning", "hardcoded-in-formula",
                            coord(_meta_row, col),
                            f"table {name} column {col_name!r} "
                            f"formula hard-codes number(s) "
                            f"{', '.join(_magic)}: "
                            f"={_meta_formula.lstrip('=')} — put "
                            "the value in a cell so it can be "
                            "audited and changed in one place")
            if calc and (len(calc) > MAX_FORMULA_CHARS
                         or _formula_rot(
                             calc, sheet.defined_names,
                             sheet.tables,
                             context_entry=_entry)
                         or _VOLATILE_EXTERNAL.search(calc)):
                add("warning", "unread-content",
                    coord(data_lo, col),
                    f"calculated column formula for table "
                    f"{name} column {col_name!r} could not "
                    "be re-evaluated (broken, volatile or "
                    "over-long); its cells were not verified")
                calc = None
            if calc:
                _calc_unread = False
                for row in range(data_lo, data_hi + 1):
                    cell = sheet.get(row, col)
                    if cell is None or cell.number is None:
                        continue
                    # Substitute this-row structured refs
                    # ([@Qty], Table[@Qty],
                    # Table[[#This Row],[Qty]]) with the
                    # same-row cell, then re-evaluate.
                    formula = calc.lstrip("=")
                    def _this_row(m):
                        ref_name = (m.group(1) or m.group(2)
                                    or "").strip()
                        if ref_name in columns:
                            return coord(
                                row, c_lo + columns.index(ref_name))
                        return m.group(0)
                    formula = re.sub(
                        r"(?:[A-Za-z_][A-Za-z0-9_.]*)?"
                        r"\[\s*@\s*([^\]]+)\]|"
                        r"(?:[A-Za-z_][A-Za-z0-9_.]*)?"
                        r"\[\[#This Row\],\[([^\]]+)\]\]",
                        _this_row, formula)
                    expected, known_error = _eval_formula(
                        formula, sheet, ordered, by_col, by_row,
                        row=row, col=col)
                    if known_error:
                        add("error", "stale-or-wrong-total",
                            cell.ref,
                            f"calculated column formula "
                            f"={calc} for table {name} column "
                            f"{col_name!r} evaluates to an error "
                            f"but the stored value is "
                            f"{cell.number:g}")
                    elif expected is None or isinstance(
                            expected, str):
                        if not _calc_unread:
                            _calc_unread = True
                            add("warning", "unread-content",
                                cell.ref,
                                f"calculated column formula "
                                f"for table {name} column "
                                f"{col_name!r} could not be "
                                "re-evaluated; its cells were "
                                "not verified")
                    elif isinstance(expected, float) and not _close(
                            cell.number, expected):
                        add("error", "stale-or-wrong-total",
                            cell.ref,
                            f"cell overrides the calculated "
                            f"column formula ={calc} of table "
                            f"{name} column {col_name!r}: it "
                            f"should be {expected:g} but the "
                            f"stored value is {cell.number:g}")
            if totals < 1 or (fn == "none"
                              and not totals_formula):
                continue
            totals_row = r_hi
            cell = sheet.get(totals_row, col)
            data_cells = [sheet.get(row, col) for row in range(
                data_lo, data_hi + 1)]
            # SUBTOTAL semantics: text numbers and logicals
            # in the data range do not count; errors
            # propagate (except count, which counts them).
            numbers = [c.number for c in data_cells
                       if c is not None and c.number is not None
                       and not c.is_text
                       and not isinstance(c.value, bool)]
            visible = [c.number for c in data_cells
                       if c is not None and c.number is not None
                       and not c.is_text
                       and not isinstance(c.value, bool)
                       and c.row not in sheet.hidden_rows]
            _has_error = any(
                c is not None and c.is_error
                for c in data_cells)
            expected = None
            if totals_formula or fn == "custom":
                if totals_formula and _formula_rot(
                        totals_formula, sheet.defined_names,
                        sheet.tables, context_entry=_entry):
                    add("warning", "unread-content",
                        coord(totals_row, col),
                        f"table {name} column {col_name!r} has "
                        "a custom totals-row formula that could "
                        "not be re-evaluated; its stored total "
                        "was not verified")
                    continue
                if totals_formula:
                    expected, _err = _eval_formula(
                        totals_formula.lstrip("="), sheet, ordered,
                        by_col, by_row, row=totals_row, col=col)
                if expected is None or isinstance(expected, str):
                    if not totals_formula and cell is not None \
                            and cell.formula:
                        continue  # cell formula verified as a
                        # formula cell (stale/magic checks)
                    add("warning", "unread-content",
                        coord(totals_row, col),
                        f"table {name} column {col_name!r} has "
                        "a custom totals-row formula that could "
                        "not be re-evaluated; its stored total "
                        "was not verified")
                    continue
            else:
                def _agg(nums, visible_only=False):
                    if fn == "sum":
                        return sum(nums)
                    if fn == "average":
                        return sum(nums) / len(nums) if nums else None
                    if fn == "min":
                        return min(nums) if nums else None
                    if fn == "max":
                        return max(nums) if nums else None
                    if fn == "countNums":
                        return float(len(nums))
                    if fn == "count":
                        return float(sum(
                            1 for c in data_cells
                            if c is not None
                            and (c.value is not None
                                 or c.formula)
                            and not (visible_only
                                     and c.row in
                                     sheet.hidden_rows)))
                    if fn == "stdDev":
                        return statistics.stdev(nums) \
                            if len(nums) >= 2 else None
                    if fn == "var":
                        return statistics.variance(nums) \
                            if len(nums) >= 2 else None
                    return None
                # SUBTOTAL-based totals exclude filtered rows;
                # accept either the all-rows or visible-rows
                # aggregate, flag only a value matching neither.
                if _has_error and fn != "count":
                    if cell is not None \
                            and cell.number is not None:
                        add("error", "total-mismatch",
                            cell.ref,
                            f"table {name} column "
                            f"{col_name!r} totals row "
                            f"declares {fn} over data "
                            "containing an error value, so "
                            "it should be an error, but the "
                            f"stored value is "
                            f"{cell.number:g}")
                    continue
                candidates = {_agg(numbers),
                              _agg(visible, True)}
                candidates.discard(None)
                if cell is not None and cell.number is not None \
                        and not cell.formula \
                        and len(visible) < len(numbers) \
                        and _agg(numbers) is not None \
                        and _close(cell.number, _agg(numbers)) \
                        and not _close(
                            cell.number,
                            _agg(visible, True) or 0):
                    add("warning", "hidden-in-aggregate",
                        cell.ref,
                        f"table {name} column {col_name!r} "
                        "totals row includes hidden/filtered "
                        "rows; hidden values still count")
                if not candidates:
                    continue
                if cell is None or cell.number is None:
                    add("error", "total-mismatch",
                        coord(totals_row, col),
                        f"table {name} column {col_name!r} "
                        f"declares totalsRowFunction={fn} but "
                        "its totals-row cell is blank")
                elif not any(_close(cell.number, cand)
                             for cand in candidates):
                    add("error", "total-mismatch", cell.ref,
                        f"table {name} column {col_name!r} "
                        f"totals row declares {fn} of the "
                        f"{len(numbers)} data value(s) = "
                        f"{_fmt(_agg(numbers))} but the stored "
                        f"value is {cell.number:g}")
                continue
            if cell is None or cell.number is None:
                add("error", "total-mismatch",
                    coord(totals_row, col),
                    f"table {name} column {col_name!r} has a "
                    "custom totals-row formula but its "
                    "totals-row cell is blank")
            elif not _close(cell.number, expected):
                add("error", "total-mismatch", cell.ref,
                    f"table {name} column {col_name!r} custom "
                    f"totals-row formula ={totals_formula} "
                    f"should be {expected:g} but the stored "
                    f"value is {cell.number:g}")


_UNIT_FAMILIES = [
    {"kg": 1000.0, "g": 1.0, "mg": 0.001,
     "lb": 453.59237, "oz": 28.349523125},
    {"km": 1000000.0, "m": 1000.0, "cm": 10.0, "mm": 1.0,
     "ft": 304.8, "in": 25.4, "mi": 1609344.0},
    {"l": 1000.0, "ml": 1.0, "gal": 3785.411784,
     "gallon": 3785.411784, "gallons": 3785.411784},
    {"m²": 1.0, "m2": 1.0, "坪": 3.305785,
     "平方公尺": 1.0},
    {"小時": 60.0, "小时": 60.0, "分鐘": 1.0, "分钟": 1.0,
     "h": 60.0, "hr": 60.0, "hrs": 60.0, "hour": 60.0,
     "hours": 60.0, "min": 1.0, "mins": 1.0, "minute": 1.0,
     "minutes": 1.0, "sec": 1.0 / 60, "secs": 1.0 / 60,
     "second": 1.0 / 60, "seconds": 1.0 / 60, "秒": 1.0 / 60,
     "天": 1440.0, "週": 10080.0, "周": 10080.0,
     "星期": 10080.0},
    {"km/h": 1.0, "mph": 1.609344, "m/s": 3.6},
    {"tb": 1e12, "gb": 1e9, "mb": 1e6, "kb": 1e3,
     "byte": 1.0, "bytes": 1.0},
    {"dozen": 12.0, "pc": 1.0, "pcs": 1.0, "unit": 1.0,
     "units": 1.0, "item": 1.0, "items": 1.0,
     "個": 1.0, "个": 1.0, "件": 1.0},
]


def _unit_expected(cells, total_cell, fallback_text=""):
    """Mixed-unit sum converted to the total's unit:
    10kg + 1000g = 11kg, not 1010."""
    def unit_of(cell):
        if not isinstance(cell.value, str):
            return None
        m = _UNIT_SUFFIX.search(cell.value.strip())
        return m.group(0).strip().casefold() if m else None
    if _metric_kind(fallback_text) in (
            "bounded", "unique", "median", "peak",
            "cumulative", "bounded-or-sum", "drawdown",
            "spread", "product", "db", "var") and re.search(
            r"per\b|每|平均|average|avg|可用性|availability|"
            r"/(?:用戶|用户|人|戶|户)",
            (fallback_text or "").casefold()):
        return None  # per-unit KPI, not a unit sum
    total_unit = unit_of(total_cell)
    if not total_unit and fallback_text:
        m = re.search(r"\((kg|g|mg|km|m|cm|mm|l|ml|lb|oz|ft|in|h|hr|hrs|hours?|min|mins|minutes?|kb|mb|gb|tb|dozen|pcs?)\)",
                      fallback_text.casefold())
        total_unit = m.group(1) if m else None
    if not total_unit:
        return None
    _temp = {"°c": "c", "℃": "c", "°f": "f", "℉": "f"}
    if total_unit in _temp:
        # Temperature converts affinely, not by a factor:
        # convert each part into the total's unit, then sum.
        parts = [(unit_of(c), c.number) for c in cells
                 if c.number is not None]
        if len(parts) < 2 or any(u not in _temp for u, _ in parts):
            return None
        def _conv(v, u):
            if _temp[u] == _temp[total_unit]:
                return v
            return v * 9 / 5 + 32 if _temp[total_unit] == "f" \
                else (v - 32) * 5 / 9
        return sum(_conv(v, u) for u, v in parts)
    for family in _UNIT_FAMILIES:
        if total_unit not in family:
            continue
        parts = [(unit_of(c), c.number) for c in cells
                 if c.number is not None]
        if len(parts) < 2 or any(
                u not in family for u, _ in parts):
            return None
        return sum(v * family[u] for u, v in parts) \
            / family[total_unit]
    return None


def _nested_subtotal_name(cell, sheet):
    if not cell.formula:
        return False
    m = re.fullmatch(
        r"\s*\+?\(?\s*([A-Za-z_][A-Za-z0-9_.]*)\s*\)?\s*",
        cell.formula)
    if not m:
        return False
    target = sheet.defined_names.get(m.group(1).casefold(), "")
    return bool(re.match(
        r"\s*\+?\(?\s*(?:_xlfn\.)?(?:SUBTOTAL|AGGREGATE)\s*\(",
        target, re.IGNORECASE))


@lru_cache(maxsize=65536)
def _label_scale(text):
    t = (text or "").casefold()
    # Denomination/tier phrases are not scales: 千元級產品,
    # 千元禮券張數, millions-club, $M-tier, $M&A, 000s SKU.
    # Strip only the guarded phrase so a true scale elsewhere
    # in the same label still applies.
    t = re.sub(r"thousands\s+separator|千元券|萬元戶|万元户|"
               r"not\s+in\s+(?:thousands|millions|billions)|"
               r"non-?(?:thousands|millions)|"
               r"(?:千元|萬元|百萬元|億元)(?:以下|以上|未滿|超過)|"
               r"(?:千元|百元|萬元|百萬元|億元)"
               r"(?:級|禮券|鈔|券|戶|獎|店|俱樂部|會員|紅包|"
               r"折價券|套餐|課程|豪宅|大樓)|"
               r"\b(?:millions|billions|thousands)\s+of\s+"
               r"(?:downloads|views|users|fans|followers|"
               r"members|subscribers|visits|impressions)\b|"
               r"(?:千元|百元|萬元|億元).{0,6}(?:張數|戶數)|"
               r"\b(?:millions|thousands)[-\s]+"
               r"(?:club|members?|fans?|followers?|tier)\b|"
               r"\$m\s*(?:&|-\s*tier\b)|(?<!\d)000s\s+sku\b|"
               r"not\s+(?:stated\s+)?in\s+"
               r"(?:thousands|millions|billions)|"
               r"not\s+(?:thousands|millions|billions)\b|"
               r"(?:formerly|previously|no\s+longer|originally|"
               r"was|were)\s+(?:stated\s+)?(?:in\s+)?"
               r"(?:thousands|millions|billions)|"
               r"非(?:以)?(?:千元|萬元|百萬元|億元)(?:計|計算)?|"
               r"不是(?:以)?(?:千元|萬元|百萬元|億元)(?:計)?|"
               r"未以(?:千元|萬元|百萬元|億元)計|"
               r"(?:原|舊|旧)(?:百萬元|千萬元|萬元|千元|億元)|"
               r"(?:逾|超過|超过|高於|高于|大於|大于)"
               r"(?:千元|萬元|百萬元|億元|千|萬)|"
               r"(?:千元|萬元|百萬元|億元)(?:門檻|门槛)|"
               r"(?:over|above|exceeding|more\s+than)\s+"
               r"(?:\$m|millions|thousands|billions)\b",
               " ", t)
    # Generic denomination-modifier structure: a scale word
    # directly modifying a following noun (千元門票收入,
    # Billions club revenue, Millions of customers) names a
    # denomination/audience, not the unit of the amount.
    # Declarations survive: 營收（萬元）, 金額千元 (at end),
    # in millions, (millions), millions of dollars/units.
    t = re.sub(r"(?:兆元|億元|百萬元|千萬元|十萬元|萬元|"
               r"千元|百元)(?=[一-鿿])(?!計)",
               " ", t)
    t = re.sub(r"(?<!in )(?<!\()\b(?:millions|billions|"
               r"thousands)(?:-|\s+)"
               r"(?:of\s+(?!dollars\b|units\b)[a-z][a-z-]*|"
               r"(?!(?:of|dollars|units|usd|eur|rmb|cny|gbp|"
               r"jpy|twd|hkd)\b)[a-z][a-z-]*)",
               " ", t)
    for pattern, scale in (
            (r"千兆|千萬億|千万亿", 1e15),
            (r"百兆|百萬億|百万亿", 1e14),
            (r"十兆|十萬億|十万亿", 1e13),
            (r"萬億|万亿|兆元|億萬元|亿万元", 1e12),
            (r"千億|千亿", 1e11),
            (r"百億|百亿", 1e10),
            (r"十億|十亿", 1e9),
            (r"萬萬元|万万元", 1e8),
            (r"in\s+billions|\bbillions\b", 1e9),
            (r"億元|亿元|[（(]\s*億\s*[）)]", 1e8),
            (r"仟萬元|仟万元|千萬元|千万元", 1e7),
            (r"百萬元|百万元|in\s+millions|\bmillions\b|\$m\b|"
            r"[（(]\s*百萬\s*[）)]", 1e6),
            (r"十萬元|十万元|[（(]\s*十萬\s*[）)]", 1e5),
            (r"萬元|万元|\$0000s|in\s+tens\s+of\s+thousands|"
            r"[（(]\s*萬\s*[）)]", 1e4),
            (r"千元|仟元|in\s+thousands|(?<!\d)000s|\$000\b|"
            r"\(thousands(?:\s+of\s+dollars)?\)|"
            r"\b(?:usd|dollars)\s+thousands\b|"
            r"\bthousands\s+of\s+dollars\b|"
            r"\(\s*(?:in\s+)?['’]?000'?s?\s*\)|"
            r"\(\s*(?:nt\$|hk\$|us\$|\$)\s*thousands\s*\)|"
            r"\b(?:eur|rmb|cny|usd|gbp|jpy|twd|hkd)\s+thousands\b|"
            r"\bthousands\s+(?:eur|rmb|cny|usd|gbp|jpy|twd|hkd)\b|"
            r"(?:hk\$|nt\$|us\$|\$)\s*['’]000\b|"
            r"\bthousands\s+of\s+units\b|"
            r"[（(]\s*千\s*[）)]", 1e3)):
        if re.search(pattern, t):
            return scale
    return 1.0


def _semantic_expected(pairs, total_text):
    """Domain totals that are not sums: league points
    (3W+D or 2W+D), chargeable weight max(actual,
    volumetric), calories 4/4/9/7."""
    t = (total_text or "").casefold()
    if not re.search(
            r"points?|積分|總分|weight|重量|total|總計|合計|金額|"
            r"market\s+cap|市值|reorder|訂購點|再訂購點|due|應付|"
            r"resistance|電阻|电阻|energy|耗電|用電量|電量|"
            r"power|功率|area|面積|面积|kcal|calories|大卡|"
            r"總產量|production|"
            r"熱量|卡路里|千卡", t):
        return None
    if not any(re.search(
            r"wins?|draws?|actual|volumetric|dimensional|"
            r"unit\s*price|qty|quantity|share\s+price|"
            r"stock\s+price|shares?\s+outstanding|"
            r"daily\s+demand|lead\s+time|resistor|"
            r"^power$|^hours?$|voltage|^current$|^length$|"
            r"^width$|protein|carb|\bfat\b|"
            r"勝場|和局|平局|實際重量|材積|單價|數量|股價|"
            r"流通股|每日需求|前置時間|電阻|功率|電壓|電流|"
            r"^price$|^qty$|discount|coupon|折扣|每份|"
            r"energy\s+usage|用電量|demand|需量|"
            r"面積|單產|每公頃|"
            r"長度|寬度|蛋白|碳水|脂肪", label or "",
            re.IGNORECASE) for label, *_ in pairs):
        return None  # no domain component: do not scan 22 ways
    def find(pattern):
        return [pair[1] for pair in pairs
                if re.search(pattern, pair[0] or "", re.IGNORECASE)]
    wins, draws = find(r"\bwins?\b|勝場|勝(?!率|負|算|利)"), find(
        r"\bdraws?\b|和局|平局|和(?!局|平)")
    if wins and draws and re.search(r"points?|積分|總分", t):
        bonus = sum(find(r"bonus|獎分|加分"))
        deduct = sum(find(r"deduct|penalt|扣分"))
        known = re.compile(
            r"\bwins?\b|勝場|勝率|勝負|勝(?!率|負|算|利)|\bdraws?\b|和局|平局|"
            r"\bloss(?:es)?\b|敗|負場|bonus|獎分|加分|"
            r"deduct|penalt|扣分", re.IGNORECASE)
        if any(not known.search(label or "")
               for label, *_ in pairs):
            return None  # unmodelled component: do not judge
        return {3 * sum(wins) + sum(draws) + bonus - deduct,
                2 * sum(wins) + sum(draws) + bonus - deduct}
    actual = find(r"actual|實際重量|實重")
    volum = find(r"volumetric|dimensional|材積|體積重量|抛重")
    if (actual or volum) and re.search(
            r"weight|重量|計費重", t):
        base = max(([actual[0]] if actual else [])
                   + ([volum[0]] if volum else []))
        # Carriers round chargeable weight up to the
        # next 0.5 or 1 kg: 12.3 -> 12.5 or 13.
        return {base,
                math.ceil(base * 2) / 2,
                float(math.ceil(base))}
    price = find(r"unit\s*price|單價|单价")
    if not price and re.search(r"due|應付|应付", t):
        price = find(r"^price$")
    qty = find(r"^(?:qty|quantity|數量|数量|件數)$")
    if price and qty and re.search(
            r"total|總計|合計|金額|due|應付|应付", t):
        expected = price[0] * qty[0]
        for _pair in pairs:
            label, v = _pair[0], _pair[1]
            if re.search(r"unit\s*price|^price$|單價|单价|"
                         r"^(?:qty|quantity|數量|数量|件數)$",
                         label or "", re.IGNORECASE):
                continue
            if re.search(r"discount\s+per\s+unit|"
                         r"per[-\s]unit\s+discount|每份折扣|"
                         r"每件折扣", label or "",
                         re.IGNORECASE):
                expected -= abs(v) * qty[0]
                continue
            _pct = len(_pair) > 2 and _pair[2]
            _amt = abs(v) * price[0] * qty[0] \
                if _pct and abs(v) <= 1 else \
                abs(v) * price[0] * qty[0] / 100.0 \
                if _pct else abs(v)
            if re.search(r"discount|coupon|折扣|優惠|折扣券",
                         label or "", re.IGNORECASE):
                expected -= _amt
            elif re.search(r"tax|shipping|稅|運費|fee|手續費|"
                           r"charge|電費|需量|demand",
                           label or "", re.IGNORECASE):
                expected += _amt
        return {expected}
    usage = find(r"energy\s+usage|用電量|用电量")
    rate = find(r"^rate$|流動單價|單價|单价")
    demand = find(r"demand|需量")
    if usage and rate and re.search(
            r"total|due|應繳|应付|金額", t):
        return {usage[0] * rate[0]
                + (demand[0] if demand else 0)}
    area = find(r"^area$|面積|公頃|hectares?")
    yield_ = find(r"單產|每公頃產量|單位面積產量|"
                  r"production\s+per\s+hectare|yield")
    if area and yield_ and re.search(
            r"總產量|total\s+production|產量|production", t):
        return {area[0] * yield_[0]}
    share_price = find(r"share\s+price|stock\s+price|股價")
    shares = find(r"shares?\s+outstanding|流通股|股數|股份數")
    if share_price and shares and re.search(
            r"market\s+cap|市值", t):
        return {share_price[0] * shares[0]}
    demand = find(r"daily\s+demand|每日需求|日需求")
    lead = find(r"lead\s+time|前置時間|前置期")
    safety = find(r"safety\s+stock|安全庫存|安全存量")
    if demand and lead and re.search(
            r"reorder\s+point|訂購點|再訂購點", t):
        return {demand[0] * lead[0]
                + (safety[0] if safety else 0)}
    resistors = find(r"resistor|電阻|电阻")
    if len(resistors) >= 2 and re.search(
            r"parallel|並聯|并联|equivalent\s+resistance|"
            r"等效電阻|總電阻", t) and all(
            v for v in resistors):
        return {1.0 / sum(1.0 / v for v in resistors)}
    power = find(r"^power$|功率")
    hours = find(r"^hours?$|時數|小时|小時")
    if power and hours and re.search(
            r"energy|耗電|用電量|電量", t):
        return {power[0] * hours[0]}
    voltage = find(r"voltage|電壓|电压")
    current = find(r"^current$|電流|电流")
    if voltage and current and re.search(r"power|功率", t):
        return {voltage[0] * current[0]}
    length = find(r"^length$|長度|长度|^長$|^长$")
    width = find(r"^width$|寬度|宽度|^寬$|^宽$")
    if length and width and re.search(r"area|面積|面积", t):
        return {length[0] * width[0]}
    protein, carb = find(r"protein|蛋白"), find(r"carb|碳水|醣")
    fat, alcohol = find(r"\bfat\b|脂肪"), find(r"alcohol|酒精")
    if protein and carb and fat and re.search(
            r"kcal|calories|大卡|熱量|卡路里|千卡", t):
        return {4 * protein[0] + 4 * carb[0] + 9 * fat[0]
                + (7 * alcohol[0] if alcohol else 0)}
    return None


def check_sheet(sheet: Sheet) -> list[Finding]:
    findings: list[Finding] = []

    _seen_unresolved = set()
    _error_cells = set()

    # A table totals cell whose declared function is not a
    # plain sum (average/min/max/count/stdDev/var/custom or a
    # totals-row formula) is verified against that function
    # by _check_table_specs; the labelled-total sum check
    # must not also judge it as a sum (correct average 25
    # under a Total label is not a wrong total of 50).
    _nonsum_totals = set()
    for _b, _cols, _tot, _hdr, _specs, _tname \
            in sheet.table_specs:
        if _tot < 1:
            continue
        for _i, (_fn, _lbl, _calc, _tf) in enumerate(_specs):
            if _fn not in ("sum", "none") or _tf:
                _nonsum_totals.add(coord(_b[1], _b[2] + _i))

    def add(sev, code, cell_ref, msg):
        if code == "total-mismatch" \
                and cell_ref in _nonsum_totals \
                and msg.startswith("labelled total"):
            return
        if sev == "error":
            _error_cells.add(cell_ref)
        # One unresolved/circular warning per cell: three
        # spellings of "could not verify" for the same cell
        # (union + undefined name + generic) is noise, and a
        # duplicated circular error is not two faults.
        if code in ("unresolved-reference",
                    "circular-reference",
                    "double-counted-subtotal",
                    "external-link"):
            if (code, cell_ref) in _seen_unresolved:
                return
            _seen_unresolved.add((code, cell_ref))
        findings.append(Finding(sev, code, sheet.name, cell_ref, msg))

    _rot_set = _defined_name_rot(
        sheet.defined_names, sheet.tables,
        sheet.qualified_names, sheet.qualified_targets)
    # Only names this sheet actually reads: an unused broken
    # name is reported once by the workbook-level pass, not
    # once per sheet plus once there (one cause, one report).
    _used_here = set()
    for _c in sheet.cells.values():
        if _c.formula:
            _used_here |= {
                t.casefold() for t in re.findall(
                    r"[A-Za-z_\u4e00-\u9fff]"
                    r"[A-Za-z0-9_.\u4e00-\u9fff]*",
                    _scrub_strings(_c.formula))}
    _rot_names = [
        (_dn, _dt) for _dn, _dt in
        sorted(sheet.defined_names.items())
        if not _dn.startswith(("_xlnm", "print_"))
        and _dn in _rot_set and _dn in _used_here]
    for _dn, _dt in _rot_names[:20]:
        add("warning", "unread-content", "(sheet)",
            f"defined name '{_dn}' points at an unknown "
            f"function, undefined name or external "
            f"workbook: {_dt}")
    if len(_rot_names) > 20:
        add("warning", "unread-content", "(sheet)",
            f"and {len(_rot_names) - 20} more defined names "
            "point at unknown functions, undefined names or "
            "external workbooks (not listed individually)")
    ordered = sorted(sheet.cells.values(), key=lambda c: (c.row, c.col))
    by_col: dict[int, list[Cell]] = {}
    by_row: dict[int, list[Cell]] = {}
    for cell in ordered:
        by_col.setdefault(cell.col, []).append(cell)
        by_row.setdefault(cell.row, []).append(cell)
    if sheet.table_specs:
        _check_table_specs(sheet, add, ordered, by_col, by_row)

    header_text = {}
    for row in range(1, 6):
        for c in by_row.get(row, ()):
            if isinstance(c.value, str) and \
                    parse_number(c.value, sheet.decimal_comma) is None:
                header_text.setdefault(
                    c.col, normalize_label(c.value).casefold())
    id_cols = {c.col for row in range(1, 6)
               for c in by_row.get(row, ())
               if isinstance(c.value, str)
               and _ID_HEADER.search(
                   normalize_label(c.value).casefold())}
    hidden_numeric = [c for c in ordered
                      if (c.row in sheet.hidden_rows
                          or c.col in sheet.hidden_cols)
                      and (c.number is not None or c.formula)]
    hidden_any = [c for c in ordered
                  if (c.row in sheet.hidden_rows
                      or c.col in sheet.hidden_cols)
                  and c.value is not None]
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
    _agg_formula_by_col = {}
    for _c in ordered:
        if _c.formula and re.match(
                r"\s*\+?\(?\s*(?:_xlfn\.)?"
                r"(?:SUBTOTAL|AGGREGATE|SUM|SUMPRODUCT|"
                r"SUMIF|SUMIFS|PRODUCT)\s*\(",
                _c.formula, re.IGNORECASE):
            _agg_formula_by_col.setdefault(
                _c.col, []).append(_c)
    _header_like = _header_like_rows(by_row, sheet.decimal_comma)
    total_label_rows = {
        row for row, cells in by_row.items()
        if row not in _header_like
        and any(is_total_label(c.value) for c in cells
               if isinstance(c.value, str))}
    # Indexes computed once, not per formula: recomputing
    # header-total columns / scanning whole columns for every
    # formula cell is O(formulas x cells) (5000-formula chain
    # 11s, wide sheets worse). Windows below bisect into the
    # sorted by_col/by_row lists instead of filtering them.
    _sorted_total_label_rows = sorted(total_label_rows)
    _col_rows = {col: [c.row for c in cells]
                 for col, cells in by_col.items()}
    _row_cols = {row: [c.col for c in cells]
                 for row, cells in by_row.items()}
    _header_total_cols = {
        c.col for row in range(1, 6)
        for c in by_row.get(row, ())
        if isinstance(c.value, str)
        and is_total_label(c.value)
        and not is_stat_label(c.value)}
    _total_label_col_rows = {}
    for _c in ordered:
        if isinstance(_c.value, str) and \
                is_total_label(_c.value) and \
                not is_stat_label(_c.value):
            _total_label_col_rows.setdefault(
                _c.col, []).append(_c.row)
    _numeric_rows_by_col = {
        col: [c.row for c in cells
              if c.number is not None
              and c.row not in total_label_rows]
        for col, cells in by_col.items()}
    _numeric_cols_by_row = {
        row: [c.col for c in cells
              if c.number is not None
              and c.col not in _header_total_cols]
        for row, cells in by_row.items()}
    _agg_rows_by_col = {
        col: [c.row for c in cells]
        for col, cells in _agg_formula_by_col.items()}
    _hidden_by_col = {}
    for _c in hidden_numeric:
        _hidden_by_col.setdefault(_c.col, []).append(_c)
    _hidden_any_by_col = {}
    for _c in hidden_any:
        _hidden_any_by_col.setdefault(_c.col, []).append(_c)

    def _col_window(col, lo, hi):
        cells = by_col.get(col, ())
        rows = _col_rows.get(col, ())
        return cells[bisect.bisect_left(rows, lo):
                     bisect.bisect_right(rows, hi)]

    def _row_window(row, lo, hi):
        cells = by_row.get(row, ())
        cols = _row_cols.get(row, ())
        return cells[bisect.bisect_left(cols, lo):
                     bisect.bisect_right(cols, hi)]
    # Missing-value markers inside an otherwise numeric column
    # are silently excluded from every total over that column.
    markers = {"-", "—", "–", "n/a", "na", "null", "tbd", "pending",
               "unknown", "missing", "缺值", "無資料", "无数据",
               "待補", "待补", "待定", "待確認", "待确认"}
    def _is_marker(text: str) -> bool:
        # Full-width spellings (Ｎ／Ａ, ＴＢＤ, －) and trailing
        # sentence punctuation (N/A., TBD。, 待補。) are the same
        # marker; NFKC folds width, then strip the tail dot.
        norm = unicodedata.normalize("NFKC", text).strip().casefold()
        norm = norm.rstrip(".。．·… ").strip()
        return norm in markers \
            or norm.replace(".", "") in markers \
            or norm.replace(" ", "") in markers
    for col, cells in by_col.items():
        if col in id_cols:
            continue  # "-" in an ID column is not missing data
        numeric = [c for c in cells if c.number is not None
                   and (not c.is_text or sheet.all_text)]
        if len(numeric) < 2:
            continue
        for c in cells:
            if isinstance(c.value, str) and not c.formula \
                    and _is_marker(c.value) \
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
        if cell.hidden_format and cell.value is not None \
                and str(cell.value) != "":
            add("warning", "hidden-by-format", cell.ref,
                "cell holds a value but its formatting (;;; / [White] / "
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
                if cell.col not in id_cols and (
                        not sheet.all_text
                        or (re.match(r"^-?0\d", v)
                            and not formatted_money)):
                    add("warning", "number-as-text", cell.ref,
                        f"'{v}' looks like a number but may be stored as "
                        "text; SUM over it can silently skip it")

        if sheet.all_text and isinstance(cell.value, str) \
                and not cell.formula:
            text = cell.value
            # +5 alone is just a number on open; +2+2 / +A1 /
            # +cmd are formulas (third pattern below).
            if re.match(r"^[\s\x0b\x0c]*[=|]", text) or \
                    re.match(
                        r"^[\s\x0b\x0c]*@(?:[A-Za-z]"
                        r"[A-Za-z0-9_.]*\s*\(|\$?[A-Za-z]{1,3}"
                        r"\$?\d+\b|[+\-]|(?:cmd|dde)\b|"
                        r"[A-Za-z][A-Za-z0-9_.]*\s*\|)",
                        text, re.IGNORECASE) or re.match(
                    r"^[+-](?:\d+\s*[-+*/^&]|[A-Za-z])",
                    text.strip()):
                add("warning", "formula-injection", cell.ref,
                    "cell text starts with a character a "
                    "spreadsheet may execute as a formula when "
                    f"this CSV is opened: {text.strip()[:60]!r}")
        if not cell.formula:
            if (cell.is_array or cell.is_data_table) and \
                    cell.value is not None:
                add("warning", "unresolved-reference", cell.ref,
                    "array/data-table result cell has no "
                    "formula of its own; its stored value "
                    "was not verified")
            continue
        formula = cell.formula
        if len(formula) > 1000:
            _check_deadline()
        # Excel allows 64 nested function levels; deeper
        # nesting is disclosed unresolved up front, before
        # the O(n^2) aggregate/magic scans burn the budget
        # on a dozen 1300-deep SUM(SUM(...)) cells.
        _depth = _peak = 0
        _in_str = False
        _i = 0
        while _i < len(formula):
            _ch = formula[_i]
            if _in_str:
                if _ch == '"':
                    if formula[_i:_i + 2] == '""':
                        _i += 1
                    else:
                        _in_str = False
            elif _ch == '"':
                _in_str = True
            elif _ch == "(":
                _depth += 1
                _peak = max(_peak, _depth)
                if _peak > 64:
                    break
            elif _ch == ")":
                _depth = max(0, _depth - 1)
            _i += 1
        if _peak > 64:
            if "#REF!" in formula.upper():
                add("error", "broken-reference", cell.ref,
                    "formula references a deleted cell/range "
                    "(nested over 64 levels, not fully checked)")
            add("warning", "unresolved-reference", cell.ref,
                "formula is nested over Excel's 64-level "
                "limit; it was not re-evaluated, so its "
                "stored value was not verified")
            continue
        if len(formula) > MAX_FORMULA_CHARS:
            if "#REF!" in formula.upper():
                add("error", "broken-reference", cell.ref,
                    "formula references a deleted cell/range "
                    "(overlong formula, not fully checked)")
            if sheet.all_text and re.search(
                    r"^\s*@?\s*(?:cmd|dde)\b|\b(?:HYPERLINK|CALL|"
                    r"IMPORTXML|IMPORTDATA|WEBSERVICE|COPILOT|TRANSLATE|DETECTLANGUAGE|STOCKHISTORY|REGISTER.ID|RTD|EXEC|GOOGLEFINANCE)\s*\(",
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
                r"^\s*@?\s*(?:cmd|dde)\b|\|.*!|"
                r"\b(?:HYPERLINK|CALL|IMPORTXML|IMPORTDATA|"
                r"IMPORTFEED|IMPORTHTML|IMPORTRANGE|IMAGE|REGISTER.ID|RTD|EXEC|GOOGLEFINANCE)\s*\(|"
                r"\b(?:WEBSERVICE|COPILOT|TRANSLATE|DETECTLANGUAGE|STOCKHISTORY)\s*\(",
                formula, re.IGNORECASE):
            add("warning", "formula-injection", cell.ref,
                "CSV formula reaches outside the sheet (DDE / "
                f"hyperlink / web service): ={formula[:80]}")
        scrubbed = _blank_iferror(_scrub_strings(
            _normalize_double_qualified(formula)))
        if sheet.all_text and re.search(
                r"\(\s*\(\s*\$?[A-Za-z]{1,3}\$?\d+"
                r"(?::\$?[A-Za-z]{1,3}\$?\d+)?\s*,|"
                r"(?<![A-Za-z0-9_.])\(\s*\$?[A-Za-z]{1,3}"
                r"\$?\d+(?::\$?[A-Za-z]{1,3}\$?\d+)?"
                r"\s*,\s*\$?[A-Za-z]{1,3}\$?\d+|"
                r"\$?[A-Za-z]{1,3}\$?\d+"
                r"(?::\$?[A-Za-z]{1,3}\$?\d+)?\s+"
                r"\$?[A-Za-z]{1,3}\$?\d+|"
                r"(?:^|[(,])\s*@\$?[A-Za-z]{1,3}\$?\d+",
                _scrub_strings(formula)):
            # Union (B2,B2), intersection B2:B3 C2:C3 and
            # implicit intersection @B2:B3 have no cached
            # value in CSV: disclose, never silent-clean.
            add("warning", "unresolved-reference", cell.ref,
                "CSV formula uses union/intersection/@ "
                "operators that were not re-evaluated; "
                f"its value was not verified: ={formula[:80]}")
        if sum(scrubbed.count(_op) for _op in "+-*/^&") > 900:
            # A1+A1+... x1000: evaluation/double-count walks
            # hit recursion limits; disclose this cell instead
            # of crashing (exit 2) or passing it silently.
            add("warning", "unresolved-reference", cell.ref,
                "formula has over 900 operators; it was not "
                "fully re-evaluated, so its value was not "
                "verified")
        for _ref in _REF_TOKEN.finditer(scrubbed):
            _b = _ref_bounds(_ref)
            if _b and not (1 <= _b[0] and _b[1] <= 1048576
                           and 1 <= _b[2] and _b[3] <= 16384):
                add("error", "broken-reference", cell.ref,
                    f"formula references {_ref.group(0)}, "
                    f"outside the Excel grid: ={formula}")
                break
        # 3D references Jan:Mar!B2 / 'Jan:Mar'!B2: both
        # endpoints must exist; a valid 3D span is not
        # re-evaluated (unresolved), a missing endpoint is
        # a broken reference, not a single-sheet lookup.
        for _3d in re.finditer(
                r"(?:'((?:[^']|'')+):((?:[^']|'')+)'|"
                r"([A-Za-z_][A-Za-z0-9_.]*):"
                r"([A-Za-z_][A-Za-z0-9_.]*))!",
                scrubbed):
            if _3d.start() > 0 and scrubbed[_3d.start() - 1] == "]":
                continue  # [1]Jan:Dec!A1 is an external 3D span
            if "[" in (_3d.group(0)) or "\\" in _3d.group(0):
                continue  # external path qualifier, not 3D
            _a = (_3d.group(1) or _3d.group(3)).replace("''", "'")
            _b = (_3d.group(2) or _3d.group(4)).replace("''", "'")
            if sheet.workbook_sheets and (
                    _a.casefold() not in sheet.workbook_sheets
                    or _b.casefold()
                    not in sheet.workbook_sheets):
                add("error", "broken-reference", cell.ref,
                    f"formula 3D reference {_a}:{_b} includes "
                    f"a sheet that is not in this workbook: "
                    f"={formula}")
            else:
                add("warning", "unresolved-reference", cell.ref,
                    f"formula uses a 3D reference {_a}:{_b}, "
                    "which is not re-evaluated, so its stored "
                    "value was not verified")
        if "#REF!" in scrubbed.upper():
            add("error", "broken-reference", cell.ref,
                f"formula references a deleted cell/range: ={formula}")
        for token in ERROR_TOKENS:
            if cell.is_error and isinstance(cell.value, str) \
                    and cell.value.strip().upper() == token:
                continue  # cache already reports this error
            if token != "#REF!" and token in \
                    _fault_scan(scrubbed).upper():
                add("error", "formula-error", cell.ref,
                    f"formula contains error value {token}: ={formula}")
                break
        # A defined name can itself be broken/external/circular:
        # =Broken where Broken = #REF! is a broken reference even
        # though the formula text looks innocent.
        used_names = {t.casefold() for t in re.findall(
            r"[A-Za-z_\u4e00-\u9fff][A-Za-z0-9_.\u4e00-\u9fff]*",
            _blank_entity_fields(
                scrubbed, sheet.defined_names))} \
            - _bound_names(formula)
        # Names read only for coordinates (=ROW(MyRange))
        # cannot make the cell circular through their bounds.
        try:
            _value_names = {
                n[1].casefold()
                for n in _value_ref_nodes(
                    _parse_formula(formula))
                if n[0] == "name"}
        except _Unknown:
            _value_names = None  # unparseable: conservative
        for name in sorted(used_names & sheet.defined_names.keys()):
            target = sheet.defined_names[name]
            # General name graph: A=B+1, B=C+1, C=A+1 and
            # LoopA=SUM(LoopB) are cycles too, not only bare
            # name-to-name chains. Sheet-qualified Data!LoopB
            # still names LoopB.
            def _name_refs(text, _src=None):
                # Value dependencies only: a name target of
                # ROW(OtherName) is not a value cycle.
                try:
                    refs = {
                        n[1].casefold()
                        for n in _value_ref_nodes(_parse_formula(
                            str(text).lstrip("=")))
                        if n[0] == "name"}
                    refs &= sheet.defined_names.keys()
                except _Unknown:
                    refs = None
                if refs is not None:
                    if re.search(r"\b(?:_xlfn\.)?LAMBDA\s*\(",
                                 text, re.IGNORECASE):
                        refs = {r for r in refs if not re.search(
                            r"\b(?:_xlfn\.)?LAMBDA\s*\(",
                            sheet.defined_names.get(r, ""),
                            re.IGNORECASE)}
                    return refs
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
                refs &= sheet.defined_names.keys()
                if re.search(r"\b(?:_xlfn\.)?LAMBDA\s*\(",
                             text, re.IGNORECASE):
                    # Recursive/mutual LAMBDA calls are legal
                    # when the callee is itself a LAMBDA.
                    refs = {r for r in refs if not re.search(
                        r"\b(?:_xlfn\.)?LAMBDA\s*\(",
                        sheet.defined_names.get(r, ""),
                        re.IGNORECASE)}
                return refs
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
                        r"RANDARRAY|CELL|INFO|INDIRECT|OFFSET)\s*\(",
                        link, re.IGNORECASE):
                    add("warning", "volatile-function", cell.ref,
                        f"formula uses defined name '{name}' "
                        f"which hides a volatile/indirect "
                        f"function: {link}")
                if re.search(
                        r"\b(?:WEBSERVICE|IMAGE|RTD|CALL|FIELDVALUE|COPILOT|"
                        r"TRANSLATE|DETECTLANGUAGE|STOCKHISTORY|"
                        r"REGISTER\.ID|EVALUATE|IMPORTXML|"
                        r"IMPORTDATA|IMPORTRANGE|FILTERXML|ENCODEURL|"
                        r"CUBEVALUE|CUBEMEMBER|CUBEMEMBERPROPERTY|"
                        r"CUBERANKEDMEMBER|CUBEKPIMEMBER|CUBESET|"
                        r"CUBESETCOUNT)\s*\(|"
                        r"[A-Za-z][A-Za-z0-9_.]*\|[^!]*!",
                        link, re.IGNORECASE) or \
                        _entity_field_spans(
                            _scrub_strings(link),
                            sheet.defined_names):
                    add("warning", "external-link", cell.ref,
                        f"formula uses defined name '{name}' "
                        f"which hides an external call: {link}")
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
                    if qm.start() > 0 and _scrub_strings(
                            link)[qm.start() - 1] in "]#":
                        continue  # [1]Sheet1!A1 is external
                    qname = (qm.group(1) or qm.group(2)).replace(
                        "''", "'")
                    if "[" in qname or ":" in qname:
                        continue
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
                    r"(?<![\w\]])\[[^\]]+\]\s*'?(?:[^'!]*!|"
                    r"[A-Za-z_\u4e00-\u9fff])",
                    _blank_optional_params(link),
                    re.IGNORECASE) for link in chain):
                add("warning", "external-link", cell.ref,
                    f"formula uses defined name '{name}' which "
                    f"reads another workbook: {target}")
            else:
                bounds = _arg_bounds(target, sheet)
                if bounds and bounds[0] <= cell.row <= bounds[1] \
                        and bounds[2] <= cell.col <= bounds[3] \
                        and (_value_names is None
                             or name in _value_names):
                    add("error", "circular-reference", cell.ref,
                        f"formula uses defined name '{name}' which "
                        f"includes its own cell: {target}")
        # /(0) and /0 divide by zero; /(0+B1) does not -- the
        # parenthesised form must close right after the zero.
        # Not division: the error literal #DIV/0! itself, a
        # structured-ref column name (Table1[Rate/0]), a
        # guarded ISERROR/ISERR/IFNA argument, or the dead
        # branch of IF(TRUE,...,1/0) / IF(FALSE,1/0,...).
        _div_scan = scrubbed
        _div_scan = _ERROR_TOKEN_RE.sub(" ", _div_scan)
        _div_scan = _blank_structured(_div_scan, sheet.tables)[0]
        for _gm in list(re.finditer(
                r"\b(?:ISERROR|ISERR|IFERROR|ISNA|ISNUMBER|"
                r"ISTEXT|ISBLANK|ISLOGICAL|ISREF|ISNONTEXT|ISFORMULA|"
                r"ERROR\.TYPE|TYPE)\s*\(",
                _div_scan, re.IGNORECASE)):
            _depth, _end = 0, None
            for _i in range(_gm.end() - 1, len(_div_scan)):
                if _div_scan[_i] == "(":
                    _depth += 1
                elif _div_scan[_i] == ")":
                    _depth -= 1
                    if _depth == 0:
                        _end = _i
                        break
            if _end is not None:
                _div_scan = _div_scan[:_gm.start()] + " " * (
                    _end - _gm.start() + 1) + _div_scan[_end + 1:]
        # Lazy branches: IF/CHOOSE/IFS/SWITCH evaluate only
        # the selected branch, and IFNA's fallback only on
        # #N/A, so a dead branch cannot divide by zero.
        # The selector is evaluated (CHOOSE(1.9,...) truncates
        # to 1, CHOOSE(1+0,...), SWITCH("a",...) and
        # SWITCH(1.0,1,...) all select); when it cannot be
        # evaluated nothing is blanked. Selector/case/
        # condition arguments always evaluate and are never
        # blanked. Latent rot in a dead branch (undefined
        # name, #REF!, external link, volatile) is still
        # reported by the scans below -- only the runtime
        # division error is suppressed.
        def _lazy_value(arg, coerce=True):
            if not arg.strip():
                return None, False
            value, err = _eval_formula(
                arg, sheet, ordered, by_col, by_row,
                row=cell.row, col=cell.col)
            # String selectors coerce as Excel does:
            # IF("TRUE",...), CHOOSE("1",...), IFS("FALSE",...)
            # select a branch; IF("x",...) is a known error
            # and evaluates neither branch.
            if coerce and isinstance(value, str):
                text = value.strip()
                if text.upper() in ("TRUE", "FALSE"):
                    return (1.0 if text.upper() == "TRUE"
                            else 0.0), False
                parsed = parse_number(
                    text, sheet.decimal_comma)
                if parsed is not None:
                    return parsed, False
                return None, True
            return value, err

        for _gm in list(re.finditer(
                r"\b(IF|IFNA|CHOOSE|IFS|SWITCH|LET|COUNT|COUNTA)\s*\(",
                _div_scan, re.IGNORECASE)):
            _depth, _end = 0, None
            for _i in range(_gm.end() - 1, len(_div_scan)):
                if _div_scan[_i] == "(":
                    _depth += 1
                elif _div_scan[_i] == ")":
                    _depth -= 1
                    if _depth == 0:
                        _end = _i
                        break
            if _end is None:
                continue
            _args = _split_args(_div_scan[_gm.end():_end])
            _orig = _split_args(formula[_gm.end():_end])
            if len(_orig) != len(_args):
                _orig = _args
            _fn = _gm.group(1).upper()
            _dead = set()
            if _fn in ("COUNT", "COUNTA"):
                _dead = set(range(len(_args)))
            if _fn == "LET" and len(_args) >= 3:
                _bind = {}
                for _j in range(0, len(_args) - 1, 2):
                    _bind[_args[_j].strip().casefold()] = _j + 1
                _needed = {
                    w.casefold() for w in re.findall(
                        r"[A-Za-z_][A-Za-z0-9_.]*", _args[-1])}
                _changed = True
                while _changed:
                    _changed = False
                    for _name, _idx in _bind.items():
                        if _name in _needed:
                            for _w in re.findall(
                                    r"[A-Za-z_][A-Za-z0-9_.]*",
                                    _args[_idx]):
                                if _w.casefold() not in _needed:
                                    _needed.add(_w.casefold())
                                    _changed = True
                _dead = {_idx for _name, _idx in _bind.items()
                         if _name not in _needed}
            if _fn == "IF" and len(_args) >= 2:
                _cond, _err = _lazy_value(_orig[0])
                if _err:
                    _dead = {1, 2}
                elif isinstance(_cond, (int, float)):
                    _dead = {2} if _cond else {1}
            elif _fn == "IFNA" and len(_args) >= 2:
                _first, _err = _lazy_value(_orig[0])
                if not _err and _first is not None:
                    _dead = {1}
            elif _fn == "CHOOSE" and len(_args) >= 2:
                _sel, _err = _lazy_value(_orig[0])
                if not _err and isinstance(
                        _sel, (int, float)):
                    _idx = int(_sel)  # Excel truncates
                    _dead = set(range(1, len(_args))) - {_idx}
            elif _fn == "IFS" and len(_args) >= 2:
                for _j in range(0, len(_args) - 1, 2):
                    _cond, _err = _lazy_value(_orig[_j])
                    if _err:
                        _dead |= set(range(_j + 1, len(_args)))
                        break
                    if not isinstance(_cond, (int, float)):
                        break
                    if _cond:
                        _dead |= set(range(
                            _j + 2, len(_args)))
                        break
                    _dead.add(_j + 1)
            elif _fn == "SWITCH" and len(_args) >= 3:
                _probe, _err = _lazy_value(_orig[0], coerce=False)
                if not _err and _probe is not None:
                    _pairs = _args[1:]
                    _default = len(_args) - 1 \
                        if len(_pairs) % 2 else None
                    _matched = None
                    for _j in range(1, len(_args) - 1, 2):
                        if _default is not None \
                                and _j >= _default:
                            break
                        _case, _cerr = _lazy_value(_orig[_j], coerce=False)
                        if _cerr or _case is None:
                            _matched = -1
                            break
                        if isinstance(_probe, str) and \
                                isinstance(_case, str):
                            _eq = _probe.casefold() == \
                                _case.casefold()
                        elif isinstance(_probe, (int, float)) \
                                and isinstance(
                                    _case, (int, float)):
                            _eq = _close(float(_probe),
                                         float(_case))
                        else:
                            _eq = False
                        if _eq:
                            _matched = _j
                            break
                    if _matched is not None and _matched >= 0:
                        _dead = set(range(
                            2, len(_args), 2)) - {_matched + 1}
                        if _default is not None:
                            _dead.add(_default)
                        # Case expressions after the match
                        # never evaluate either.
                        _dead |= set(range(
                            _matched + 2, len(_args)))
                        _dead.discard(_matched + 1)
                    elif _matched is None:
                        _dead = set(range(2, len(_args), 2))
                        if _default is not None:
                            _dead.discard(_default)
            if not _dead:
                continue
            _cursor = _gm.end()
            for _j, _arg in enumerate(_args):
                _pos = _div_scan.find(_arg, _cursor, _end) \
                    if _arg else -1
                if _pos < 0:
                    continue
                _cursor = _pos + len(_arg)
                if _j in _dead:
                    _div_scan = _div_scan[:_pos] + " " * len(
                        _arg) + _div_scan[_pos + len(_arg):]
        if re.search(r"/\s*(?:\(\s*[+-]?0+(?:\.0*)?"
                     r"(?:[eE][+-]?\d+)?%?\s*\)"
                     r"|[+-]?0+(?:\.0*)?(?:[eE][+-]?\d+)?%?"
                     r"(?![\d.]))", _div_scan):
            add("error", "division-by-zero", cell.ref,
                f"formula divides by literal zero: ={formula}")
        if re.search(r"(?<![\w\]])\[[^\]]+\]\s*'?"
                     r"(?:[^'!]*!|[A-Za-z_\u4e00-\u9fff]"
                     r"[A-Za-z0-9_.\u4e00-\u9fff]*(?:\[|(?![\w])))",
                     _blank_optional_params(scrubbed),
                     re.IGNORECASE):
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
        if re.search(r"\b(?:WEBSERVICE|IMAGE|RTD|CALL|FIELDVALUE|COPILOT|"
                     r"TRANSLATE|DETECTLANGUAGE|STOCKHISTORY|"
                     r"REGISTER\.ID|EVALUATE|IMPORTXML|IMPORTDATA|"
                     r"FILTERXML|ENCODEURL|CUBEVALUE|CUBEMEMBER|"
                     r"CUBEMEMBERPROPERTY|CUBERANKEDMEMBER|"
                     r"CUBEKPIMEMBER|CUBESET|CUBESETCOUNT|"
                     r"IMPORTRANGE)\s*\(", scrubbed, re.IGNORECASE) \
                or re.search(r"[A-Za-z][A-Za-z0-9_.]*\|[^!]*!",
                             scrubbed) \
                or re.search(r'\bHYPERLINK\s*\(\s*"(?:[a-z][a-z0-9+.-]*:|\\\\|//)',
                             formula, re.IGNORECASE) \
                or re.search(
                    r'\bHYPERLINK\s*\(\s*"[^"#]*'
                    r'(?:\.(?:xlsx|xlsm|xlsb|xls|csv)\b|/|\\)',
                    formula, re.IGNORECASE) \
                or (re.search(r"\bHYPERLINK\s*\(", scrubbed,
                              re.IGNORECASE)
                    and not re.search(
                        r'\bHYPERLINK\s*\(\s*"(?:#|[^"]*!)',
                        formula, re.IGNORECASE)):
            if re.search(r"\bCOPILOT\s*\(", scrubbed,
                         re.IGNORECASE):
                add("warning", "external-link", cell.ref,
                    "formula calls COPILOT, an external AI "
                    "service this checker cannot "
                    "re-evaluate (only the cached value "
                    f"remains): ={formula}")
            else:
                add("warning", "external-link", cell.ref,
                    "formula reaches outside the workbook: "
                    f"={formula}")
        for _gb_err in _groupby_pivotby_errors(scrubbed) \
                + _trimrange_errors(scrubbed) \
                + _copilot_errors(scrubbed) \
                + _percentof_errors(scrubbed) \
                + _lambda_errors(scrubbed):
            add("error", "formula-error", cell.ref,
                f"invalid {_gb_err}: ={formula}")
        if re.search(
                r"(?:\$?[A-Za-z]{1,3}\$?\d+|\$?[A-Za-z]{1,3}"
                r"|\$?\d+)\s*\.(?:\:\.|\:)|"
                r"(?:\$?[A-Za-z]{1,3}\$?\d+|\$?[A-Za-z]{1,3}"
                r"|\$?\d+)\s*\:\.",
                scrubbed):
            add("warning", "unresolved-reference", cell.ref,
                "formula uses a trim reference (.: / :. / "
                ".:.), which this checker does not "
                "re-evaluate, so its stored value was not "
                f"verified: ={formula}")
        _entity_fields = _entity_field_spans(
            scrubbed,
            set(sheet.defined_names) | _bound_names(formula))
        if _entity_fields:
            add("warning", "unresolved-reference", cell.ref,
                "formula uses entity field access ("
                + ", ".join("." + f for _a, _b, f
                            in _entity_fields[:4])
                + "), which this checker does not "
                "re-evaluate, so its stored value was not "
                f"verified: ={formula}")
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
            "", scrubbed, flags=re.IGNORECASE) \
            if "!" in scrubbed else scrubbed
        # References qualified with another sheet's name point
        # elsewhere even when the coordinates match this cell:
        # ='Other 2024'!A2 in A2 is not circular.
        if "!" in own:
            own = re.sub(
                r"(?:'(?:[^']|'')+'|[^\s!]+)!"
                r"\$?[A-Z]{1,3}\$?\d+(?::\$?[A-Z]{1,3}\$?\d+)?",
                " ", own, flags=re.IGNORECASE)
        try:
            _vrefs = _value_ref_nodes(_parse_formula(formula))
        except _Unknown:
            _vrefs = None
        if _vrefs is None:
            circular = any(
                r_lo <= cell.row <= r_hi
                and c_lo <= cell.col <= c_hi
                for r_lo, r_hi, c_lo, c_hi in
                (_ref_bounds(m)
                 for m in _REF_TOKEN.finditer(own)))
        else:
            circular = False
            for _node in _vrefs:
                if _node[0] == "ref":
                    _qual = _node[2]
                    if _qual:
                        _qname = (_qual[1:-1].replace("''", "'")
                                  if _qual.startswith("'")
                                  else _qual)
                        if _qname.casefold() != \
                                sheet.name.casefold():
                            continue
                    _b = _arg_bounds(_node[1], sheet)
                elif _node[0] == "table":
                    _found = _arg_bounds_ex(
                        _node[1], sheet, row=cell.row,
                        col=cell.col)
                    _b = _found[0] if _found and (
                        not _found[1]
                        or _found[1].casefold()
                        == sheet.name.casefold()) else None
                else:
                    continue  # names: bounds check above
                if _b and _b[0] <= cell.row <= _b[1] \
                        and _b[2] <= cell.col <= _b[3]:
                    circular = True
                    break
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
                if fn.upper().removeprefix(
                        "_XLFN.").removeprefix("_XLWS.")
                    not in _REEVALUATED_FUNCTIONS})
            bare_name = re.fullmatch(
                r"[A-Za-z_][A-Za-z0-9_.]*", formula.strip())
            if unknown_only or "{" in formula or "#" in \
                    _ERROR_TOKEN_RE.sub("", scrubbed) or (
                    bare_name and not re.fullmatch(
                        r"\$?[A-Za-z]{1,3}\$?\d+",
                        bare_name.group(0))
                    and bare_name.group(0).casefold()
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
                    formula, sheet, ordered, by_col, by_row,
                    row=cell.row, col=cell.col)
                if known_error and "#REF!" not in scrubbed:
                    add("error", "formula-error", cell.ref,
                        f"={formula} evaluates to an error"
                        + (f" but the stored value is "
                           f"{cell.value!r}"
                           if cell.value is not None else
                           " and has no stored value"))
                elif expected is not None:
                    if cell.value is not None and isinstance(
                            expected, str):
                        if str(cell.value) != expected:
                            add("error", "stale-or-wrong-total",
                                cell.ref,
                                f"={formula} should be "
                                f"{expected!r} but the stored "
                                f"value is {cell.value!r}")
                    elif cell.value is not None:
                        cached = (1.0 if cell.value else 0.0) \
                            if isinstance(cell.value, bool) \
                            else parse_number(
                                cell.value, sheet.decimal_comma)
                        if isinstance(expected, bool) != \
                                isinstance(cell.value, bool) \
                                or cached is None or not _close(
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
                    # CSV formula with no cache that could
                    # not be re-evaluated: disclose, never
                    # silent-clean (README contract). A cell
                    # already carrying an error (broken ref,
                    # division) is not also "unverified".
                    if cell.ref not in _error_cells:
                        add("warning", "unresolved-reference",
                            cell.ref,
                            "CSV formula could not be "
                            "re-evaluated, so its value was "
                            "not verified")
                elif cell.ref in _error_cells:
                    pass  # already reported as an error above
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
        # [Book.xlsx]SalesTotal is one external cause, not
        # two undefined names (Book.xlsx, SalesTotal).
        _scan = re.sub(
            r"(?<![\w\]])'?\[[^\]]+\]\s*'?"
            r"(?:[^'!]*!)?[A-Za-z_\u4e00-\u9fff]"
            r"[A-Za-z0-9_.\u4e00-\u9fff]*(?:\[[^\]]*\])?",
            " ", _scan)
        _scan = _ERROR_TOKEN_RE.sub(" ", _scan)
        _scan = _blank_eta_names(_blank_entity_fields(
            _scan,
            set(sheet.defined_names) | _bound_names(formula)))
        # Sheet-qualified defined name (Data!LocalRate): the
        # name is local to that sheet, not undefined here.
        def _qualified_name(_m):
            _sheet = (_m.group(1) or _m.group(2)).replace(
                "''", "'").casefold()
            _name = _m.group(3).casefold()
            if _name in sheet.qualified_names.get(_sheet, ()) \
                    or _name in sheet.defined_names:
                return " "
            return _m.group(0)
        _scan = re.sub(
            r"(?:'((?:[^']|'')+)'|"
            r"([A-Za-z_\u4e00-\u9fff]"
            r"[A-Za-z0-9_.\u4e00-\u9fff]*))!"
            r"([A-Za-z_\u4e00-\u9fff]"
            r"[A-Za-z0-9_.\u4e00-\u9fff]*)",
            _qualified_name, _scan)
        _scan = re.sub(
            r"(?:'(?:[^']|'')+'|[^\s!(),;+\-*/^&=<>%]+)!",
            "", _scan)
        _scan = _blank_structured(_scan, sheet.tables)[0]
        _scan = re.sub(
            r"(?:[^\W\d_]|_)[\w.]*\s*\(", "(", _scan)
        _scan = re.sub(r"\b\d+(?:\.\d*)?[eE][+-]?\d+\b|"
                       r"\B\.\d+[eE][+-]?\d+\b", " ", _scan)
        _scan = _REF_TOKEN.sub(" ", _scan)
        # LET(name,value,...,body) and LAMBDA(param,...,body)
        # bind their names; _xlpm.x is the stored spelling of
        # a lambda parameter. Parse the original scrubbed
        # formula (function names are already blanked in
        # _scan, which is why this never matched before).
        _bound = set()
        for _lm in re.finditer(
                r"\b(_xlfn\.)?(LET|LAMBDA)\s*\(", scrubbed,
                re.IGNORECASE):
            _depth, _end = 0, None
            for _i in range(_lm.end() - 1, len(scrubbed)):
                if scrubbed[_i] == "(":
                    _depth += 1
                elif scrubbed[_i] == ")":
                    _depth -= 1
                    if _depth == 0:
                        _end = _i
                        break
            if _end is None:
                continue
            _args = _split_args(scrubbed[_lm.end():_end])
            _names = []
            if _lm.group(2).upper() == "LET":
                _names = _args[0::2][:-1] if len(_args) >= 3 \
                    else []
            else:
                _names = _args[:-1]
            for _nm in _names:
                _nm = _nm.strip().strip("[]").removeprefix(
                    "_xlpm.").strip("[]")
                if re.fullmatch(r"(?:[^\W\d_]|_)[\w.]*",
                                _nm):
                    _bound.add(_nm.casefold())
                    _bound.add("_xlpm." + _nm.casefold())
        _undefined = sorted({
            t for t in re.findall(
                r"(?:[^\W\d_]|_)[\w.]*", _scan)
            if t.casefold() not in sheet.defined_names
            and t.casefold() not in _bound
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

        # Double count across SUM arguments: SUM(A1:A3)+A2
        # adds A2 twice even though no labelled total is
        # involved, and SUM(A1:A3)+SUM(A2:A4) overlaps.
        # Subtraction is an intentional exclusion, not a
        # double count, and stays clean.
        _agg_calls = list(_aggregate_calls(formula))
        _sum_calls = [
            (args_text, start_at, end_at)
            for fn, args_text, start_at, end_at
            in _agg_calls if fn == "SUM"]
        _sum_bounds = []
        for _args_text, _st, _en in _sum_calls:
            for _arg in _split_args(_args_text):
                _b = _arg_bounds(_arg, sheet, row=cell.row,
                                 col=cell.col)
                if _b:
                    _sum_bounds.append((_b, _st, _en, _arg))
        if _sum_bounds or "+" in scrubbed or any(
                _f in ("SUMPRODUCT", "SUBTOTAL", "SUMIF",
                       "SUMIFS", "PRODUCT", "AGGREGATE",
                       "AVERAGE", "COUNT", "COUNTA")
                for _f, _a, _s, _e in _agg_calls):
            _rest = list(scrubbed)
            for _fn2, _at, _st, _en in _agg_calls:
                for _i in range(_st, min(_en, len(_rest))):
                    _rest[_i] = " "
            _rest = "".join(_rest)
            _bare_bounds = []
            for _rm in _REF_TOKEN.finditer(_rest):
                _before = _rest[:_rm.start()].rstrip()
                _after = _rest[_rm.end():].lstrip()
                if not (_before.endswith("+")
                        or (not _before
                            or _before.endswith("("))
                        and _after.startswith("+")):
                    continue
                if _after[:1] in ("*", "/", "^", "%"):
                    continue
                _rb = _ref_bounds(_rm)
                if _rb[0] != _rb[1] or _rb[2] != _rb[3]:
                    continue
                _bare_bounds.append((_rb, _rm.start()))
                for (_r_lo, _r_hi, _c_lo, _c_hi), _st, _en, \
                        _arg in _sum_bounds:
                    if _r_lo <= _rb[0] <= _r_hi and \
                            _c_lo <= _rb[2] <= _c_hi:
                        add("warning",
                            "double-counted-subtotal",
                            cell.ref,
                            f"formula adds {_rm.group(0)} on "
                            f"top of SUM({_arg}), which "
                            "already includes it, counting "
                            "it twice")
                        break
            for _i in range(len(_sum_bounds)):
                for _j in range(_i + 1, len(_sum_bounds)):
                    _a, _a_st, _a_en, _a_arg = _sum_bounds[_i]
                    _b, _b_st, _b_en, _b_arg = _sum_bounds[_j]
                    if _a_st == _b_st:
                        continue  # one SUM, handled below
                    _between = scrubbed[_a_en:_b_st] \
                        if _a_en <= _b_st else ""
                    if "+" not in _between or \
                            "-" in _between:
                        continue
                    if _a[0] <= _b[1] and _b[0] <= _a[1] and \
                            _a[2] <= _b[3] and _b[2] <= _a[3]:
                        add("warning",
                            "double-counted-subtotal",
                            cell.ref,
                            f"SUM({_a_arg}) and SUM({_b_arg}) "
                            "overlap and are added together, "
                            "counting the overlap twice")
            # Labelled subtotal across additive terms:
            # SUM(B1:B2)+SUM(B3), SUM(B1:B2)+B3 and nested
            # SUM(SUM(B1:B2),B3) count B1:B2 twice even
            # though no single SUM range overlaps. A subtotal
            # above/left of its inputs counts too, but only
            # across terms -- SUM(B3:B5) with the total at
            # the top is a legitimate layout. Subtracted
            # terms are intentional exclusions.
            # Additive normalisation over the parsed formula:
            # parentheses vanish, nested SUMs flatten, and
            # SUM(B1:B2+B3) is the same addition as
            # SUM(B1:B2)+B3. Text scanning missed all three
            # shapes. Subtracted leaves are exclusions.
            _terms = []
            _xterms = []
            try:
                _ast = _parse_formula(formula)
            except _Unknown:
                _ast = None
            if _ast is not None:
                _leaf = [0]
                def _collect(node, sign, aggregate=False,
                             sumlike=True, crit_sig=None,
                             kind=None):
                    if not isinstance(node, tuple) or not node:
                        return
                    if node[0] == "bin" and node[1] in "+-":
                        _collect(node[2], sign, aggregate,
                                 sumlike, crit_sig, kind)
                        _collect(node[3], sign if node[1] == "+"
                                 else -sign, aggregate, sumlike,
                                 crit_sig, kind)
                    elif node[0] == "un":
                        _collect(node[2],
                                 -sign if node[1] == "-" else sign,
                                 aggregate, sumlike, crit_sig,
                                 kind)
                    elif node[0] == "call" and node[1] in (
                            "SUM", "MAX", "MIN", "ABS",
                            "AVERAGE", "COUNT", "COUNTA",
                            "SUMPRODUCT", "SUBTOTAL", "SUMIF",
                            "SUMIFS", "PRODUCT", "AGGREGATE"):
                        _args = node[2]
                        if node[1] in ("SUBTOTAL", "AGGREGATE"):
                            _code = _args[0][1] if _args and \
                                _args[0][0] == "num" else None
                            if _code not in (9, 109):
                                return
                            _args = _args[2:] if node[1] == \
                                "AGGREGATE" else _args[1:]
                        elif node[1] == "SUMPRODUCT" and \
                                len(_args) != 1:
                            return  # a product, not a sum
                        elif node[1] in ("SUMIF", "SUMIFS"):
                            _rng = (_args[2] if len(_args) > 2
                                    else _args[0]) \
                                if node[1] == "SUMIF" else \
                                (_args[0] if _args else None)
                            if _rng is not None and \
                                    _rng[0] == "ref":
                                _b = _arg_bounds(
                                    _rng[1], sheet)
                                if _b and _dc_criteria_excluded(
                                        formula, node[1], sheet,
                                        ordered,
                                        total_label_rows, _b):
                                    # Excluded alone, but the
                                    # selected subtotal still
                                    # double-counts against a
                                    # separate inputs term:
                                    # collect as non-sumlike.
                                    if _rng:
                                        _collect(
                                            _rng, sign,
                                            aggregate=True,
                                            sumlike=False)
                                    return
                            _args = [_rng] if _rng else []
                            _pairs = []
                            _raw = node[2]
                            if node[1] == "SUMIF" and \
                                    len(_raw) >= 2:
                                _pairs = [(_raw[0], _raw[1])]
                            elif node[1] == "SUMIFS":
                                _pairs = [
                                    (_raw[i], _raw[i + 1])
                                    for i in range(
                                        1, len(_raw) - 1, 2)]
                            crit_sig = tuple(
                                (_arg_bounds(r[1], sheet)
                                 if r[0] == "ref" else None,
                                 _node_literal(
                                     c, sheet, ordered))
                                for r, c in _pairs) or crit_sig
                        for _a in _args:
                            if _a[0] == "num":
                                continue
                            _collect(
                                _a, sign, aggregate=True,
                                sumlike=node[1] not in (
                                    "MAX", "MIN", "ABS"),
                                crit_sig=crit_sig,
                                kind=kind or node[1])
                    elif node[0] == "bin" and node[1] in "*/":
                        # SUM(B3)*1 is still adding B3.
                        for _side, _other in (
                                (node[2], node[3]),
                                (node[3], node[2])):
                            if _other[0] == "num" and \
                                    _other[1] == 1:
                                _collect(_side, sign, aggregate,
                                         sumlike, crit_sig, kind)
                                break
                    elif sign > 0 and node[0] in (
                            "ref", "name", "table"):
                        _text = node[1]
                        if node[0] == "ref" and node[2]:
                            _q = node[2][1:-1].replace(
                                "''", "'") if node[2].startswith(
                                "'") else node[2]
                            if _q.casefold() != \
                                    sheet.name.casefold():
                                return
                        _found = _arg_bounds_ex(
                            _text, sheet, row=cell.row,
                            col=cell.col)
                        if _found:
                            _b, _owner = _found
                            if _owner and _owner.casefold() \
                                    != sheet.name.casefold():
                                _xterms.append((_b, _owner, kind))
                                return
                            _leaf[0] += 1
                            _terms.append((
                                _b, _leaf[0],
                                aggregate or _b[0] != _b[1]
                                or _b[2] != _b[3], sumlike,
                                crit_sig, kind))
                try:
                    _collect(_ast, 1)
                except RecursionError:
                    _terms = []  # flat 1000-term formula: disclose
                    # via unresolved re-evaluation, never crash
            if _ast is None:
                for (_b, _st, _en, _arg) in _sum_bounds:
                    _pre = scrubbed[:_st].rstrip()
                    if _pre.endswith("-"):
                        continue
                    _terms.append((_b, _st))
                _terms.extend(_bare_bounds)
            def _term_ids(row, col):
                return {t[1] for t in _terms
                        if t[0][0] <= row <= t[0][1]
                        and t[0][2] <= col <= t[0][3]}

            def _sumlike_ids():
                return {t[1] for t in _terms
                        if len(t) < 4 or t[3]}
            def _ignores_nested(node):
                if not isinstance(node, tuple) or not node:
                    return False
                if node[0] == "un":
                    return _ignores_nested(node[2])
                if node[0] == "bin" and node[1] in "+*":
                    for side, other in ((node[2], node[3]),
                                        (node[3], node[2])):
                        if other[0] == "num" and (
                                (node[1] == "+"
                                 and other[1] == 0)
                                or (node[1] == "*"
                                    and other[1] == 1)):
                            return _ignores_nested(side)
                    return False
                if node[0] == "call" and node[1] == "SUM" \
                        and len(node[2]) == 1:
                    return _ignores_nested(node[2][0])
                if node[0] == "call" and node[1] == "SUBTOTAL":
                    return bool(node[2]
                                and node[2][0][0] == "num"
                                and node[2][0][1] in (9, 109))
                if node[0] == "call" and \
                        node[1] == "AGGREGATE":
                    return bool(
                        len(node[2]) >= 2
                        and node[2][0][0] == "num"
                        and node[2][0][1] == 9
                        and node[2][1][0] == "num"
                        and node[2][1][1] <= 3)
                return False
            try:
                _outer_ignores_subtotal = _ignores_nested(_ast)
            except RecursionError:
                _outer_ignores_subtotal = False
            # Table totals double-count, label or not:
            # SUM(data)+SUM(totals), SUBTOTAL(109,data,totals)
            # and SUM(#Data,#Totals) add the totals cell and
            # the data it already sums.  AVERAGE(#All) is not
            # a sum and stays clean; a SUBTOTAL outer call
            # skips a nested SUBTOTAL totals cell by design.
            def _table_double(bounds_list, specs, owner_sheet):
                for _tb, _tcols, _ttot, _thdr, _tspecs, _tn \
                        in specs:
                    if _ttot < 1:
                        continue
                    for _i, (_fn, _l, _c, _tf) in \
                            enumerate(_tspecs):
                        if _fn not in ("sum", "custom") \
                                and not _tf:
                            continue
                        _col = _tb[2] + _i
                        _tot_cell = owner_sheet.get(
                            _tb[1], _col) if owner_sheet else None
                        if _tot_cell is None or \
                                _tot_cell.number is None:
                            continue
                        _hits_tot = any(
                            b[0] <= _tb[1] <= b[1]
                            and b[2] <= _col <= b[3]
                            for b in bounds_list)
                        _hits_data = any(
                            b[0] <= _tb[1] - _ttot
                            and b[1] >= _tb[0] + _thdr
                            and b[2] <= _col <= b[3]
                            for b in bounds_list)
                        if _hits_tot and _hits_data:
                            return _tn, _tot_cell
                return None
            _sum_bounds_list = [
                t[0] for t in _terms
                if len(t) < 6 or t[5] in (
                    None, "SUM", "SUBTOTAL", "AGGREGATE",
                    "PRODUCT")]
            _td = _table_double(
                _sum_bounds_list, sheet.table_specs, sheet)
            if _td is None and _xterms:
                _by_owner = {}
                for _b, _owner, _kind in _xterms:
                    if _kind in (None, "SUM", "SUBTOTAL",
                                 "AGGREGATE", "PRODUCT"):
                        _by_owner.setdefault(
                            _owner.casefold(), []).append(_b)
                for _owner_key, _blist in _by_owner.items():
                    _osheet = sheet.all_sheets.get(_owner_key)
                    if _osheet is not None:
                        _td = _table_double(
                            _blist, _osheet.table_specs, _osheet)
                        if _td:
                            break
            if _td is not None and not (
                    _outer_ignores_subtotal
                    and _td[1].formula and re.match(
                        r"\s*\+?\(?\s*(?:_xlfn\.)?"
                        r"(?:SUBTOTAL|AGGREGATE)\s*\(",
                        _td[1].formula, re.IGNORECASE)):
                add("warning", "double-counted-subtotal",
                    cell.ref,
                    f"formula adds the table {_td[0]} totals "
                    f"cell {_td[1].ref} and the data it "
                    "already totals, counting them twice")
            _dc_labelled = None
            _sumlike = _sumlike_ids()
            # Only labelled totals inside a term's bounds can
            # double-count; enumerating every total row/column
            # per formula is O(formulas x totals).
            _dc_subs = {}
            for _t in _terms:
                _b = _t[0]
                _lo = bisect.bisect_left(
                    _sorted_total_label_rows, _b[0])
                _hi = bisect.bisect_right(
                    _sorted_total_label_rows, _b[1])
                for _row in _sorted_total_label_rows[_lo:_hi]:
                    for _sub in _row_window(
                            _row, _b[2], _b[3]):
                        _dc_subs[(_sub.row, _sub.col)] = _sub
            for _sub in sorted(_dc_subs.values(),
                               key=lambda c: (c.row, c.col)):
                _row = _sub.row
                if _sub.number is None or \
                        (_sub.row, _sub.col) == \
                        (cell.row, cell.col):
                    continue
                if _outer_ignores_subtotal and \
                        _sub.formula and re.match(
                            r"\s*\+?\(?\s*(?:_xlfn\.)?"
                            r"(?:SUBTOTAL|AGGREGATE)\s*\(",
                            _sub.formula, re.IGNORECASE):
                    continue  # Excel skips nested SUBTOTAL
                _sub_terms = _term_ids(_sub.row, _sub.col)
                if not _sub_terms:
                    continue
                # Below-cells are this subtotal's inputs
                # only when it sits at the top (nothing
                # above it to total); otherwise they are
                # the next segment (SUM(B3)+SUM(B4)).
                _num_rows = _numeric_rows_by_col.get(
                    _sub.col, ())
                _has_above = bool(_num_rows) and \
                    _num_rows[0] < _row
                _dc_others = {}
                for _t in _terms:
                    _b = _t[0]
                    if _b[2] <= _sub.col <= _b[3]:
                        for _o in _col_window(
                                _sub.col, _b[0], _b[1]):
                            _dc_others[_o.row] = _o
                for _o in sorted(_dc_others.values(),
                                 key=lambda c: c.row):
                    if _o.number is None or \
                            _o.row in total_label_rows or \
                            _o.row == _row:
                        continue
                    _o_terms = _term_ids(_o.row, _o.col)
                    if not _o_terms:
                        continue
                    if (_o.row < _row and (
                            _sub_terms & _sumlike
                            or _o_terms - _sub_terms)) or \
                            (not _has_above
                             and _o_terms - _sub_terms):
                        _dc_labelled = _sub
                        break
                if _dc_labelled:
                    break
            if _dc_labelled is None and _header_total_cols:
                # Horizontal: subtotal under a Total header,
                # inputs to its left (or right, across terms).
                _dc_subs = {}
                for _t in _terms:
                    _b = _t[0]
                    for _col in _header_total_cols:
                        if _b[2] <= _col <= _b[3]:
                            for _sub in _col_window(
                                    _col, _b[0], _b[1]):
                                _dc_subs[(_sub.row,
                                          _sub.col)] = _sub
                for _sub in sorted(_dc_subs.values(),
                                   key=lambda c: (c.col,
                                                  c.row)):
                    _col = _sub.col
                    if _sub.number is None or \
                            (_sub.row, _sub.col) == \
                            (cell.row, cell.col):
                        continue
                    _sub_terms = _term_ids(
                        _sub.row, _sub.col)
                    if not _sub_terms:
                        continue
                    _num_cols = _numeric_cols_by_row.get(
                        _sub.row, ())
                    _has_left = bool(_num_cols) and \
                        _num_cols[0] < _col
                    _dc_others = {}
                    for _t in _terms:
                        _b = _t[0]
                        if _b[0] <= _sub.row <= _b[1]:
                            for _o in _row_window(
                                    _sub.row, _b[2], _b[3]):
                                _dc_others[_o.col] = _o
                    for _o in sorted(_dc_others.values(),
                                     key=lambda c: c.col):
                        if _o.number is None or \
                                _o.col == _col or \
                                _o.col in _header_total_cols:
                            continue
                        _o_terms = _term_ids(
                            _o.row, _o.col)
                        if not _o_terms:
                            continue
                        if (_o.col < _col and (
                                _sub_terms & _sumlike
                                or _o_terms - _sub_terms)) or \
                                (not _has_left
                                 and _o_terms - _sub_terms):
                            _dc_labelled = _sub
                            break
                    if _dc_labelled:
                        break
            if _dc_labelled is None:
                for _i in range(len(_terms)):
                    for _j in range(_i + 1, len(_terms)):
                        _a, _b = _terms[_i][0], _terms[_j][0]
                        if _terms[_i][1] == _terms[_j][1]:
                            continue
                        if not (_terms[_i][2]
                                if len(_terms[_i]) > 2 else True) \
                                and not (_terms[_j][2]
                                         if len(_terms[_j]) > 2
                                         else True):
                            continue  # A1+A1 is doubling
                        if not (_terms[_i][1]
                                in _sumlike_ids()
                                or _terms[_j][1]
                                in _sumlike_ids()):
                            continue
                        _si = _terms[_i][4] if len(
                            _terms[_i]) > 4 else None
                        _sj = _terms[_j][4] if len(
                            _terms[_j]) > 4 else None
                        if _si and _sj and _si != _sj and \
                                len(_si) == len(_sj) == 1 and \
                                _si[0][0] == _sj[0][0]:
                            _ca, _cb = _si[0][1], _sj[0][1]
                            def _disjoint(a, b):
                                if isinstance(a, str) and \
                                        isinstance(b, str):
                                    ma = re.fullmatch(
                                        r"(>=|<=|<>|>|<|=)?"
                                        r"(.+)", a.strip())
                                    mb = re.fullmatch(
                                        r"(>=|<=|<>|>|<|=)?"
                                        r"(.+)", b.strip())
                                    if ma and mb:
                                        oa = ma.group(1) or "="
                                        ob = mb.group(1) or "="
                                        va, vb = ma.group(2), \
                                            mb.group(2)
                                        if oa == ob == "=":
                                            return va.casefold() \
                                                != vb.casefold()
                                        try:
                                            fa, fb = float(va), \
                                                float(vb)
                                        except ValueError:
                                            return False
                                        return fa == fb and {
                                            oa, ob} in (
                                            {">", "<="},
                                            {">=", "<"})
                                return a != b
                            if _disjoint(_ca, _cb):
                                continue  # partition, no overlap
                        if _a[0] <= _b[1] and _b[0] <= _a[1] \
                                and _a[2] <= _b[3] \
                                and _b[2] <= _a[3]:
                            _dc_labelled = cell
                            break
                    if _dc_labelled:
                        break
                if _dc_labelled is not None:
                    add("warning", "double-counted-subtotal",
                        cell.ref,
                        "formula adds overlapping ranges, "
                        "counting the overlap twice")
                    _dc_labelled = None
            if _dc_labelled is not None:
                add("warning", "double-counted-subtotal",
                    cell.ref,
                    f"formula adds the labelled total at "
                    f"{_dc_labelled.ref} and the cells it "
                    "already totals, counting them twice")
        for fn, args_text, start_at, end_at in _agg_calls:
            _dc_fn = fn in ("SUM", "PRODUCT", "SUMIF",
                            "SUMIFS") or (
                fn == "SUMPRODUCT"
                and len(_split_args(args_text)) == 1) or (
                fn in ("SUBTOTAL", "AGGREGATE")
                and _split_args(args_text)
                and _split_args(args_text)[0].strip()
                in ("9", "109"))
            if fn in ("SUM", "PRODUCT"):
                # Multi-argument / overlapping double count:
                # SUM(B3,B1:B2) where B3 is the subtotal of
                # B1:B2 counts them twice across arguments.
                _all_bounds = [b for b in (
                    _arg_bounds(a, sheet, row=cell.row,
                                col=cell.col)
                    for a in _split_args(args_text)) if b]
                _dc = False
                for _r_lo, _r_hi, _c_lo, _c_hi in _all_bounds:
                    _lo = bisect.bisect_left(
                        _sorted_total_label_rows, _r_lo)
                    _hi = bisect.bisect_right(
                        _sorted_total_label_rows, _r_hi)
                    for _row in _sorted_total_label_rows[
                            _lo:_hi]:
                        for _sub in _row_window(
                                _row, _c_lo, _c_hi):
                            _col = _sub.col
                            if _sub.number is None:
                                continue
                            _inputs = [
                                o for o in _col_window(
                                    _col, 1, _row - 1)
                                if o.row not in total_label_rows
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
            aggregate_option = None
            if fn in ("SUBTOTAL", "AGGREGATE"):
                first = _split_args(args_text)
                if first:
                    code_value, _ = _eval_formula(
                        first[0], sheet, ordered, by_col, by_row)
                    if isinstance(code_value, (int, float)):
                        subtotal_code = int(code_value)
                if fn == "AGGREGATE" and len(first) > 1:
                    opt_value, _ = _eval_formula(
                        first[1], sheet, ordered, by_col, by_row)
                    if isinstance(opt_value, (int, float)):
                        aggregate_option = int(opt_value)
            for arg in _split_args(args_text):
                bounds = _arg_bounds(arg, sheet, row=cell.row,
                                     col=cell.col)
                if bounds is None and fn == "SUMPRODUCT":
                    for _rm in _REF_TOKEN.finditer(arg):
                        _rb = _ref_bounds(_rm)
                        if _rb and any(
                                _rb[0] <= o.row <= _rb[1]
                                for _hc, _hcs in
                                _hidden_any_by_col.items()
                                if _rb[2] <= _hc <= _rb[3]
                                for o in _hcs):
                            add("warning",
                                "hidden-in-aggregate",
                                cell.ref,
                                f"SUMPRODUCT({arg}) "
                                "includes hidden "
                                "row(s)/column(s); hidden "
                                "values still count")
                            break
                if bounds is None:
                    _xfound = _arg_bounds_ex(
                        arg, sheet, row=cell.row, col=cell.col)
                    if _xfound is not None:
                        # Cross-sheet range/table: the
                        # evaluator verifies the cached value
                        # against the owning sheet; here only
                        # the hidden-in-aggregate disclosure
                        # needs the owner's hidden rows/cols.
                        _xb, _xowner = _xfound
                        _xsheet = sheet.all_sheets.get(
                            (_xowner or "").casefold())
                        if _xsheet is not None and any(
                                _xb[0] <= o.row <= _xb[1]
                                and _xb[2] <= o.col <= _xb[3]
                                and (o.row in _xsheet.hidden_rows
                                     or o.col
                                     in _xsheet.hidden_cols)
                                and not (
                                    fn == "SUBTOTAL"
                                    and o.row in
                                    _xsheet.filtered_rows
                                    and o.col not in
                                    _xsheet.hidden_cols)
                                and not (
                                    subtotal_code
                                    and subtotal_code > 100
                                    and o.row in
                                    _xsheet.hidden_rows
                                    and o.col not in
                                    _xsheet.hidden_cols)
                                and not (
                                    fn == "AGGREGATE"
                                    and aggregate_option
                                    in (1, 3, 5, 7)
                                    and o.row in
                                    _xsheet.hidden_rows
                                    and o.col not in
                                    _xsheet.hidden_cols)
                                and (o.number is not None
                                     or o.formula)
                                for o in _xsheet.cells.values()):
                            add("warning",
                                "hidden-in-aggregate", cell.ref,
                                f"{fn}({arg}) includes hidden "
                                "row(s)/column(s) on sheet "
                                f"{_xsheet.name}; hidden values "
                                "still count")
                        continue
                    if fn in ("SUM", "AVERAGE", "COUNT", "MIN", "MAX",
                              "PRODUCT") and arg.upper() not in (
                            "TRUE", "FALSE") and arg.casefold() not in {
                            m.casefold() for m in re.findall(
                                r"LET\s*\(\s*([A-Za-z_][A-Za-z0-9_.]*)",
                                formula, re.IGNORECASE)} and (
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
                _dc_arg = _dc_fn
                if fn in ("SUMIF", "SUMIFS") and _dc_arg and \
                        _dc_criteria_excluded(
                            formula, fn, sheet, ordered,
                            total_label_rows, bounds):
                    _dc_arg = False
                if r_lo <= cell.row <= r_hi and \
                        c_lo <= cell.col <= c_hi and not circular:
                    add("error", "circular-reference", cell.ref,
                        f"formula aggregates a range that includes "
                        f"its own cell: ={formula}")
                    circular = True
                # SUBTOTAL(101-111) excludes hidden rows by
                # design, but hidden columns still count.
                _hidden_src = (_hidden_any_by_col if fn in (
                    "COUNTIF", "COUNTIFS", "COUNTA",
                    "COUNTBLANK", "AVERAGEA", "MAXA",
                    "MINA", "SUMIF", "SUMIFS", "AVERAGEIF",
                    "AVERAGEIFS", "MAXIFS", "MINIFS",
                    "SUMPRODUCT") else _hidden_by_col)
                hidden = any(
                    r_lo <= o.row <= r_hi
                    and not (fn == "SUBTOTAL"
                             and o.row in sheet.filtered_rows
                             and o.col not in sheet.hidden_cols)
                    and not (subtotal_code and subtotal_code > 100
                             and o.row in sheet.hidden_rows
                             and o.col not in sheet.hidden_cols)
                    and not (fn == "AGGREGATE"
                             and aggregate_option in (1, 3, 5, 7)
                             and o.row in sheet.hidden_rows
                             and o.col not in sheet.hidden_cols)
                    for _hc, _hcs in _hidden_src.items()
                    if c_lo <= _hc <= c_hi
                    for o in _hcs)
                if True:
                    if hidden:
                        add("warning", "hidden-in-aggregate", cell.ref,
                            f"{fn}({arg}) includes hidden "
                            "row(s)/column(s); hidden values still count")
                if _dc_arg:
                    # SUM over a SUBTOTAL cell plus its inputs
                    # counts them twice (Excel SUBTOTAL would
                    # skip the nested subtotal; SUM does not).
                    for o in (o for _c in range(
                            c_lo, min(c_hi, c_lo + 16383) + 1)
                            for o in _agg_formula_by_col.get(
                                _c, ())[
                                bisect.bisect_left(
                                    _agg_rows_by_col.get(
                                        _c, ()), r_lo):
                                bisect.bisect_right(
                                    _agg_rows_by_col.get(
                                        _c, ()), r_hi)]):
                        if not (r_lo <= o.row <= r_hi
                                and c_lo <= o.col <= c_hi
                                and o.formula and re.match(
                                    r"\s*\+?\(?\s*(?:_xlfn\.)?"
                                    r"(?:SUBTOTAL|AGGREGATE|SUM|"
                                    r"SUMPRODUCT|SUMIF|SUMIFS|"
                                    r"PRODUCT)\s*\(",
                                    o.formula, re.IGNORECASE)
                                and not (
                                    fn in ("SUBTOTAL", "AGGREGATE")
                                    and re.match(
                                        r"\s*\+?\(?\s*"
                                        r"(?:_xlfn\.)?"
                                        r"(?:SUBTOTAL|AGGREGATE)"
                                        r"\s*\(",
                                        o.formula,
                                        re.IGNORECASE))):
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
                                f"subtotal at {o.ref} and its "
                                "inputs, counting them twice")
                            break
                if _dc_arg:
                    # Horizontal: =SUM(A2:C2) where C2 sits under
                    # a Subtotal header and A2:B2 are its inputs.
                    if r_lo == r_hi and c_lo < c_hi:
                        for sub_cell in _row_window(
                                r_lo, c_lo, c_hi):
                            sub_col = sub_cell.col
                            _hl_rows = _total_label_col_rows.get(
                                sub_col, ())
                            header = bool(_hl_rows) and \
                                _hl_rows[0] < r_lo
                            left_inputs = [
                                o for o in _row_window(
                                    r_lo, c_lo, sub_col - 1)
                                if o.number is not None]
                            if header \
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
                    _tl_lo = bisect.bisect_left(
                        _sorted_total_label_rows, r_lo)
                    _tl_hi = bisect.bisect_right(
                        _sorted_total_label_rows, r_hi)
                    for row in (_sorted_total_label_rows[
                            _tl_lo:_tl_hi]
                            if c_lo == c_hi else ()):
                        if row == cell.row:
                            continue
                        subtotal_cell = sheet.cells.get((row, c_lo))
                        above = [o for o in _col_window(
                                     c_lo, r_lo, row - 1)
                                 if o.row not in total_label_rows
                                 and o.number is not None]
                        if subtotal_cell is not None \
                                and subtotal_cell.number is not None \
                                and above and not (
                                    fn in ("SUBTOTAL", "AGGREGATE")
                                    and subtotal_cell.formula
                                    and re.match(
                                        r"\s*\+?\(?\s*"
                                        r"(?:_xlfn\.)?"
                                        r"(?:SUBTOTAL|AGGREGATE)"
                                        r"\s*\(",
                                        subtotal_cell.formula,
                                        re.IGNORECASE)):
                            add("warning", "double-counted-subtotal",
                                cell.ref,
                                f"{fn}({arg}) includes the labelled "
                                f"total at {subtotal_cell.ref} and "
                                "the rows above it, counting them "
                                "twice")
                            break

        if cell.number is not None and re.search(
                # Union is a parenthesised group of ranges
                # SUM((A1:A2,B1:B2)), not a function argument
                # list INDEX(A1:A2,0,1) / FILTER(A1:A2,...);
                # range-of-ranges needs a ref before the colon.
                r"\(\s*\(\s*\$?[A-Za-z]{1,3}\$?\d+\s*:\s*"
                r"\$?[A-Za-z]{1,3}\$?\d+\s*,|"
                r"\$?[A-Za-z]{1,3}\$?\d+\s*:\s*"
                r"[A-Za-z_][A-Za-z0-9_.]*\s*\(|"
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
                formula, sheet, ordered, by_col, by_row,
                row=cell.row, col=cell.col)
            if expected is None and not known_error and re.fullmatch(
                    r'"(?:[^"]|"")*"', formula.strip()):
                literal = parse_number(
                    formula.strip()[1:-1].replace('""', '"'))
                if literal is None or not _close(cell.number, literal):
                    add("error", "stale-or-wrong-total", cell.ref,
                        f"={formula} is text, but the stored "
                        f"value is {_fmt(cell.number)}")
            elif expected is None and not known_error:
                known_fns = _REEVALUATED_FUNCTIONS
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
            elif isinstance(expected, str):
                # Text formula, numeric-looking cache: ="1200"
                # or TEXT(A1,"0") stored as the number 1200 (no
                # t="str") feeds SUM as a number Excel would
                # never produce from this formula; a t="str"
                # cache must match the rendered text exactly.
                if not cell.is_text or str(cell.value) != expected:
                    add("error", "stale-or-wrong-total", cell.ref,
                        f"={formula} is text ({expected!r}) but "
                        f"the stored value is {cell.value!r} — "
                        "the file may have been edited without "
                        "recalculation")
            elif isinstance(expected, bool):
                add("error", "stale-or-wrong-total", cell.ref,
                    f"={formula} is {str(expected).upper()} "
                    f"but the stored value is {cell.value!r} "
                    "— the file may have been edited without "
                    "recalculation")
            elif isinstance(expected, float) and cell.is_text:
                add("error", "stale-or-wrong-total", cell.ref,
                    f"={formula} is a number ({expected:g}) "
                    f"but the stored value is text "
                    f"{cell.value!r} — the file may have been "
                    "edited without recalculation")
            elif isinstance(expected, float) and not _close(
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

    # Mixed currency inside an aggregate formula, not only
    # under a Total label: SUM/SUBTOTAL/AVERAGE/SUMPRODUCT
    # or B1+B2 over USD+EUR cells mixes currencies silently.
    for cell in ordered:
        if not cell.formula:
            continue
        _f = _normalize_double_qualified(cell.formula)
        if not re.search(
                r"\b(?:SUMIFS|SUMIF|AVERAGEIFS|AVERAGEIF|MAXIFS|MINIFS|SUM|SUBTOTAL|AGGREGATE|AVERAGE|PRODUCT|"
                r"SUMPRODUCT|MIN|MAX)\s*\(|[A-Za-z]{1,3}\d+\s*"
                r"[+\-]\s*\$?[A-Za-z]{1,3}\d+",
                _scrub_strings(_f), re.IGNORECASE):
            continue
        _bounds = _formula_ref_bounds(_f, sheet)
        if not _bounds:
            continue
        _currencies = set()
        _seen_cells = 0
        for _r_lo, _r_hi, _c_lo, _c_hi in _bounds:
            for _col in range(_c_lo, _c_hi + 1):
                for _o in _col_window(_col, _r_lo, _r_hi):
                    _seen_cells += 1
                    if _seen_cells > 10000:
                        break
                    _cur = currency_of(_o.value) or \
                        _o.format_currency
                    if _cur:
                        _currencies.add(_cur)
        if "¥" in _currencies and _currencies & {"JPY", "CNY"}:
            _currencies.discard("¥")
        if len(_currencies) > 1:
            add("warning", "mixed-currency", cell.ref,
                "aggregate mixes currencies ("
                + ", ".join(sorted(_currencies))
                + "); conversion cannot be verified")
    findings.extend(_check_labelled_totals(sheet))
    _seen_mixed = set()
    _deduped = []
    for _f in findings:
        if _f.code == "mixed-currency":
            if _f.cell in _seen_mixed:
                continue
            _seen_mixed.add(_f.cell)
        _deduped.append(_f)
    findings = _deduped
    # One cause, one report: a volatile/external warning on
    # a cell already explains why it was not verified, so a
    # second unresolved-reference for the same cell is noise.
    _explained = {f.cell for f in findings
                  if f.code in ("volatile-function",
                                "external-link")}
    findings = [f for f in findings
                if not (f.code == "unresolved-reference"
                        and f.cell in _explained)]
    # Spill/array followers repeat one cause per cell:
    # collapse identical unresolved/unread warnings to
    # the first, however many cells the array spans.
    _seen_warn = {}
    _collapsed = []
    for _f in findings:
        if _f.code in ("unresolved-reference",
                       "unread-content"):
            _key = (_f.code, re.sub(
                r"[A-Z]{1,3}\d+|\d+", "#", _f.message))
            if _key in _seen_warn:
                _seen_warn[_key][1] += 1
                continue
            _seen_warn[_key] = [_f, 0]
        _collapsed.append(_f)
    for _first, _extra in _seen_warn.values():
        if _extra:
            _first.message += (
                f" (and {_extra} more cell(s) with the "
                "same warning)")
    return _collapsed


def _tol(a: float, b: float, n: int = 1) -> bool:
    """Close, with rounding tolerance growing with the row count:
    33.33 x 3 legitimately totals 100.01 after cent rounding."""
    # Capped: uncapped, 1000 rows earn 5.01 of tolerance and a
    # total wrong by 5 checks clean. Cent-rounding slack is a
    # few cents, not a few units.
    return abs(a - b) <= min(0.01 + 0.005 * max(n, 1), 0.11) + \
        min(1e-9 * max(abs(a), abs(b)), 0.5)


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
                if item[1] == "ABS":
                    extra = 0.0
                elif item[1] == "INT":
                    extra = 1.0
                else:
                    places = 0.0
                    if len(item[2]) > 1 and \
                            item[2][1][0] == "num":
                        places = item[2][1][1]
                    unit = 10.0 ** (-places)
                    extra = 0.5 * unit if item[1] == "ROUND" \
                        else unit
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

    _header_like = _header_like_rows(by_row, sheet.decimal_comma)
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
                if row not in _header_like and \
                        is_total_label(cell.value):
                    return cell
                if first_text is None:
                    first_text = cell
        return first_text

    def row_is_total(row: int) -> bool:
        if row in _header_like:
            return False  # header, not a total row
        cell = label_of(row)
        if not cell:
            return False
        if re.fullmatch(
                r"(?i)cogs|cost\s+of\s+goods\s+sold|銷貨成本",
                normalize_label(cell.value)):
            # COGS is a component under gross profit unless
            # beginning/purchases inventory rows sit above.
            return any(
                isinstance(o.value, str) and re.search(
                    r"beginning\s+inventory|purchases|"
                    r"期初存貨|進貨", o.value, re.IGNORECASE)
                for r2 in by_row if r2 < row
                for o in by_row[r2])
        if re.fullmatch(r"(?i)total|總計|合計",
                        normalize_label(cell.value)):
            labels = [normalize_label(label_of(r2).value)
                      for r2 in by_row if label_of(r2)]
            if any(re.fullmatch(
                    r"(?i)done|completed|完成|已完成", x)
                    for x in labels) and any(re.fullmatch(
                    r"(?i)progress|進度|完成率", x)
                    for x in labels):
                return False  # denominator, not a sum
        return is_total_label(cell.value)

    total_rows = {r for r in by_row if row_is_total(r)}
    # Statistic rows (Average/Mean/Median/Max/Min/Count)
    # summarise the rows above; they are not components of
    # a Total below them.
    _stat_rows = {
        r for r in by_row
        if (label_of(r) and re.fullmatch(
            r"(?i)(?:average|mean|median|maximum|minimum|"
            r"max|min|count|summary|平均|平均值|中位數|"
            r"最大值|最小值|筆數|個數)(?:\s*[:：])?",
            normalize_label(label_of(r).value).strip()))}
    # Closing balance / 期末餘額 with an opening anchor above
    # is a total row; without one it stays a disclosed
    # non-label (the opening figure is not in the sheet).
    _opening_rows = {
        r for r, cells in by_row.items()
        if any(_is_opening_label(o.value)
               or _BUDGET_ANCHOR.match(
                   normalize_label(o.value))
               if isinstance(o.value, str) else False
               for o in cells)}
    _cogs_rows = {r for r in total_rows if label_of(r)
                  and re.fullmatch(
                      r"(?i)cogs|cost\s+of\s+goods\s+sold|"
                      r"銷貨成本",
                      normalize_label(label_of(r).value))}
    for r, cells in by_row.items():
        if any(_is_closing_label(o.value) for o in cells) \
                and any(o < r for o in _opening_rows) \
                and not any(c > r for c in _cogs_rows):
            # Ending inventory above a COGS bottom line is
            # a component, not a closing total.
            total_rows.add(r)
    # Statement of changes in equity: 本期淨利 between 期初權益
    # and 期末權益/權益總計 is a rollforward component, not a
    # total of the opening balance. The closing row is the
    # total; dividends deduct there (see _expense_deducts).
    _eq_open = [r for r in _opening_rows if any(
        isinstance(o.value, str) and re.search(
            r"權益|equity|股本|capital|保留盈餘|retained",
            o.value, re.IGNORECASE)
        for o in by_row.get(r, ()))]
    _eq_close = [r for r in total_rows if any(
        isinstance(o.value, str) and re.search(
            r"期末.*(?:權益|保留盈餘)|權益總計|權益合計|"
            r"ending.*(?:equity|retained)|"
            r"closing.*(?:equity|retained)|total\s+equity",
            o.value, re.IGNORECASE)
        for o in by_row.get(r, ()))]
    if _eq_open and _eq_close:
        for r in list(total_rows):
            if any(o < r < c for o in _eq_open
                   for c in _eq_close):
                _lab = label_of(r)
                if _lab and re.search(
                        r"淨利|淨收入|損益|net\s+(?:income|profit)|"
                        r"綜合損益|earnings",
                        normalize_label(_lab.value),
                        re.IGNORECASE):
                    total_rows.discard(r)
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

    _column_rows_cache = {}

    def _col_slice(col, lo, hi):
        """Column cells with lo < row < hi, via bisect instead
        of rescanning the whole column for every total."""
        cells = _column_cells(col)
        if col not in _column_rows_cache:
            _column_rows_cache[col] = [o.row for o in cells]
        rows = _column_rows_cache[col]
        return cells[bisect.bisect_right(rows, lo):
                     bisect.bisect_left(rows, hi)]

    def _col_iter(col, lo, hi):
        """Same window as _col_slice without copying it: the
        next-label lookahead runs per component row, and
        copying the rest of a 50k column per row is O(n^2)."""
        cells = _column_cells(col)
        if col not in _column_rows_cache:
            _column_rows_cache[col] = [o.row for o in cells]
        rows = _column_rows_cache[col]
        for i in range(bisect.bisect_right(rows, lo),
                       bisect.bisect_left(rows, hi)):
            yield cells[i]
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
    _SHARE_WORDS = (r"share|composition|proportion|percentage|"
                    r"\bpct\b|allocation|\bmix\b|weight|"
                    r"占比|佔比|比重|比例|權重|組成|構成比|市佔|佔有|占有|份額|"
                    r"% of|percent of")
    _KPI_RATE = (r"margin|growth|conversion|yield|utili[sz]ation|"
                 r"毛利率|成長率|增長率|轉換率|收益率|"
                 r"使用率|流失率")

    _share_cache = {}

    def is_share_col(col, text):
        _key = (col, text)
        if _key in _share_cache:
            return _share_cache[_key]
        _result = _is_share_col(col, text)
        _share_cache[_key] = _result
        return _result

    def _is_share_col(col, text):
        if re.search(r"shares|share[_\s]price", text) \
                and "%" not in text:
            return False  # equity shares, not composition share
        # KPI rate columns (Margin %, Growth %) are not
        # composition shares; a Tax/Discount percent row in
        # an amount column does not make the column a share.
        if re.search(_KPI_RATE, text) and not re.search(
                _SHARE_WORDS, text):
            return False
        if re.search(r"tax|discount|rate|稅率|折扣|利率", text) \
                and not re.search(_SHARE_WORDS, text):
            return False
        if re.search(_SHARE_WORDS, text):
            return True
        values = [c.number for c in by_col.get(col, ())
                  if c.number is not None and c.row not in total_rows]
        totals = [c.number for c in by_col.get(col, ())
                  if c.number is not None and c.row in total_rows]
        numeric_cells = [c for c in by_col.get(col, ())
                         if c.number is not None
                         and c.row not in total_rows]
        percent_cells = [
            c for c in numeric_cells
            if c.is_percent_format or (
                isinstance(c.value, str)
                and c.value.strip()[-1:] == "%")]
        # Share only when the column is predominantly
        # percent-written, not one Tax 10% row among amounts.
        percent_formatted = len(percent_cells) >= 2 and \
            len(percent_cells) * 2 > len(numeric_cells)
        if "%" in text or percent_formatted:
            if values and max(values) > 1 and percent_formatted:
                # Amount 100 + GST 5% + PST 7% is predominantly
                # percent-written but is not a share column:
                # the plain amount and the money total say so.
                # A true share column is all-percent or its
                # total is itself a share (<=200%).
                if len(percent_cells) == len(numeric_cells) or \
                        (totals and max(abs(t) for t in totals)
                         <= 2):
                    return True
                return False
            if "%" in text and values and \
                    all(abs(v) <= 1 for v in values) and totals:
                return True
            if totals and values and max(values) <= 1 \
                    and 0.5 <= totals[0] <= 1.5 \
                    and totals[0] > max(values):
                return True
            # Share % written in percent points without the
            # sign (33.3 + 33.3 + 33.3 = 100.0): rounding at
            # 0.05/row, not a 0.1 mismatch.
            if "%" in text and values and totals and \
                    all(0 <= v <= 100 for v in values) and \
                    90 <= totals[0] <= 110:
                return True
        return False

    def is_non_amount(col, text):
        if re.search(r"(?:average|avg|平均).{0,8}(?:daily\s+"
                     r"(?:census|patients?|available\s+rooms?|"
                     r"rooms?\s+(?:available|sold)|"
                     r"room\s+nights?|footfall|transactions?|"
                     r"sales|revenue)|census)|"
                     r"平均(?:每日|每天|日)?.{0,4}(?:住院人數|"
                     r"門診人數|佔用病床數|病床數|可售房間|"
                     r"入住房間|房間數|間夜|來客|客流|交易|"
                     r"營收)|"
                     r"(?:churn|流失).{0,4}(?:mrr|arr)", text):
            return False  # census / churned amount sums
        if re.search(r"yield\s*\(\s*(?:kg|t|tonnes?|tons?|"
                     r"lbs?)\s*\)", text):
            return False  # Yield (kg) is production, sums
        if re.search(
                r"growth\s+hormone|yield\s+sign|margin\s+note|"
                r"conversion\s+van|phone\s+cases|postal\s+stamps|"
                r"date\s+palm|code\s+books|rate\s+card|"
                r"marginalia", text):
            return False  # noun phrase, not a metric header
        if is_share_col(col, text):
            return False
        if re.search(r"(?:average|avg|平均)\s*(?:inventory|"
                     r"balance|庫存|存貨|餘額|余额)", text):
            return False  # stock level is an amount
        if re.search(r"amount|revenue|sales|price|qty|quantity|"
                     r"金額|數量|售價", text) and not re.search(
                r"%|\brate\b|avg|average|平均|稅率|折扣率", text):
            return False
        return bool(_ID_HEADER.search(text) or re.search(
            r"(?<![a-z])date(?![a-z])|(?<![a-z])year(?![a-z])|"
            r"(?<![a-z])zip(?![a-z])|(?<![a-z])code(?![a-z])|"
            r"when|日期|年月日|\bid\b|postal|phone|編號|郵遞|年份|"
            r"序號|排名|名次|電話|手機|學號|座號|rank|ranking|"
            r"統編|工號|員編|帳號|證號|發票號碼|緯度|經度|"
            r"民國年|西元年|民國|西元|身高|體重|体重|房號|樓層|"
            r"車牌|车牌|里程|年齡|年龄|年資|年资|油量|電壓|电压|"
            r"生日|staff\s*no|room\s*(?:no|number)|license\s*plate|"
            r"mileage|voltage|(?<![a-z])bmi(?![a-z])|"
            r"latitude|longitude|(?<![a-z])age(?![a-z])|"
            r"epoch|timestamp|expiry|expiration|"
            r"(?<![a-z])(?:month|quarter|week|period)(?![a-z])|"
            r"serial|sequence|"
            r"avg|average|unit price|%|\brate\b|費率|平均|稅率|率|"
            r"利率|毛利率|折扣率|匯率|discount_rate|tax_rate|"
            r"margin|growth|conversion|yield|utili[sz]ation|"
            r"成長率|增長率|轉換率|收益率|使用率|流失率", text))

    non_amount_cols = {
        col for col, text in header_text.items()
        if is_non_amount(col, text)}
    # Rows that are really a second header line: several year
    # headings, or a repeated header label.
    header_rows = set(_header_like)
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
                if any(c.number is not None
                       for q in by_row if q < row
                       for c in by_row[q]):
                    # Metadata rows above the real header
                    # are not components of totals below it.
                    header_rows.add(row)
            continue
        if len(texts) >= 2 and not any(
                c.number is not None for c in by_row[row]) and \
                (len(set(texts) & _first_header_texts) >= 2
                 or (any(re.search(
                     r"item|amount|product|price|name|qty|"
                     r"quantity|description|項目|金額|品名|"
                     r"數量|單價", t) for t in texts)
                     and any(c.number is not None
                             for q in by_row if q < row
                             for c in by_row[q]))
                 or (lambda prev: prev in total_rows)(
                     next((q for q in range(row - 1, 0, -1)
                           if by_row.get(q)), None))):
            # Repeated header, or a new table's header directly
            # after the previous table's Total row (labels may
            # differ entirely: Item,Amount -> Product,Price).
            header_rows.add(row)

    _sorted_header_rows = sorted(header_rows)

    def _prev_in(sorted_rows, lo, hi):
        i = bisect.bisect_left(sorted_rows, hi) - 1
        return sorted_rows[i] if i >= 0 and sorted_rows[i] > lo else None

    for r in list(total_rows):
        _close_cells = [o for o in by_row.get(r, ())
                        if _is_closing_label(o.value)
                        and not is_total_label(o.value)]
        if not _close_cells:
            continue
        _segment_start = _prev_in(_sorted_header_rows, 0, r) or 0
        _anchored = False
        for _close in _close_cells:
            for o in _opening_rows:
                if not _segment_start < o < r:
                    continue
                if any(o < t < r for t in total_rows):
                    continue  # previous block's anchor
                if any(q not in by_row
                       for q in range(o, r + 1)):
                    continue  # blank-row block break
                if any(
                        a.col == _close.col
                        and isinstance(a.value, str)
                        and (_is_opening_label(a.value)
                             or _BUDGET_ANCHOR.match(
                                 normalize_label(a.value)))
                        and _anchor_matches(a.value,
                                            _close.value)
                        for a in by_row.get(o, ())):
                    _anchored = True
        if not _anchored:
            total_rows.discard(r)

    # Prefix flag rows: contextual/salary/inventory context is
    # "any label above", computed once instead of rescanning
    # every row for every total (repeated subtotals were O(n^2)).
    _ctx_flag_rows, _salary_flag_rows, _inv_flag_rows = [], [], []
    for _row in sorted(by_row):
        _lab = label_of(_row)
        _txt = normalize_label(_lab.value).casefold() if _lab else ""
        if re.search(r"gross|opening|beginning|balance|debit|"
                     r"期初|應發|薪資|庫存|stock|inventory", _txt) \
                and not re.search(r"shrinkage|盤虧", _txt):
            _ctx_flag_rows.append(_row)
        if _SALARY_CONTEXT.search(_txt):
            _salary_flag_rows.append(_row)
        if re.search(r"opening\s+(?:inventory|stock)|purchases|"
                     r"期初庫存|庫存|進貨", _txt):
            _inv_flag_rows.append(_row)
    _neighbour_cur_cache = {}
    _cum_col_cache = {}
    _pct_written_cache = {}
    # Total-at-top: Net sales / Total first, components below
    # (Gross sales, Discount). The Gross row is a component of
    # the top total, not a total of what is above it.
    _component_total_rows = set()
    _sorted_rows_all = sorted(by_row)
    for _tr in sorted(total_rows):
        _top_lab = label_of(_tr)
        if not _top_lab or not re.search(
                r"net|overall|combined|total|總計|合計|總額|淨",
                normalize_label(_top_lab.value),
                re.IGNORECASE) or re.search(
                r"subtotal|小計|gross",
                normalize_label(_top_lab.value),
                re.IGNORECASE):
            continue
        _seg_top = max((h for h in header_rows if h < _tr), default=0)
        _above_num = any(
            o.number is not None
            for _r2 in _sorted_rows_all
            if _seg_top < _r2 < _tr
            for o in by_row[_r2])
        if _above_num:
            continue
        _next_hdr = next(
            (h for h in sorted(header_rows) if h > _tr), 10 ** 9)
        _below_totals = [row for row in sorted(total_rows)
                         if _tr < row < _next_hdr]
        _below_num = any(
            o.number is not None
            for _r2 in _sorted_rows_all
            if _tr < _r2 < _next_hdr
            for o in by_row[_r2])
        if _below_totals and _below_num:
            for _bt in _below_totals:
                if any(o.number is not None
                       for _r2 in _sorted_rows_all
                       if _bt < _r2 < _next_hdr
                       for o in by_row[_r2]):
                    _component_total_rows.add(_bt)
    _sorted_total_rows = sorted(total_rows)

    _many_totals = len(total_rows) > 20
    _premium_share_rows = sorted(
        _r for _r in by_row
        if label_of(_r) and _PREMIUM_SHARE.search(
            normalize_label(label_of(_r).value)))

    for r in sorted(total_rows):
        _check_deadline()
        if r in _component_total_rows:
            continue
        label = label_of(r)
        label_col = label.col if label else None
        label_multiplier = _label_scale(
            label.value if label else "")
        is_subtotal = bool(label and _SUBTOTAL_WORDS.search(
            normalize_label(label.value)))
        for cell in by_row.get(r, ()):
            if cell.is_date_format or (
                    cell.col in non_amount_cols
                    and not _metric_kind(
                        (label.value if label else "") + " "
                        + header_text.get(cell.col, ""))
                    and not _metric_kind(
                        header_text.get(cell.col, ""))
                    and not _ID_HEADER.search(
                        header_text.get(cell.col, ""))):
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
                    if bounds:
                        _unknown_fn = any(
                            fn.upper().removeprefix("_XLFN.")
                            .removeprefix("_XLWS.")
                            not in _REEVALUATED_FUNCTIONS
                            for fn in re.findall(
                                r"\b(_xlfn\.[A-Za-z]"
                                r"[A-Za-z0-9_.]*|[A-Za-z]"
                                r"[A-Za-z0-9_.]*)\s*\(",
                                _scrub_strings(
                                    cell.formula),
                                re.IGNORECASE))
                        _prompt_nonsum = re.search(
                            r"average|mean|median|maximum|"
                            r"minimum|count|平均|中位|最大|"
                            r"最小|筆數|件數",
                            cell.formula, re.IGNORECASE)
                        if not (_unknown_fn
                                and not _prompt_nonsum
                                and cell.number is not None
                                and all(
                                    c_lo == cell.col
                                    and c_hi == cell.col
                                    and r_hi < r
                                    for _r_lo, r_hi, c_lo,
                                    c_hi in bounds)):
                            continue
                        # Total label + external/unknown
                        # function over this column above:
                        # the numeric cache still claims
                        # this column's total.
                        scale_info = (1.0, 0.0, 0.0)
                    # Constant/defined-name total: value is
                    # the claim, checked below at scale 1.
                    scale_info = (1.0, 0.0, 0.0)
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
                        if resolved and any(
                                c_lo != cell.col or c_hi != cell.col
                                or r_hi >= r
                                for _r_lo, r_hi, c_lo, c_hi
                                in resolved):
                            continue
                        if not resolved:
                            # Constant / defined-name total
                            # (=1000, =LET(x,1000,x), =Secret)
                            # still claims this column's total;
                            # check its value, do not escape.
                            _v, _ = _eval_formula(
                                cell.formula, sheet, ordered,
                                by_col, by_row)
                            if _v is None and cell_value is None:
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
            multiplier = label_multiplier / _label_scale(
                header_text.get(cell.col, ""))
            if formula_scale != 1.0 or (
                    multiplier < 1.0
                    and label_multiplier == 1.0):
                multiplier = 1.0
            target = (cell_value - formula_offset) \
                / formula_scale * multiplier
            _seg_lo = max(
                _prev_in(_sorted_total_rows, 0, r) or 0,
                _prev_in(_sorted_header_rows, 0, r) or 0) \
                if _many_totals else 0
            _sem_pairs = []
            for _o in _col_slice(cell.col, _seg_lo, r):
                if _o.row >= r or _o.row in total_rows \
                        or _o.row in _stat_rows \
                        or _o.row in header_rows \
                        or _o.number is None:
                    continue
                _lab = label_of(_o.row)
                _sem_pairs.append((
                    _lab.value if _lab else "", _o.number,
                    _o.is_percent_format or (
                        isinstance(_o.value, str)
                        and _o.value.strip().endswith("%"))))
            _unit_exp = _unit_expected(
                [_o for _o in _col_slice(cell.col, _seg_lo, r)
                 if _o.row not in total_rows
                 and _o.row not in header_rows], cell,
                (label.value if label else "") + " "
                + header_text.get(cell.col, ""))
            if _unit_exp is not None:
                if not _tol(target, _unit_exp, 3):
                    findings.append(Finding(
                        "error", "total-mismatch", sheet.name,
                        cell.ref,
                        f"labelled total is "
                        f"{_fmt(cell_value)} but the parts "
                        f"convert to {_fmt(_unit_exp)}"))
                continue
            _sem = _semantic_expected(
                _sem_pairs,
                (label.value if label else "") + " "
                + header_text.get(cell.col, ""))
            if _sem is not None:
                if not any(_tol(target, _e, len(_sem_pairs))
                           for _e in _sem):
                    findings.append(Finding(
                        "error", "total-mismatch", sheet.name,
                        cell.ref,
                        f"labelled total is "
                        f"{_fmt(cell_value)} but the domain "
                        f"formula gives "
                        f"{_fmt(sorted(_sem)[-1])}"))
                continue
            # KPI metric: the total label or the column
            # header carries non-sum semantics (unique /
            # cumulative / median / peak / average-ratio).
            # Verify against the parts; do not sum-check.
            if _GRADE_HEADER.search(
                    header_text.get(cell.col, "")):
                _cred_col = next(
                    (c2 for c2, t2 in header_text.items()
                     if c2 != cell.col
                     and _CREDITS_HEADER.match(t2)), None)
                if _cred_col is not None:
                    _seg_g = _prev_in(
                        _sorted_header_rows, 0, r) or 0
                    _pairs_g = []
                    for _o in _col_slice(cell.col, _seg_g, r):
                        if _o.row in total_rows or \
                                _o.row in header_rows or \
                                _o.number is None:
                            continue
                        _cc = sheet.get(_o.row, _cred_col)
                        if _cc is not None and \
                                _cc.number is not None:
                            _pairs_g.append(
                                (_cc.number, _o.number))
                    if _pairs_g and sum(
                            q for q, _v in _pairs_g):
                        _exp_g = sum(
                            q * v for q, v in _pairs_g) / sum(
                            q for q, _v in _pairs_g)
                        if not _tol(target, _exp_g,
                                    len(_pairs_g)):
                            findings.append(Finding(
                                "error", "total-mismatch",
                                sheet.name, cell.ref,
                                f"labelled total is "
                                f"{_fmt(cell_value)} but the "
                                f"credit-weighted average is "
                                f"{_fmt(_exp_g)}"))
                        continue
            if _metric_kind(
                    (label.value if label else "") + " "
                    + header_text.get(cell.col, "")) \
                    == "bounded":
                # Per-row ratio column (載客率 = passengers /
                # capacity): the Total must be the weighted
                # Σnumerator/Σdenominator, not the simple
                # average of the row ratios.
                _seg_w = _prev_in(
                    _sorted_header_rows, 0, r) or 0
                _rows_w = [
                    _o for _o in _col_slice(
                        cell.col, _seg_w, r)
                    if _o.row not in total_rows
                    and _o.row not in header_rows
                    and _o.number is not None]
                _weighted = []
                if len(_rows_w) >= 2:
                    _other_cols = [
                        _c2 for _c2 in header_text
                        if _c2 != cell.col]
                    for _nc in _other_cols:
                        for _dc in _other_cols:
                            if _nc == _dc:
                                continue
                            _pairs_w = []
                            _ok_w = True
                            for _o in _rows_w:
                                _n = sheet.get(_o.row, _nc)
                                _d = sheet.get(_o.row, _dc)
                                if _n is None or _d is None \
                                        or _n.number is None \
                                        or _d.number in (
                                            None, 0) \
                                        or _n.is_percent_format \
                                        or _d.is_percent_format \
                                        or (isinstance(
                                            _n.value, str)
                                            and _n.value.strip()
                                            .endswith("%")) \
                                        or (isinstance(
                                            _d.value, str)
                                            and _d.value.strip()
                                            .endswith("%")):
                                    _ok_w = False
                                    break
                                _ratio = _n.number / _d.number
                                if not (
                                        abs(_o.number - _ratio)
                                        <= 0.0011
                                        + 0.001 * abs(_ratio)
                                        or abs(_o.number
                                               - _ratio * 100)
                                        <= 0.11
                                        + 0.001 * abs(
                                            _ratio * 100)):
                                    _ok_w = False
                                    break
                                _pairs_w.append(
                                    (_n.number, _d.number,
                                     _o.number))
                            if _ok_w and _pairs_w:
                                _scale_w = 100.0 if abs(
                                    _pairs_w[0][2]
                                    - _pairs_w[0][0]
                                    / _pairs_w[0][1] * 100) \
                                    < abs(_pairs_w[0][2]
                                          - _pairs_w[0][0]
                                          / _pairs_w[0][1]) \
                                    else 1.0
                                _weighted.append(
                                    sum(_p[0]
                                        for _p in _pairs_w)
                                    / sum(_p[1]
                                          for _p in _pairs_w)
                                    * _scale_w)
                if _weighted:
                    _weighted = min(
                        _weighted,
                        key=lambda _w: abs(_w - target))
                    if not _tol(target, _weighted,
                                len(_rows_w)):
                        findings.append(Finding(
                            "error", "total-mismatch",
                            sheet.name, cell.ref,
                            f"labelled total is "
                            f"{_fmt(cell_value)} but the "
                            f"weighted ratio "
                            f"sum(numerator)/sum(denominator) "
                            f"is {_fmt(_weighted)}"))
                    continue
            _kpi = _metric_kind(
                (label.value if label else "") + " "
                + header_text.get(cell.col, "")) or \
                _metric_kind(header_text.get(cell.col, ""))
            if not _kpi and re.fullmatch(
                    r"tables?|seats?|桌數|門市數|座位數",
                    header_text.get(cell.col, "").strip(),
                    re.IGNORECASE) and any(
                    re.search(r"turnover|翻桌",
                              _h or "", re.IGNORECASE)
                    for _h in header_text.values()):
                # Capacity repeats daily beside a turnover
                # KPI; the Total row repeats it, never sums.
                _kpi = "bounded"
            if re.search(r"(?:total|總|总)\s*oee|oee\s*(?:total|總計|总计)",
                         (label.value if label else "")
                         + " " + header_text.get(cell.col, ""),
                         re.IGNORECASE):
                _factor_labels = [
                    (label_of(o.row).value or "")
                    for o in _col_slice(
                        cell.col,
                        _prev_in(_sorted_header_rows, 0, r) or 0,
                        r)
                    if o.row not in total_rows
                    and o.row not in header_rows
                    and o.number is not None and label_of(o.row)]
                if len(_factor_labels) >= 2 and all(
                        re.search(
                            r"availability|performance|quality|"
                            r"稼動|稼动|性能|品質|品质|良率",
                            _fl, re.IGNORECASE)
                        for _fl in _factor_labels):
                    _kpi = "product"  # OEE = A x P x Q
            if not _kpi and _ID_HEADER.search(
                    header_text.get(cell.col, "")):
                _id_parts = [
                    o.number for o in _col_slice(
                        cell.col,
                        _prev_in(_sorted_header_rows, 0, r) or 0,
                        r)
                    if o.row not in total_rows
                    and o.row not in header_rows
                    and o.number is not None]
                if len(_id_parts) >= 2 and _tol(
                        target, sum(_id_parts), len(_id_parts)):
                    findings.append(Finding(
                        "error", "total-mismatch", sheet.name,
                        cell.ref,
                        f"labelled total is {_fmt(cell_value)} "
                        f"but that is the sum of the "
                        f"{len(_id_parts)} identifier values "
                        f"above; identifiers do not add up"))
                continue  # arbitrary ID total is not a sum claim
            if _kpi == "peak" and re.fullmatch(
                    r"max|maximum|滿分|最高分",
                    header_text.get(cell.col, "").strip()):
                _kpi = None  # exam Max column sums to total max
            if _kpi == "cumulative":
                # 累計預算 over category rows （人事費/業務費）
                # sums across categories; only a period
                # series （一月/二月） totals to its last value.
                _plabels = [
                    label_of(o.row).value
                    for o in _col_slice(
                        cell.col,
                        _prev_in(_sorted_header_rows, 0, r) or 0,
                        r)
                    if o.row not in total_rows
                    and o.row not in header_rows
                    and o.number is not None
                    and label_of(o.row)]
                if _plabels and not any(
                        _is_period_label(_t) for _t in _plabels) \
                        and not _is_period_label(
                            header_text.get(label_col, "")) \
                        and _metric_kind(
                            label.value if label else "") \
                        != "cumulative":
                    # Header-cumulative over categories sums;
                    # a cumulative total label itself (Year
                    # to date) still totals to the last part.
                    _kpi = None
            if _kpi == "bounded" and re.search(
                    r"unit\s+cost|單位成本|单位成本",
                    header_text.get(cell.col, "")):
                # Component decomposition （材料+人工+費用 =
                # 單位成本） sums; peer plants' unit costs
                # stay bounded.
                _seg0 = _prev_in(_sorted_header_rows, 0, r) or 0
                _labels0 = [
                    label_of(o.row).value
                    for o in _col_slice(cell.col, _seg0, r)
                    if o.row not in total_rows
                    and o.row not in header_rows
                    and o.number is not None and label_of(o.row)]
                if _labels0 and all(
                        _COST_COMPONENT.search(_t or "")
                        for _t in _labels0):
                    _kpi = None
            if _kpi:
                _seg = _prev_in(_sorted_header_rows, 0, r) or 0
                _parts = [
                    o.number for o in _col_slice(cell.col, _seg, r)
                    if True
                    and o.row not in total_rows
                    and o.row not in header_rows
                    and o.number is not None]
                if _kpi == "composition" and len(_parts) >= 2:
                    _rows_m = [
                        o for o in _col_slice(cell.col, _seg, r)
                        if o.row not in total_rows
                        and o.row not in header_rows
                        and o.number is not None]
                    _pct_m = [o for o in _rows_m
                              if o.is_percent_format or (
                                  isinstance(o.value, str)
                                  and o.value.strip()
                                  .endswith("%"))]
                    _bare_m = [o for o in _rows_m
                               if o not in _pct_m
                               and abs(o.number) > 1]
                    if _pct_m and _bare_m:
                        findings.append(Finding(
                            "error", "total-mismatch",
                            sheet.name, _bare_m[0].ref,
                            "share column mixes percent values "
                            "with bare percent-points; the "
                            "scale is inconsistent"))
                    # Share column beside its numerator column:
                    # each share must be numerator / column sum,
                    # not merely compose to 100 (70/20/10 fake).
                    _sh = header_text.get(cell.col, "")
                    for _nc in (cell.col - 1, cell.col + 1):
                        _nh = header_text.get(_nc, "")
                        if not _nh or not (
                                _nh.casefold() in _sh.casefold()
                                or re.fullmatch(
                                    r"占比|佔比|share|%|比例",
                                    _sh.strip(), re.IGNORECASE)
                                and re.search(
                                    r"收入|營收|金额|金額|revenue|"
                                    r"sales|amount|件數|數量",
                                    _nh, re.IGNORECASE)):
                            continue
                        _rows_s = [
                            o for o in _col_slice(
                                cell.col, _seg, r)
                            if o.row not in total_rows
                            and o.row not in header_rows
                            and o.number is not None]
                        _nums = []
                        for _o in _rows_s:
                            _ncell = sheet.get(_o.row, _nc)
                            if _ncell is None or \
                                    _ncell.number is None:
                                _nums = []
                                break
                            _nums.append(_ncell.number)
                        if not _nums or not sum(_nums):
                            continue
                        _scale_s = 100.0 if not _pct_m and max(
                            abs(x) for x in _parts) > 1.5 \
                            else 1.0
                        _bad_s = [
                            (_o, _n / sum(_nums) * _scale_s)
                            for _o, _n in zip(_rows_s, _nums)
                            if abs(_o.number
                                   - _n / sum(_nums)
                                   * _scale_s)
                            > (0.6 if _scale_s == 100
                               else 0.006)]
                        if _bad_s:
                            _o, _exp_s = _bad_s[0]
                            findings.append(Finding(
                                "error", "total-mismatch",
                                sheet.name, _o.ref,
                                f"share is {_fmt(_o.number)} "
                                f"but its part of the "
                                f"{_nh} column is "
                                f"{_fmt(_exp_s)}"))
                        break
                if _WEIGHTED_LABEL.search(
                        header_text.get(cell.col, "")):
                    # 加權平均價格 column header, value on the
                    # Total row, inputs in qty/price columns:
                    # verify sum(qty*price)/sum(qty) exactly.
                    _qcs, _pcs = _weighted_candidates(
                        header_text, exclude_col=cell.col)
                    _expected = []
                    for _qc in _qcs:
                        for _pc in _pcs:
                            _pairs = []
                            for _o in by_col.get(_qc, ()):
                                if _seg < _o.row < r and \
                                        _o.row not in total_rows \
                                        and _o.number is not None:
                                    _p = sheet.get(_o.row, _pc)
                                    if _p is not None and \
                                            _p.number is not None:
                                        _pairs.append(
                                            (_o.number,
                                             _p.number))
                            if _pairs and sum(
                                    q for q, _p in _pairs):
                                _expected.append((
                                    sum(q * p for q, p in _pairs)
                                    / sum(q for q, _p in _pairs),
                                    len(_pairs)))
                    if _expected:
                        if not any(
                                _tol(target, _exp, _n)
                                for _exp, _n in _expected):
                            _exp, _n = min(
                                _expected,
                                key=lambda e: abs(
                                    e[0] - target))
                            findings.append(Finding(
                                "error", "total-mismatch",
                                sheet.name, cell.ref,
                                f"weighted average is "
                                f"{_fmt(cell_value)} but "
                                f"sum(qty*price)/sum(qty) over "
                                f"{_n} rows is {_fmt(_exp)}"))
                        continue
                if _kpi == "bounded" and len(_parts) == 1 and \
                        "%" in header_text.get(cell.col, "") and \
                        abs(target - 100) <= 0.11 and \
                        abs(_parts[0]) <= 1:
                    # Margin % 40% with a plain Total 100 is a
                    # percent-points composition claim over
                    # parts not all shown; the scale alone
                    # cannot convict it (disclosed, README).
                    continue
                if len(_parts) >= 1:
                    _ok, _expect = _metric_verdict(
                        _kpi, target, _parts)
                    if not _ok:
                        findings.append(Finding(
                            "error", "total-mismatch",
                            sheet.name, cell.ref,
                            f"labelled total is "
                            f"{_fmt(cell_value)} but a "
                            f"{_kpi} total of the "
                            f"{len(_parts)} numbers above "
                            f"must be {_expect}"))
                    continue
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
            segment_start = _prev_in(_sorted_header_rows, 0, r) or 0
            # Total value shifted one column right: inputs in
            # B, Total row empty in B, value sitting in C over
            # no inputs of its own. Checking only C (and the
            # label column) reports a wrong total clean, in a
            # single table and in a stacked segment alike.
            # The immediate left column is then the claimed
            # column; a value over its own inputs, or a total
            # row that also fills the left column, is not a
            # shift and keeps its own verdict.
            _left_col = cell.col - 1
            if _left_col >= 1 and _left_col != label_col \
                    and _left_col not in non_amount_cols \
                    and not any(
                        o.number is not None
                        and segment_start < o.row < r
                        and o.row not in header_rows
                        for o in _col_slice(
                            cell.col, segment_start, r)) \
                    and any(
                        o.number is not None
                        and o.row not in header_rows
                        for o in _col_slice(
                            _left_col, segment_start, r)) \
                    and not any(
                        o.col == _left_col
                        and (o.number is not None or o.formula)
                        for o in by_row.get(r, ())):
                columns.append(_left_col)
            for col in columns:
                if col in non_amount_cols:
                    continue
                above, above_no_year, visible, non_text = [], [], [], []
                currencies, unknown = set(), False
                column_cells = _column_cells(col)
                _above_lo = segment_start
                if _many_totals and is_subtotal:
                    _lt = _prev_in(_sorted_total_rows,
                                   segment_start, r)
                    if _lt:
                        _above_lo = _lt
                _share_col = is_share_col(
                    col, header_text.get(col, ""))
                for other in _col_slice(col, _above_lo, r):
                    if other.row <= segment_start:
                        continue
                    if other.row in total_rows or \
                            other.row in _stat_rows or \
                            other.row in header_rows:
                        continue
                    if other.is_date_format:
                        continue
                    _ol = label_of(other.row)
                    if not _share_col and (
                            isinstance(other.value, str)
                            and bool(re.search(r"%[)）]?$", other.value.strip()))
                            or other.is_percent_format) and _ol \
                            and _RATE_WORDS.search(
                                normalize_label(_ol.value)
                                .casefold()):
                        # Rate row, not an amount -- except in
                        # a share column, where a Tax/Shipping
                        # percent is a composition component
                        # that adds into the 100% total.
                        continue
                    if other.formula and other.value is None:
                        # An uncached formula above may still be
                        # re-evaluable (CSV totals, =A1*B1 rows).
                        evaluated, _ = _eval_formula(
                            other.formula, sheet, ordered,
                            by_col, by_row)
                        if isinstance(evaluated, str):
                            evaluated = 0.0  # "" ignored by SUM
                        elif not isinstance(
                                evaluated, (int, float)) or \
                                isinstance(evaluated, bool):
                            evaluated = None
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
                        _prev_t = _prev_in(
                            _sorted_total_rows,
                            segment_start, r)
                        if cur and not (
                                is_subtotal and _prev_t
                                and other.row < _prev_t):
                            currencies.add(cur)
                        # Currency in an adjacent column:
                        # a,USD,100 / b,EUR,100 / Total,,200.
                        _prev_t2 = _prev_in(
                            _sorted_total_rows,
                            segment_start, r)
                        if is_subtotal and _prev_t2 and \
                                other.row < _prev_t2:
                            continue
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
                        r"(?:^|[_\s(])(USD|EUR|GBP|JPY|TWD|CNY|"
                        r"HKD|AUD|CAD|CHF|NTD|RMB)\s*\)?$",
                        header_text_col, re.IGNORECASE)
                    if suffix:
                        header_cur = normalize_currency(suffix.group(1))
                if header_cur:
                    currencies.add(header_cur)
                if unknown:
                    continue
                if "¥" in currencies and currencies & {"JPY", "CNY"}:
                    currencies.discard("¥")  # ¥ is JPY or CNY
                if len(currencies) > 1 and header_cur:
                    # amount_TWD over USD+TWD rows is a converted
                    # column, not an unverified mix: the foreign
                    # rows were converted into the header
                    # currency at a rate this checker cannot
                    # see, but the total must at least cover
                    # the same-currency rows.
                    same = sum(
                        o.number for o in _col_slice(
                            col, segment_start, r)
                        if True
                        and o.row not in total_rows
                        and o.number is not None
                        and (currency_of(o.value)
                             or o.format_currency) == header_cur)
                    if target + 0.01 >= same:
                        verdict = "ok"
                    else:
                        verdict = (len(above), same)
                    break
                if len(currencies) > 1:
                    verdict = ("mixed", currencies)
                    break
                candidates = [above, above_no_year, visible, non_text]
                _segment_ids = set()
                # Signed composition: Subtotal/Discount/Tax rows
                # and A/Discount/Total deduct the discount row;
                # the bare sum must not make a wrong total clean.
                signed = []
                percent_row = False
                last_total = _prev_in(
                    _sorted_total_rows, segment_start, r)
                total_label_text = normalize_label(
                    label.value).casefold() if label else ""
                contextual_ok = bool(
                    _NET_LABEL.search(total_label_text)
                    or last_total is not None
                    or bisect.bisect_left(_ctx_flag_rows, r) > 0)
                _sal_lo = bisect.bisect_left(
                    _salary_flag_rows, last_total or 0)
                salary_ok = bool(_SALARY_CONTEXT.search(
                    total_label_text)) or (
                    _sal_lo < len(_salary_flag_rows)
                    and _salary_flag_rows[_sal_lo] < r)
                inventory_ctx = bool(re.search(
                    r"庫存|stock|inventory", total_label_text)) or \
                    bisect.bisect_left(_inv_flag_rows, r) > 0
                tax_pct_base = None
                excl_tax = bool(_EXCL_TAX.search(total_label_text))
                excl_seen = False
                _ship_before_tax = 0.0
                _tax_rate_after_ship = 0.0
                _unknown_pct_delta = 0.0
                _pending_pct = []
                _part_scaled = False
                _base_excluded = False
                _cap_value = None
                _floor_value = None
                cumulative = False
                _prev_total_value = None
                _segment_signed = []
                # Cumulative detection needs the raw segment rows
                # that the signed builder below skips (they are
                # already inside their subtotal).
                _pre_prev, _pre_seg = None, []
                _tb_i = bisect.bisect_left(_sorted_total_rows, r)
                _pre_start = (_sorted_total_rows[_tb_i - 2]
                              if _tb_i >= 2
                              and _sorted_total_rows[_tb_i - 2]
                              > segment_start
                              else segment_start)
                for _o in _col_slice(col, _pre_start - 1
                                     if _pre_start > segment_start
                                     else segment_start, r):
                    if _o.row in header_rows:
                        continue
                    _v = _o.number
                    if _v is None:
                        continue
                    if _o.row in total_rows:
                        _tl = label_of(_o.row)
                        _tt = normalize_label(
                            _tl.value).casefold() if _tl else ""
                        _seg = [
                            -abs(_sv) if _is_subtractive(
                                _sl, True, salary_ok, _tt)
                            or _expense_deducts(_tt, _sl)
                            else _sv
                            for _sv, _sl in _pre_seg]
                        if _pre_prev is not None and _seg \
                                and _tol(_v, _pre_prev
                                         + sum(_seg),
                                         len(_seg) + 1) \
                                and not _tol(_v, sum(_seg),
                                             len(_seg)):
                            cumulative = True
                        _pre_prev, _pre_seg = _v, []
                    else:
                        _lc = label_of(_o.row)
                        _ll = normalize_label(_lc.value).casefold() \
                            if _lc else ""
                        _pre_seg.append((_v, _ll))
                for other in _col_slice(
                        col,
                        last_total - 1 if (_many_totals
                                           and last_total)
                        else segment_start, r):
                    if other.row in header_rows:
                        continue
                    if other.row <= segment_start:
                        continue
                    if last_total is not None and \
                            other.row < last_total and \
                            other.row not in total_rows and not (
                                isinstance(other.value, str)
                                and re.search(
                                r"%[)）]?$",
                                other.value.strip())):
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
                    if not isinstance(value, (int, float)) \
                            or isinstance(value, bool):
                        continue  # "" / text: SUM ignores it
                    label_cell = label_of(other.row)
                    row_label = normalize_label(
                        label_cell.value).casefold() \
                        if label_cell is not None else ""
                    if re.search(
                            r"最低收費|最低運費|"
                            r"minimum\s+(?:freight\s+)?charge",
                            row_label) and re.search(
                            r"運費|freight", total_label_text):
                        _floor_value = value
                        _base_excluded = True
                        continue  # floor: max(parts, minimum)
                    if re.search(
                            r"代收貨款|代收金額|"
                            r"cash\s+on\s+delivery|"
                            r"(?<![a-z])cod(?![a-z])",
                            row_label, re.IGNORECASE) \
                            and not re.search(
                                r"手續費|fee", row_label,
                                re.IGNORECASE) and re.search(
                                r"運費|freight",
                                total_label_text):
                        _base_excluded = True
                        continue  # COD collected, not freight
                    if re.search(
                            r"計費重|計費重量|chargeable\s+weight|"
                            r"每公斤|運費單價|"
                            r"freight\s+rate\s+per\s+kg|"
                            r"rate\s+per\s+kg",
                            row_label, re.IGNORECASE) \
                            and re.search(
                                r"運費|freight",
                                total_label_text):
                        _base_excluded = True
                        continue  # weight/rate inputs, not sums
                    if re.search(
                            r"自付上限|oop\s+maximum|"
                            r"out[-\s]of[-\s]pocket\s+maximum",
                            row_label) and re.search(
                            r"自付|patient|oop|out[-\s]of",
                            total_label_text):
                        _cap_value = value
                        continue  # cap truncates, not adds
                    if re.search(r"toward\s+degree|畢業總學分",
                                 total_label_text) and re.search(
                            r"attempted|修習", row_label):
                        _base_excluded = True
                        continue  # attempted is a memo row
                    if _PREMIUM_BASE.match(row_label) and sum(
                            1 for _sr in _premium_share_rows
                            if segment_start < _sr < r) >= 2:
                        # Premium base, not a share: 總額
                        # is the shares alone.
                        _base_excluded = True
                        continue
                    if re.search(
                            r"淨(?:現金)?(?:流出|流入)|"
                            r"net\s+(?:cash\s+)?(?:out|in)flows?",
                            total_label_text) and re.search(
                            r"流出|流入|outflows?|inflows?|"
                            r"現金支出|現金收入|payments?|"
                            r"receipts?", row_label):
                        # Signed flow components (流出 -1000)
                        # contribute their magnitude under a
                        # net-flow magnitude total.
                        value = abs(value)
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
                        _RATE_LABEL.search(row_label)
                        or ("%" in row_label
                            and abs(value) <= 100))
                    _label_pct = re.search(
                        r"(\d+(?:\.\d+)?)\s*%", row_label)
                    if rate_labelled and "%" in row_label \
                            and not _label_pct and not re.search(
                                r"\brate\b|率", row_label) \
                            and abs(value) > 1:
                        # "Tax%,15" in an amount column is the
                        # computed amount; a rate would be
                        # written 15% / 0.15 / under Tax rate.
                        rate_labelled = False
                    if rate_labelled and _label_pct and signed:
                        # "Tax 5%,15" under Subtotal 300: 15 is
                        # the computed amount (5% of 300), not
                        # a 15% rate. A bare rate value equals
                        # the labelled percent (5) or fraction.
                        _pct = float(_label_pct.group(1))
                        _base = sum(signed)
                        _prefixes = [sum(signed[:i + 1])
                                     for i in range(len(signed))]
                        if _base and any(_tol(
                                abs(value),
                                abs(_b) * _pct / 100.0, 2)
                                for _b in _prefixes) \
                                and not _tol(abs(value), _pct, 1) \
                                and not _tol(
                                    abs(value), _pct / 100.0, 1):
                            rate_labelled = False
                    is_pct = (isinstance(other.value, str)
                              and bool(re.search(r"%[)）]?$", other.value.strip()))) \
                        or other.is_percent_format \
                        or (rate_labelled and signed and value != 0)
                    pct_value = value
                    if is_pct and not other.is_percent_format and \
                            not (isinstance(other.value, str)
                                 and re.search(
                                     r"%[)）]?$",
                                     other.value.strip())) and \
                            abs(value) > 1:
                        pct_value = value / 100.0
                    _ps = _label_scale(row_label)
                    if _ps > 1 and not is_pct:
                        # Part-label scale (營收（萬元）,10):
                        # the part is stated in 萬元 while the
                        # total is plain; scale it (relative to
                        # any column-header scale) or the sum
                        # contradicts itself. Row orientation
                        # already scales via the header.
                        value = value * _ps / _label_scale(
                            header_text.get(col, ""))
                        _part_scaled = True
                    subtractive_row = _is_subtractive(
                        row_label, contextual_ok, salary_ok,
                        total_label_text) or (
                        inventory_ctx and re.search(
                            r"\bsold\b|damaged|spoilage|shrinkage|usage|purchase\s+returns?|進貨退回|採購退回|"
                        r"write-?offs?|transfers? out|耗損|"
                            r"銷貨|出貨|損壞|報廢|盤虧", row_label))
                    if re.search(r"gross profit|毛利",
                                 total_label_text) and \
                            re.search(
                                r"cogs|cost of (?:goods|sales|revenue)|^cost$|銷貨成本|營業成本|^成本$",
                                row_label):
                        subtractive_row = True
                    if _expense_deducts(total_label_text,
                                        row_label):
                        subtractive_row = True
                    if _is_closing_label(total_label_text) \
                            and re.search(
                                r"credits?(?!\s+(?:notes?|applied|card|balance))|貸方(?!餘額)|存入", row_label,
                                re.IGNORECASE) and not re.search(
                                r"receivables?|應收", total_label_text):
                        subtractive_row = False
                    if inventory_ctx and re.search(
                            r"returns?\b|退貨入庫|銷貨退回|銷退",
                            row_label) and not _RETURN_COST.search(
                            row_label) and not re.search(
                            r"purchase returns?|進貨退回",
                            row_label):
                        # Returned goods go back into stock.
                        subtractive_row = False
                    if re.search(
                            r"實領|net\s+pay|take[-\s]home",
                            total_label_text) and re.search(
                            r"employer|雇主|公司提撥|公司負擔",
                            row_label, re.IGNORECASE):
                        continue  # employer cost, not deducted
                    if excl_tax and other.row not in total_rows \
                            and _excluded_component(
                                total_label_text, row_label):
                        # Total excl. tax: the tax row is shown
                        # for information; it neither adds nor
                        # deducts. Including it is the cheat.
                        excl_seen = True
                        continue
                    _next_label = ""
                    for _no in _col_iter(col, other.row, r):
                        if _no.number is not None:
                            _nl = label_of(_no.row)
                            _next_label = normalize_label(
                                _nl.value).casefold() if _nl else ""
                            # Two rate rows before one amount
                            # row (營業稅率/附加稅率/稅額): look
                            # through intervening rate rows to
                            # the amount row they describe.
                            if re.search(r"rate|率", _next_label) \
                                    and isinstance(_no.value, str) \
                                    and _no.value.strip().endswith(
                                        "%"):
                                continue
                            break
                    _stem = re.sub(
                        r"rate|率|%|年|annual", "", row_label).strip()
                    _rate_amount_pair = bool(
                        is_pct and _RATE_WORDS.search(row_label)
                        and _next_label and (
                            (_stem and _stem in _next_label)
                            or (re.search(r"tax|稅|surcharge|附加",
                                          row_label)
                                and re.search(r"稅額|稅金|tax",
                                              _next_label))
                            or (re.search(r"discount|折扣",
                                          row_label)
                                and re.search(r"discount|折扣",
                                              _next_label))
                            or (re.search(r"interest|利率|利息",
                                          row_label)
                                and re.search(r"interest|利息",
                                              _next_label))))
                    if _rate_amount_pair:
                        continue  # amount row composes; rate is info
                    if is_pct and other.row not in total_rows \
                            and not signed and not _share_col \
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
                                 or not row_label) \
                            and signed \
                            and not is_share_col(
                                col, header_text.get(col, "")):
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
                                base * abs(pct_value)
                        if tax_like and _ship_before_tax:
                            _tax_rate_after_ship += pct_value
                        delta = base * abs(pct_value) * (
                            -1 if sign < 0 else 1)
                        signed.append(delta)
                        _segment_signed.append(delta)
                        percent_row = True
                    elif subtractive_row and not _share_col:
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
                if _is_decrease_total(total_label_text) \
                        and signed and sum(signed) < 0:
                    # 淨減少/Net decrease: positive magnitude,
                    # negate the composed signed sum (see
                    # _is_decrease_total). Authoritative: the
                    # bare signed sum (-600) is the trap.
                    # Unsigned outflow components already sum
                    # to the magnitude and stay as they are.
                    signed = [-v for v in signed]
                _ded_subtotal = bool(
                    _DEDUCTION_SUBTOTAL.match(
                        total_label_text))
                if _ded_subtotal and signed and all(
                        v <= 0 for v in signed):
                    # 扣款總額/Total deductions is the
                    # magnitude of its deduction rows, which
                    # the signed builder stored negative.
                    signed = [-v for v in signed]
                if _cap_value is not None and signed and \
                        sum(signed) > _cap_value:
                    signed = [_cap_value]
                    _base_excluded = True
                if _floor_value is not None and signed and \
                        sum(signed) < _floor_value:
                    signed = [_floor_value]
                    _base_excluded = True
                signed_authoritative = _part_scaled or (
                    _base_excluded and bool(signed)) or (
                    _ded_subtotal and bool(signed)) or (
                    (len(signed) >= 2 and (
                        any(v < 0 for v in signed)
                        or percent_row))
                    or excl_seen or cumulative
                    or (_is_decrease_total(total_label_text)
                        and bool(signed))) \
                    and not (re.search(
                        r"gross|毛額|總額未扣", total_label_text)
                        and not re.search(
                            r"gross (?:profit|pay|sales|revenue|margin)",
                            total_label_text)
                        and not any(
                            re.search(
                                r"ingredient|food\s+cost|waste|"
                                r"spoilage|cogs",
                                normalize_label(
                                    label_of(o.row).value
                                ).casefold()
                                if label_of(o.row) else "")
                            for o in _col_slice(
                                col, segment_start, r)
                            if o.number is not None))
                # Parallel section totals (Total Assets then
                # Total Liabilities then Total Equity, then
                # Total Liabilities and Equity; 負債總計 then
                # 權益總計, then 負債及權益總計): a section
                # total sums only its own components, never
                # the previous section's total; a combined
                # total sums the named section totals. With
                # no components shown it cannot be verified.
                _parallel = False
                _combined = None
                if last_total is not None:
                    _lt = label_of(last_total)
                    _lt_text = normalize_label(
                        _lt.value).casefold() if _lt else ""
                    _sec = _section_name(total_label_text)
                    _prev_sec = _section_name(_lt_text)
                    _parts = _combined_sections(_sec)
                    if _parts and all(
                            part in _BS_SECTIONS
                            for part in _parts):
                        _named = []
                        for _trow in sorted(total_rows):
                            if _trow >= r:
                                continue
                            _tlab = label_of(_trow)
                            _tsec = _section_name(
                                _tlab.value) if _tlab else None
                            if _tsec in _parts:
                                _tc = sheet.get(_trow, col)
                                _vals = ([_tc.number]
                                         if _tc is not None
                                         and _tc.number is not None
                                         else [])
                                if _vals:
                                    _named.append(_vals[0])
                        if len(_named) >= 2:
                            _combined = _named
                    _act = _cashflow_activity(total_label_text)
                    _prev_act = _cashflow_activity(_lt_text)
                    _seg_has = any(
                        o.row not in total_rows
                        and o.number is not None
                        for o in _col_slice(col, last_total, r))
                    if _combined is None and _act and _prev_act \
                            and _act != _prev_act and (
                                _seg_has or not re.search(
                                    r"provided\s+by|used\s+in",
                                    total_label_text)) and (
                                _seg_has or not
                                _is_decrease_total(
                                    total_label_text)):
                        _parallel = True
                    elif _combined is None and _sec and _prev_sec \
                            and _sec != _prev_sec and (
                                (_sec in _BS_SECTIONS
                                 and _prev_sec in _BS_SECTIONS)
                                or (re.search(
                                    r"[一-鿿]", _sec)
                                    and _sec not in _prev_sec
                                    and _prev_sec not in _sec)):
                        _parallel = True
                if _combined is not None:
                    signed = _combined
                    candidates = [signed]
                    signed_authoritative = True
                elif _parallel:
                    _segment = [
                        -abs(o.number) if _is_subtractive(
                            normalize_label(
                                label_of(o.row).value).casefold()
                            if label_of(o.row) else "",
                            True, salary_ok, total_label_text)
                        or _expense_deducts(
                            total_label_text,
                            normalize_label(
                                label_of(o.row).value).casefold()
                            if label_of(o.row) else "")
                        else o.number
                        for o in _col_slice(col, last_total, r)
                        if o.row not in total_rows
                        and o.row not in header_rows
                        and o.number is not None]
                    if not _segment:
                        verdict = "ok"
                        break
                    if _ded_subtotal and all(
                            v <= 0 for v in _segment):
                        _segment = [-v for v in _segment]
                    signed = _segment
                    candidates = [signed]
                    signed_authoritative = True
                elif signed_authoritative:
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
                parts = []
                if not (_many_totals and is_subtotal):
                    for row in _sorted_total_rows[
                            bisect.bisect_right(
                                _sorted_total_rows, segment_start):
                            bisect.bisect_left(
                                _sorted_total_rows, r)]:
                        _pc = sheet.get(row, col)
                        if _pc is not None \
                                and _pc.number is not None:
                            parts.append(_pc.number)
                if cumulative and parts:
                    parts = parts[-1:]
                if len(parts) >= 2 and not signed_authoritative:
                    candidates.append(parts)
                # Summary block: Subtotal, then Tax/Shipping
                # rows, then Total. The total composes the last
                # subtotal plus the rows after it, not the raw
                # inputs and not the tax row alone.
                prev_total = last_total
                if prev_total is not None and not is_subtotal:
                    block = [c.number for c in _col_slice(
                                 col, prev_total - 1, prev_total + 1)
                             if c.number is not None]
                    block += [c.number for c in _col_slice(
                                  col, prev_total, r)
                              if c.number is not None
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
                # Multi-section sheets: the second Subtotal (or
                # a second bare Total/合計 in a parallel
                # section) sums only its own section (rows
                # after the previous total row), not every
                # number above it. A text-only heading row
                # between the totals makes the segment
                # authoritative; without one the segment is
                # one candidate beside the composed total.
                if is_subtotal or re.fullmatch(
                        r"totals?|合計|總計|总计|合计",
                        total_label_text):
                    prev = last_total
                    if prev is not None:
                        segment = []
                        for o in _col_slice(col, prev, r):
                            if o.number is not None \
                                    and o.row not in header_rows:
                                seg_label = label_of(o.row)
                                seg_text = normalize_label(
                                    seg_label.value).casefold() \
                                    if seg_label else ""
                                segment.append(
                                    -abs(o.number)
                                    if _is_subtractive(
                                        seg_text, True, salary_ok,
                                        total_label_text)
                                    else o.number)
                        if segment and not _part_scaled and not (
                                signed_authoritative and any(
                                    v < 0 for v in segment)
                                and segment != signed):
                            _heading = any(
                                prev < hrow < r
                                and not any(
                                    o.number is not None
                                    or o.formula
                                    for o in by_row.get(hrow, ()))
                                and any(
                                    isinstance(o.value, str)
                                    and parse_number(
                                        o.value,
                                        sheet.decimal_comma)
                                    is None
                                    and not is_total_label(o.value)
                                    for o in by_row.get(hrow, ()))
                                for hrow in range(prev + 1, r))
                            if _heading and not is_subtotal:
                                candidates = [segment]
                            else:
                                candidates.append(segment)
                            # A one-item segment is still this
                            # subtotal's segment (Suma header
                            # sheets lost it to the len>=2 gate).
                            _segment_ids.add(id(segment))
                # Total at the top: amounts below it.
                if len(above_no_year) < 1 \
                        and not signed_authoritative \
                        and re.fullmatch(
                            r"(?:(?:grand|net|gross|overall|"
                            r"combined)\s*)?"
                            r"totals?"
                            r"(?:\s+(?:amount|sum|value|sales|"
                            r"revenue|income|payment))?"
                            r"(?:\s*\([^)]*\))?\s*[:：]?"
                            r"|合計|總計|总计|合计|含稅總額|含稅總計|含稅金額"
                            r"|(?:overall|combined|net\s+sales)",
                            total_label_text):
                    _next_hdr_b = next(
                        (h for h in _sorted_header_rows
                         if h > r), 10 ** 9)
                    below, _below_signed, _below_semantic = \
                        [], [], False
                    for o in _col_slice(col, r, _next_hdr_b):
                        if o.number is None:
                            continue
                        _bl0 = label_of(o.row)
                        if below and o.row in total_rows \
                                and _bl0 and re.fullmatch(
                                    r"totals?|合計|總計|总计|合计",
                                    normalize_label(
                                        _bl0.value).casefold()):
                            # A bare grand total below a
                            # top total restates the same
                            # components; it is not another
                            # component of the top total.
                            break
                        below.append(o.number)
                        _bl = label_of(o.row)
                        _bt = normalize_label(
                            _bl.value).casefold() if _bl else ""
                        _bs = _label_scale(_bt)
                        _bv = o.number * (_bs / _label_scale(
                            header_text.get(col, ""))
                            if _bs > 1 else 1)
                        if _bs > 1 or _is_subtractive(
                                _bt, True, salary_ok,
                                total_label_text):
                            _below_semantic = True
                        _below_signed.append(
                            -abs(_bv) if _is_subtractive(
                                _bt, True, salary_ok,
                                total_label_text) else _bv)
                    if len(below) >= 2:
                        candidates.append(
                            _below_signed if _below_semantic
                            else below)
                if not _part_scaled and not signed_authoritative and above_no_year \
                        and not cell.is_percent_format \
                        and is_share_col(
                            col, header_text.get(col, "")) \
                        and all(0 <= v <= 1 for v in above_no_year):
                    # Share fractions 0.4 + 0.6 labelled Total 100.
                    # A percent-formatted Total storing 100
                    # displays 10000%, not 100%: no rescale.
                    candidates.append(
                        [v * 100 for v in above_no_year])
                if not signed_authoritative and signed and \
                        last_total is not None and \
                        bisect.bisect_left(
                            _sorted_total_rows, r) == 1:
                    candidates.append(signed)
                # A Cumulative component row is already the
                # running total: a plain Total below it equals
                # that value, never the sum double-counting it.
                _cum_rows = []
                if not _part_scaled and re.fullmatch(
                        r"totals?|合計|總計|总计|合计",
                        total_label_text):
                    if col not in _cum_col_cache:
                        _cum_col_cache[col] = [
                            o for o in _column_cells(col)
                            if o.row not in total_rows
                            and o.row not in header_rows
                            and o.number is not None
                            and label_of(o.row) is not None
                            and _metric_kind(normalize_label(
                                label_of(o.row).value))
                            == "cumulative"]
                    _cum_rows = [
                        o for o in _cum_col_cache[col]
                        if segment_start < o.row < r]
                if _cum_rows and not any(
                        o.row > _cum_rows[-1].row
                        and o.row not in total_rows
                        and o.row not in header_rows
                        and o.number is not None
                        for o in _col_slice(
                            col, _cum_rows[-1].row, r)):
                    candidates = [[_cum_rows[-1].number]]
                usable = [c for c in candidates if len(c) >= 1]
                if not usable or max(len(c) for c in usable) < 1:
                    continue
                if is_share_col(col, header_text.get(col, "")):
                    # Percent-points (33.3) round at 0.05/row;
                    # fractions (0.333) at 0.0005/row.
                    if col not in _pct_written_cache:
                        _pct_written_cache[col] = any(
                            o.number is not None
                            and o.row not in total_rows
                            and (o.is_percent_format or (
                                isinstance(o.value, str)
                                and o.value.strip()[-1:] == "%"))
                            for o in by_col.get(col, ()))
                    _pct_written = _pct_written_cache[col]
                    scale = 0.0005 if _pct_written or not (
                        above_no_year
                        and max(above_no_year) > 1) else 0.05
                    share_tol = min(
                        scale * max(len(above_no_year), 1)
                        + scale / 5, 0.5 if scale > 0.001 else 0.005)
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
                       or c is signed or c is visible
                       or id(c) in _segment_ids):
                    if visible and above and \
                            _tol(target, sum(visible), len(visible)) \
                            and not _tol(target, sum(above), len(above)):
                        verdict = ("hidden", None)
                    elif not cell.formula and visible and above \
                            and len(visible) < len(above) \
                            and _tol(target, sum(above),
                                     len(above)) \
                            and not _tol(target, sum(visible),
                                         len(visible)):
                        # Constant total silently includes
                        # hidden rows: disclose like the
                        # visible-only case (hidden 0 stays
                        # clean via the visible-sum test).
                        verdict = ("hidden-included", None)
                    else:
                        verdict = "ok"
                    break
                if signed_authoritative or (
                        signed and last_total is not None
                        and bisect.bisect_left(
                            _sorted_total_rows, r) == 1):
                    verdict = (len(signed), sum(signed))
                    break
                if len(parts) >= 2:
                    # Grand total over section subtotals only
                    # (負債總計+權益總計=負債及權益總計): no raw
                    # inputs above, but the subtotals compose it.
                    verdict = (len(parts), sum(parts))
                    break
                below_candidates = [c for c in usable
                                    if len(c) >= 2]
                if not above_no_year and below_candidates \
                        and not any(
                            _tr > r and label_of(_tr) and
                            re.search(
                                r"surplus|deficit|結餘|餘絀|"
                                r"total\s+(?:revenue|expenses|"
                                r"income|donations)",
                                normalize_label(
                                    label_of(_tr).value),
                                re.IGNORECASE)
                            for _tr in _sorted_total_rows):
                    # Top-placed total over components below;
                    # a later total row (Total expenses,
                    # Surplus) means this is a section total,
                    # not the invoice-on-top shape.
                    verdict = (len(below_candidates[0]),
                               sum(below_candidates[0]), "below")
                    break
                if len(above_no_year) >= 1:
                    verdict = (len(above_no_year), sum(above_no_year))
                    break
            if verdict == "hidden" or (isinstance(verdict, tuple)
                    and verdict and verdict[0] == "hidden"):
                findings.append(Finding(
                    "warning", "hidden-in-aggregate", sheet.name,
                    cell.ref,
                    "labelled total matches only the visible rows; "
                    "hidden rows above it are excluded"))
            elif isinstance(verdict, tuple) and verdict \
                    and verdict[0] == "hidden-included":
                findings.append(Finding(
                    "warning", "hidden-in-aggregate", sheet.name,
                    cell.ref,
                    "labelled total includes hidden rows above "
                    "it; hidden values still count"))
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
        if cell.is_date_format and isinstance(
                cell.value, (int, float)) \
                and not isinstance(cell.value, bool) \
                and abs(cell.value) <= 10:
            return cell.value * 24  # time serial, in hours
        if not isinstance(cell.value, str) or cell.formula:
            return None
        _hm = re.fullmatch(
            r"([+-]?)(\d+(?:\.\d+)?)\s*h(?:ours?|rs?)?"
            r"(?:\s*(\d+(?:\.\d+)?)\s*m(?:in(?:utes?)?)?)?",
            cell.value.strip(), re.IGNORECASE)
        if _hm:
            sign = -1 if _hm.group(1) == "-" else 1
            return sign * (float(_hm.group(2)) +
                           float(_hm.group(3) or 0) / 60)
        match = re.fullmatch(
            r"([+-]?)(\d+):([0-5]\d)(?::([0-5]\d))?",
            cell.value.strip())
        if not match:
            return None
        sign = -1 if match.group(1) == "-" else 1
        return sign * (int(match.group(2))
                       + int(match.group(3)) / 60
                       + int(match.group(4) or 0) / 3600)

    _clock_hdr = re.compile(
        r"clock|shift|timezone|time\s*zone|打卡|上班|下班|"
        r"時區|时区|start|end|開始|开始|結束|结束",
        re.IGNORECASE)
    for r in sorted(total_rows):
        for cell in by_row.get(r, ()):
            if _clock_hdr.search(
                    header_text.get(cell.col, "")):
                continue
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
            _clock = {}
            for o in by_col.get(cell.col, ()):
                if o.row >= r or o.row in total_rows:
                    continue
                _d = duration_of(o)
                if _d is None:
                    continue
                _lab = label_of(o.row)
                _lt = normalize_label(
                    _lab.value).casefold() if _lab else ""
                if re.search(r"上班|開始|开始|start|clock\s*in|"
                             r"打卡上班|進場|入場", _lt):
                    _clock["start"] = _d
                elif re.search(r"下班|結束|结束|end|clock\s*out|"
                               r"打卡下班|離場|退場", _lt):
                    _clock["end"] = _d
            if "start" in _clock and "end" in _clock:
                _diff = _clock["end"] - _clock["start"]
                if _diff < 0:
                    _diff += 24
                candidates = [[_diff]]
            else:
                candidates = [c for c in (above, segment)
                              if len(c) >= 2]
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
            and not is_stat_label(cell.value)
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
            _hdr_d = {o.col: o.value
                      for o in by_row.get(header_row, ())
                      if isinstance(o.value, str)}
            left_cells_d = [o for o in by_row.get(cell.row, ())
                            if o.col < c and not _clock_hdr.search(
                                _hdr_d.get(o.col, ""))]
            left_durations = [duration_of(o) for o in left_cells_d]
            left_durations = [d for d in left_durations
                              if d is not None]
            header_by_col_d = {
                o.col: o.value for o in by_row.get(header_row, ())
                if isinstance(o.value, str)}
            subtotal_cols_d = [
                o.col for o in left_cells_d
                if is_total_label(header_by_col_d.get(o.col, ""))
                and _SUBTOTAL_WORDS.search(
                    header_by_col_d.get(o.col, ""))]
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
        and (_WEIGHTED_LABEL.search(normalize_label(cell.value))
             or (is_total_label(cell.value)
                 and not is_stat_label(cell.value))
             or (re.fullmatch(
                    r"unit\s+cost|單位成本|单位成本",
                    normalize_label(cell.value).strip(),
                    re.IGNORECASE)
                 and any(isinstance(o.value, str)
                         and o.col < cell.col
                         and _COST_COMPONENT.search(o.value)
                         for o in by_row[row]))
             or (_is_closing_label(cell.value)
                 and any(isinstance(o.value, str)
                         and o.col < cell.col
                         and (_is_opening_label(o.value)
                              or _BUDGET_ANCHOR.match(
                                  normalize_label(o.value)))
                         and _anchor_matches(o.value,
                                             cell.value)
                         for o in by_row[row])))
        and sum(1 for o in by_row[row]
                if isinstance(o.value, str)
                and parse_number(o.value, sheet.decimal_comma)
                is None) >= 2})
    # Running-balance column (Date,Debit,Credit,Balance /
    # 項目,金額,餘額): each balance is the previous balance
    # plus this row's movement, not a row total of the cells
    # to its left. Verify the chain and keep it out of the
    # row-total pass below.
    _balance_cols = set()
    for row in sorted(by_row):
        headers = {o.col: normalize_label(o.value).casefold()
                   for o in by_row[row]
                   if isinstance(o.value, str)
                   and parse_number(o.value,
                                    sheet.decimal_comma) is None}
        if len(headers) < 2:
            continue
        for col, text in headers.items():
            if not re.fullmatch(
                    r"balance|running balance|餘額|結餘|"
                    r"帳戶餘額|累計餘額", text):
                continue
            movement = {}
            for o_col, o_text in headers.items():
                if o_col >= col:
                    continue
                if re.search(r"debit|借方|存入|收入|流入",
                             o_text):
                    movement[o_col] = 1
                elif re.search(r"credit|貸方|提款|支出|流出",
                               o_text):
                    movement[o_col] = -1
                elif re.search(r"amount|金額|增減|變動|movement",
                               o_text):
                    movement[o_col] = 1
            data = [o for o in by_col.get(col, ())
                    if o.row > row and o.number is not None
                    and o.row not in total_rows]
            if not movement or len(data) < 2:
                continue
            _balance_cols.add((col, row))
            # Debit-normal and credit-normal ledgers flip the
            # debit/credit signs; either consistent chain is
            # clean, only a chain matching neither flags.
            _chains = []
            for _flip in (1, -1):
                _errors = []
                prev = None
                for cell in data:
                    delta = 0.0
                    seen_movement = False
                    for o_col, sign in movement.items():
                        other = sheet.get(cell.row, o_col)
                        if other is not None \
                                and other.number is not None:
                            _sign = sign * _flip
                            delta += _sign * abs(other.number) \
                                if _sign < 0 else other.number
                            seen_movement = True
                    if prev is not None and seen_movement:
                        expected = prev + delta
                        if not _tol(cell.number, expected, 2):
                            _errors.append(Finding(
                                "error", "total-mismatch",
                                sheet.name, cell.ref,
                                f"running balance is "
                                f"{_fmt(cell.number)} but the "
                                f"previous balance "
                                f"{_fmt(prev)} plus this row's "
                                f"movement {_fmt(delta)} is "
                                f"{_fmt(expected)}"))
                    prev = cell.number
                _chains.append(_errors)
            findings.extend(min(_chains, key=len))
    header_total_cols = [
        (c, row) for c, row in header_total_cols
        if (c, row) not in _balance_cols]
    # Remaining-budget column （預算/實際/剩餘預算） is a
    # difference, not a row total of budget + actual:
    # verify budget - actual per row and keep it out of
    # the row-total pass (the column total still sums).
    for _hrow in sorted(by_row):
        _hdrs = {o.col: normalize_label(o.value).casefold()
                 for o in by_row[_hrow]
                 if isinstance(o.value, str)
                 and parse_number(o.value,
                                  sheet.decimal_comma) is None}
        if len(_hdrs) < 3:
            continue
        for _rc, _rt in _hdrs.items():
            if not _REMAINING_BUDGET.match(_rt):
                continue
            _bc = next((col for col, t in sorted(_hdrs.items())
                        if col < _rc and re.search(
                            r"預算|预算|budget", t)
                        and not _REMAINING_BUDGET.match(t)), None)
            _ac = next((col for col, t in sorted(_hdrs.items())
                        if col < _rc and re.search(
                            r"實際|实际|actual|執行金額|spent", t)),
                       None)
            if _bc is None or _ac is None:
                continue
            for _cell in by_col.get(_rc, ()):
                if _cell.row <= _hrow or _cell.number is None:
                    continue
                _b = sheet.get(_cell.row, _bc)
                _a = sheet.get(_cell.row, _ac)
                if _b is None or _a is None or \
                        _b.number is None or _a.number is None:
                    continue
                _exp = _b.number - _a.number
                if not _tol(_cell.number, _exp, 2):
                    findings.append(Finding(
                        "error", "total-mismatch", sheet.name,
                        _cell.ref,
                        f"remaining budget is "
                        f"{_fmt(_cell.number)} but budget "
                        f"{_fmt(_b.number)} minus actual "
                        f"{_fmt(_a.number)} is {_fmt(_exp)}"))
    header_total_cols = [
        (c, row) for c, row in header_total_cols
        if not _REMAINING_BUDGET.match(
            normalize_label(
                next((o.value for o in by_row.get(row, ())
                      if o.col == c
                      and isinstance(o.value, str)), "")))]
    # Net income between Opening equity/retained earnings
    # and Closing equity/retained earnings is a rollforward
    # component column, not a row total of the opening
    # balance (column orientation already treats it so).
    def _ni_component(c, row):
        headers = {o.col: normalize_label(o.value).casefold()
                   for o in by_row.get(row, ())
                   if isinstance(o.value, str)}
        if not re.search(r"net\s+(?:income|profit)|淨利|"
                         r"本期淨利|earnings",
                         headers.get(c, "")):
            return False
        opening = any(
            col < c and _is_opening_label(text) and re.search(
                r"equity|retained|權益|保留盈餘|股本|capital",
                text)
            for col, text in headers.items())
        closing = any(
            col > c and re.search(
                r"closing|ending|期末|total\s+equity|權益總計",
                text) and re.search(
                r"equity|retained|權益|保留盈餘", text)
            for col, text in headers.items())
        return opening and closing
    header_total_cols = [
        (c, row) for c, row in header_total_cols
        if not _ni_component(c, row)]

    def _net_at_left(c, row):
        headers = {o.col: o.value for o in by_row.get(row, ())
                   if isinstance(o.value, str)
                   and parse_number(o.value,
                                    sheet.decimal_comma) is None}
        if not headers:
            return False
        first = min(headers)
        if c == first:
            return False
        return bool(re.search(
            r"net|overall|combined|total|總計|合計|總額|淨",
            normalize_label(headers[first]), re.IGNORECASE)) \
            and not re.search(
                r"gross|毛額",
                normalize_label(headers[first]),
                re.IGNORECASE) and any(
            col > c and not is_total_label(text)
            for col, text in headers.items())

    for _row in sorted(by_row):
        _headers = {o.col: o.value for o in by_row[_row]
                    if isinstance(o.value, str)
                    and parse_number(o.value,
                                     sheet.decimal_comma) is None}
        if len(_headers) < 3:
            continue
        _first = min(_headers)
        if not is_total_label(_headers[_first]) or not re.search(
                r"net|overall|combined|total|總計|合計|總額|淨",
                normalize_label(_headers[_first]),
                re.IGNORECASE) or re.search(
                r"gross|毛額",
                normalize_label(_headers[_first]),
                re.IGNORECASE):
            continue
        if not any(not is_total_label(t)
                   for col, t in _headers.items()
                   if col > _first):
            continue
        for _data in by_col.get(_first, ()):
            if _data.row <= _row or _data.number is None:
                continue
            _parts = []
            for _col in sorted(_headers):
                if _col <= _first:
                    continue
                _cell = sheet.get(_data.row, _col)
                if _cell is None or _cell.number is None:
                    continue
                _hdr = normalize_label(
                    _headers[_col]).casefold()
                _v = _cell.number * _label_scale(_hdr)
                _parts.append(
                    -abs(_v) if _is_subtractive(
                        _hdr, True, False,
                        normalize_label(
                            _headers[_first]).casefold())
                    else _v)
            _claim = _data.number * _label_scale(
                normalize_label(_headers[_first]).casefold())
            if len(_parts) >= 2 and not _tol(
                    _claim, sum(_parts), len(_parts)):
                findings.append(Finding(
                    "error", "total-mismatch", sheet.name,
                    _data.ref,
                    f"row total is {_fmt(_claim)} but the "
                    f"numbers to its right add up to "
                    f"{_fmt(sum(_parts))}"))
    header_total_cols = [
        (c, row) for c, row in header_total_cols
        if not _net_at_left(c, row)]
    # Weighted-average row (加權平均價格 over qty/price
    # columns): verify sum(qty*price)/sum(qty) exactly over
    # this segment only -- never pairs from a previous
    # stacked table or a total row. Without identifiable
    # qty/price columns, verify only within the parts'
    # bounds (an out-of-bounds value is not clean).
    for row in sorted(by_row):
        label = label_of(row)
        if not label or not _WEIGHTED_LABEL.search(
                normalize_label(label.value)):
            continue
        values = [o for o in by_row[row]
                  if o.number is not None and o.col != label.col]
        if not values:
            continue
        cell = values[-1]
        _seg = max((h for h in header_rows if h < row),
                   default=0)
        # This segment's own headers win over the first
        # table's when the table is stacked.
        _headers = dict(header_text)
        if _seg:
            for o in by_row.get(_seg, ()):
                if isinstance(o.value, str) and parse_number(
                        o.value, sheet.decimal_comma) is None:
                    _headers[o.col] = normalize_label(
                        o.value).casefold()
        # The value sits under the price column in the row
        # shape; only the label column is excluded (a
        # weighted-average header never self-matches).
        qty_cols, price_cols = _weighted_candidates(
            _headers, exclude_col=label.col)
        expected = []
        for qty_col in qty_cols:
            for price_col in price_cols:
                pairs = []
                for o in by_col.get(qty_col, ()):
                    if not _seg < o.row < row \
                            or o.row in header_rows \
                            or o.row in total_rows \
                            or o.number is None:
                        continue
                    price = sheet.get(o.row, price_col)
                    if price is not None \
                            and price.number is not None:
                        pairs.append((o.number, price.number))
                if pairs and sum(q for q, _p in pairs):
                    expected.append((
                        sum(q * p for q, p in pairs)
                        / sum(q for q, _p in pairs),
                        len(pairs)))
        if expected:
            if not any(_tol(cell.number, exp, n)
                       for exp, n in expected):
                exp, n = min(expected, key=lambda e: abs(
                    e[0] - cell.number))
                findings.append(Finding(
                    "error", "total-mismatch", sheet.name,
                    cell.ref,
                    f"weighted average is {_fmt(cell.number)} "
                    f"but sum(qty*price)/sum(qty) over "
                    f"{n} rows is {_fmt(exp)}"))
            continue
        parts = [o.number for o in by_col.get(cell.col, ())
                 if _seg < o.row < row
                 and o.row not in header_rows
                 and o.row not in total_rows
                 and o.number is not None]
        if len(parts) >= 1:
            _ok, _expect = _metric_verdict(
                "bounded", cell.number, parts)
            if not _ok:
                findings.append(Finding(
                    "error", "total-mismatch", sheet.name,
                    cell.ref,
                    f"weighted average is {_fmt(cell.number)} "
                    f"but a weighted average of the "
                    f"{len(parts)} numbers above must be "
                    f"{_expect}"))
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
             if row > header_row),
            default=None)
        # Row total shifted one column right: Total header in
        # C, C empty on the data row, value in D. It claims
        # the same left-hand inputs; D under its own total
        # header is a different total and is excluded.
        _shifted = [
            o for o in by_col.get(c + 1, ())
            if o.row > header_row
            and (o.number is not None or o.formula)
            and not is_total_label(header_text.get(c + 1, ""))
            and not any(x.col == c
                        and (x.number is not None or x.formula)
                        for x in by_row.get(o.row, ()))]
        for cell in list(by_col.get(c, ())) + _shifted:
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
            _hdr = header_text.get(c, "")
            _stub = next(
                (o.value for o in by_row.get(cell.row, ())
                 if isinstance(o.value, str)
                 and parse_number(o.value,
                                  sheet.decimal_comma) is None),
                "")
            _total_scale = _label_scale(_hdr)
            _stub_scale = _label_scale(_stub)
            # Row stub scale offsets the total-header scale:
            # Amount (in thousands) 10,20 | Total (in
            # thousands) 30 is already in thousands; scaling
            # only the total manufactures 30000 vs 30. A plain
            # total header keeps the stub units as-is.
            _left_header_scaled = any(
                _label_scale(header_text.get(o.col, "")) > 1
                for o in by_row.get(cell.row, ())
                if o.col < c and o.number is not None)
            cell_value *= (_total_scale / _stub_scale
                           if _total_scale > 1
                           and _stub_scale > 1
                           and not _left_header_scaled
                           else _total_scale)
            _unit_exp = _unit_expected(
                [o for o in by_row.get(cell.row, ())
                 if o.col < c], cell,
                header_text.get(c, ""))
            if _unit_exp is not None:
                if not _tol(cell_value, _unit_exp, 3):
                    findings.append(Finding(
                        "error", "total-mismatch", sheet.name,
                        cell.ref,
                        f"labelled total is "
                        f"{_fmt(cell_value)} but the parts "
                        f"convert to {_fmt(_unit_exp)}"))
                continue
            _sem = _semantic_expected(
                [(header_text.get(o.col, ""),
                  o.number * _label_scale(
                      header_text.get(o.col, "")),
                  o.is_percent_format or (
                      isinstance(o.value, str)
                      and o.value.strip().endswith("%")))
                 for o in by_row.get(cell.row, ())
                 if o.col < c and o.number is not None],
                header_text.get(c, ""))
            if _sem is not None:
                if not any(_tol(cell_value, _e, 3)
                           for _e in _sem):
                    findings.append(Finding(
                        "error", "total-mismatch", sheet.name,
                        cell.ref,
                        f"labelled total is "
                        f"{_fmt(cell_value)} but the domain "
                        f"formula gives "
                        f"{_fmt(sorted(_sem)[-1])}"))
                continue
            if re.fullmatch(r"總價|total\s+price",
                            header_text.get(c, "").strip()) \
                    and not any(
                        re.search(r"price|單價|qty|quantity|數量",
                                  header_text.get(o.col, ""))
                        for o in by_row.get(cell.row, ())
                        if o.col < c and o.number is not None):
                # 總價 as a property attribute column: the
                # column total verifies it; counts to its
                # left are not price components. (Invoice
                # qty x unit price = 總價 still checks.)
                continue
            if _stub and is_total_label(_stub):
                # Total row of a qty/price/discount table
                # with a blank unit price: the column totals
                # already verify it; a row sum of qty minus
                # coupon is nonsense (30 - 300 != 3700).
                _price_cols = [
                    _pc for _pc, _ph in header_text.items()
                    if _pc < c and re.search(
                        r"price|單價|单价", _ph or "")]
                _qty_cols = [
                    _qc for _qc, _qh in header_text.items()
                    if _qc < c and re.fullmatch(
                        r"qty|quantity|數量|数量|件數",
                        (_qh or "").strip())]
                if _qty_cols and any(
                        (sheet.get(cell.row, _pc) is None
                         or sheet.get(
                             cell.row, _pc).number is None)
                        for _pc in _price_cols):
                    continue
            # KPI row: the row label (Unique users /
            # Cumulative signups / Median cycle days / NPS /
            # Revenue per employee ...) or the Total header
            # qualifier carries non-sum semantics.
            _row_label = next(
                (o.value for o in by_row.get(cell.row, ())
                 if isinstance(o.value, str)
                 and parse_number(o.value,
                                  sheet.decimal_comma) is None),
                "")
            _kpi = _metric_kind(
                _row_label + " " + header_text.get(c, "")) or \
                _metric_kind(_row_label)
            if not _kpi:
                # Yield A | Yield B | Total: the metric lives
                # in the input headers, not the row label.
                # Only when every numeric input header is the
                # same metric kind (a discount-rate column
                # beside amounts must not suppress the sum).
                _left_kinds = [
                    _metric_kind(header_text.get(o.col, ""))
                    for o in by_row.get(cell.row, ())
                    if o.col < c and o.number is not None]
                if len(_left_kinds) >= 2 and \
                        len(set(_left_kinds)) == 1 and \
                        _left_kinds[0]:
                    _kpi = _left_kinds[0]
            if not _kpi and _ID_HEADER.search(
                    normalize_label(_row_label).casefold()):
                _id_left = [o.number for o in
                            by_row.get(cell.row, ())
                            if o.col < c and o.number is not None]
                if len(_id_left) >= 2 and _tol(
                        cell_value, sum(_id_left),
                        len(_id_left)):
                    findings.append(Finding(
                        "error", "total-mismatch", sheet.name,
                        cell.ref,
                        f"row total is {_fmt(cell_value)} but "
                        f"that is the sum of the "
                        f"{len(_id_left)} identifier values to "
                        f"its left; identifiers do not add up"))
                continue  # arbitrary ID total is not a sum claim
            if _WEIGHTED_LABEL.search(header_text.get(c, "")):
                # Weighted-average header: with two or more
                # qty/price pairs to its left (the transposed
                # shape) verify sum(qty*price)/sum(qty)
                # exactly; with one pair verify only within
                # that row's price bounds (a cumulative
                # weighted average need not equal the row
                # price, but 999 over a price of 100 is out).
                _qty = [o for o in by_row.get(cell.row, ())
                        if o.col < c and o.number is not None
                        and re.search(
                            r"qty|quantity|units?|shares|數量|"
                            r"数量|股數|件數|權重|权重|weight",
                            header_text.get(o.col, ""))
                        and not _WEIGHTED_LABEL.search(
                            header_text.get(o.col, ""))]
                _price = [o for o in by_row.get(cell.row, ())
                          if o.col < c and o.number is not None
                          and re.search(
                              r"price|rate|cost|價格|价格|單價|"
                              r"单价|售價|利率|成本",
                              header_text.get(o.col, ""))
                          and not _WEIGHTED_LABEL.search(
                              header_text.get(o.col, ""))]
                _pairs = [(q.number, pr.number)
                          for q, pr in zip(_qty, _price)]
                if len(_pairs) >= 2 and sum(
                        q for q, _pr in _pairs):
                    _exp = sum(q * pr for q, pr in _pairs) / \
                        sum(q for q, _pr in _pairs)
                    if not _tol(cell_value, _exp, len(_pairs)):
                        findings.append(Finding(
                            "error", "total-mismatch",
                            sheet.name, cell.ref,
                            f"weighted average is "
                            f"{_fmt(cell_value)} but "
                            f"sum(qty*price)/sum(qty) over "
                            f"{len(_pairs)} pairs is "
                            f"{_fmt(_exp)}"))
                    continue
                if _price:
                    _vals = [o.number for o in _price]
                    _ok, _expect = _metric_verdict(
                        "bounded", cell_value, _vals)
                    if not _ok:
                        findings.append(Finding(
                            "error", "total-mismatch",
                            sheet.name, cell.ref,
                            f"weighted average is "
                            f"{_fmt(cell_value)} but a "
                            f"weighted average of the prices "
                            f"to its left must be {_expect}"))
                    continue
                continue  # total-row shape: column check owns it
            if _kpi == "bounded" and re.fullmatch(
                    r"unit\s+cost|單位成本|单位成本",
                    header_text.get(c, "").strip()) and any(
                    _COST_COMPONENT.search(
                        header_text.get(o.col, ""))
                    for o in by_row.get(cell.row, ())
                    if o.col < c and o.number is not None):
                _kpi = None  # components sum to unit cost
            if _kpi == "cumulative" and not _is_period_label(
                    _row_label) and not any(
                        _is_period_label(
                            header_text.get(o.col, ""))
                        for o in by_row.get(cell.row, ())
                        if o.col < c and o.number is not None):
                _kpi = None  # category row: cumulative cols sum
            if re.search(r"(?:total|總|总)\s*oee",
                         header_text.get(c, ""), re.IGNORECASE):
                _lh = [header_text.get(o.col, "")
                       for o in by_row.get(cell.row, ())
                       if o.col < c and o.number is not None]
                if len(_lh) >= 2 and all(
                        re.search(
                            r"availability|performance|quality|"
                            r"稼動|稼动|性能|品質|品质|良率", _h)
                        for _h in _lh):
                    _kpi = "product"
            if _kpi and re.match(
                    r"(?:average|overall|total)\s+\S",
                    header_text.get(c, "")):
                # Average length of stay beside a Patients
                # denominator column is a metric column (the
                # column total owns it), not a row summary of
                # the denominator. Jan LOS | Feb LOS | Average
                # LOS is a row summary: left headers share the
                # metric kind.
                _lk = [_metric_kind(header_text.get(o.col, ""))
                       for o in by_row.get(cell.row, ())
                       if o.col < c and o.number is not None]
                if not _lk or any(k != _kpi for k in _lk):
                    continue
            if _kpi:
                _parts = [
                    o.number * _label_scale(
                        header_text.get(o.col, ""))
                    for o in by_row.get(cell.row, ())
                    if o.col < c and o.number is not None]
                if len(_parts) >= 1:
                    _ok, _expect = _metric_verdict(
                        _kpi, cell_value, _parts)
                    if not _ok:
                        findings.append(Finding(
                            "error", "total-mismatch",
                            sheet.name, cell.ref,
                            f"row total is "
                            f"{_fmt(cell_value)} but a "
                            f"{_kpi} total of the "
                            f"{len(_parts)} numbers to its "
                            f"left must be {_expect}"))
                    continue
            left_cells = [o for o in by_row.get(cell.row, ())
                          if o.col < c and o.col not in non_amount_cols
                          or (o.col < c and o.number is not None
                              and abs(o.number) < 1)]
            left_cells = [o for o in by_row.get(cell.row, ())
                          if o.col < c]
            if re.search(r"實領|net\s+pay|take[-\s]home",
                         header_text.get(c, "")):
                # Employer cost is not deducted from (or added
                # to) net pay, row orientation as in column.
                left_cells = [
                    o for o in left_cells
                    if not re.search(
                        r"employer|雇主|公司提撥|公司負擔",
                        header_text.get(o.col, ""))]
            if _is_closing_label(header_text.get(c, "")):
                _earlier_closing = [
                    o.col for o in left_cells
                    if _is_closing_label(
                        header_text.get(o.col, ""))]
                if _earlier_closing:
                    # Dual quantity/amount layout: the
                    # amount segment starts after the
                    # quantity closing column.
                    left_cells = [
                        o for o in left_cells
                        if o.col > max(_earlier_closing)]
            if sum(1 for o in left_cells
                   if _PREMIUM_SHARE.search(
                       header_text.get(o.col, ""))) >= 2:
                left_cells = [
                    o for o in left_cells
                    if not _PREMIUM_BASE.match(
                        header_text.get(o.col, ""))]
            _total_hdr_row = header_text.get(c, "")
            if re.search(r"total\s+paid|保險給付",
                         _total_hdr_row) and any(
                    re.search(r"allowed|核定",
                              header_text.get(o.col, ""))
                    for o in left_cells):
                left_cells = [
                    o for o in left_cells
                    if not re.search(
                        r"billed|申請金額|除外|核減|excluded",
                        header_text.get(o.col, ""))]
            if re.search(r"total\s+due|自付總額|病患自付",
                         _total_hdr_row):
                _share_cells = [
                    o for o in left_cells
                    if re.search(
                        r"copay|coinsurance|deductible|"
                        r"部分負擔|共付|自負|excluded|除外",
                        header_text.get(o.col, ""))]
                if _share_cells:
                    left_cells = _share_cells
            _rate_pair_cols = set()
            for o in left_cells:
                _h = header_text.get(o.col, "")
                _stem_r = re.sub(
                    r"\s*(?:rate|%|pct)\s*$", "", _h)
                if _stem_r and _stem_r != _h and any(
                        o2.col != o.col and _stem_r in
                        header_text.get(o2.col, "")
                        for o2 in left_cells):
                    _rate_pair_cols.add(o.col)
            if _rate_pair_cols:
                left_cells = [
                    o for o in left_cells
                    if o.col not in _rate_pair_cols]
            def effective(o):
                if o.number is not None:
                    return o.number * _label_scale(
                        header_text.get(o.col, ""))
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
                        and bool(re.search(r"%[)）]?$", o.value.strip()))):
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
                        and bool(re.search(r"%[)）]?$", o.value.strip()))):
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
            _share_headers = " ".join(
                header_text.get(o.col, "")
                for o in left_cells)
            _share_row = bool(re.search(
                r"share|composition|proportion|percentage|"
                r"\bpct\b|allocation|\bmix\b|weight|"
                r"占比|佔比|比重|比例|權重|組成|構成比",
                _row_label + " " + _share_headers,
                re.IGNORECASE)) and not (
                re.search(r"shares|share[_\s]price",
                          _share_headers)
                and "%" not in _share_headers)
            if _share_row:
                pct_values = [effective(o) for o in left_cells
                              if effective(o) is not None
                              and not o.is_date_format]
            if (not left or _share_row) and \
                    len(pct_values) >= 2 and pct_values:
                _sum = sum(pct_values)
                if not (_tol(cell_value, _sum, len(pct_values))
                        or _tol(cell_value, _sum * 100,
                                len(pct_values))
                        or abs(cell_value - _sum) <= 0.0011
                        or abs(cell_value - _sum * 100) <= 0.11):
                    findings.append(Finding(
                        "error", "total-mismatch", sheet.name,
                        cell.ref,
                        f"row total is {cell_value:g} but the "
                        f"percentages to its left add up to "
                        f"{_sum:g}"))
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
            # A Subtotal (or intermediate total: Gross profit,
            # Operating income) column to the left already
            # includes the columns before it: price,Subtotal,
            # tax,Total checks Subtotal+tax, and Revenue,COGS,
            # Gross profit,SG&A,Operating income checks
            # Gross-SG&A, not every number to the left.
            subtotal_cols = [o.col for o in left_cells
                             if effective(o) is not None
                             and is_total_label(
                                 header_text.get(o.col, ""))]
            _prev_subtotal_value = None
            _row_segment_candidate = None
            _row_cumulative_candidate = None
            _cum_headers = [
                o for o in left_cells
                if effective(o) is not None
                and _metric_kind(
                    header_text.get(o.col, "")) == "cumulative"]
            if _cum_headers and re.fullmatch(
                    r"totals?|合計|總計|总计|合计",
                    header_text.get(c, "")) and not any(
                    o.col > _cum_headers[-1].col
                    and effective(o) is not None
                    for o in left_cells):
                _row_cumulative_candidate = effective(
                    _cum_headers[-1])
            if subtotal_cols:
                _prev_subtotal_value = effective(next(
                    o for o in left_cells
                    if o.col == max(subtotal_cols)))
                keep_from = max(subtotal_cols)
                if re.fullmatch(r"totals?|合計|總計|总计|合计",
                                header_text.get(c, "")):
                    _seg_vals = [
                        effective(o) for o in left_cells
                        if o.col > keep_from
                        and effective(o) is not None
                        and o.col not in non_amount_cols
                        and not _is_rate_cell(o)
                        and not is_total_label(
                            header_text.get(o.col, ""))]
                    if _seg_vals:
                        _row_segment_candidate = sum(_seg_vals)
                total_is_subtotal = bool(_SUBTOTAL_WORDS.search(
                    header_text.get(c, "")))
                _sec = _section_name(header_text.get(c, ""))
                _prev_sec = _section_name(
                    header_text.get(keep_from, ""))
                _act = _cashflow_activity(header_text.get(c, ""))
                _prev_act = _cashflow_activity(
                    header_text.get(keep_from, ""))
                _parts = _combined_sections(_sec)
                _equity_roll = bool(
                    re.search(r"closing|ending|期末|total\s+equity|"
                              r"權益總計", header_text.get(c, ""))
                    and re.search(r"equity|retained|權益|保留盈餘",
                                  header_text.get(c, ""))
                    and any(_is_opening_label(
                        header_text.get(o.col, ""))
                        for o in left_cells)
                    and any(re.search(
                        r"net\s+(?:income|profit)|淨利|earnings",
                        header_text.get(o.col, ""))
                        for o in left_cells))
                if _parts and all(
                        part in _BS_SECTIONS for part in _parts) \
                        and sum(1 for o in left_cells
                                if _section_name(
                                    header_text.get(o.col, ""))
                                in _parts) >= 2:
                    # Combined section total: only the named
                    # section totals compose it.
                    left_cells = [
                        o for o in left_cells
                        if _section_name(
                            header_text.get(o.col, ""))
                        in _parts]
                elif _equity_roll:
                    pass  # opening + net income - dividends
                elif (_act and _prev_act and _act != _prev_act
                      and (any(o.col > keep_from
                               and effective(o) is not None
                               and not is_total_label(
                                   header_text.get(o.col, ""))
                               for o in left_cells)
                           or (not re.search(
                               r"provided\s+by|used\s+in",
                               header_text.get(c, ""))
                               and not _is_decrease_total(
                                   header_text.get(c, ""))))) \
                        or (_sec and _prev_sec
                            and _sec != _prev_sec
                            and ((_sec in _BS_SECTIONS
                                  and _prev_sec in _BS_SECTIONS)
                                 or (re.search(r"[一-鿿]", _sec)
                                     and _sec not in _prev_sec
                                     and _prev_sec not in _sec))):
                    # Parallel section: only its own segment.
                    left_cells = [
                        o for o in left_cells
                        if o.col > keep_from
                        and not is_total_label(
                            header_text.get(o.col, ""))]
                elif total_is_subtotal:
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
                             _salary_row,
                             header_text.get(
                                 subtotal_cols[-1], ""))
                         or _expense_deducts(
                             header_text.get(
                                 subtotal_cols[-1], ""),
                             header_text.get(o.col, ""))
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
            _fx_codes = r"USD|TWD|NTD|EUR|JPY|CNY|RMB|HKD|GBP|AUD|CAD|CHF|KRW|SGD"
            _total_fx = re.search(
                r"\b(" + _fx_codes + r")\b",
                header_text.get(c, ""), re.IGNORECASE)
            if _total_fx:
                _keep_fx = _total_fx.group(1).upper()
                _filtered = [
                    o for o in left_cells
                    if not (lambda m: m and m.group(1).upper()
                            != _keep_fx)(re.search(
                                r"\b(" + _fx_codes + r")\b",
                                header_text.get(o.col, ""),
                                re.IGNORECASE))]
                if _filtered and len(_filtered) < len(left_cells):
                    left_cells = _filtered
                    left = [effective(o) for o in left_cells
                            if effective(o) is not None
                            and o.col not in non_amount_cols
                            and not o.is_date_format
                            and not _is_rate_cell(o)]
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
                        _SUBTOTAL_WORDS.search(
                                  header_text.get(c, "")):
                    _seg_hdr = next(
                        (header_text.get(o.col, "")
                         for o in left_cells
                         if effective(o) == left[0]), "")
                    _seg_signed = -abs(left[0]) if _is_subtractive(
                        _seg_hdr, True, _salary_row) else left[0]
                    if _tol(cell_value,
                            _prev_subtotal_value + _seg_signed, 2):
                        continue  # cumulative subtotal column
                _single_expected = left[0]
                if _is_decrease_total(
                        header_text.get(c, "")):
                    _sh = header_text.get(
                        left_cells[0].col, "") \
                        if left_cells else ""
                    _signed_single = -abs(left[0]) if (
                        _is_subtractive(
                            _sh, True, False,
                            header_text.get(c, ""))
                        or _expense_deducts(
                            header_text.get(c, ""), _sh)) \
                        else left[0]
                    _single_expected = -_signed_single \
                        if _signed_single < 0 else _signed_single
                if re.search(
                        r"subtotal|cumulative|running|ytd|"
                        r"小計|小计|累計|累计",
                        header_text.get(c, ""), re.I):
                    _prev_series = [
                        o.number for o in by_col.get(c, ())
                        if header_row < o.row < cell.row
                        and o.row not in header_rows
                        and o.number is not None]
                    if _prev_series and _tol(
                            cell_value,
                            _prev_series[-1] + left[0], 2):
                        continue  # running subtotal series
                if not _tol(cell_value, _single_expected, 1):
                    findings.append(Finding(
                        "error", "total-mismatch", sheet.name,
                        cell.ref,
                        f"row total is {_fmt(cell_value)} but "
                        f"the single number to its left is "
                        f"{_fmt(_single_expected)}"))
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
                re.search(r"inventory|stock|opening\s+(?:inventory|stock)|"
                          r"purchases|庫存|期初|進貨", h)
                for h in headers_by_col.values()) or bool(
                re.search(r"inventory|stock|庫存", total_header))
            salary_ok = bool(_SALARY_CONTEXT.search(total_header)) \
                or any(_SALARY_CONTEXT.search(h)
                       for h in headers_by_col.values())

            def _sub_header(o):
                header = headers_by_col.get(o.col, "")
                if inventory_ctx and re.search(
                        r"returns?\b|退貨入庫|銷貨退回|銷退",
                        header) and not _RETURN_COST.search(header) \
                        and not re.search(
                            r"purchase returns?|進貨退回", header):
                    return False  # back into stock
                if re.search(r"gross profit|毛利", total_header) \
                        and re.search(
                            r"cogs|cost of (?:goods|sales|revenue)|^cost$|銷貨成本|營業成本|^成本$",
                            header):
                    return True
                if _expense_deducts(total_header, header):
                    return True
                return _is_subtractive(
                    header, contextual_ok, salary_ok,
                    total_header) or (
                    contextual_ok and inventory_ctx and re.search(
                        r"\bsold\b|damaged|spoilage|usage|"
                        r"write-?offs?|transfers? out|耗損|"
                        r"銷貨|出貨|損壞|報廢", header)) or (
                    inventory_ctx
                    and _is_closing_label(total_header)
                    and re.search(r"^sales\b|銷貨", header))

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
            # Product pairs beyond qty x price: activity x
            # emission_factor, shares x share_price, distance
            # x rate_per_km, boxes x units_per_box, speed x
            # time, voltage x current, clicks x CPC, orders x
            # AOV, subscribers x ARPU, 時數 x 時薪, 晚數 x
            # 每晚房價. A per-unit/factor header paired with a
            # quantity-like header means the row total is the
            # product; the summed value must still flag.
            _per_unit = (
                r"price|cost|售價|單價|優惠價|per[_\s]|_per[_\s]|"
                r"每|factor|nightly|hourly|daily|weekly|"
                r"rate_per|units_per|emission|時薪|房價|"
                r"\bcpc\b|\baov\b|\barpu\b|wage|salary_per|"
                r"(?<![a-z])(?:width|height)(?![a-z])|"
                r"(?:^|[\s（(])(?:長度|寬度|高度|長|寬|高)"
                r"(?:$|[\s)）])|(?<![a-z])time(?![a-z])|current|duration")
            _quantity_like = (
                r"(?<![a-z])qty(?![a-z])|quantity|units?|"
                r"(?<![a-z])count(?![a-z])|items?|seats?|數量|"
                r"件數|(?<![a-z])(?:length|width|height)(?![a-z])|"
                r"(?:^|[\s（(])(?:長度|寬度|高度|長|寬|高)"
                r"(?:$|[\s)）])|activity|"
                r"shares|distance|area|boxes|speed|(?<![a-z])time(?![a-z])|"
                r"voltage|current|clicks|orders|subscribers|"
                r"hours|nights|days|guests|rooms|students|"
                r"employees|members|users|visits|sessions|"
                r"時數|晚數|距離|面積|股數|訂單|點擊|訂閱|"
                r"人數|天數|小時|分鐘")
            qty_price = any(re.search(_quantity_like, h)
                            for h in headers_left) and any(
                re.search(_per_unit, h) for h in headers_left)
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
            # Cap/floor, dozens and factor chains are row
            # compositions, not sums: MIN(amount,cap),
            # MAX(amount,floor), units = dozens*12, premium =
            # base x age_factor x smoker_factor.
            _hdr_vals = [(header_text.get(o.col, ""), effective(o))
                         for o in left_cells
                         if effective(o) is not None
                         and o.col not in non_amount_cols
                         and not _is_rate_cell(o)]
            for _hdr, _val in _hdr_vals:
                _rest = [v for h, v in _hdr_vals if h != _hdr]
                if re.search(r"\bcap\b|maximum|limit|上限", _hdr) \
                        and _rest:
                    candidates.append(min(sum(_rest), _val))
                if re.search(r"\bfloor\b|minimum|下限|保底", _hdr) \
                        and _rest:
                    candidates.append(max(sum(_rest), _val))
                if re.search(r"dozen|打", _hdr):
                    candidates.append(_val * 12)
                    candidates.append(_val)
            if any(re.search(r"factor|multiplier|係數|倍率", h)
                   for h, _v in _hdr_vals) and len(_hdr_vals) >= 2:
                _prod = 1.0
                for _h, _v in _hdr_vals:
                    _prod *= _v
                candidates.append(_prod)
            if any(re.search(
                    r"\bcap\b|\bfloor\b|maximum|minimum|dozen|"
                    r"factor|multiplier|上限|下限|係數", h)
                   for h, _v in _hdr_vals):
                # The summed value is the cheat here, not a
                # legitimate composition.
                candidates = [c for c in candidates
                              if not _tol(c, sum(left), n)]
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
                              and not re.search(
                                  r"discount|returns?|折扣|退貨",
                                  header_text.get(x[1].col, ""))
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
                            if sign < 0:
                                delta = -abs(value)
                            elif re.search(
                                    r"淨(?:現金)?(?:流出|流入)|"
                                    r"net\s+(?:cash\s+)?"
                                    r"(?:out|in)flows?",
                                    total_header) and re.search(
                                    r"流出|流入|outflows?|"
                                    r"inflows?|現金支出|現金收入|"
                                    r"payments?|receipts?",
                                    header_text.get(o.col, "")):
                                delta = abs(value)
                            else:
                                delta = value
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
            if re.search(
                    r"subtotal|cumulative|running|ytd|小計|小计|"
                    r"累計|累计", total_header, re.I):
                # Series column (Month,Amount,Subtotal): this
                # row is the previous row's subtotal plus
                # this row's amount, as Running/YTD already
                # check clean.
                _prev_series = [
                    o.number for o in by_col.get(c, ())
                    if header_row < o.row < cell.row
                    and o.row not in header_rows
                    and o.number is not None]
                if _prev_series and left:
                    candidates.append(
                        _prev_series[-1] + sum(left)
                        - 2 * sum(abs(v) for v in subtractive)
                        if subtractive else
                        _prev_series[-1] + sum(left))
            if _prev_subtotal_value is not None and _SUBTOTAL_WORDS.search(total_header):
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
                    # Dual interpretation: a bare fractional
                    # tax/discount column (tax 0.17 on 3.33)
                    # may be a small amount, not a rate; and
                    # a rate column with its amount column
                    # (tax rate 5%, tax 5) is already applied
                    # in the plain sum.
                    for _o, _sign in zip(rate_cells,
                                         rate_signs):
                        _hdr = header_text.get(_o.col, "")
                        if not _o.is_percent_format and \
                                "%" not in _hdr and \
                                not _RATE_LABEL.search(_hdr) \
                                and abs(effective(_o)) < 1:
                            seq_candidates.append(
                                sum(positive)
                                - sum(abs(v)
                                      for v in subtractive)
                                + (_sign or 1)
                                * abs(effective(_o)))
                    for _o in rate_cells:
                        _stem = re.sub(
                            r"\s*(?:rate|%|pct)\s*$", "",
                            header_text.get(
                                _o.col, "").casefold())
                        _base = sum(positive) - sum(
                            abs(v) for v in subtractive)
                        for _a in left_cells:
                            if _a is _o or \
                                    effective(_a) is None:
                                continue
                            _ahdr = header_text.get(
                                _a.col, "").casefold()
                            if _stem and _stem in _ahdr and \
                                    _tol(effective(_a),
                                         abs(_rate_value(_o))
                                         * (_base
                                            - effective(_a)),
                                         2):
                                seq_candidates.append(
                                    sum(positive)
                                    - sum(abs(v) for v
                                          in subtractive))
                    if multipliers:
                        # Bare rate/FX multiplier columns compose
                        # multiplicatively, not sequentially.
                        seq_candidates += [
                            cand for cand in candidates
                            if cand not in seq_candidates]
                    candidates = seq_candidates
            if _row_segment_candidate is not None:
                candidates.append(_row_segment_candidate)
            if _row_cumulative_candidate is not None:
                candidates = [_row_cumulative_candidate]
            if _is_decrease_total(header_text.get(c, "")) \
                    and candidates:
                candidates = [-cand if cand < 0 else cand
                              for cand in candidates]
            _shared_scales = {
                _label_scale(header_text.get(o.col, ""))
                for o in left_cells
                if effective(o) is not None
                and not _is_rate_cell(o)}
            if _label_scale(total_header) == 1 \
                    and len(_shared_scales) == 1:
                _shared = next(iter(_shared_scales))
                if _shared > 1:
                    # Jan (000s) 100, Feb (000s) 200, plain
                    # Total 300 inherits the shared scale;
                    # raw Total 300000 also reconciles, and
                    # 999 / 999000 still flag.
                    candidates += [cand / _shared
                                   for cand in list(candidates)]
            scale_info = _total_formula_scale(cell.formula) \
                if cell.formula else None
            row_scale, row_offset, row_tol = scale_info \
                if scale_info else (1.0, 0.0, 0.0)
            if any(_tol(cell_value, cand * row_scale + row_offset, n)
                   or abs(cell_value - (cand * row_scale
                                        + row_offset)) <= row_tol
                   for cand in candidates):
                if not cell.formula:
                    _vis = [effective(o) for o in left_cells
                            if effective(o) is not None
                            and o.col not in non_amount_cols
                            and o.col not in sheet.hidden_cols
                            and not o.is_date_format
                            and not _is_rate_cell(o)]
                    if _vis and len(_vis) < len(left) and \
                            _tol(cell_value, sum(left),
                                 len(left)) and not _tol(
                                     cell_value, sum(_vis),
                                     len(_vis)):
                        findings.append(Finding(
                            "warning", "hidden-in-aggregate",
                            sheet.name, cell.ref,
                            "row total includes hidden columns "
                            "to its left; hidden values still "
                            "count"))
                continue
            _vis_left = [effective(o) for o in left_cells
                         if effective(o) is not None
                         and o.col not in non_amount_cols
                         and o.col not in sheet.hidden_cols
                         and not o.is_date_format
                         and not _is_rate_cell(o)]
            if _vis_left and len(_vis_left) < len(left) and \
                    _tol(cell_value, sum(_vis_left),
                         len(_vis_left)) and not _tol(
                             cell_value, sum(left), len(left)):
                findings.append(Finding(
                    "warning", "hidden-in-aggregate", sheet.name,
                    cell.ref,
                    "row total matches only the visible columns; "
                    "hidden columns to its left are excluded"))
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
    # KPI labels that are not sums: Peak is the maximum, and
    # a Total unique (deduplicated) count cannot be verified
    # exactly, but it must lie between the largest part and
    # the sum of the parts. Outside those bounds it is
    # impossible, not merely unverified. Month-end is a
    # closing label (see _CLOSING_LABEL): with an opening
    # anchor it reconciles, without one it is disclosed.
    _kpi_label = re.compile(
        r"^(?:monthly\s+|每月|月)?"
        r"(?:(?:grand\s+)?total|subtotal|總計|合計|小計|"
        r"median|cumulative|peak|maximum|minimum|mean|min|max|unique|distinct|ytd|year[-\s]to[-\s]date|running|"
        r"average|overall|中位數|累計|峰值|最高|最大值|最小值|本年累計|平均|總|"
        r"不重複|去重)?"
        r"(?:\s*(?:conversion\s+rate|nps|aov|arpu|ctr|cpc|"
        r"roas|roi|roe|roa|retention\s+rate|"
        r"occupancy|轉換率|毛利率|流失率|使用率|覆蓋率|"
        r"準確率|出席率|入住率))?"
        r"(?:\s+(?:total|unique|distinct|median|cumulative|"
        r"peak|average|users?|總計|合計))?"
        r"(?:\s+users?)?(?:用戶數|用戶|總數|總計|合計|值|數){0,2}"
        r"(?:\s*\((?:unique|deduplicated|median|average|"
        r"peak|cumulative|不重複|去重|中位數|累計)\))?"
        r"(?:\s*（(?:不重複|去重|中位數|累計)）)?"
        r"\s*[:：]?\s*$", re.IGNORECASE)

    def _kpi_kind(text, header=False):
        if not isinstance(text, str):
            return None
        t = normalize_label(text)
        if re.fullmatch(
                r"gross\s+margin\s*(?:%|rate|pct)?|毛利率",
                t.strip(), re.IGNORECASE):
            # Domain margin check below owns the row label;
            # a Total/qualified margin header still bounds.
            return None
        if re.fullmatch(
                r"conversion\s+rate|轉換率|roas",
                t.strip(), re.IGNORECASE):
            # A bare KPI row across period columns is a
            # per-period ratio, not a total of the rows
            # above it (Total conversion rate still is).
            return None
        if not _kpi_label.match(t):
            # Qualified generic KPI header: Total defect
            # rate / Total OEE / 總不良率 is a bounded total
            # even though the metric name is not listed.
            if header and re.match(
                    r"(?:total|overall|總)",
                    t, re.IGNORECASE):
                return _metric_kind(t)
            return None
        if header and t.casefold() in (
                "平均", "average", "avg"):
            return None  # per-row average column, not a total
        if header and not re.search(
                r"total|average|overall|median|cumulative|"
                r"peak|maximum|minimum|unique|distinct|subtotal|ytd|running|"
                r"總計|合計|小計|中位數|累計|峰值|最高|平均|"
                r"不重複|去重", t, re.IGNORECASE):
            # A bare KPI column name (Conversion Rate, CPC,
            # NPS, 轉換率) is a per-row metric, not a total
            # of the numbers to its left. Only a qualified
            # header (Total NPS, Average CTR) is a KPI total.
            return None
        return _metric_kind(t)

    def _kpi_check(kind, value, parts, ref, where):
        if len(parts) < 1:
            return
        ok, expect = _metric_verdict(kind, value, parts)
        if not ok:
            findings.append(Finding(
                "error", "total-mismatch", sheet.name, ref,
                f"labelled {kind} total is {_fmt(value)} "
                f"but it must be {expect} "
                f"({len(parts)} numbers {where})"))

    # Gross margin % / 毛利率 row: (revenue - cost) / revenue
    # over the segment above, not a bounded average of the
    # amount parts (40% over 1000/600 is exact, 60% is not).
    for r in sorted(by_row):
        for cell in by_row[r]:
            if not isinstance(cell.value, str) or not re.search(
                    r"gross\s+margin|毛利率",
                    normalize_label(cell.value), re.IGNORECASE):
                continue
            for value_cell in by_row[r]:
                if value_cell.col == cell.col \
                        or value_cell.number is None:
                    continue
                _rev = _cost = None
                for o in _col_slice(value_cell.col, 0, r):
                    if o.number is None:
                        continue
                    _lab = label_of(o.row)
                    _lt = normalize_label(
                        _lab.value).casefold() if _lab else ""
                    if re.search(
                            r"revenue|sales|營收|收入", _lt):
                        _rev = o.number
                    elif re.search(
                            r"cogs|cost|成本", _lt):
                        _cost = o.number
                if _rev and _cost is not None:
                    _expected = (_rev - _cost) / _rev
                    _value = value_cell.number
                    if _tol(_value, _rev - _cost, 2) and \
                            not re.search(
                                r"rate|%|率", cell.value,
                                re.IGNORECASE):
                        continue  # plain gross margin amount
                    if abs(_value) > 1:
                        _value /= 100.0
                    if abs(_value - _expected) > 0.0011:
                        findings.append(Finding(
                            "error", "total-mismatch",
                            sheet.name, value_cell.ref,
                            f"gross margin is "
                            f"{_fmt(value_cell.number)} but "
                            f"(revenue {_fmt(_rev)} - cost "
                            f"{_fmt(_cost)}) / revenue is "
                            f"{_fmt(_expected)}"))
    for r in sorted(by_row):
        for cell in by_row[r]:
            kind = _kpi_kind(cell.value)
            if not kind:
                continue
            segment_start = _prev_in(
                _sorted_header_rows, 0, r) or 0
            for value_cell in by_row[r]:
                if value_cell.col == cell.col \
                        or value_cell.number is None:
                    continue
                parts = [
                    o.number for o in _col_slice(
                        value_cell.col, segment_start, r)
                    if o.row not in total_rows
                    and o.row not in header_rows
                    and o.number is not None]
                _hdr_v = header_text.get(value_cell.col, "")
                if kind == "cumulative" and (
                        _CREDITS_HEADER.match(_hdr_v)
                        or _GRADE_HEADER.search(_hdr_v)
                        or _hdr_v in ("平均", "average")):
                    # Cumulative credits sum; cumulative
                    # GPA/average is credit-weighted, never
                    # the last term's value.
                    _cred_col = next(
                        (c2 for c2, t2 in header_text.items()
                         if _CREDITS_HEADER.match(t2)), None)
                    if _CREDITS_HEADER.match(_hdr_v):
                        if parts and not _tol(
                                value_cell.number, sum(parts),
                                len(parts)):
                            findings.append(Finding(
                                "error", "total-mismatch",
                                sheet.name, value_cell.ref,
                                f"labelled cumulative total is "
                                f"{_fmt(value_cell.number)} but "
                                f"the credits above add up to "
                                f"{_fmt(sum(parts))}"))
                        continue
                    if _cred_col is not None:
                        _pairs_g = []
                        for _o in _col_slice(
                                value_cell.col, segment_start, r):
                            if _o.row in total_rows or \
                                    _o.row in header_rows or \
                                    _o.number is None:
                                continue
                            _cc = sheet.get(_o.row, _cred_col)
                            if _cc is not None and \
                                    _cc.number is not None:
                                _pairs_g.append(
                                    (_cc.number, _o.number))
                        if _pairs_g and sum(
                                q for q, _v in _pairs_g):
                            _exp_g = sum(
                                q * v for q, v in _pairs_g) / sum(
                                q for q, _v in _pairs_g)
                            if not _tol(value_cell.number,
                                        _exp_g, len(_pairs_g)):
                                findings.append(Finding(
                                    "error", "total-mismatch",
                                    sheet.name, value_cell.ref,
                                    f"labelled cumulative total "
                                    f"is "
                                    f"{_fmt(value_cell.number)} "
                                    f"but the credit-weighted "
                                    f"average is "
                                    f"{_fmt(_exp_g)}"))
                            continue
                if len(parts) < 2 and normalize_label(
                        cell.value).casefold() in (
                        "mean", "min", "max"):
                    continue  # a person's name, not a summary
                _kpi_check(kind, value_cell.number, parts,
                           value_cell.ref, "above")
    for row in sorted(by_row):
        texts = [o for o in by_row[row]
                 if isinstance(o.value, str)
                 and parse_number(o.value,
                                  sheet.decimal_comma) is None]
        if len(texts) < 2:
            continue
        for cell in texts:
            kind = _kpi_kind(cell.value, header=True)
            if not kind:
                continue
            value_cells = [
                o for o in by_col.get(cell.col, ())
                if o.row > row and o.number is not None]
            for value_cell in value_cells:
                left = [
                    o for o in by_row.get(value_cell.row, ())
                    if o.col < cell.col
                    and o.number is not None]
                # Series column (Month,Amount,Cumulative
                # Total / Median / Peak / Unique): each row
                # is the running metric over the single
                # amount column above it, not a row total
                # of this row's amount alone.
                if kind in ("cumulative", "median", "peak",
                            "unique") and len(value_cells) >= 2 \
                        and len(left) == 1:
                    left_header = next(
                        (o.value for o in texts
                         if o.col == left[0].col), "")
                    if _metric_kind(left_header) != "cumulative":
                        running = [
                            o.number for o in by_col.get(
                                left[0].col, ())
                            if row < o.row <= value_cell.row
                            and o.row not in total_rows
                            and o.row not in header_rows
                            and o.number is not None]
                        if kind == "cumulative":
                            if running and not _tol(
                                    value_cell.number,
                                    sum(running), len(running)):
                                findings.append(Finding(
                                    "error", "total-mismatch",
                                    sheet.name, value_cell.ref,
                                    f"labelled cumulative total "
                                    f"is {_fmt(value_cell.number)} "
                                    f"but the running sum of the "
                                    f"{len(running)} numbers above "
                                    f"it is {_fmt(sum(running))}"))
                            continue
                        _kpi_check(kind, value_cell.number,
                                   running, value_cell.ref,
                                   "above it in the series")
                        continue
                parts = [o.number for o in left]
                _kind = kind
                if re.search(r"(?:total|總|总)\s*oee",
                             str(cell.value), re.IGNORECASE):
                    _lh = [next((o.value for o in texts
                                 if o.col == _o.col), "")
                           for _o in left]
                    if len(_lh) >= 2 and all(
                            re.search(
                                r"availability|performance|"
                                r"quality|稼動|稼动|性能|"
                                r"品質|品质|良率",
                                str(_h), re.IGNORECASE)
                            for _h in _lh):
                        _kind = "product"  # OEE = A x P x Q
                _kpi_check(_kind, value_cell.number, parts,
                           value_cell.ref, "to its left")
    # Total-at-left mirror: Total,99,10,20 claims 99 is the
    # sum of the numbers to its right.
    for row in sorted(by_row):
        if row > 2 and any(
                isinstance(o.value, str)
                for r2 in by_row if r2 < row
                for o in by_row[r2]):
            continue  # column-total row, not a mirror row
        cells = sorted(by_row[row], key=lambda o: o.col)
        if not cells or not isinstance(cells[0].value, str) \
                or not re.fullmatch(
                    r"\s*(?:grand\s+)?(?:total|subtotal|"
                    r"總計|合計|小計|总计|合计|小计)\s*[:：]?\s*",
                    cells[0].value, re.IGNORECASE):
            continue
        nums = [o for o in cells[1:] if o.number is not None]
        if len(nums) >= 3 and not _tol(
                nums[0].number,
                sum(o.number for o in nums[1:]), len(nums) - 1):
            findings.append(Finding(
                "error", "total-mismatch", sheet.name,
                nums[0].ref,
                f"labelled total is {_fmt(nums[0].number)} "
                f"but the {len(nums) - 1} numbers to its "
                f"right add up to "
                f"{_fmt(sum(o.number for o in nums[1:]))}"))
    # Non-sum table totals cells are judged by their
    # declared function, not as labelled sums.
    _nonsum = set()
    for _b, _cols, _tot, _hdr, _specs, _tn in sheet.table_specs:
        if _tot >= 1:
            for _i, (_fn, _l, _c, _tf) in enumerate(_specs):
                if _fn not in ("sum", "none") or _tf:
                    _nonsum.add(coord(_b[1], _b[2] + _i))
    if _nonsum:
        findings = [f for f in findings if not (
            f.code == "total-mismatch" and f.cell in _nonsum
            and f.message.startswith("labelled total"))]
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
                # External-workbook qualifiers ('[Book.xlsx]S1',
                # 'C:\Docs\[Book.xlsx]S1') and 3D spans
                # ('Sheet 1:Sheet 3') are not missing sheets:
                # external-link / 3D handling covers them.
                if "[" in name or ":" in name or "\\" in name \
                        or "/" in name:
                    continue
                _ns = match.start(1) if match.group(1) \
                    else match.start(2)
                if _ns > 0 and scrubbed[_ns - 1] in "]:#":

                    continue  # [1]Sheet1!A1 external; Jan:Dec!A1
                    # second 3D endpoint (3D scan covers it)
                if name.casefold() not in sheet_names:
                    findings.append(Finding(
                        "error", "broken-reference", sheet.name,
                        cell.ref,
                        f"formula references sheet '{name}', which "
                        f"is not in this workbook: ={cell.formula}"))
                    break
    # Unused defined names that are broken/external are still
    # workbook rot a reader should see, once per name.
    # Reachable from a cell/CF/DV formula (transitively
    # through other names) is used; a name only another
    # unused name reads is still unused, and its rot is
    # judged on the whole chain (Foo=Bar+1, Bar=#REF!).
    # Scope-aware usage: (sheet-or-None, name). A local name
    # used on one sheet does not mark a same-named local on
    # another sheet used; a qualified Data!Name use counts
    # for Data's local; unqualified counts for the consumer
    # sheet's local if present, else the global.
    def _refs_in(text, consumer):
        scrub = _scrub_strings(text or "")
        out = set()
        qualified_spans = []
        for _qm in re.finditer(
                r"(?:'((?:[^']|'')+)'|"
                r"([A-Za-z_\u4e00-\u9fff]"
                r"[A-Za-z0-9_.\u4e00-\u9fff]*))!"
                r"([A-Za-z_\u4e00-\u9fff]"
                r"[A-Za-z0-9_.\u4e00-\u9fff]*)", scrub):
            _sh = (_qm.group(1) or _qm.group(2)).replace(
                "''", "'").casefold()
            out.add((_sh, _qm.group(3).casefold()))
            qualified_spans.append(_qm.span())
        for _wm in re.finditer(
                r"[A-Za-z_\u4e00-\u9fff]"
                r"[A-Za-z0-9_.\u4e00-\u9fff]*", scrub):
            if any(a <= _wm.start() < b
                   for a, b in qualified_spans):
                continue
            _w = _wm.group(0).casefold()
            if consumer is not None and _w in \
                    consumer.qualified_names.get(
                        consumer.name.casefold(), ()):
                out.add((consumer.name.casefold(), _w))
            else:
                out.add((None, _w))
        return out

    def _global_of(_sh):
        return _sh.global_names or {
            _n: _t for _n, _t in _sh.defined_names.items()
            if _n not in _sh.qualified_targets.get(
                _sh.name.casefold(), {})}

    def _target_of(scope_name):
        _scope, _name = scope_name
        for _sh in sheets:
            if _scope is None:
                if _name in _global_of(_sh):
                    return _global_of(_sh)[_name]
            elif _sh.name.casefold() == _scope:
                return _sh.qualified_targets.get(
                    _scope, {}).get(_name)
        return None

    def _consumer_of(scope):
        if scope is None:
            return None
        for _sh in sheets:
            if _sh.name.casefold() == scope:
                return _sh
        return None

    used_scoped = set()
    for sheet in sheets:
        for cell in sheet.cells.values():
            if cell.formula and \
                    len(cell.formula) <= MAX_FORMULA_CHARS:
                used_scoped |= _refs_in(cell.formula, sheet)
        for _f in sheet.cf_dv_formulas:
            if len(_f) > MAX_FORMULA_CHARS and \
                    "over-long CF/DV formula" not in \
                    sheet.unread_parts:
                sheet.unread_parts.append(
                    "over-long CF/DV formula")
                continue
            used_scoped |= _refs_in(_f, sheet)
    _frontier = [sn for sn in used_scoped
                 if _target_of(sn) is not None]
    while _frontier:
        _cur = _frontier.pop()
        for _sn in _refs_in(_target_of(_cur) or "",
                            _consumer_of(_cur[0])):
            if _sn not in used_scoped and \
                    _target_of(_sn) is not None:
                used_scoped.add(_sn)
                _frontier.append(_sn)
    _reported_global = set()
    for sheet in sheets:
        _local = sheet.qualified_targets.get(
            sheet.name.casefold(), {})
        _scopes = [(sheet.name.casefold(), _local),
                   (None, _global_of(sheet))]
        for _scope, _scope_names in _scopes:
            if _scope is None:
                _scope_names = {
                    _n: _t for _n, _t in _scope_names.items()
                    if _n not in _reported_global and any(
                        _n not in _s2.qualified_targets.get(
                            _s2.name.casefold(), {})
                        for _s2 in sheets)}
                _reported_global |= set(_scope_names)
            _unused = {_n for _n in _scope_names
                       if (_scope, _n) not in used_scoped}
            _read_by_unused = set()
            for _n in _unused:
                for _sn in _refs_in(_scope_names[_n], sheet):
                    if _sn[0] == _scope and \
                            _sn[1] in _unused and \
                            _sn[1] != _n:
                        _read_by_unused.add(_sn[1])
            _roots = _unused - _read_by_unused
            if _unused and not _roots:
                _roots = {sorted(_unused)[0]}
            for name in sorted(_roots):
                _own = _scope_names[name]
                # Chain-expanded target text for classification.
                _chain, _seen_chain, _stack = [], set(), [name]
                while _stack:
                    _cur = _stack.pop()
                    if _cur in _seen_chain or _cur not in _scope_names:
                        continue
                    _seen_chain.add(_cur)
                    _chain.append(_scope_names[_cur])
                    _stack.extend(
                        w.casefold() for w in re.findall(
                            r"[A-Za-z_][A-Za-z0-9_.]*",
                            _scrub_strings(_scope_names[_cur])))
                target = " ; ".join(_chain)
                _cyclic = any(
                    w.casefold() in _seen_chain
                    for _t in _chain
                    for w in re.findall(
                        r"[A-Za-z_][A-Za-z0-9_.]*",
                        _scrub_strings(_t))
                    if w.casefold() in _scope_names) and \
                    len(_seen_chain) >= 1 and any(
                        name in {w.casefold() for w in re.findall(
                            r"[A-Za-z_][A-Za-z0-9_.]*",
                            _scrub_strings(_t))}
                        for _t in _chain)
                if "#REF!" in target.upper():
                    findings.append(Finding(
                        "warning", "unresolved-reference", sheet.name,
                        "(sheet)",
                        f"defined name '{name}' points at a deleted "
                        f"reference and is not used by any formula: "
                        f"{target}"))
                elif re.search(
                        r"(?<![\w\]])\[[^\]]+\]\s*'?(?:[^'!]*!|"
                        r"[A-Za-z_\u4e00-\u9fff])",
                        _blank_optional_params(target),
                        re.IGNORECASE) or re.search(
                        r"\b(?:IMAGE|RTD|CALL|EVALUATE|WEBSERVICE|FIELDVALUE|"
                        r"COPILOT|TRANSLATE|DETECTLANGUAGE|"
                        r"STOCKHISTORY|"
                        r"IMPORTXML|IMPORTDATA|IMPORTRANGE|"
                        r"REGISTER\.ID)\s*\(|[A-Za-z][\w.]*\|[^!]*!|"
                        r"\bHYPERLINK\s*\(\s*(?!\"#)",
                        target, re.IGNORECASE) or \
                        _entity_field_spans(
                            _scrub_strings(target),
                            sheet.defined_names):
                    findings.append(Finding(
                        "warning", "external-link", sheet.name,
                        "(sheet)",
                        f"defined name '{name}' reads another "
                        f"workbook or reaches outside it and is not "
                        f"used by any formula: {target}"))
                elif re.search(
                        r"\b(?:NOW|TODAY|RAND|RANDBETWEEN|"
                        r"RANDARRAY|CELL|INFO)\s*\(",
                        target, re.IGNORECASE):
                    findings.append(Finding(
                        "warning", "volatile-function", sheet.name,
                        "(sheet)",
                        f"defined name '{name}' hides a volatile "
                        f"function and is not used by any formula: "
                        f"{target}"))
                elif re.search(
                        r"\b(?:INDIRECT|OFFSET)\s*\(",
                        target, re.IGNORECASE) or any(
                        fn.upper().removeprefix("_XLFN.")
                        not in _EXCEL_FUNCTIONS
                        for fn in re.findall(
                            r"\b([A-Za-z_][A-Za-z0-9_.]*)\s*\(",
                            _scrub_strings(target))):
                    findings.append(Finding(
                        "warning", "unresolved-reference",
                        sheet.name, "(sheet)",
                        f"defined name '{name}' uses INDIRECT/"
                        f"OFFSET or an unknown function and is not "
                        f"used by any formula: {target}"))
                elif _formula_rot(
                        _own, _scope_names, sheet.tables,
                        qualified=sheet.qualified_names,
                        qualified_targets=sheet.qualified_targets):
                    findings.append(Finding(
                        "warning", "unresolved-reference",
                        sheet.name, "(sheet)",
                        f"defined name '{name}' is circular or "
                        f"reads a broken/undefined name and is not "
                        f"used by any formula: {target}"))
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
    # Index formula cells by column and by row: scanning
    # every formula cell per reference is O(formulas^2) on a
    # chain (20000 links blew the budget on graph building
    # alone, before any cycle check ran).
    _fc_by_col = {}
    _fc_by_row = {}
    for key in formula_cells:
        _fc_by_col.setdefault((key[0], key[2]), []).append(key)
        _fc_by_row.setdefault((key[0], key[1]), []).append(key)
    for _lst in _fc_by_col.values():
        _lst.sort(key=lambda k: k[1])
    for _lst in _fc_by_row.values():
        _lst.sort(key=lambda k: k[2])
    _fc_col_rows = {k: [x[1] for x in v]
                    for k, v in _fc_by_col.items()}
    _fc_row_cols = {k: [x[2] for x in v]
                    for k, v in _fc_by_row.items()}
    for _i, (key, (sheet, cell)) in enumerate(formula_cells.items()):
        if _i % 256 == 0:
            _check_deadline()
        if len(cell.formula) > MAX_FORMULA_CHARS:
            continue
        try:
            node = _parse_formula(cell.formula)
        except _Unknown:
            continue
        stack = list(_value_ref_nodes(node))
        seen_names = set()
        while stack:
            item = stack.pop()
            if isinstance(item, tuple):
                if item and item[0] in ("name", "table"):
                    if item[0] == "table" or (
                            item[1].casefold()
                            in sheet.tables):
                        _found = _arg_bounds_ex(
                            item[1], sheet, row=cell.row,
                            col=cell.col)
                        if _found:
                            (_rlo, _rhi, _clo, _chi), _own = \
                                _found
                            _ts = (_own or sheet.name).casefold()
                            for _col in range(_clo, _chi + 1):
                                _lst = _fc_by_col.get(
                                    (_ts, _col), ())
                                _rows = _fc_col_rows.get(
                                    (_ts, _col), ())
                                for other in _lst[
                                        bisect.bisect_left(
                                            _rows, _rlo):
                                        bisect.bisect_right(
                                            _rows, _rhi)]:
                                    edges[key].add(other)
                        if item[0] == "table":
                            continue
                    if item[1].casefold() in seen_names:
                        continue
                    seen_names.add(item[1].casefold())
                    target = sheet.defined_names.get(
                        item[1].casefold())
                    if target:
                        try:
                            stack.extend(_value_ref_nodes(
                                _parse_formula(
                                    target.lstrip("="))))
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
                        if c_hi - c_lo <= r_hi - r_lo:
                            for _col in range(
                                    c_lo, c_hi + 1):
                                _lst = _fc_by_col.get(
                                    (target_sheet, _col), ())
                                _rows = _fc_col_rows.get(
                                    (target_sheet, _col), ())
                                for other in _lst[
                                        bisect.bisect_left(
                                            _rows, r_lo):
                                        bisect.bisect_right(
                                            _rows, r_hi)]:
                                    edges[key].add(other)
                        else:
                            for _row in range(
                                    r_lo, r_hi + 1):
                                _lst = _fc_by_row.get(
                                    (target_sheet, _row), ())
                                _cols = _fc_row_cols.get(
                                    (target_sheet, _row), ())
                                for other in _lst[
                                        bisect.bisect_left(
                                            _cols, c_lo):
                                        bisect.bisect_right(
                                            _cols, c_hi)]:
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
    _external_cells = {(f.sheet, f.cell) for f in findings
                       if f.code == "external-link"}
    _named_elsewhere = set()
    for f in findings:
        if f.code in ("external-link", "broken-reference"):
            _named_elsewhere |= {
                m.casefold() for m in re.findall(
                    r"defined name '([^']+)'", f.message)}
    _error_cells_wb = {(f.sheet, f.cell) for f in findings
                       if f.severity == "error"}
    findings = [
        f for f in findings
        if not (f.code == "unresolved-reference"
                and (f.sheet, f.cell) in _external_cells
                and "could not be re-evaluated from "
                    "same-sheet cells" in f.message)
        # A cell already carrying an error (broken sheet,
        # deleted ref) is not also generically "unverified".
        and not (f.code == "unresolved-reference"
                 and (f.sheet, f.cell) in _error_cells_wb
                 and ("could not be re-evaluated" in f.message))
        and not (f.code == "unread-content"
                 and any(
                     m.casefold() in _named_elsewhere
                     for m in re.findall(
                         r"defined name '([^']+)'", f.message)))]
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

def _sanitize_terminal(text) -> str:
    """Strip terminal control / bidi-override characters from
    untrusted text (sheet names, cell contents, file names in
    error messages) before it reaches stdout, stderr or a
    Markdown table: an ANSI escape in a formula must not
    inject into the reader's terminal or log."""
    text = str(text)
    text = re.sub(r"\x1b\[[0-9;]*[A-Za-z]", "", text)
    text = re.sub(r"\x1b\][^\x07\x1b]*(?:\x07|\x1b\\)", "", text)
    text = re.sub(r"[\x00-\x1f\x7f-\x9f]", " ", text)
    text = re.sub(r"[\u200b-\u200f\u202a-\u202e"
                  r"\u2066-\u2069\ufeff\u061c]", "", text)
    return text


def render_markdown(path: Path, sheets: list[Sheet],
                    findings: list[Finding]) -> str:
    errors = sum(1 for f in findings if f.severity == "error")
    warnings = len(findings) - errors
    def clean_text(text):
        out = _sanitize_terminal(text).replace(
            "\\", "\\\\").replace("&", "&amp;")
        for ch in "|<>[]`*_~":
            out = out.replace(
                ch, "&lt;" if ch == "<" else
                "&gt;" if ch == ">" else "\\" + ch)
        return out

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
        lines.append(f"| {f.severity} | {sheet_name} | "
                     f"{clean_text(f.cell)} | "
                     f"`{f.code}` | {msg} |")
    return "\n".join(lines) + "\n"


def _emit(text: str) -> bool:
    """Write report to stdout; False on write failure
    (ENOSPC, closed pipe) so callers exit 2, never 1."""
    try:
        sys.stdout.write(text)
        sys.stdout.flush()
        return True
    except OSError:
        try:
            print("gridgumshoe: cannot write report to "
                  "stdout", file=sys.stderr)
        except OSError:
            pass
        try:
            # Keep the interpreter shutdown flush from
            # turning exit 2 into 120 on a full device.
            _fd = os.open(os.devnull, os.O_WRONLY)
            os.dup2(_fd, sys.stdout.fileno())
        except (OSError, ValueError):
            pass
        return False


def _fail(path: Path, fmt: str, message: str) -> int:
    global _DEADLINE
    _DEADLINE = None
    # Machine consumers get a parseable error object on stdout, not
    # an empty stream; humans still get the message on stderr.
    message = _sanitize_terminal(message)
    if fmt == "json":
        _emit(json.dumps(
            {"schema_version": 1,
             "file": _sanitize_terminal(path.name),
             "error": message, "findings": [],
             "summary": {"sheets": 0, "cells": 0, "errors": 0,
                         "warnings": 0}},
            indent=2, ensure_ascii=False) + "\n")
    try:
        print(f"gridgumshoe: {message}", file=sys.stderr)
    except OSError:
        pass
    return 2


def main(argv: list[str] | None = None) -> int:
    # Reports contain ✅, — and sheet names in any language; a
    # Windows console defaulting to cp1252 must not crash on them.
    for stream in (sys.stdout, sys.stderr):
        try:
            stream.reconfigure(encoding="utf-8", errors="replace")
        except (AttributeError, ValueError, OSError):
            pass
    # SIGPIPE stays ignored (Python default): a closed pipe
    # raises BrokenPipeError inside _emit, which exits 2 per
    # the documented contract. SIG_DFL would kill the process
    # with exit 141 before _emit could handle it.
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
                if re.fullmatch(r"--fo(?:r(?:m(?:a(?:t)?)?)?)?",
                                arg) and i + 1 < len(effective_argv):
                    fmt = effective_argv[i + 1]
                elif re.match(r"--fo(?:r(?:m(?:a(?:t)?)?)?)?=",
                              arg):
                    fmt = arg.split("=", 1)[1]
            message = _sanitize_terminal(message)
            if fmt is not None and fmt.casefold() == "json":
                _emit(json.dumps(
                    {"schema_version": 1, "file": None,
                     "error": message, "findings": [],
                     "summary": {"sheets": 0, "cells": 0,
                                 "errors": 0, "warnings": 0}},
                    indent=2, ensure_ascii=False) + "\n")
            try:
                print(f"gridgumshoe: {message}",
                      file=sys.stderr)
            except OSError:
                pass
            raise SystemExit(2)

    parser = _Parser(
        prog="gridgumshoe",
        description="Spreadsheet health checks for .csv, .xlsx and .xlsm files.",
        epilog="Exit codes: 0 = clean (or below --fail-on), "
               "1 = findings at or above --fail-on, "
               "2 = unreadable input or bad arguments. "
               "Examples: python3 gridgumshoe.py budget.xlsx; "
               "python3 gridgumshoe.py budget.csv "
               "--format json; "
               "python3 gridgumshoe.py budget.xlsx "
               "--fail-on error. Use -- before a file "
               "name starting with a dash. "
               "The input file is never modified and no "
               "network is used.")
    parser.add_argument(
        "file", type=Path,
        help="the .csv, .xlsx or .xlsm file to check")
    parser.add_argument("--format", type=str.casefold,
                        choices=("markdown", "json"),
                        default="markdown",
                        help="report format (default: markdown; "
                             "json carries schema_version 1)")
    parser.add_argument("--fail-on", type=str.casefold,
                        choices=("error", "warning", "never"),
                        default="warning",
                        help="lowest severity that makes the "
                             "exit code 1 (default: warning)")
    parser.add_argument("--version", action="version",
                        version=f"gridgumshoe {__version__}")
    if effective_argv in (["--help"], ["-h"]):
        return 0 if _emit(parser.format_help()) else 2
    if effective_argv == ["--version"]:
        return 0 if _emit(
            f"gridgumshoe {__version__}\n") else 2
    try:
        args = parser.parse_args(effective_argv)
    except OSError:
        return 2  # --help/--version write failed
    except SystemExit:
        # argparse --help writes outside _emit; force the
        # flush now so a closed pipe exits 2, not 120 at
        # interpreter shutdown.
        if not _emit(""):
            return 2
        raise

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
            MemoryError, _BudgetExceeded) as exc:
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
        _ok = _emit(json.dumps(
            {"schema_version": 1,
             "file": _sanitize_terminal(args.file.name),
             "error": None,
             "findings": [f.as_dict() for f in findings],
             "summary": {
                 "sheets": len(sheets),
                 "cells": sum(len(sh.cells) for sh in sheets),
                 "errors": sum(1 for f in findings
                               if f.severity == "error"),
                 "warnings": sum(1 for f in findings
                                 if f.severity == "warning")}},
            indent=2, ensure_ascii=False) + "\n")
    else:
        _ok = _emit(render_markdown(args.file, sheets, findings))
    if not _ok:
        return 2

    if args.fail_on == "never":
        return 0
    threshold = {"error": {"error"}, "warning": {"error", "warning"}}
    return 1 if any(f.severity in threshold[args.fail_on]
                    for f in findings) else 0


if __name__ == "__main__":
    raise SystemExit(main())
