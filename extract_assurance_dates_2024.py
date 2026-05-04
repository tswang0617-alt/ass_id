from __future__ import annotations

import argparse
import datetime as dt
import json
import math
import re
import statistics
import subprocess
import sys
import time
import unicodedata
from collections import Counter, defaultdict
from dataclasses import dataclass, field
from pathlib import Path
from typing import Iterable

import fitz
import openpyxl
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter


REPORT_YEAR = 2024


@dataclass
class Anchor:
    text: str
    norm: str
    weight: int


@dataclass
class DateCandidate:
    normalized: str
    raw: str
    score: int
    context: str
    page_no: int
    block_y_ratio: float | None = None


@dataclass
class PageCandidate:
    page_no: int
    score: int
    page_score: int
    date_score: int
    matched_anchors: list[str]
    title_hits: list[str]
    best_date: DateCandidate | None
    candidate_dates: list[DateCandidate]
    snippet: str
    text_chars: int


@dataclass
class AssuranceTask:
    report_year: int
    market: str
    code: str
    company_name: str
    short_name: str
    assurance_type: str
    reason: str
    org: str
    standard: str
    opinion_type: str
    pdf_path: Path
    anchors: list[Anchor] = field(default_factory=list)


@dataclass
class PageRecord:
    page_no: int
    text: str
    norm_text: str
    blocks: list[tuple[float, float, float, float, str]]
    width: float
    height: float
    text_source: str = "text_layer"
    ocr_error: str = ""
    image_count: int = 0
    image_area_ratio: float = 0.0


def normalize_text(value: object) -> str:
    text = unicodedata.normalize("NFKC", str(value or ""))
    text = re.sub(r"\s+", "", text)
    text = re.sub(r"[()（）\[\]【】{}<>《》,，.。:：;；/／\\\-－_、\"'`~!！?？|]", "", text)
    return text.lower()


def compact_snippet(text: str, max_len: int = 260) -> str:
    text = unicodedata.normalize("NFKC", text or "")
    text = " ".join(text.split())
    return text[:max_len]


def excel_safe(value: object) -> object:
    if isinstance(value, str):
        return ILLEGAL_CHARACTERS_RE.sub("", value)
    return value


def add_anchor(raw: str, anchors: dict[str, Anchor], weight: int) -> None:
    raw = str(raw or "").strip()
    if not raw:
        return
    norm = normalize_text(raw)
    if len(norm) < 2:
        return
    previous = anchors.get(norm)
    if previous is None or weight > previous.weight:
        anchors[norm] = Anchor(raw, norm, weight)


def institution_variants(org: str, assurance_type: str) -> list[Anchor]:
    anchors: dict[str, Anchor] = {}
    org = str(org or "").strip()
    add_anchor(org, anchors, 30)

    no_paren = re.sub(r"[（(].*?[）)]", "", org).strip()
    add_anchor(no_paren, anchors, 26)

    for token in re.findall(r"[A-Za-z][A-Za-z0-9&.]{1,}", org):
        token = token.strip(".")
        if token.lower() not in {"co", "ltd", "limited", "taiwan", "inc", "corp"}:
            add_anchor(token, anchors, 18)

    for part in re.split(r"[()（）,，/／、\s]+", org):
        part = part.strip()
        if len(normalize_text(part)) >= 3:
            add_anchor(part, anchors, 16)

    for suffix in ["股份有限公司", "有限公司", "聯合會計師事務所", "會計師事務所", "集團私人有限公司臺灣分公司", "台灣分公司", "臺灣分公司"]:
        if suffix in org:
            add_anchor(org.split(suffix)[0], anchors, 22)

    norm_org = normalize_text(org)
    synonym_groups = [
        (["bsi", "英國標準協會"], ["BSI", "英國標準協會", "新加坡商英國標準協會", "英國標準協會台灣分公司", "英國標準協會臺灣分公司"]),
        (["sgs", "台灣檢驗科技", "臺灣檢驗科技"], ["SGS", "台灣檢驗科技", "臺灣檢驗科技", "SGS台灣檢驗科技", "SGS臺灣檢驗科技"]),
        (["格瑞"], ["格瑞國際驗證", "格瑞國際", "格瑞"]),
        (["法標", "法國標準", "afnor"], ["法標國際認證", "法國標準協會", "AFNOR"]),
        (["亞瑞仕"], ["亞瑞仕國際驗證", "亞瑞仕"]),
        (["衛理"], ["台灣衛理", "臺灣衛理", "衛理國際"]),
        (["tuv", "tüv", "德國萊因"], ["TUV", "TÜV", "德國萊因"]),
        (["資誠", "pwc"], ["資誠", "PwC", "普華永道"]),
        (["安永", "ey"], ["安永", "EY"]),
        (["kpmg", "安侯建業"], ["KPMG", "安侯建業", "KPMG安侯建業"]),
        (["deloitte", "勤業眾信"], ["Deloitte", "勤業眾信"]),
        (["國富浩華", "crowe"], ["國富浩華", "Crowe"]),
        (["秉承"], ["秉承"]),
        (["利安達"], ["利安達", "Reanda"]),
        (["青山永續"], ["青山永續"]),
        (["正大", "grantthornton"], ["正大", "Grant Thornton"]),
        (["思享永續"], ["思享永續"]),
        (["揚智"], ["揚智"]),
        (["永安"], ["永安"]),
    ]
    for triggers, variants in synonym_groups:
        if any(trigger in norm_org for trigger in triggers):
            for variant in variants:
                add_anchor(variant, anchors, 20)

    return sorted(anchors.values(), key=lambda a: (-a.weight, -len(a.norm), a.text))


ROC_PREFIX_PATTERN = r"(中\s*華\s*民\s*國|民\s*國)?"
DATE_DIGIT_CHARS = "0-9０-９"
DATE_PATTERNS = [
    re.compile(rf"{ROC_PREFIX_PATTERN}\s*([{DATE_DIGIT_CHARS}]{{2,4}})\s*年\s*([{DATE_DIGIT_CHARS}]{{1,2}})\s*月\s*([{DATE_DIGIT_CHARS}]{{1,2}})\s*日"),
    re.compile(rf"{ROC_PREFIX_PATTERN}\s*([{DATE_DIGIT_CHARS}]{{2,4}})\s*([./-])\s*([{DATE_DIGIT_CHARS}]{{1,2}})\s*\3\s*([{DATE_DIGIT_CHARS}]{{1,2}})"),
]

CHINESE_NUM_CHARS = "零〇○ＯO0０一二三四五六七八九十百千廿卅兩元"
CHINESE_DATE_PATTERN = re.compile(
    rf"{ROC_PREFIX_PATTERN}\s*([{CHINESE_NUM_CHARS}\s]{{1,14}})\s*年\s*"
    rf"([{CHINESE_NUM_CHARS}\s]{{1,8}})\s*月\s*"
    rf"([{CHINESE_NUM_CHARS}\s]{{1,8}})\s*日"
)

MONTHS = {
    "jan": 1,
    "january": 1,
    "feb": 2,
    "february": 2,
    "mar": 3,
    "march": 3,
    "apr": 4,
    "april": 4,
    "may": 5,
    "jun": 6,
    "june": 6,
    "jul": 7,
    "july": 7,
    "aug": 8,
    "august": 8,
    "sep": 9,
    "sept": 9,
    "september": 9,
    "oct": 10,
    "october": 10,
    "nov": 11,
    "november": 11,
    "dec": 12,
    "december": 12,
}
EN_DATE_PATTERNS = [
    re.compile(r"\b([0-9]{1,2})\s+(Jan(?:uary)?|Feb(?:ruary)?|Mar(?:ch)?|Apr(?:il)?|May|Jun(?:e)?|Jul(?:y)?|Aug(?:ust)?|Sep(?:t(?:ember)?)?|Oct(?:ober)?|Nov(?:ember)?|Dec(?:ember)?)\.?,?\s+([0-9]{4})\b", re.I),
    re.compile(r"\b(Jan(?:uary)?|Feb(?:ruary)?|Mar(?:ch)?|Apr(?:il)?|May|Jun(?:e)?|Jul(?:y)?|Aug(?:ust)?|Sep(?:t(?:ember)?)?|Oct(?:ober)?|Nov(?:ember)?|Dec(?:ember)?)\.?\s+([0-9]{1,2}),?\s+([0-9]{4})\b", re.I),
]


TITLE_WEIGHTS = {
    "獨立有限確信報告": 34,
    "會計師確信報告": 34,
    "永續報告書確信報告": 34,
    "第三方確信報告": 34,
    "外部確信報告": 34,
    "外部保證報告": 34,
    "確信機構意見書": 34,
    "獨立確信報告": 32,
    "有限確信報告": 30,
    "確信報告": 22,
    "確信聲明": 20,
    "有限確信": 16,
    "獨立保證意見聲明書": 34,
    "獨立保證聲明書": 30,
    "保證聲明書": 26,
    "保證聲明": 22,
    "保證報告": 20,
    "保證證書": 26,
    "獨立第三方查證聲明書": 34,
    "查證聲明書": 28,
    "查證聲明": 24,
    "查證報告": 22,
    "查證證書": 30,
    "驗證聲明書": 28,
    "驗證聲明": 24,
    "驗證報告": 22,
    "驗證證書": 26,
    "第三方查證": 20,
    "第三方驗證": 20,
    "第三方保證": 20,
    "獨立保證": 20,
    "AA1000": 10,
    "AA1000AS": 12,
    "ISAE3000": 12,
    "ISAE 3000": 12,
    "確信準則3000": 14,
    "中華確信準則": 12,
    "非屬歷史性財務資訊": 12,
    "Independent Assurance Statement": 24,
    "Assurance Statement": 20,
    "Verification Statement": 20,
    "Limited Assurance": 16,
}

DATE_POSITIVE_TERMS = {
    "簽署": 16,
    "簽發": 16,
    "出具": 16,
    "報告日": 16,
    "報告日期": 18,
    "確信報告日": 20,
    "查證日期": 16,
    "驗證日期": 16,
    "保證日期": 16,
    "聲明書日期": 16,
    "日期": 8,
    "核發": 8,
    "會計師": 8,
    "代表": 4,
    "主任稽核員": 5,
    "執業會計師": 8,
    "Date": 8,
    "Issued": 10,
    "Signed": 14,
    "For and on behalf": 10,
}

DATE_NEGATIVE_TERMS = {
    "報導期間": -24,
    "報告期間": -24,
    "涵蓋期間": -22,
    "揭露期間": -20,
    "資料期間": -18,
    "自": -4,
    "至": -4,
    "期間": -10,
    "年度": -6,
    "使用聲明": -18,
    "GRI": -12,
    "有效期限": -20,
    "證書有效": -20,
    "內部稽核": -12,
    "前一本報告": -12,
    "上一版": -10,
    "during": -14,
    "period": -12,
    "for the period": -18,
    "coverage period": -18,
}

ADDITIVE_TITLE_WEIGHTS = {
    "第三方保證聲明書": 32,
    "獨立第三方保證聲明書": 34,
    "第三方確信聲明書": 32,
    "獨立第三方確信聲明書": 34,
    "永續報告書保證聲明書": 34,
    "永續報告書確信聲明書": 34,
    "Independent Assurance Opinion Statement": 28,
    "Independent Verification Opinion Statement": 28,
    "Independent Verification Statement": 26,
    "Sustainability Assurance Statement": 28,
}

ADDITIVE_DATE_NEGATIVE_TERMS = {
    "有效期": -24,
    "有效期間": -24,
    "到期日": -24,
    "證書號碼": -18,
    "憑證": -16,
    "管理系統": -16,
    "財務報表": -16,
    "截至": -10,
    "基準日": -12,
    "審查期間": -18,
    "查證期間": -18,
    "驗證期間": -18,
    "保證期間": -18,
    "valid until": -26,
    "valid from": -22,
    "certificate is valid": -26,
    "certified on": -18,
    "expiry": -20,
    "expiration": -20,
    "reporting period": -24,
}

for term, weight in ADDITIVE_TITLE_WEIGHTS.items():
    TITLE_WEIGHTS.setdefault(term, weight)
for term, weight in ADDITIVE_DATE_NEGATIVE_TERMS.items():
    DATE_NEGATIVE_TERMS.setdefault(term, weight)


APPENDIX_TERMS = [
    "附錄",
    "附表",
    "appendix",
    "附錄一",
    "附錄二",
    "附錄三",
    "附錄四",
    "附錄五",
]

ASSURANCE_BODY_TERMS = {
    "責任": 4,
    "查證範圍": 8,
    "查證標準": 8,
    "保證範圍": 8,
    "保證標準": 8,
    "確信範圍": 8,
    "確信標的": 10,
    "標的資訊": 10,
    "受查者": 8,
    "結論": 8,
    "查證結論": 12,
    "確信結論": 12,
    "保證結論": 12,
    "執行程序": 6,
    "查證程序": 8,
    "有限確信": 8,
    "中度保證": 8,
    "For and on behalf": 8,
    "Conclusion": 8,
}

GRI_INDEX_TERMS = [
    "GRI內容索引",
    "GRI準則內容索引",
    "GRI準則索引",
    "GRI索引",
    "GRI Standards Index",
    "內容索引表",
    "準則對照表",
    "SASB索引",
    "TCFD揭露對照表",
]

REFERRAL_ONLY_TERMS = [
    "請參閱附錄",
    "請詳附錄",
    "詳附錄",
    "詳閱本報告書附錄",
    "請見附錄",
    "請參閱本報告書附錄",
    "確信報告請參閱附錄",
    "確信報告於",
    "確信報告請參閱",
    "查證聲明書請參閱",
    "保證聲明書請參閱",
    "請參照附錄",
    "詳見附錄",
    "請參閱附表",
    "詳見附表",
    "請參閱第",
    "詳見第",
    "參閱本報告附錄",
]

GHG_TERMS = [
    "溫室氣體",
    "溫室氣體盤查",
    "溫室氣體查證",
    "溫室氣體查驗",
    "溫室氣體確信",
    "GHG",
    "ISO 14064",
    "ISO14064",
    "Greenhouse Gas",
]

NON_REPORT_CERTIFICATE_TERMS = [
    "ISO 9001",
    "ISO9001",
    "ISO 14001",
    "ISO14001",
    "ISO 45001",
    "ISO45001",
    "ISO 27001",
    "ISO27001",
    "ISO/IEC 27001",
    "ISO 50001",
    "ISO50001",
    "ISO 14064",
    "ISO14064",
    "ISO 14067",
    "ISO14067",
    "PAS 2060",
    "CNS 14064",
    "管理系統",
    "證書有效",
    "有效期限",
    "valid until",
    "valid from",
    "certificate is valid",
    "certified that",
    "certification",
]

REPORT_ASSURANCE_CERTIFICATE_KEEP_TERMS = [
    "永續報告",
    "永續報告書",
    "sustainability report",
    "AA1000",
    "AA1000AS",
    "Assurance Statement",
    "Independent Assurance",
    "保證聲明書",
    "確信報告",
    "確信聲明",
    "查證聲明書",
    "第三方確信",
    "第三方保證",
]

ACCOUNTING_PROVIDER_TERMS = [
    "會計師",
    "會計師事務所",
    "資誠",
    "勤業眾信",
    "安侯建業",
    "安永",
    "致遠",
    "維揚",
    "Crowe",
    "PwC",
    "KPMG",
    "Deloitte",
    "EY",
    "Grant Thornton",
    "Reanda",
]

ACCOUNTING_STANDARD_TERMS = [
    "ISAE 3000",
    "ISAE3000",
    "確信準則3000",
    "確信準則 3000",
    "原公報第一號",
    "中華確信準則",
    "非屬歷史性財務資訊",
]

ACCOUNTING_ASSURANCE_TERMS = [
    "會計師有限確信報告",
    "會計師確信報告",
    "有限確信報告",
    "確信準則3000",
    "ISAE 3000",
    "ISAE3000",
    "International Standard on Assurance Engagements",
    "非屬歷史性財務資訊",
    "會計師",
    "執業會計師",
    "會計師事務所",
]

THIRD_PARTY_ONLY_TERMS = [
    "第三方查證聲明書",
    "獨立第三方查證聲明書",
    "第三方查證",
    "第三方驗證",
    "查證聲明書",
    "查證聲明",
    "查證證書",
    "驗證聲明書",
    "驗證聲明",
    "驗證證書",
    "保證聲明書",
    "保證聲明",
    "保證證書",
    "AA1000",
    "AA1000AS",
    "SGS",
    "BSI",
    "AFNOR",
    "Bureau Veritas",
    "TUV",
    "TÜV",
    "格瑞",
    "台灣檢驗科技",
]

STRONG_THIRD_PARTY_CONFLICT_TERMS = [
    "SGS",
    "台灣檢驗科技",
    "Bureau Veritas",
    "BUREAU VERITAS",
    "AFNOR",
    "BSI",
    "TUV",
    "TÜV",
    "格瑞",
    "AA1000",
    "AA1000AS",
    "查證標準",
    "保證標準",
]


def normalize_date(prefix: str | None, year: str, month: str, day: str) -> str | None:
    try:
        y = int(unicodedata.normalize("NFKC", str(year)).strip())
        m = int(unicodedata.normalize("NFKC", str(month)).strip())
        d = int(unicodedata.normalize("NFKC", str(day)).strip())
    except (TypeError, ValueError):
        return None
    if prefix or y < 1911:
        y += 1911
    try:
        value = dt.date(y, m, d)
    except ValueError:
        return None
    if not (dt.date(2000, 1, 1) <= value <= dt.date(2035, 12, 31)):
        return None
    return value.isoformat()


def chinese_number_to_int(value: str) -> int | None:
    text = unicodedata.normalize("NFKC", re.sub(r"\s+", "", value or ""))
    if not text:
        return None
    if text.isdigit():
        return int(text)
    text = text.replace("元", "一").replace("廿", "二十").replace("卅", "三十")
    digit_map = {
        "零": 0,
        "〇": 0,
        "○": 0,
        "Ｏ": 0,
        "O": 0,
        "o": 0,
        "0": 0,
        "一": 1,
        "二": 2,
        "兩": 2,
        "三": 3,
        "四": 4,
        "五": 5,
        "六": 6,
        "七": 7,
        "八": 8,
        "九": 9,
    }
    unit_map = {"十": 10, "百": 100, "千": 1000}

    # Years are often written digit-by-digit: 民國一一四年 or 二零二五年.
    if len(text) > 1 and all(char in digit_map for char in text):
        return int("".join(str(digit_map[char]) for char in text))
    if len(text) == 1 and text in digit_map:
        return digit_map[text]

    total = 0
    current = 0
    for char in text:
        if char in digit_map:
            current = digit_map[char]
        elif char in unit_map:
            unit = unit_map[char]
            total += (current or 1) * unit
            current = 0
        else:
            return None
    return total + current


def date_text_variants(text: str) -> list[str]:
    variants = []
    base = text or ""
    for candidate in (base, unicodedata.normalize("NFKC", base)):
        if candidate and candidate not in variants:
            variants.append(candidate)
        collapsed = re.sub(r"\s+", "", candidate)
        if collapsed and collapsed not in variants:
            variants.append(collapsed)
    return variants or [""]


def normalize_chinese_date(prefix: str | None, year: str, month: str, day: str) -> str | None:
    parsed_year = chinese_number_to_int(year)
    parsed_month = chinese_number_to_int(month)
    parsed_day = chinese_number_to_int(day)
    if parsed_year is None or parsed_month is None or parsed_day is None:
        return None
    return normalize_date(prefix, str(parsed_year), str(parsed_month), str(parsed_day))


def normalize_english_date(groups: tuple[str, ...], pattern_index: int) -> str | None:
    if pattern_index == 0:
        day, month_name, year = groups
    else:
        month_name, day, year = groups
    month = MONTHS.get(month_name.lower().rstrip("."))
    if not month:
        return None
    try:
        return dt.date(int(year), month, int(day)).isoformat()
    except ValueError:
        return None


def date_score(normalized: str, raw: str, context: str, report_year: int, y_ratio: float | None, anchors: list[Anchor]) -> int:
    score = 0
    date_value = dt.date.fromisoformat(normalized)
    if date_value.year == report_year + 1:
        score += 24
    elif date_value.year == report_year:
        score += 3
    elif date_value.year == report_year + 2:
        score += 5
    else:
        score -= 12

    if date_value == dt.date(report_year, 1, 1) or date_value == dt.date(report_year, 12, 31):
        score -= 36
    if date_value == dt.date(report_year + 1, 1, 1) or date_value == dt.date(report_year + 1, 12, 31):
        score -= 28
    if date_value.month in {5, 6, 7, 8, 9} and date_value.year == report_year + 1:
        score += 8

    for term, weight in DATE_POSITIVE_TERMS.items():
        if term in context:
            score += weight
    for term, weight in DATE_NEGATIVE_TERMS.items():
        if term in context:
            score += weight

    norm_context = normalize_text(context)
    if any(anchor.norm in norm_context for anchor in anchors[:8]):
        score += 8

    if y_ratio is not None:
        if y_ratio >= 0.82:
            score += 16
        elif y_ratio >= 0.65:
            score += 10
        elif y_ratio <= 0.25:
            score -= 6

    if re.search(r"20[0-9]{2}\s*[./-]\s*0?1\s*[./-]\s*0?1", raw) or "1月1日" in raw:
        score -= 16
    if re.search(r"20[0-9]{2}\s*[./-]\s*12\s*[./-]\s*31", raw) or "12月31日" in raw:
        score -= 16

    return score


def collect_dates_from_text(page_no: int, text: str, blocks: list[tuple[float, float, float, float, str]], height: float, report_year: int, anchors: list[Anchor]) -> list[DateCandidate]:
    candidates: dict[tuple[str, str], DateCandidate] = {}

    def add_candidate(normalized: str | None, raw: str, context: str, y_ratio: float | None) -> None:
        if not normalized:
            return
        score = date_score(normalized, raw, context, report_year, y_ratio, anchors)
        key = (normalized, re.sub(r"\s+", "", unicodedata.normalize("NFKC", raw.strip())))
        candidate = DateCandidate(normalized, raw.strip(), score, compact_snippet(context, 220), page_no, y_ratio)
        previous = candidates.get(key)
        if previous is None or candidate.score > previous.score:
            candidates[key] = candidate

    for source_text in date_text_variants(text):
        for pattern in DATE_PATTERNS:
            for match in pattern.finditer(source_text):
                if len(match.groups()) == 5:
                    normalized = normalize_date(match.group(1), match.group(2), match.group(4), match.group(5))
                else:
                    normalized = normalize_date(match.group(1), match.group(2), match.group(3), match.group(4))
                start, end = match.span()
                context = source_text[max(0, start - 120): min(len(source_text), end + 120)]
                add_candidate(normalized, match.group(0), context, None)

        for match in CHINESE_DATE_PATTERN.finditer(source_text):
            normalized = normalize_chinese_date(match.group(1), match.group(2), match.group(3), match.group(4))
            start, end = match.span()
            context = source_text[max(0, start - 120): min(len(source_text), end + 120)]
            add_candidate(normalized, match.group(0), context, None)

        for idx, pattern in enumerate(EN_DATE_PATTERNS):
            for match in pattern.finditer(source_text):
                normalized = normalize_english_date(match.groups(), idx)
                start, end = match.span()
                context = source_text[max(0, start - 120): min(len(source_text), end + 120)]
                add_candidate(normalized, match.group(0), context, None)

    for x0, y0, x1, y1, block_text in blocks:
        y_ratio = (y0 + y1) / 2 / height if height else None
        for source_text in date_text_variants(block_text):
            for pattern in DATE_PATTERNS:
                for match in pattern.finditer(source_text):
                    if len(match.groups()) == 5:
                        normalized = normalize_date(match.group(1), match.group(2), match.group(4), match.group(5))
                    else:
                        normalized = normalize_date(match.group(1), match.group(2), match.group(3), match.group(4))
                    start, end = match.span()
                    context = source_text[max(0, start - 120): min(len(source_text), end + 120)]
                    add_candidate(normalized, match.group(0), context, y_ratio)
            for match in CHINESE_DATE_PATTERN.finditer(source_text):
                normalized = normalize_chinese_date(match.group(1), match.group(2), match.group(3), match.group(4))
                start, end = match.span()
                context = source_text[max(0, start - 120): min(len(source_text), end + 120)]
                add_candidate(normalized, match.group(0), context, y_ratio)
            for idx, pattern in enumerate(EN_DATE_PATTERNS):
                for match in pattern.finditer(source_text):
                    normalized = normalize_english_date(match.groups(), idx)
                    start, end = match.span()
                    context = source_text[max(0, start - 120): min(len(source_text), end + 120)]
                    add_candidate(normalized, match.group(0), context, y_ratio)

    return sorted(candidates.values(), key=lambda c: (c.score, c.normalized), reverse=True)


def title_hits_for_text(text: str) -> list[str]:
    hits = []
    norm = normalize_text(text)
    for term in TITLE_WEIGHTS:
        if normalize_text(term) in norm:
            hits.append(term)
    return hits


def page_title_score(text: str) -> tuple[int, list[str]]:
    score = 0
    hits = []
    norm = normalize_text(text)
    for term, weight in TITLE_WEIGHTS.items():
        if normalize_text(term) in norm:
            score += weight
            hits.append(term)
    return score, hits


def is_statement_title_term(term: str) -> bool:
    norm = normalize_text(term)
    return any(token in norm for token in ["報告", "聲明", "證書", "意見書", "statement", "report"])


def toc_penalty(text: str, page_no: int) -> int:
    norm = normalize_text(text)
    penalty = 0
    if page_no <= 8 and ("目錄" in text or "contents" in norm):
        penalty += 60
    if "gri內容索引" in norm or "gri準則索引" in norm or "使用聲明" in text:
        penalty += 20
    if "關於本報告書" in text or "編輯方針" in text or "報告書編輯原則" in text:
        penalty += 45
    if "報告書之期間" in text or "報導期間" in text or "涵蓋期間" in text:
        penalty += 35
    if any(term in text for term in ["請參閱附錄", "請詳附錄", "詳附錄", "詳閱本報告書附錄", "請見附錄", "請參閱本報告書附錄"]):
        penalty += 45
    if "本報告書已委託" in text and any(term in text for term in ["請參閱", "詳閱", "詳附錄", "請見"]):
        penalty += 35
    return penalty


def term_in_text(text: str, norm: str, term: str) -> bool:
    return term in text or normalize_text(term) in norm


def task_text(task: AssuranceTask) -> str:
    return " ".join([task.assurance_type, task.org, task.standard, task.opinion_type])


def task_norm(task: AssuranceTask) -> str:
    return normalize_text(task_text(task))


def has_any_term(text: str, norm: str, terms: Iterable[str]) -> bool:
    return any(term_in_text(text, norm, term) for term in terms)


def is_accounting_provider_task(task: AssuranceTask) -> bool:
    text = task_text(task)
    norm = normalize_text(text)
    provider_hit = has_any_term(task.org, normalize_text(task.org), ACCOUNTING_PROVIDER_TERMS)
    standard_hit = has_any_term(text, norm, ACCOUNTING_STANDARD_TERMS)
    return provider_hit and (standard_hit or task.assurance_type == "會計師確信")


def effective_assurance_type(task: AssuranceTask) -> str:
    """Use provider/standard to route accounting-firm assurance even if Excel typed it as third-party."""
    if task.assurance_type == "會計師確信" or is_accounting_provider_task(task):
        return "會計師確信"
    return "第三方確信"


def has_accounting_page_signal(text: str, norm: str, task: AssuranceTask) -> bool:
    return bool(matched_anchors_for_page(norm, task.anchors)) or has_any_term(text, norm, ACCOUNTING_ASSURANCE_TERMS)


def has_third_party_only_page_signal(text: str, norm: str) -> bool:
    return has_any_term(text, norm, THIRD_PARTY_ONLY_TERMS)


def has_strong_third_party_conflict_signal(text: str, norm: str) -> bool:
    return has_any_term(text, norm, STRONG_THIRD_PARTY_CONFLICT_TERMS)


def is_conflicting_page_for_task(page: PageRecord, task: AssuranceTask) -> bool:
    effective_type = effective_assurance_type(task)
    if effective_type == "會計師確信":
        return (
            has_strong_third_party_conflict_signal(page.text, page.norm_text)
            and not has_accounting_page_signal(page.text, page.norm_text, task)
        )
    return False


def page_image_stats(page: fitz.Page, rect: fitz.Rect) -> tuple[int, float]:
    """Estimate whether a PDF page embeds the assurance report as images."""
    try:
        images = page.get_image_info(xrefs=True)
    except Exception:
        images = []
    if not images:
        return 0, 0.0
    page_area = max(1.0, float(rect.width * rect.height))
    image_area = 0.0
    for image in images:
        bbox = image.get("bbox")
        if not bbox:
            continue
        try:
            box = fitz.Rect(bbox)
        except Exception:
            continue
        image_area += max(0.0, float(box.width * box.height))
    return len(images), min(1.0, image_area / page_area)


def detect_appendix_start_page(pages: list[PageRecord]) -> int:
    if not pages:
        return 1
    total_pages = len(pages)
    if total_pages <= 12:
        return 1

    floor_page = max(1, math.floor(total_pages * 0.35))
    appendix_hits = []
    for page in pages:
        if page.page_no < floor_page:
            continue
        if any(term_in_text(page.text, page.norm_text, term) for term in APPENDIX_TERMS):
            if page.page_no < total_pages * 0.55 and ("目錄" in page.text or "contents" in page.norm_text):
                continue
            appendix_hits.append(page.page_no)

    if appendix_hits:
        return max(1, min(appendix_hits) - 1)
    return max(1, math.floor(total_pages * 0.55))


def is_gri_index_page(text: str) -> bool:
    norm = normalize_text(text)
    term_hits = sum(1 for term in GRI_INDEX_TERMS if term_in_text(text, norm, term))
    disclosure_hits = len(re.findall(r"\b(?:GRI\s*)?[0-9]{2,3}-[0-9]{1,2}\b", text, re.I))
    standard_hits = len(re.findall(r"\b(?:SASB|TCFD|IFRS|ESRS)\b", text, re.I))
    return term_hits > 0 or disclosure_hits >= 8 or standard_hits >= 8


def is_referral_only_page(text: str) -> bool:
    norm = normalize_text(text)
    if any(term_in_text(text, norm, term) for term in REFERRAL_ONLY_TERMS):
        return True
    if "外部保證" in text and any(term in text for term in ["請參閱", "詳閱", "詳見", "請見"]):
        return True
    if "外部確信" in text and any(term in text for term in ["請參閱", "詳閱", "詳見", "請見"]):
        return True
    return False


def is_greenhouse_statement_page(text: str) -> bool:
    norm = normalize_text(text)
    lead_norm = normalize_text(text[:1200])
    if not any(term_in_text(text, norm, term) for term in GHG_TERMS):
        return False

    statementish = any(
        term in lead_norm
        for term in [
            normalize_text("溫室氣體查證聲明書"),
            normalize_text("溫室氣體查驗聲明書"),
            normalize_text("溫室氣體驗證聲明書"),
            normalize_text("查驗聲明書"),
            normalize_text("驗證聲明書"),
            "verificationstatement",
        ]
    )
    sustainability_statement = any(term in lead_norm for term in ["永續報告書", "永續報告", "sustainabilityreport"]) and any(
        term in lead_norm
        for term in [
            normalize_text("保證聲明書"),
            normalize_text("確信報告"),
            normalize_text("查證聲明書"),
            "assurancestatement",
        ]
    )
    if statementish and not sustainability_statement:
        return True
    if "iso14064" in norm and not sustainability_statement:
        return True
    return False


def is_greenhouse_topic_page(text: str, norm: str | None = None) -> bool:
    norm = norm if norm is not None else normalize_text(text)
    return any(term_in_text(text, norm, term) for term in GHG_TERMS)


def is_non_report_certificate_page(text: str, norm: str | None = None) -> bool:
    """Exclude management-system/GHG certificate pages that sit beside assurance statements."""
    norm = norm if norm is not None else normalize_text(text)
    if not any(term_in_text(text, norm, term) for term in NON_REPORT_CERTIFICATE_TERMS):
        return False
    keep_as_assurance = any(term_in_text(text, norm, term) for term in REPORT_ASSURANCE_CERTIFICATE_KEEP_TERMS)
    if keep_as_assurance:
        return False
    certificate_signal = any(
        token in norm
        for token in [
            "certificate",
            "certification",
            normalize_text("證書"),
            normalize_text("管理系統"),
            normalize_text("有效期限"),
            "validuntil",
            "validfrom",
        ]
    )
    return certificate_signal


def image_assurance_score(page: PageRecord, task: AssuranceTask, total_pages: int, appendix_start_page: int) -> int:
    if page.page_no < appendix_start_page or page.image_count <= 0:
        return 0
    if is_greenhouse_statement_page(page.text):
        return 0
    if is_non_report_certificate_page(page.text, page.norm_text):
        return 0
    norm = page.norm_text
    if is_greenhouse_topic_page(page.text, norm):
        return 0

    title_score, title_hits = page_title_score(page.text)
    anchors = matched_anchors_for_page(norm, task.anchors)
    score = 0
    if page.image_area_ratio >= 0.18:
        score += 18
    if page.image_count >= 2:
        score += 10
    score += min(36, title_score)
    score += min(24, len(anchors) * 12)
    if any(term_in_text(page.text, norm, term) for term in task_review_terms(task)):
        score += 10
    if any(term_in_text(page.text, norm, term) for term in APPENDIX_TERMS):
        score += 6
    if page.page_no / max(1, total_pages) >= 0.72:
        score += 6
    if is_gri_index_page(page.text) and not any(is_statement_title_term(hit) for hit in title_hits):
        score -= 30
    if is_referral_only_page(page.text) and not title_hits:
        score -= 20
    return score


def matched_anchors_for_page(page_norm: str, anchors: list[Anchor]) -> list[Anchor]:
    matches = []
    for anchor in anchors:
        if anchor.norm and anchor.norm in page_norm:
            matches.append(anchor)
    return matches


def score_page(page: PageRecord, task: AssuranceTask, total_pages: int, appendix_start_page: int = 1) -> PageCandidate | None:
    if page.page_no < appendix_start_page:
        return None
    if is_greenhouse_statement_page(page.text):
        return None
    if is_non_report_certificate_page(page.text, page.norm_text):
        return None

    anchors = matched_anchors_for_page(page.norm_text, task.anchors)
    title_score, title_hits = page_title_score(page.text)
    statement_title_hits = [hit for hit in title_hits if is_statement_title_term(hit)]
    statement_title_score = sum(TITLE_WEIGHTS[hit] for hit in statement_title_hits)
    supporting_title_score = min(18, title_score - statement_title_score)

    anchor_score = 0
    for anchor in anchors[:8]:
        anchor_score += anchor.weight
    if len(anchors) > 1:
        anchor_score += min(10, len(anchors) * 2)
    if anchors and statement_title_score:
        anchor_score += 18

    type_score = 0
    norm = page.norm_text
    effective_type = effective_assurance_type(task)
    if is_conflicting_page_for_task(page, task):
        return None
    if effective_type == "會計師確信":
        for term in ["會計師", "確信報告", "有限確信", "確信準則3000", "中華確信準則", "非屬歷史性財務資訊"]:
            if normalize_text(term) in norm:
                type_score += 7
    else:
        for term in ["第三方", "查證聲明", "查證證書", "驗證聲明", "驗證證書", "保證聲明", "保證證書", "AA1000", "AA1000AS", "保證標準", "查證標準"]:
            if normalize_text(term) in norm:
                type_score += 7

    standard_score = 0
    standard_norm = normalize_text(task.standard)
    if standard_norm:
        for token in ["aa1000", "isae3000", "確信準則3000", "中華確信準則", "第1類型", "第2類型", "type1", "type2"]:
            if token in standard_norm and token in norm:
                standard_score += 8

    body_score = 0
    for term, weight in ASSURANCE_BODY_TERMS.items():
        if term_in_text(page.text, norm, term):
            body_score += weight
    body_score = min(body_score, 34)

    position_ratio = page.page_no / max(1, total_pages)
    position_score = 0
    if position_ratio >= 0.82:
        position_score += 18
    elif position_ratio >= 0.68:
        position_score += 12
    elif position_ratio >= 0.55:
        position_score += 8
    if any(term_in_text(page.text, norm, term) for term in APPENDIX_TERMS):
        position_score += 10

    dates = collect_dates_from_text(page.page_no, page.text, page.blocks, page.height, task.report_year, task.anchors)
    best_date = dates[0] if dates and dates[0].score >= 8 else None
    date_part = max(0, best_date.score) if best_date else 0
    date_part = min(date_part, 40)

    penalty = toc_penalty(page.text, page.page_no)
    if is_gri_index_page(page.text) and not (statement_title_score >= 28 and body_score >= 18):
        penalty += 85
    if is_referral_only_page(page.text) and body_score < 18:
        penalty += 70
    if is_greenhouse_topic_page(page.text, norm) and not (anchors and body_score >= 18):
        penalty += 65
    if effective_type == "第三方確信" and not anchors and any(term in page.text for term in ["會計師", "確信報告"]):
        penalty += 35
    page_score = anchor_score + statement_title_score + supporting_title_score + type_score + standard_score + body_score + position_score - penalty
    total_score = page_score + date_part

    has_statement_signal = bool(statement_title_hits) or (bool(anchors) and body_score >= 18 and type_score >= 14)
    if not has_statement_signal:
        return None
    if total_score < 28:
        return None

    snippet = best_snippet(page.text, task.anchors, title_hits, best_date)
    return PageCandidate(
        page_no=page.page_no,
        score=total_score,
        page_score=page_score,
        date_score=best_date.score if best_date else 0,
        matched_anchors=[a.text for a in anchors[:8]],
        title_hits=title_hits[:8],
        best_date=best_date,
        candidate_dates=dates[:8],
        snippet=snippet,
        text_chars=len(page.text),
    )


def attach_adjacent_dates(candidates: list[PageCandidate], pages: list[PageRecord], task: AssuranceTask) -> None:
    """Attach a nearby signing date to multi-page assurance reports.

    Accounting assurance reports often start with a strong title on one page and
    carry the signature/date block on the next page. This keeps the page location
    anchored to the report while still extracting the signing date.
    """
    page_by_no = {page.page_no: page for page in pages}
    for candidate in candidates:
        if candidate.page_score < 45:
            continue
        if not candidate.title_hits:
            continue
        current_score = candidate.best_date.score if candidate.best_date else -999
        nearby_dates: list[DateCandidate] = []
        for offset in [1, 2, 3, -1, 4]:
            nearby = page_by_no.get(candidate.page_no + offset)
            if nearby is None:
                continue
            if is_conflicting_page_for_task(nearby, task):
                continue
            dates = collect_dates_from_text(nearby.page_no, nearby.text, nearby.blocks, nearby.height, task.report_year, task.anchors)
            for date in dates:
                adjusted = DateCandidate(
                    normalized=date.normalized,
                    raw=date.raw,
                    score=date.score - abs(offset) * 3,
                    context=date.context,
                    page_no=date.page_no,
                    block_y_ratio=date.block_y_ratio,
                )
                if adjusted.score >= 18:
                    nearby_dates.append(adjusted)
        if not nearby_dates:
            continue
        nearby_dates.sort(key=lambda item: (item.score, item.normalized), reverse=True)
        best_nearby = nearby_dates[0]
        if candidate.best_date is None or best_nearby.score > current_score + 6:
            candidate.best_date = best_nearby
            candidate.date_score = best_nearby.score
            candidate.score = candidate.page_score + min(max(best_nearby.score, 0), 40)
        merged = candidate.candidate_dates + nearby_dates
        seen = set()
        deduped = []
        for date in sorted(merged, key=lambda item: (item.score, item.normalized), reverse=True):
            key = (date.page_no, date.normalized, date.raw)
            if key in seen:
                continue
            seen.add(key)
            deduped.append(date)
        candidate.candidate_dates = deduped[:8]


def best_snippet(text: str, anchors: list[Anchor], title_hits: list[str], best_date: DateCandidate | None) -> str:
    positions = []
    norm_text = normalize_text(text)
    for anchor in anchors[:8]:
        idx = norm_text.find(anchor.norm)
        if idx >= 0:
            positions.append(idx)
    for title in title_hits:
        idx = text.find(title)
        if idx >= 0:
            positions.append(idx)
    if best_date:
        idx = text.find(best_date.raw)
        if idx >= 0:
            positions.append(idx)
    if not positions:
        return compact_snippet(text, 360)
    idx = min(positions)
    return compact_snippet(text[max(0, idx - 180): idx + 420], 520)


def confidence_label(score: int, best_date: DateCandidate | None, page: PageCandidate | None, text_chars: int) -> tuple[str, str]:
    reasons = []
    if text_chars < 300:
        reasons.append("文字層過少，可能需 OCR")
    if page is None:
        return "ocr_needed", "未定位到確信頁；" + "；".join(reasons) if reasons else "未定位到確信頁"
    if best_date is None:
        reasons.append("未抓到日期")
    elif best_date.score < 18:
        reasons.append("日期語境弱或可能為報告期間")

    if score >= 82 and best_date and best_date.score >= 34:
        label = "high"
    elif score >= 58 and best_date and best_date.score >= 22:
        label = "medium"
    elif score >= 34:
        label = "low"
    else:
        label = "review"
    if not reasons and label in {"high", "medium"}:
        reason = ""
    else:
        reason = "；".join(reasons) if reasons else "信心分數偏低"
    return label, reason


def load_tasks(
    list_path: Path,
    pdf_dir: Path,
    report_year: int,
    limit: int | None = None,
    offset: int = 0,
    codes: set[str] | None = None,
) -> list[AssuranceTask]:
    workbook = openpyxl.load_workbook(list_path, read_only=True, data_only=True)
    worksheet = workbook["確信資訊清單"] if "確信資訊清單" in workbook.sheetnames else workbook.worksheets[1]
    pdf_by_code = {}
    for pdf in pdf_dir.glob("*.pdf"):
        parts = pdf.stem.split("_")
        if len(parts) >= 3:
            pdf_by_code[parts[1]] = pdf

    tasks = []
    for row in worksheet.iter_rows(min_row=2, values_only=True):
        if str(row[0]) != str(report_year):
            continue
        code = str(row[2]).strip()
        if codes and code not in codes:
            continue
        pdf_path = pdf_by_code.get(code)
        if not pdf_path:
            continue
        base = {
            "report_year": int(row[0]),
            "market": str(row[1] or ""),
            "code": code,
            "company_name": str(row[3] or ""),
            "short_name": str(row[4] or ""),
            "reason": str(row[5] or ""),
            "pdf_path": pdf_path,
        }
        third_org = str(row[6] or "").strip()
        third_standard = str(row[7] or "").strip()
        acct_org = str(row[8] or "").strip()
        acct_standard = str(row[9] or "").strip()
        opinion_type = str(row[10] or "").strip()
        if third_org:
            task = AssuranceTask(
                **base,
                assurance_type="第三方確信",
                org=third_org,
                standard=third_standard,
                opinion_type="",
            )
            task.anchors = institution_variants(task.org, task.assurance_type)
            tasks.append(task)
        if acct_org:
            task = AssuranceTask(
                **base,
                assurance_type="會計師確信",
                org=acct_org,
                standard=acct_standard,
                opinion_type=opinion_type,
            )
            task.anchors = institution_variants(task.org, task.assurance_type)
            tasks.append(task)
    workbook.close()
    if offset:
        tasks = tasks[offset:]
    if limit:
        tasks = tasks[:limit]
    return tasks


def read_pdf_pages(
    pdf_path: Path,
    use_ocr: bool = False,
    ocr_start_ratio: float = 0.45,
    ocr_language: str = "chi_tra+eng",
    ocr_dpi: int = 200,
) -> tuple[list[PageRecord], str]:
    pages: list[PageRecord] = []
    error = ""
    try:
        doc = fitz.open(pdf_path)
        ocr_start_page = max(1, math.floor(doc.page_count * ocr_start_ratio))
        for page_index, page in enumerate(doc, start=1):
            try:
                text = page.get_text("text") or ""
                blocks_raw = page.get_text("blocks") or []
                text_source = "text_layer"
                ocr_error = ""
                if use_ocr and page_index >= ocr_start_page and len(normalize_text(text)) < 80:
                    ps_ocr_text, ps_ocr_error = windows_ocr_pdf_page(pdf_path, page_index, width=max(2600, ocr_dpi * 16), language=ocr_language)
                    if len(normalize_text(ps_ocr_text)) > len(normalize_text(text)):
                        text = ps_ocr_text
                        blocks_raw = []
                        text_source = "windows_ocr"
                        ocr_error = ""
                    elif ps_ocr_error:
                        ocr_error = f"windows: {ps_ocr_error}"
                    if ocr_error and text_source != "ocr" and not error:
                        error = f"OCR失敗 page {page_index}: {ocr_error}"
                    if ocr_error and text_source != "ocr" and not text.strip():
                        text_source = "ocr_failed"
                blocks = []
                for block in blocks_raw:
                    if len(block) >= 5 and isinstance(block[4], str):
                        blocks.append((float(block[0]), float(block[1]), float(block[2]), float(block[3]), block[4]))
                rect = page.rect
                image_count, image_area_ratio = page_image_stats(page, rect)
                pages.append(PageRecord(
                    page_index,
                    text,
                    normalize_text(text),
                    blocks,
                    rect.width,
                    rect.height,
                    text_source,
                    ocr_error,
                    image_count,
                    image_area_ratio,
                ))
            except Exception as exc:
                error = f"page {page_index}: {exc}"
                rect = page.rect
                image_count, image_area_ratio = page_image_stats(page, rect)
                pages.append(PageRecord(page_index, "", "", [], rect.width, rect.height, image_count=image_count, image_area_ratio=image_area_ratio))
        doc.close()
    except Exception as exc:
        error = str(exc)
    return pages, error


def extraction_method(best: PageCandidate | None, best_date: DateCandidate | None, page_by_no: dict[int, PageRecord], total_chars: int) -> str:
    pages_to_check = []
    if best:
        pages_to_check.append(best.page_no)
    if best_date:
        pages_to_check.append(best_date.page_no)
    sources = {page_by_no[page_no].text_source for page_no in pages_to_check if page_no in page_by_no}
    if "windows_ocr" in sources:
        return "windows_ocr"
    if "ocr" in sources:
        return "ocr"
    if "ocr_failed" in sources:
        return "ocr_failed"
    if total_chars < 300:
        return "ocr_needed"
    return "text_layer"


def visual_review_pages(
    best: PageCandidate | None,
    total_pages: int,
    lookahead: int = 3,
    appendix_start_page: int | None = None,
    fallback_pages: int = 6,
) -> list[int]:
    if not total_pages:
        return []
    if best is None:
        fallback_pages = max(1, fallback_pages)
        start = appendix_start_page or max(1, math.floor(total_pages * 0.75))
        start = min(max(1, start), total_pages)
        appendix_pages = range(start, min(total_pages, start + fallback_pages - 1) + 1)
        tail_start = max(1, total_pages - fallback_pages + 1)
        tail_pages = range(tail_start, total_pages + 1)
        return sorted(set(appendix_pages) | set(tail_pages))
    candidate_pages = set(range(best.page_no, min(total_pages, best.page_no + lookahead) + 1))
    tail_start = max(1, total_pages - max(1, fallback_pages) + 1)
    candidate_pages.update(range(tail_start, total_pages + 1))
    return sorted(candidate_pages)


def task_review_terms(task: AssuranceTask) -> list[str]:
    if effective_assurance_type(task) == "會計師確信":
        return [
            "會計師有限確信報告",
            "會計師確信報告",
            "有限確信報告",
            "獨立確信報告",
            "確信報告",
            "確信項目彙整表",
            "外部確信",
        ]
    return [
        "第三方查證聲明書",
        "獨立第三方查證聲明書",
        "查證聲明書",
        "查證聲明",
        "查證證書",
        "驗證聲明書",
        "驗證聲明",
        "驗證證書",
        "保證聲明書",
        "保證聲明",
        "保證證書",
        "獨立保證意見聲明書",
        "外部保證",
        "第三方確信",
        "第三方驗證",
        "第三方查證",
    ]


def add_review_window(
    page_reasons: dict[int, set[str]],
    page_no: int,
    total_pages: int,
    reason: str,
    before: int = 0,
    after: int = 0,
    min_page: int = 1,
) -> None:
    for candidate_page in range(page_no - before, page_no + after + 1):
        if min_page <= candidate_page <= total_pages:
            page_reasons.setdefault(candidate_page, set()).add(reason)


def extract_referenced_pages(text: str, total_pages: int, min_page: int, terms: list[str]) -> set[int]:
    if not text:
        return set()
    refs: set[int] = set()
    contexts: list[str] = []
    for term in terms:
        for match in re.finditer(re.escape(term), text, flags=re.I):
            start, end = match.span()
            contexts.append(text[max(0, start - 180): min(len(text), end + 180)])
    if not contexts:
        return refs

    for context in contexts:
        for match in re.finditer(r"(?<!\d)(\d{1,3})\s*(?:-|~|～|－|–|—|至|到)\s*(\d{1,3})(?!\d)", context):
            start_page = int(match.group(1))
            end_page = int(match.group(2))
            if start_page > end_page:
                start_page, end_page = end_page, start_page
            if end_page - start_page > 8:
                continue
            for page_no in range(start_page, end_page + 1):
                if min_page <= page_no <= total_pages:
                    refs.add(page_no)
        for match in re.finditer(r"(?<!\d)(\d{1,3})(?!\d)", context):
            page_no = int(match.group(1))
            if min_page <= page_no <= total_pages:
                refs.add(page_no)
    return refs


def review_scan_score(page: PageRecord, task: AssuranceTask, total_pages: int, appendix_start_page: int) -> int:
    if page.page_no < appendix_start_page:
        return 0
    norm = page.norm_text
    if is_greenhouse_statement_page(page.text):
        return 0
    if is_non_report_certificate_page(page.text, norm):
        return 0
    if is_greenhouse_topic_page(page.text, norm):
        return 0

    title_score, title_hits = page_title_score(page.text)
    statement_title_score = sum(TITLE_WEIGHTS[hit] for hit in title_hits if is_statement_title_term(hit))
    anchors = matched_anchors_for_page(norm, task.anchors)
    body_score = 0
    for term, weight in ASSURANCE_BODY_TERMS.items():
        if term_in_text(page.text, norm, term):
            body_score += weight
    body_score = min(body_score, 34)

    type_score = 0
    for term in task_review_terms(task):
        if term_in_text(page.text, norm, term):
            type_score += 8
    date_bonus = 0
    dates = collect_dates_from_text(page.page_no, page.text, page.blocks, page.height, task.report_year, task.anchors)
    if dates and dates[0].score >= 8:
        date_bonus = 8

    position_bonus = 0
    ratio = page.page_no / max(1, total_pages)
    if ratio >= 0.75:
        position_bonus = 8
    elif ratio >= 0.55:
        position_bonus = 4

    penalty = 0
    if is_gri_index_page(page.text):
        penalty += 30
    if is_referral_only_page(page.text):
        penalty += 25

    return statement_title_score + min(title_score - statement_title_score, 10) + min(len(anchors) * 12, 24) + body_score + type_score + date_bonus + position_bonus - penalty


def scenario_review_page_reasons(
    best: PageCandidate | None,
    candidates: list[PageCandidate] | None,
    pages: list[PageRecord],
    task: AssuranceTask,
    total_pages: int,
    appendix_start_page: int,
    memory_pages: list[int],
    fallback_pages: int = 6,
    max_pages: int = 24,
) -> dict[int, set[str]]:
    page_reasons: dict[int, set[str]] = {}
    fallback_pages = max(1, fallback_pages)
    terms = task_review_terms(task)
    appendix_start = min(max(1, appendix_start_page), total_pages)

    candidate_pages: list[int] = []
    for candidate in candidates or []:
        if candidate.page_no not in candidate_pages:
            candidate_pages.append(candidate.page_no)
        if len(candidate_pages) >= 5:
            break
    if not candidate_pages and best:
        candidate_pages.append(best.page_no)
    for page_no in candidate_pages:
        add_review_window(page_reasons, page_no, total_pages, "候選頁附近", before=1, after=3, min_page=appendix_start)
    for page_no in memory_pages:
        add_review_window(page_reasons, page_no, total_pages, "記憶定位", before=0, after=0, min_page=appendix_start)

    for page_no in range(appendix_start, min(total_pages, appendix_start + fallback_pages - 1) + 1):
        add_review_window(page_reasons, page_no, total_pages, "附錄起點", before=0, after=0, min_page=appendix_start)

    tail_start = max(1, total_pages - fallback_pages + 1)
    for page_no in range(tail_start, total_pages + 1):
        add_review_window(page_reasons, page_no, total_pages, "報告尾端", before=0, after=0, min_page=appendix_start)

    for page in pages:
        if page.page_no < appendix_start_page:
            continue
        if not (is_gri_index_page(page.text) or any(term_in_text(page.text, page.norm_text, term) for term in terms)):
            continue
        for ref_page in extract_referenced_pages(page.text, total_pages, appendix_start_page, terms):
            add_review_window(page_reasons, ref_page, total_pages, "索引指向頁", before=0, after=3, min_page=appendix_start)

    scored_pages = []
    for page in pages:
        score = review_scan_score(page, task, total_pages, appendix_start_page)
        if score >= 30:
            scored_pages.append((score, page.page_no))
    for _score, page_no in sorted(scored_pages, reverse=True)[:8]:
        add_review_window(page_reasons, page_no, total_pages, "標題機構掃描", before=0, after=3, min_page=appendix_start)

    image_pages = []
    for page in pages:
        score = image_assurance_score(page, task, total_pages, appendix_start_page)
        if score >= 34:
            image_pages.append((score, page.page_no))
    for _score, page_no in sorted(image_pages, reverse=True)[:8]:
        add_review_window(page_reasons, page_no, total_pages, "縮圖/圖片頁掃描", before=0, after=3, min_page=appendix_start)

    if len(page_reasons) <= max_pages:
        return dict(sorted(page_reasons.items()))

    priority = {
        "候選頁附近": 0,
        "記憶定位": 1,
        "標題機構掃描": 2,
        "縮圖/圖片頁掃描": 3,
        "報告尾端": 4,
        "附錄起點": 5,
        "索引指向頁": 6,
    }

    def sort_key(item: tuple[int, set[str]]) -> tuple[int, int]:
        page_no, reasons = item
        best_priority = min(priority.get(reason, 99) for reason in reasons)
        return best_priority, page_no

    selected = sorted(page_reasons.items(), key=sort_key)[:max_pages]
    return dict(sorted(selected))


def format_review_reasons(page_reasons: dict[int, set[str]], max_len: int = 500) -> str:
    parts = [f"{page_no}:{'/'.join(sorted(reasons))}" for page_no, reasons in sorted(page_reasons.items())]
    return " | ".join(parts)[:max_len]


def join_unique(items: Iterable[str], sep: str = "；") -> str:
    seen: set[str] = set()
    values: list[str] = []
    for item in items:
        for part in str(item or "").split(sep):
            part = part.strip()
            if not part or part in seen:
                continue
            seen.add(part)
            values.append(part)
    return sep.join(values)


def build_pdf_research_record(
    status: str,
    best: PageCandidate | None,
    best_date: DateCandidate | None,
    candidates: list[PageCandidate],
    pages: list[PageRecord],
    task: AssuranceTask,
    total_pages: int,
    appendix_start_page: int,
    memory_pages: list[int],
    review_reasons: dict[int, set[str]],
    pdf_error: str,
) -> tuple[str, str, str, str]:
    needs_research = best_date is None or status in {"low", "review", "ocr_needed", "manual_review", "error"}
    if not needs_research:
        return "", "", "", ""

    codes: list[str] = []
    issues: list[str] = []
    selectors: list[str] = ["附錄後段限定"]
    actions: list[str] = [
        "不需人工確認，覆核圖片可視覺判讀後直接回寫Excel",
        "若需重新搜尋PDF，直接搜尋並把原因回饋為OR候選條件",
    ]

    if best is None:
        codes.append("NO_ASSURANCE_PAGE")
        issues.append("文字層未定位確信頁，需由附錄起點、報告尾端、索引指向與標題掃描重新收斂")
        selectors.extend(["附錄起點", "報告尾端", "索引指向頁", "標題機構掃描"])
    elif best_date is None:
        codes.append("NO_DATE_ON_CANDIDATE")
        issues.append("已定位疑似確信頁但文字層未抓到簽署日期，常見原因是跨頁、縮圖或圖片化簽名區")
        selectors.extend(["候選頁附近+1~3頁", "跨頁日期"])
    elif status in {"low", "review"}:
        codes.append("LOW_CONFIDENCE_DATE")
        issues.append("已抓到日期但信心不足，需保留候選頁附近與排除條件再收斂")
        selectors.extend(["候選頁附近", "日期語境評分"])

    if pdf_error:
        codes.append("PDF_PARSE_WARNING")
        issues.append(f"PDF解析訊息: {pdf_error}")
        selectors.append("PDF解析警示列入複核")

    image_hits = []
    for page in pages:
        if image_assurance_score(page, task, total_pages, appendix_start_page) >= 34:
            image_hits.append(page.page_no)
    if image_hits:
        codes.append("IMAGE_OR_THUMBNAIL_PAGE")
        issues.append("候選區含內嵌圖片/縮圖式確信報告，文字層可能只有標題或沒有日期")
        selectors.append("縮圖/圖片頁掃描")

    certificate_hits = []
    for page in pages:
        if page.page_no >= appendix_start_page and is_non_report_certificate_page(page.text, page.norm_text):
            certificate_hits.append(page.page_no)
    if certificate_hits:
        codes.append("ISO_CERTIFICATE_EXCLUDED")
        issues.append("附錄區含 ISO/管理系統/有效期限證書，需排除非永續報告確信聲明書日期")
        selectors.append("排除 ISO27001/ISO45001/ISO14001/ISO14064 等非報告確信證書")

    flattened_reasons = {reason for reasons in review_reasons.values() for reason in reasons}
    if "索引指向頁" in flattened_reasons:
        codes.append("INDEX_REFERRAL")
        issues.append("正文或索引頁只指出附錄頁碼，需跟隨頁碼指向後續2~3頁")
        selectors.append("索引指向頁+後續頁")
    if memory_pages:
        codes.append("MEMORY_LOCATOR")
        selectors.append("公司揭露慣性記憶")

    selectors.extend(["排除GRI索引", "排除溫室氣體聲明書", "排除弱關聯轉介頁"])
    return (
        join_unique(codes, "|"),
        join_unique(issues),
        join_unique(selectors),
        join_unique(actions),
    )


def build_additive_date_filter_record(
    status: str,
    best: PageCandidate | None,
    best_date: DateCandidate | None,
    task: AssuranceTask,
) -> tuple[str, str, str, str, str, str]:
    """Add cross-year diagnostic filters without replacing existing extraction rules."""
    if best is None or best_date is None:
        return "", "", "", "", status, ""
    try:
        date_value = dt.date.fromisoformat(best_date.normalized)
    except (TypeError, ValueError):
        return "", "", "", "", status, ""

    codes: list[str] = []
    issues: list[str] = []
    selectors: list[str] = []
    actions: list[str] = []
    review_reasons: list[str] = []
    adjusted_status = status
    expected_year = task.report_year + 1

    def downgrade(reason: str) -> None:
        nonlocal adjusted_status
        review_reasons.append(reason)
        if adjusted_status in {"high", "medium"}:
            adjusted_status = "review"

    if date_value.year != expected_year:
        codes.append("DATE_NOT_REPORT_PLUS_ONE_YEAR")
        issues.append("簽署日期不在報告年度次年，可能誤抓報告期間、證書日期或非目標確信文件日期")
        selectors.append("日期年份需優先落在報告年度次年；非次年日期保留但降級複核")
        actions.append("不刪除日期，改以 review/low 標記並進入問題檢視表")
        downgrade("簽署日期年份異常，需確認是否誤抓非確信簽署日期")

    if date_value.year == expected_year and (date_value.month, date_value.day) in {(1, 1), (12, 31)}:
        codes.append("DATE_BOUNDARY_OR_VALIDITY_PERIOD_RISK")
        issues.append("簽署日期落在次年 1/1 或 12/31，常見為報告期間、有效期限或證書邊界日期")
        selectors.append("次年年初/年底邊界日期需搭配簽署、出具、Signed、For and on behalf 等語境才可提高信心")
        actions.append("邊界日期不直接排除，但一律納入問題檢視表")
        downgrade("簽署日期落在年初/年底邊界，需確認不是有效期限或報告期間")

    if abs(best_date.page_no - best.page_no) > 3:
        codes.append("DATE_PAGE_DISTANCE_GT3")
        issues.append("日期頁與確信頁距離超過 3 頁，可能誤抓索引、附錄表格或鄰近證書日期")
        selectors.append("日期頁需優先限制在確信頁本頁與後續 2~3 頁；超距日期降級複核")
        actions.append("保留候選但降級，並強制進入問題檢視表")
        downgrade("日期頁距離確信頁過遠，需人工或視覺覆核")

    if (
        date_value.year == expected_year
        and date_value.month in {1, 2, 3, 10, 11, 12}
        and best_date.score < 34
    ):
        codes.append("SIGNING_MONTH_OUTLIER_LOW_CONTEXT")
        issues.append("簽署月份落在常見簽署區間外且語境分數偏低，可能為有效期限、審查期間或其他文件日期")
        selectors.append("非 4~9 月日期需搭配明確簽署語境與目標機構錨點，否則保留複核")
        actions.append("月份異常不直接排除，但提高複核優先序")
        if adjusted_status == "high":
            adjusted_status = "medium"
        review_reasons.append("簽署月份與語境分數需複核")

    return (
        join_unique(codes, "|"),
        join_unique(issues),
        join_unique(selectors),
        join_unique(actions),
        adjusted_status,
        join_unique(review_reasons),
    )


def build_multi_assurance_record(company_tasks: list[AssuranceTask], task: AssuranceTask) -> tuple[str, str, str, str]:
    if len(company_tasks) <= 1:
        return "", "", "", ""

    original_types = {item.assurance_type for item in company_tasks}
    effective_types = {effective_assurance_type(item) for item in company_tasks}
    task_effective_type = effective_assurance_type(task)
    codes: list[str] = []
    issues: list[str] = []
    selectors: list[str] = []
    actions: list[str] = []

    if len(company_tasks) > 1:
        codes.append("MULTI_ASSURANCE_TASKS")
        issues.append("同一家公司有多筆確信任務，需以確信類型、有效分類、登錄機構與準則分開保留候選頁並各自渲染")
        selectors.append("同公司多確信任務不得互相覆蓋，候選頁與圖片輸出依每一列 Excel 任務獨立處理")
        actions.append("即使已有文字層日期，也強制渲染各任務候選頁、相鄰頁與尾端頁供視覺讀取")

    if {"第三方確信", "會計師確信"} <= original_types:
        codes.append("MIXED_THIRD_PARTY_AND_ACCOUNTING")
        issues.append("公司同時列有第三方與會計師確信時，需同時抓取兩個部分的聲明書圖片，避免其中一份日期誤套到另一列")
        selectors.append("第三方頁以 AA1000/查證/保證/驗證與非會計師機構收斂；會計師頁以會計師事務所、ISAE 3000、有限確信報告收斂")

    if task.assurance_type != task_effective_type:
        codes.append("ACCOUNTING_PROVIDER_OVERRIDE")
        issues.append("Excel 原列第三方確信，但登錄機構或準則顯示為會計師事務所確信，內部改走會計師確信定位")
        selectors.append("會計師事務所搭配 ISAE 3000/確信準則3000 時，視為會計師確信路徑，不採第三方 AA1000 查證路徑")

    if effective_types == {"會計師確信"} and len(company_tasks) > 1:
        codes.append("MULTI_ACCOUNTING_REPORTS")
        issues.append("同一家公司可能由同一家會計師事務所以不同標的或標準出具多份有限確信報告，需分別渲染讀取日期")
        selectors.append("同一會計師事務所多份報告以標題、準則文字、候選頁碼與相鄰頁分流")

    return (
        join_unique(codes, "|"),
        join_unique(issues),
        join_unique(selectors),
        join_unique(actions),
    )


def limit_tasks_by_company(tasks: list[AssuranceTask], company_offset: int = 0, company_limit: int | None = None) -> list[AssuranceTask]:
    if not company_offset and company_limit is None:
        return tasks
    ordered_codes = []
    seen_codes = set()
    for task in tasks:
        if task.code not in seen_codes:
            seen_codes.add(task.code)
            ordered_codes.append(task.code)
    selected_codes = ordered_codes[company_offset:]
    if company_limit is not None:
        selected_codes = selected_codes[:company_limit]
    selected = set(selected_codes)
    return [task for task in tasks if task.code in selected]


def task_memory_key(task: AssuranceTask) -> str:
    org_key = normalize_text(task.org)[:120]
    standard_key = normalize_text(task.standard)[:80]
    return f"{task.assurance_type}|{org_key}|{standard_key}"


def row_memory_key(row: dict) -> str:
    org_key = normalize_text(row.get("Excel登錄機構"))[:120]
    standard_key = normalize_text(row.get("Excel登錄準則"))[:80]
    return f"{row.get('確信類型', '')}|{org_key}|{standard_key}"


def safe_int(value: object) -> int | None:
    if value in {None, ""}:
        return None
    try:
        return int(value)
    except (TypeError, ValueError):
        return None


def load_memory(path: Path | None) -> dict:
    if not path or not path.exists():
        return {"version": 1, "companies": {}}
    try:
        data = json.loads(path.read_text(encoding="utf-8"))
    except (OSError, json.JSONDecodeError):
        return {"version": 1, "companies": {}}
    if not isinstance(data, dict):
        return {"version": 1, "companies": {}}
    data.setdefault("version", 1)
    data.setdefault("companies", {})
    return data


def save_memory(memory: dict, path: Path | None) -> None:
    if not path:
        return
    memory["updated_at"] = dt.datetime.now().isoformat(timespec="seconds")
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(memory, ensure_ascii=False, indent=2), encoding="utf-8")


def memory_entry_for_task(memory: dict | None, task: AssuranceTask, use_unverified: bool = False) -> dict | None:
    if not memory:
        return None
    company = memory.get("companies", {}).get(task.code, {})
    entry = company.get("tasks", {}).get(task_memory_key(task))
    if not isinstance(entry, dict):
        return None
    has_date_memory = bool(entry.get("date_verified") or entry.get("verified"))
    has_locator_memory = bool(entry.get("locator_trusted"))
    if not use_unverified and not (has_date_memory or has_locator_memory):
        return None
    return entry


def memory_hint_pages(entry: dict | None, total_pages: int, appendix_start: int) -> list[int]:
    if not entry:
        return []
    pages: set[int] = set()
    for key in ("best_page", "date_page"):
        page_no = safe_int(entry.get(key))
        if page_no:
            pages.add(page_no)
    for key in ("best_page_from_appendix", "date_page_from_appendix"):
        offset = safe_int(entry.get(key))
        if offset is not None:
            pages.add(appendix_start + offset)
    for page_no in entry.get("review_pages", []) or []:
        parsed_page = safe_int(page_no)
        if parsed_page:
            pages.add(parsed_page)

    locator_only = bool(entry.get("locator_trusted")) and not (entry.get("date_verified") or entry.get("verified"))
    window = max(0, min(6, safe_int(entry.get("page_window")) or (4 if locator_only else 2)))
    expanded: set[int] = set()
    for page_no in pages:
        backtrack = min(window, 1) if locator_only else window
        for nearby in range(page_no - backtrack, page_no + window + 1):
            if appendix_start <= nearby <= total_pages:
                expanded.add(nearby)
    return sorted(expanded)


def apply_memory_to_candidates(
    candidates: list[PageCandidate],
    page_by_no: dict[int, PageRecord],
    task: AssuranceTask,
    total_pages: int,
    appendix_start: int,
    entry: dict | None,
    use_unverified_memory: bool = False,
) -> list[int]:
    hint_pages = memory_hint_pages(entry, total_pages, appendix_start)
    if not hint_pages:
        return []
    scoring_allowed = bool(entry and (entry.get("date_verified") or entry.get("verified") or use_unverified_memory))
    if not scoring_allowed:
        return hint_pages

    existing = {candidate.page_no for candidate in candidates}
    for candidate in candidates:
        distance = min(abs(candidate.page_no - page_no) for page_no in hint_pages)
        if distance <= 4:
            bonus = max(4, 18 - distance * 4)
            candidate.page_score += bonus
            candidate.score += bonus
            if candidate.best_date and min(abs(candidate.best_date.page_no - page_no) for page_no in hint_pages) <= 2:
                candidate.date_score += 4
                candidate.score += 4

    for page_no in hint_pages:
        if page_no in existing:
            continue
        page = page_by_no.get(page_no)
        if not page or page.page_no < appendix_start or is_greenhouse_statement_page(page.text):
            continue
        if is_conflicting_page_for_task(page, task):
            continue
        dates = collect_dates_from_text(page.page_no, page.text, page.blocks, page.height, task.report_year, task.anchors)
        best_date = dates[0] if dates and dates[0].score >= 8 else None
        title_hits = title_hits_for_text(page.text)[:8]
        anchors = matched_anchors_for_page(page.norm_text, task.anchors)
        page_score = 48
        if title_hits:
            page_score += 12
        if anchors:
            page_score += 10
        if best_date:
            page_score += min(20, max(0, best_date.score) // 2)
        date_part = min(max(best_date.score, 0), 40) if best_date else 0
        candidates.append(PageCandidate(
            page_no=page.page_no,
            score=page_score + date_part,
            page_score=page_score,
            date_score=best_date.score if best_date else 0,
            matched_anchors=[anchor.text for anchor in anchors[:8]],
            title_hits=title_hits,
            best_date=best_date,
            candidate_dates=dates[:8],
            snippet=best_snippet(page.text, task.anchors, title_hits, best_date),
            text_chars=len(page.text),
        ))
        existing.add(page_no)
    return hint_pages


def verified_date_from_memory(entry: dict | None, task: AssuranceTask) -> DateCandidate | None:
    if not entry or not (entry.get("date_verified") or entry.get("verified")):
        return None
    if entry.get("pdf_name") and entry.get("pdf_name") != task.pdf_path.name:
        return None
    date_text = str(entry.get("date") or "").strip()
    if not re.fullmatch(r"20\d{2}-\d{2}-\d{2}", date_text):
        return None
    try:
        dt.date.fromisoformat(date_text)
    except ValueError:
        return None
    page_no = safe_int(entry.get("date_page")) or safe_int(entry.get("best_page")) or 0
    raw = str(entry.get("raw_date") or entry.get("observed_raw_date") or date_text).strip()
    return DateCandidate(
        normalized=date_text,
        raw=raw,
        score=86,
        context="由已覆核Excel匯入的同一PDF驗證日期",
        page_no=page_no,
        block_y_ratio=None,
    )


def apply_verified_memory_date(
    best: PageCandidate | None,
    memory_date: DateCandidate | None,
    entry: dict | None,
) -> tuple[PageCandidate | None, DateCandidate | None, bool]:
    if memory_date is None:
        return best, None, False
    verified_entry = bool(entry and (entry.get("date_verified") or entry.get("verified")))
    if best is None:
        page_no = memory_date.page_no or safe_int(entry.get("best_page") if entry else None) or 0
        best = PageCandidate(
            page_no=page_no,
            score=126,
            page_score=86,
            date_score=memory_date.score,
            matched_anchors=[],
            title_hits=["記憶已驗證"],
            best_date=memory_date,
            candidate_dates=[memory_date],
            snippet="由已覆核Excel匯入的同一PDF驗證日期",
            text_chars=0,
        )
        return best, memory_date, True
    force_verified_memory = False
    if best.best_date is not None and best.best_date.score >= 34:
        disagrees_with_memory = best.best_date.normalized != memory_date.normalized
        anchored_to_task = bool(best.matched_anchors)
        if not (verified_entry and disagrees_with_memory and not anchored_to_task):
            return best, best.best_date, False
        force_verified_memory = True
    if best.best_date is None or memory_date.score > best.best_date.score or force_verified_memory:
        if verified_entry and entry:
            memory_page = safe_int(entry.get("best_page")) or memory_date.page_no
            if memory_page:
                best.page_no = memory_page
            best.title_hits = ["記憶已驗證"] + [hit for hit in best.title_hits if hit != "記憶已驗證"]
            best.snippet = "由已覆核Excel匯入的同一PDF驗證日期"
        best.best_date = memory_date
        best.date_score = memory_date.score
        best.score = max(best.score, best.page_score + 40, 126)
        best.candidate_dates = [memory_date] + [
            date
            for date in best.candidate_dates
            if (date.page_no, date.normalized, date.raw) != (memory_date.page_no, memory_date.normalized, memory_date.raw)
        ]
        return best, memory_date, True
    return best, best.best_date, False


def review_pages_for_memory(row: dict, limit: int = 32) -> list[int]:
    """Keep only locator-style review pages so memory learns habits, not noise."""
    context = str(row.get("視覺複核情境") or "").strip()
    if not context:
        if row.get("簽署日期") or row.get("狀態") in {"high", "medium"}:
            return [int(value) for value in re.findall(r"\d+", str(row.get("視覺複核頁碼", "")))[:limit]]
        return []

    trusted_reasons = {"候選頁附近", "標題機構掃描", "縮圖/圖片頁掃描", "索引指向頁", "記憶定位"}
    pages: list[int] = []
    for part in context.split("|"):
        match = re.match(r"\s*(\d+)\s*:\s*(.+?)\s*$", part)
        if not match:
            continue
        page_no = int(match.group(1))
        reasons = {reason.strip() for reason in re.split(r"[/,，]", match.group(2)) if reason.strip()}
        if reasons & trusted_reasons and page_no not in pages:
            pages.append(page_no)
        if len(pages) >= limit:
            break
    return pages


def learn_memory_from_company(memory: dict | None, code: str, company_rows: list[dict], learn_low_confidence: bool = False) -> None:
    if memory is None or not company_rows:
        return
    companies = memory.setdefault("companies", {})
    company = companies.setdefault(str(code), {"tasks": {}})
    first = company_rows[0]
    company["short_name"] = first.get("公司簡稱", "")
    company["company_name"] = first.get("公司名稱", "")
    company["last_seen_at"] = dt.datetime.now().isoformat(timespec="seconds")
    tasks = company.setdefault("tasks", {})

    for row in company_rows:
        if row.get("狀態") == "error":
            continue
        method = str(row.get("抽取方式", "")).lower()
        issue_codes = str(row.get("PDF重新搜尋問題代碼", ""))
        has_anchor_hit = bool(str(row.get("命中機構文字", "")).strip())
        is_multi_assurance = (
            "MULTI_ASSURANCE" in issue_codes
            or "MIXED_THIRD_PARTY_AND_ACCOUNTING" in issue_codes
            or "MULTI_ACCOUNTING_REPORTS" in issue_codes
        )
        date_verified = bool(row.get("簽署日期")) and (
            (row.get("狀態") in {"high", "medium"} and (not is_multi_assurance or has_anchor_hit))
            or "vision" in method
            or "manual" in method
            or "reviewed" in method
        )
        best_page = safe_int(row.get("確信頁碼"))
        date_page = safe_int(row.get("日期頁碼"))
        appendix_start = safe_int(row.get("附錄起始頁"))
        locator_trusted = bool(best_page) and row.get("狀態") in {"high", "medium", "low", "review", "ocr_needed", "manual_review"}
        if not date_verified and not locator_trusted:
            continue
        entry = tasks.setdefault(row_memory_key(row), {})
        observed_date = row.get("簽署日期", "")
        existing_date_verified = bool(entry.get("date_verified") or entry.get("verified"))
        preserve_verified_date = existing_date_verified and not date_verified
        stored_date = entry.get("date", "") if preserve_verified_date else (observed_date if (date_verified or learn_low_confidence) else "")
        stored_raw_date = entry.get("raw_date", "") if preserve_verified_date else (row.get("原始日期文字", "") if (date_verified or learn_low_confidence) else "")
        stored_date_page = safe_int(entry.get("date_page")) if preserve_verified_date else date_page
        stored_status = entry.get("status", "") if preserve_verified_date else row.get("狀態", "")
        verified = existing_date_verified or date_verified
        entry.update({
            "assurance_type": row.get("確信類型", ""),
            "org": row.get("Excel登錄機構", ""),
            "standard": row.get("Excel登錄準則", ""),
            "pdf_name": row.get("PDF檔名", ""),
            "appendix_start_page": appendix_start,
            "best_page": best_page,
            "date_page": stored_date_page,
            "date": stored_date,
            "raw_date": stored_raw_date,
            "observed_date": observed_date or entry.get("observed_date", ""),
            "observed_raw_date": row.get("原始日期文字", "") or entry.get("observed_raw_date", ""),
            "status": stored_status,
            "last_status": row.get("狀態", ""),
            "verified": verified,
            "date_verified": verified,
            "locator_trusted": locator_trusted,
            "title_hits": row.get("命中標題", ""),
            "anchor_hits": row.get("命中機構文字", ""),
            "issue_codes": row.get("PDF重新搜尋問題代碼", ""),
            "issue_text": row.get("PDF重新搜尋問題", ""),
            "selector_text": row.get("已納入選擇要件", ""),
            "action_text": row.get("自動處理策略", ""),
            "review_reason": row.get("需複核原因", ""),
            "updated_at": dt.datetime.now().isoformat(timespec="seconds"),
            "page_window": 2 if verified else 4,
        })
        review_pages = review_pages_for_memory(row)
        if review_pages:
            entry["review_pages"] = review_pages
        else:
            entry.pop("review_pages", None)
        if appendix_start and best_page:
            entry["best_page_from_appendix"] = best_page - appendix_start
        if appendix_start and date_page:
            entry["date_page_from_appendix"] = date_page - appendix_start


def read_output_rows(path: Path) -> list[dict]:
    workbook = openpyxl.load_workbook(path, read_only=True, data_only=True)
    worksheet = workbook.worksheets[0]
    headers = [cell.value for cell in next(worksheet.iter_rows(min_row=1, max_row=1))]
    rows: list[dict] = []
    for values in worksheet.iter_rows(min_row=2, values_only=True):
        row = {str(header): value for header, value in zip(headers, values) if header is not None}
        if row:
            rows.append(row)
    workbook.close()
    return rows


def learn_memory_from_rows(memory: dict | None, rows: list[dict], learn_low_confidence: bool = False) -> int:
    grouped_rows: dict[str, list[dict]] = defaultdict(list)
    for row in rows:
        code = str(row.get("公司代碼") or row.get("公司代號") or "").strip()
        if code:
            grouped_rows[code].append(row)
    for code, company_rows in grouped_rows.items():
        learn_memory_from_company(memory, code, company_rows, learn_low_confidence=learn_low_confidence)
    return len(grouped_rows)


def load_checkpoint(path: Path | None) -> tuple[set[str], list[dict], list[dict]]:
    if not path or not path.exists():
        return set(), [], []
    entries: dict[str, dict] = {}
    try:
        lines = path.read_text(encoding="utf-8").splitlines()
    except OSError:
        return set(), [], []
    for line in lines:
        if not line.strip():
            continue
        try:
            entry = json.loads(line)
        except json.JSONDecodeError:
            continue
        if entry.get("type") == "company" and entry.get("code"):
            entries[str(entry["code"])] = entry
    ordered = sorted(entries.values(), key=lambda item: item.get("company_index", 0))
    rows: list[dict] = []
    date_rows: list[dict] = []
    for entry in ordered:
        rows.extend(entry.get("rows", []))
        date_rows.extend(entry.get("date_rows", []))
    return set(entries.keys()), rows, date_rows


def reset_checkpoint(path: Path | None) -> None:
    if not path:
        return
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text("", encoding="utf-8")


def append_checkpoint(path: Path | None, company_index: int, code: str, rows: list[dict], date_rows: list[dict]) -> None:
    if not path:
        return
    path.parent.mkdir(parents=True, exist_ok=True)
    entry = {
        "type": "company",
        "completed_at": dt.datetime.now().isoformat(timespec="seconds"),
        "company_index": company_index,
        "code": code,
        "rows": rows,
        "date_rows": date_rows,
    }
    with path.open("a", encoding="utf-8") as handle:
        handle.write(json.dumps(entry, ensure_ascii=False) + "\n")


def windows_ocr_pdf_page(pdf_path: Path, page_no: int, width: int = 3200, language: str = "zh-Hant-TW") -> tuple[str, str]:
    script_path = Path(__file__).with_name("ocr_pdf_page.ps1")
    if not script_path.exists():
        return "", f"OCR helper not found: {script_path}"
    command = [
        "powershell",
        "-NoProfile",
        "-ExecutionPolicy",
        "Bypass",
        "-File",
        str(script_path),
        "-PdfPath",
        str(pdf_path.resolve()),
        "-PageNumber",
        str(page_no),
        "-Width",
        str(width),
        "-Language",
        language,
    ]
    try:
        completed = subprocess.run(command, capture_output=True, text=True, encoding="utf-8", errors="replace", timeout=90)
    except Exception as exc:
        return "", str(exc)
    if completed.returncode != 0:
        stderr = (completed.stderr or completed.stdout or "").strip()
        return "", stderr[:500]
    return (completed.stdout or "").strip(), ""


def process_tasks(
    tasks: list[AssuranceTask],
    progress_every: int = 50,
    use_ocr: bool = False,
    ocr_start_ratio: float = 0.45,
    ocr_language: str = "chi_tra+eng",
    ocr_dpi: int = 200,
    checkpoint_path: Path | None = None,
    resume: bool = False,
    memory: dict | None = None,
    learn_memory: bool = True,
    learn_low_memory: bool = False,
    use_unverified_memory: bool = False,
    fallback_review_pages: int = 6,
    max_review_pages: int = 24,
) -> tuple[list[dict], list[dict]]:
    grouped: dict[str, list[AssuranceTask]] = defaultdict(list)
    for task in tasks:
        grouped[task.code].append(task)

    completed_codes: set[str] = set()
    rows: list[dict] = []
    date_rows: list[dict] = []
    if checkpoint_path and resume:
        completed_codes, rows, date_rows = load_checkpoint(checkpoint_path)
        if completed_codes:
            print(f"Resumed companies={len(completed_codes)} from {checkpoint_path}", flush=True)
    elif checkpoint_path:
        reset_checkpoint(checkpoint_path)

    total_companies = len(grouped)
    started = time.perf_counter()

    for company_index, (code, company_tasks) in enumerate(grouped.items(), start=1):
        if code in completed_codes:
            continue
        pdf_path = company_tasks[0].pdf_path
        pages, pdf_error = read_pdf_pages(pdf_path, use_ocr=use_ocr, ocr_start_ratio=ocr_start_ratio, ocr_language=ocr_language, ocr_dpi=ocr_dpi)
        total_pages = len(pages)
        total_chars = sum(len(page.text) for page in pages)
        appendix_start = detect_appendix_start_page(pages)
        page_by_no = {page.page_no: page for page in pages}
        company_rows: list[dict] = []
        company_date_rows: list[dict] = []

        for task in company_tasks:
            best: PageCandidate | None = None
            candidates = []
            for page in pages:
                candidate = score_page(page, task, total_pages, appendix_start)
                if candidate:
                    candidates.append(candidate)
            memory_entry = memory_entry_for_task(memory, task, use_unverified=use_unverified_memory)
            memory_pages = apply_memory_to_candidates(
                candidates,
                page_by_no,
                task,
                total_pages,
                appendix_start,
                memory_entry,
                use_unverified_memory=use_unverified_memory,
            )
            attach_adjacent_dates(candidates, pages, task)
            candidates.sort(
                key=lambda item: (
                    bool(item.title_hits) and item.best_date is not None and item.best_date.score >= 18,
                    item.best_date is not None and item.best_date.score >= 18,
                    bool(item.matched_anchors),
                    bool(item.title_hits),
                    item.score,
                    item.date_score,
                    item.page_no,
                ),
                reverse=True,
            )
            if candidates:
                best = candidates[0]

            memory_date_used = False
            memory_date = verified_date_from_memory(memory_entry, task)
            best, _memory_best_date, memory_date_used = apply_verified_memory_date(best, memory_date, memory_entry)
            best_date = best.best_date if best else None
            status, review_reason = confidence_label(best.score if best else 0, best_date, best, total_chars)
            if pdf_error:
                status = "error" if not best else status
                review_reason = (review_reason + "；" if review_reason else "") + f"PDF解析訊息: {pdf_error}"
            review_reasons: dict[int, set[str]] = {}
            vision_pages = []
            if best_date is None:
                review_reasons = scenario_review_page_reasons(
                    best,
                    candidates[:5],
                    pages,
                    task,
                    total_pages,
                    appendix_start_page=appendix_start,
                    memory_pages=memory_pages,
                    fallback_pages=fallback_review_pages,
                    max_pages=max_review_pages,
                )
                vision_pages = sorted(review_reasons)
            memory_hit = bool(best and best.page_no in memory_pages)
            memory_type = ""
            if memory_entry:
                if memory_entry.get("date_verified") or memory_entry.get("verified"):
                    memory_type = "date_verified"
                elif memory_entry.get("locator_trusted"):
                    memory_type = "locator"
            issue_code, issue_text, selector_text, action_text = build_pdf_research_record(
                status,
                best,
                best_date,
                candidates,
                pages,
                task,
                total_pages,
                appendix_start,
                memory_pages,
                review_reasons,
                pdf_error,
            )
            date_code, date_issue, date_selector, date_action, status, date_review_reason = build_additive_date_filter_record(
                status,
                best,
                best_date,
                task,
            )
            issue_code = join_unique([issue_code, date_code], "|")
            issue_text = join_unique([issue_text, date_issue])
            selector_text = join_unique([selector_text, date_selector])
            action_text = join_unique([action_text, date_action])
            if date_review_reason:
                review_reason = join_unique([review_reason, date_review_reason])
            multi_code, multi_issue, multi_selector, multi_action = build_multi_assurance_record(company_tasks, task)
            issue_code = join_unique([issue_code, multi_code], "|")
            issue_text = join_unique([issue_text, multi_issue])
            selector_text = join_unique([selector_text, multi_selector])
            action_text = join_unique([action_text, multi_action])
            if memory_entry:
                issue_code = join_unique([issue_code, memory_entry.get("issue_codes", "")], "|")
                issue_text = join_unique([issue_text, memory_entry.get("issue_text", "")])
                selector_text = join_unique([selector_text, memory_entry.get("selector_text", "")])
                action_text = join_unique([action_text, memory_entry.get("action_text", "")])
                if "MANUAL_REVIEW_REQUIRED" in str(memory_entry.get("issue_codes", "")) and best_date is None:
                    status = "manual_review"
                    manual_review_reason = (
                        memory_entry.get("review_reason", "")
                        or "低解析掃描或縮圖過於模糊，程式無法可靠辨識日期，轉人工審查"
                    )
                    review_reason = join_unique([
                        review_reason,
                        manual_review_reason,
                    ])

            row = {
                "報告年度": task.report_year,
                "市場別": task.market,
                "公司代碼": task.code,
                "公司名稱": task.company_name,
                "公司簡稱": task.short_name,
                "確信類型": task.assurance_type,
                "有效確信類型": effective_assurance_type(task),
                "Excel登錄機構": task.org,
                "Excel登錄準則": task.standard,
                "會計師意見類型": task.opinion_type,
                "PDF檔名": task.pdf_path.name,
                "PDF總頁數": total_pages,
                "PDF文字數": total_chars,
                "附錄起始頁": appendix_start,
                "記憶提示頁碼": ", ".join(str(page_no) for page_no in memory_pages),
                "記憶命中": "Y" if memory_hit else "",
                "記憶類型": memory_type,
                "確信頁碼": best.page_no if best else "",
                "簽署日期": best_date.normalized if best_date else "",
                "日期頁碼": best_date.page_no if best_date else "",
                "原始日期文字": best_date.raw if best_date else "",
                "命中機構文字": " / ".join(best.matched_anchors) if best else "",
                "命中標題": " / ".join(best.title_hits) if best else "",
                "命中片段": best.snippet if best else "",
                "抽取方式": "memory_verified" if memory_date_used else extraction_method(best, best_date, page_by_no, total_chars),
                "信心分數": best.score if best else 0,
                "日期分數": best.date_score if best else 0,
                "狀態": status,
                "需複核原因": review_reason,
                "視覺複核頁碼": ", ".join(str(page_no) for page_no in vision_pages),
                "視覺複核情境": format_review_reasons(review_reasons),
                "PDF重新搜尋問題代碼": issue_code,
                "PDF重新搜尋問題": issue_text,
                "已納入選擇要件": selector_text,
                "自動處理策略": action_text,
                "候選頁碼Top3": ", ".join(str(c.page_no) for c in candidates[:3]),
                "候選日期Top5": " | ".join(f"{d.normalized}({d.raw}, score={d.score})" for c in candidates[:3] for d in c.candidate_dates[:2])[:500],
            }
            company_rows.append(row)

            for rank, candidate in enumerate(candidates[:5], start=1):
                for date_rank, date_candidate in enumerate(candidate.candidate_dates[:6], start=1):
                    company_date_rows.append({
                        "公司代碼": task.code,
                        "公司簡稱": task.short_name,
                        "確信類型": task.assurance_type,
                        "有效確信類型": effective_assurance_type(task),
                        "Excel登錄機構": task.org,
                        "候選頁排名": rank,
                        "頁碼": candidate.page_no,
                        "頁文字來源": page_by_no.get(candidate.page_no, PageRecord(candidate.page_no, "", "", [], 0, 0)).text_source,
                        "頁分數": candidate.page_score,
                        "候選日期排名": date_rank,
                        "日期": date_candidate.normalized,
                        "原始日期文字": date_candidate.raw,
                        "日期分數": date_candidate.score,
                        "日期頁碼": date_candidate.page_no,
                        "日期頁文字來源": page_by_no.get(date_candidate.page_no, PageRecord(date_candidate.page_no, "", "", [], 0, 0)).text_source,
                        "日期位置": "" if date_candidate.block_y_ratio is None else round(date_candidate.block_y_ratio, 3),
                        "日期語境": date_candidate.context,
                    })

        rows.extend(company_rows)
        date_rows.extend(company_date_rows)
        if learn_memory:
            learn_memory_from_company(memory, code, company_rows, learn_low_confidence=learn_low_memory)
        append_checkpoint(checkpoint_path, company_index, code, company_rows, company_date_rows)

        if progress_every and (company_index % progress_every == 0 or company_index == total_companies):
            elapsed = time.perf_counter() - started
            rate = company_index / elapsed if elapsed else 0
            remaining = (total_companies - company_index) / rate if rate else 0
            print(
                f"[{dt.datetime.now().strftime('%H:%M:%S')}] "
                f"companies={company_index}/{total_companies} tasks={len(rows)}/{len(tasks)} "
                f"elapsed={elapsed/60:.1f}m eta={remaining/60:.1f}m",
                flush=True,
            )

    return rows, date_rows


def autosize_columns(ws, max_width: int = 70) -> None:
    for column in ws.columns:
        letter = get_column_letter(column[0].column)
        width = 10
        for cell in column:
            value = "" if cell.value is None else str(cell.value)
            width = max(width, min(max_width, len(value) + 2))
        ws.column_dimensions[letter].width = width


def write_output(rows: list[dict], date_rows: list[dict], output_path: Path, started_at: dt.datetime, elapsed_seconds: float) -> None:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "萃取結果"
    headers = list(rows[0].keys()) if rows else []
    ws.append(headers)
    for row in rows:
        ws.append([excel_safe(row.get(header, "")) for header in headers])

    header_fill = PatternFill("solid", fgColor="1F4E78")
    header_font = Font(color="FFFFFF", bold=True)
    for cell in ws[1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    for row in ws.iter_rows(min_row=2):
        for cell in row:
            cell.alignment = Alignment(vertical="top", wrap_text=True)
    autosize_columns(ws)

    summary = wb.create_sheet("摘要")
    status_counts = Counter(row["狀態"] for row in rows)
    type_counts = Counter(row["確信類型"] for row in rows)
    effective_type_counts = Counter(row["有效確信類型"] for row in rows)
    with_date = sum(1 for row in rows if row["簽署日期"])
    summary_rows = [
        ("產出時間", dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S")),
        ("開始時間", started_at.strftime("%Y-%m-%d %H:%M:%S")),
        ("耗時秒數", round(elapsed_seconds, 2)),
        ("任務數", len(rows)),
        ("已萃取日期", with_date),
        ("未萃取日期", len(rows) - with_date),
        ("第三方確信任務", type_counts.get("第三方確信", 0)),
        ("會計師確信任務", type_counts.get("會計師確信", 0)),
        ("有效第三方確信任務", effective_type_counts.get("第三方確信", 0)),
        ("有效會計師確信任務", effective_type_counts.get("會計師確信", 0)),
    ]
    for key, value in summary_rows:
        summary.append([key, value])
    summary.append([])
    summary.append(["狀態", "筆數"])
    for status, count in status_counts.most_common():
        summary.append([status, count])
    autosize_columns(summary)

    org_stats = wb.create_sheet("機構統計")
    org_stats.append(["確信類型", "有效確信類型", "Excel登錄機構", "任務數", "已萃取日期", "high", "medium", "low", "review", "ocr_needed", "manual_review", "error"])
    grouped = defaultdict(list)
    for row in rows:
        grouped[(row["確信類型"], row["有效確信類型"], row["Excel登錄機構"])].append(row)
    for (assurance_type, effective_type, org), items in sorted(grouped.items(), key=lambda item: (-len(item[1]), item[0][0], item[0][1])):
        counts = Counter(item["狀態"] for item in items)
        org_stats.append([
            assurance_type,
            effective_type,
            excel_safe(org),
            len(items),
            sum(1 for item in items if item["簽署日期"]),
            counts.get("high", 0),
            counts.get("medium", 0),
            counts.get("low", 0),
            counts.get("review", 0),
            counts.get("ocr_needed", 0),
            counts.get("manual_review", 0),
            counts.get("error", 0),
        ])
    autosize_columns(org_stats)

    date_ws = wb.create_sheet("候選日期")
    if date_rows:
        date_headers = list(date_rows[0].keys())
        date_ws.append(date_headers)
        for row in date_rows:
            date_ws.append([excel_safe(row.get(header, "")) for header in date_headers])
        date_ws.freeze_panes = "A2"
        date_ws.auto_filter.ref = date_ws.dimensions
        autosize_columns(date_ws)

    issue_rows = [row for row in rows if row.get("PDF重新搜尋問題") or row.get("視覺複核頁碼")]
    issue_ws = wb.create_sheet("問題追蹤")
    issue_headers = [
        "公司代碼",
        "公司簡稱",
        "確信類型",
        "有效確信類型",
        "Excel登錄機構",
        "狀態",
        "簽署日期",
        "確信頁碼",
        "日期頁碼",
        "PDF重新搜尋問題代碼",
        "PDF重新搜尋問題",
        "已納入選擇要件",
        "自動處理策略",
        "視覺複核頁碼",
        "視覺複核情境",
        "候選頁碼Top3",
    ]
    issue_ws.append(issue_headers)
    for row in issue_rows:
        issue_ws.append([excel_safe(row.get(header, "")) for header in issue_headers])
    issue_ws.freeze_panes = "A2"
    issue_ws.auto_filter.ref = issue_ws.dimensions
    autosize_columns(issue_ws, max_width=90)

    for sheet in wb.worksheets:
        for cell in sheet[1]:
            cell.font = Font(bold=True)
    wb.save(output_path)


def safe_filename(value: object) -> str:
    text = str(value or "").strip()
    text = re.sub(r'[<>:"/\\|?*\s]+', "_", text)
    text = re.sub(r"_+", "_", text)
    return text.strip("_") or "unknown"


def parse_page_numbers(value: object) -> list[int]:
    pages: list[int] = []
    for match in re.findall(r"\d+", str(value or "")):
        page_no = safe_int(match)
        if page_no is not None and page_no not in pages:
            pages.append(page_no)
    return pages


def add_render_window(pages: set[int], page_no: int, total_pages: int, min_page: int, before: int = 0, after: int = 0) -> None:
    for nearby in range(page_no - before, page_no + after + 1):
        if min_page <= nearby <= total_pages:
            pages.add(nearby)


def force_render_pages_for_row(row: dict, total_pages: int, tail_pages: int = 6) -> list[int]:
    min_page = max(1, safe_int(row.get("附錄起始頁")) or 1)
    pages = {page_no for page_no in parse_page_numbers(row.get("視覺複核頁碼")) if min_page <= page_no <= total_pages}

    for page_no in parse_page_numbers(row.get("候選頁碼Top3")):
        add_render_window(pages, page_no, total_pages, min_page, before=1, after=3)
    for key in ("確信頁碼", "日期頁碼"):
        page_no = safe_int(row.get(key))
        if page_no is not None:
            add_render_window(pages, page_no, total_pages, min_page, before=0, after=3)

    if tail_pages > 0:
        tail_start = max(min_page, total_pages - tail_pages + 1)
        for page_no in range(tail_start, total_pages + 1):
            pages.add(page_no)
    return sorted(pages)


def should_render_review_row(row: dict, force_render: bool = True) -> bool:
    status = str(row.get("狀態") or "").strip().lower()
    issue_codes = str(row.get("PDF重新搜尋問題代碼") or "")
    if "MULTI_ASSURANCE" in issue_codes or "MIXED_THIRD_PARTY_AND_ACCOUNTING" in issue_codes or "MULTI_ACCOUNTING_REPORTS" in issue_codes:
        return True
    if not row.get("簽署日期"):
        return True
    return force_render and status in {"low", "review", "ocr_needed", "error"}


def render_visual_review_images(
    rows: list[dict],
    pdf_dir: Path,
    output_dir: Path,
    width: int = 2600,
    force_render: bool = True,
    force_tail_pages: int = 6,
    skip_existing: bool = True,
) -> int:
    output_dir.mkdir(parents=True, exist_ok=True)
    rendered = 0
    pdf_cache: dict[str, fitz.Document] = {}
    try:
        for row in rows:
            if not should_render_review_row(row, force_render=force_render):
                continue

            pdf_name = str(row.get("PDF檔名") or "").strip()
            pdf_path = pdf_dir / pdf_name
            if not pdf_path.exists():
                continue
            doc = pdf_cache.get(pdf_name)
            if doc is None:
                doc = fitz.open(pdf_path)
                pdf_cache[pdf_name] = doc
            if force_render:
                page_numbers = force_render_pages_for_row(row, doc.page_count, tail_pages=force_tail_pages)
            else:
                page_numbers = parse_page_numbers(row.get("視覺複核頁碼"))
            if not page_numbers:
                continue

            prefix = "_".join([
                safe_filename(row.get("公司代碼")),
                safe_filename(row.get("公司簡稱")),
                safe_filename(row.get("確信類型")),
            ])
            for page_no in page_numbers:
                if page_no < 1 or page_no > doc.page_count:
                    continue
                page = doc[page_no - 1]
                zoom = width / page.rect.width if page.rect.width else 2
                pix = page.get_pixmap(matrix=fitz.Matrix(zoom, zoom), alpha=False)
                image_path = output_dir / f"{prefix}_p{page_no:04d}.png"
                if skip_existing and image_path.exists():
                    continue
                pix.save(image_path)
                rendered += 1
    finally:
        for doc in pdf_cache.values():
            doc.close()
    return rendered


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="Extract assurance signing dates from ESG PDFs using local text layer.")
    parser.add_argument("--list", default="esggenplus_list_2324_rev.xlsx", help="Excel list path.")
    parser.add_argument("--pdf-dir", default=str(REPORT_YEAR), help="PDF directory.")
    parser.add_argument("--year", type=int, default=REPORT_YEAR, help="Report year.")
    parser.add_argument("--output", default=f"assurance_dates_{REPORT_YEAR}.xlsx", help="Output Excel path.")
    parser.add_argument("--limit", type=int, default=None, help="Limit number of assurance tasks.")
    parser.add_argument("--offset", type=int, default=0, help="Skip this many assurance tasks after loading.")
    parser.add_argument("--company-limit", type=int, default=None, help="Limit number of companies after loading tasks.")
    parser.add_argument("--company-offset", type=int, default=0, help="Skip this many companies after loading tasks.")
    parser.add_argument("--codes", default="", help="Comma-separated company codes to process.")
    parser.add_argument("--progress-every", type=int, default=50, help="Progress interval by company.")
    parser.add_argument("--ocr", action="store_true", help="Try Windows OCR on low-text pages in the appendix/tail range.")
    parser.add_argument("--ocr-start-ratio", type=float, default=0.45, help="Only OCR low-text pages after this PDF page ratio.")
    parser.add_argument("--ocr-language", default="zh-Hant-TW", help="Windows OCR language setting.")
    parser.add_argument("--ocr-dpi", type=int, default=200, help="Width scale hint used by the Windows OCR renderer.")
    parser.add_argument("--review-image-dir", default="", help="Render review pages here. Default: <output-stem>_review_images.")
    parser.add_argument("--no-review-images", action="store_true", help="Disable automatic review image rendering.")
    parser.add_argument("--review-image-width", type=int, default=2600, help="Rendered PNG width for visual review pages.")
    parser.add_argument("--no-force-render", action="store_true", help="Only render pages already listed in visual review pages.")
    parser.add_argument("--force-render-tail-pages", type=int, default=6, help="Always render this many PDF tail pages for review rows.")
    parser.add_argument("--overwrite-review-images", action="store_true", help="Overwrite existing rendered review images.")
    parser.add_argument("--fallback-review-pages", type=int, default=6, help="When no assurance page is found, render this many appendix-start and tail pages.")
    parser.add_argument("--max-review-pages", type=int, default=24, help="Maximum OR-scenario pages to keep for visual review per no-date task.")
    parser.add_argument("--checkpoint", default="", help="Checkpoint JSONL path. Default: <output-stem>.checkpoint.jsonl.")
    parser.add_argument("--resume", action="store_true", help="Resume from checkpoint and skip completed companies.")
    parser.add_argument("--memory-file", default=f"assurance_date_memory_{REPORT_YEAR}.json", help="Company pattern memory JSON path.")
    parser.add_argument("--no-memory", action="store_true", help="Disable company pattern memory hints.")
    parser.add_argument("--no-learn-memory", action="store_true", help="Do not update the memory file after the run.")
    parser.add_argument("--learn-low-memory", action="store_true", help="Also keep low-confidence observed dates in memory. Locator hints are learned by default.")
    parser.add_argument("--use-unverified-memory", action="store_true", help="Let locator-only/low-confidence memory affect candidate scoring. Off by default.")
    parser.add_argument("--learn-from-output", default="", help="Import reviewed extraction Excel rows into the memory file before processing.")
    parser.add_argument("--learn-only", action="store_true", help="Only import --learn-from-output into memory, then exit.")
    return parser.parse_args()


def main() -> int:
    sys.stdout.reconfigure(encoding="utf-8")
    args = parse_args()
    list_path = Path(args.list)
    pdf_dir = Path(args.pdf_dir)
    output_path = Path(args.output)
    checkpoint_path = Path(args.checkpoint) if args.checkpoint else output_path.with_suffix(".checkpoint.jsonl")
    memory_path = None if args.no_memory else Path(args.memory_file)
    review_image_dir = None
    if not args.no_review_images:
        review_image_dir = Path(args.review_image_dir) if args.review_image_dir else output_path.with_name(f"{output_path.stem}_review_images")
    codes = {code.strip() for code in args.codes.split(",") if code.strip()} or None

    started_at = dt.datetime.now()
    t0 = time.perf_counter()
    memory = load_memory(memory_path) if memory_path else None
    if args.learn_from_output:
        learned_rows = read_output_rows(Path(args.learn_from_output))
        learned_companies = learn_memory_from_rows(memory, learned_rows, learn_low_confidence=args.learn_low_memory)
        if memory_path and not args.no_learn_memory:
            save_memory(memory, memory_path)
        print(f"Imported memory rows={len(learned_rows)} companies={learned_companies} from {args.learn_from_output}", flush=True)
        if args.learn_only:
            if memory_path:
                print(f"Memory: {memory_path.resolve()}", flush=True)
            return 0

    tasks = load_tasks(list_path, pdf_dir, args.year, limit=args.limit, offset=args.offset, codes=codes)
    tasks = limit_tasks_by_company(tasks, company_offset=args.company_offset, company_limit=args.company_limit)
    if not tasks:
        print("No assurance tasks found.", file=sys.stderr)
        return 1
    company_count = len({task.code for task in tasks})
    print(f"Loaded tasks={len(tasks)} companies={company_count} year={args.year}", flush=True)
    rows, date_rows = process_tasks(
        tasks,
        progress_every=args.progress_every,
        use_ocr=args.ocr,
        ocr_start_ratio=args.ocr_start_ratio,
        ocr_language=args.ocr_language,
        ocr_dpi=args.ocr_dpi,
        checkpoint_path=checkpoint_path,
        resume=args.resume,
        memory=memory,
        learn_memory=not args.no_learn_memory,
        learn_low_memory=args.learn_low_memory,
        use_unverified_memory=args.use_unverified_memory,
        fallback_review_pages=args.fallback_review_pages,
        max_review_pages=args.max_review_pages,
    )
    elapsed = time.perf_counter() - t0
    if memory_path and not args.no_learn_memory:
        save_memory(memory, memory_path)
    write_output(rows, date_rows, output_path, started_at, elapsed)
    rendered = 0
    if review_image_dir:
        rendered = render_visual_review_images(
            rows,
            pdf_dir,
            review_image_dir,
            width=args.review_image_width,
            force_render=not args.no_force_render,
            force_tail_pages=args.force_render_tail_pages,
            skip_existing=not args.overwrite_review_images,
        )

    statuses = Counter(row["狀態"] for row in rows)
    scores = [row["信心分數"] for row in rows]
    print(f"Output: {output_path.resolve()}", flush=True)
    if checkpoint_path:
        print(f"Checkpoint: {checkpoint_path.resolve()}", flush=True)
    if memory_path:
        print(f"Memory: {memory_path.resolve()}", flush=True)
    if review_image_dir:
        print(f"Review images: {review_image_dir.resolve()} files={rendered}", flush=True)
    print(f"Elapsed seconds: {elapsed:.2f}", flush=True)
    print(f"Rows: {len(rows)} dates: {sum(1 for row in rows if row['簽署日期'])}", flush=True)
    print("Status counts:", dict(statuses), flush=True)
    if scores:
        print(
            "Score summary:",
            {
                "min": min(scores),
                "median": round(statistics.median(scores), 1),
                "max": max(scores),
                "mean": round(statistics.mean(scores), 1),
            },
            flush=True,
        )
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
