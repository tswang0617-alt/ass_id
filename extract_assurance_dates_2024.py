from __future__ import annotations

import argparse
import datetime as dt
import math
import re
import statistics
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


DATE_PATTERNS = [
    re.compile(r"(中華民國|民國)?\s*([0-9]{2,4})\s*年\s*([0-9]{1,2})\s*月\s*([0-9]{1,2})\s*日"),
    re.compile(r"(中華民國|民國)?\s*([0-9]{2,4})\s*([./-])\s*([0-9]{1,2})\s*\3\s*([0-9]{1,2})"),
]

CHINESE_NUM_CHARS = "零〇○ＯO一二三四五六七八九十百千廿卅兩元"
CHINESE_DATE_PATTERN = re.compile(
    rf"(中華民國|民國)?\s*([{CHINESE_NUM_CHARS}\s]{{1,14}})\s*年\s*"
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
    "獨立第三方查證聲明書": 34,
    "查證聲明書": 28,
    "查證聲明": 24,
    "查證報告": 22,
    "驗證聲明書": 28,
    "驗證聲明": 24,
    "驗證報告": 22,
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
}


def normalize_date(prefix: str | None, year: str, month: str, day: str) -> str | None:
    y = int(year)
    m = int(month)
    d = int(day)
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
    text = re.sub(r"\s+", "", value or "")
    if not text:
        return None
    text = text.replace("元", "一").replace("廿", "二十").replace("卅", "三十")
    digit_map = {
        "零": 0,
        "〇": 0,
        "○": 0,
        "Ｏ": 0,
        "O": 0,
        "o": 0,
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
        key = (normalized, raw.strip())
        candidate = DateCandidate(normalized, raw.strip(), score, compact_snippet(context, 220), page_no, y_ratio)
        previous = candidates.get(key)
        if previous is None or candidate.score > previous.score:
            candidates[key] = candidate

    for pattern in DATE_PATTERNS:
        for match in pattern.finditer(text):
            if len(match.groups()) == 5:
                normalized = normalize_date(match.group(1), match.group(2), match.group(4), match.group(5))
            else:
                normalized = normalize_date(match.group(1), match.group(2), match.group(3), match.group(4))
            start, end = match.span()
            context = text[max(0, start - 120): min(len(text), end + 120)]
            add_candidate(normalized, match.group(0), context, None)

    for match in CHINESE_DATE_PATTERN.finditer(text):
        normalized = normalize_chinese_date(match.group(1), match.group(2), match.group(3), match.group(4))
        start, end = match.span()
        context = text[max(0, start - 120): min(len(text), end + 120)]
        add_candidate(normalized, match.group(0), context, None)

    for idx, pattern in enumerate(EN_DATE_PATTERNS):
        for match in pattern.finditer(text):
            normalized = normalize_english_date(match.groups(), idx)
            start, end = match.span()
            context = text[max(0, start - 120): min(len(text), end + 120)]
            add_candidate(normalized, match.group(0), context, None)

    for x0, y0, x1, y1, block_text in blocks:
        y_ratio = (y0 + y1) / 2 / height if height else None
        for pattern in DATE_PATTERNS:
            for match in pattern.finditer(block_text):
                if len(match.groups()) == 5:
                    normalized = normalize_date(match.group(1), match.group(2), match.group(4), match.group(5))
                else:
                    normalized = normalize_date(match.group(1), match.group(2), match.group(3), match.group(4))
                start, end = match.span()
                context = block_text[max(0, start - 120): min(len(block_text), end + 120)]
                add_candidate(normalized, match.group(0), context, y_ratio)
        for match in CHINESE_DATE_PATTERN.finditer(block_text):
            normalized = normalize_chinese_date(match.group(1), match.group(2), match.group(3), match.group(4))
            start, end = match.span()
            context = block_text[max(0, start - 120): min(len(block_text), end + 120)]
            add_candidate(normalized, match.group(0), context, y_ratio)
        for idx, pattern in enumerate(EN_DATE_PATTERNS):
            for match in pattern.finditer(block_text):
                normalized = normalize_english_date(match.groups(), idx)
                start, end = match.span()
                context = block_text[max(0, start - 120): min(len(block_text), end + 120)]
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


def matched_anchors_for_page(page_norm: str, anchors: list[Anchor]) -> list[Anchor]:
    matches = []
    for anchor in anchors:
        if anchor.norm and anchor.norm in page_norm:
            matches.append(anchor)
    return matches


def score_page(page: PageRecord, task: AssuranceTask, total_pages: int) -> PageCandidate | None:
    anchors = matched_anchors_for_page(page.norm_text, task.anchors)
    title_score, title_hits = page_title_score(page.text)

    anchor_score = 0
    for anchor in anchors[:8]:
        anchor_score += anchor.weight
    if len(anchors) > 1:
        anchor_score += min(10, len(anchors) * 2)

    type_score = 0
    norm = page.norm_text
    if task.assurance_type == "會計師確信":
        for term in ["會計師", "確信報告", "有限確信", "確信準則3000", "中華確信準則", "非屬歷史性財務資訊"]:
            if normalize_text(term) in norm:
                type_score += 7
    else:
        for term in ["第三方", "查證聲明", "驗證聲明", "保證聲明", "AA1000", "AA1000AS", "保證標準", "查證標準"]:
            if normalize_text(term) in norm:
                type_score += 7

    standard_score = 0
    standard_norm = normalize_text(task.standard)
    if standard_norm:
        for token in ["aa1000", "isae3000", "確信準則3000", "中華確信準則", "第1類型", "第2類型", "type1", "type2"]:
            if token in standard_norm and token in norm:
                standard_score += 8

    position_ratio = page.page_no / max(1, total_pages)
    position_score = 0
    if position_ratio >= 0.82:
        position_score += 8
    elif position_ratio >= 0.68:
        position_score += 5

    dates = collect_dates_from_text(page.page_no, page.text, page.blocks, page.height, task.report_year, task.anchors)
    best_date = dates[0] if dates and dates[0].score >= 8 else None
    date_part = max(0, best_date.score) if best_date else 0
    date_part = min(date_part, 40)

    penalty = toc_penalty(page.text, page.page_no)
    page_score = anchor_score + title_score + type_score + standard_score + position_score - penalty
    total_score = page_score + date_part

    if not anchors and title_score < 28:
        return None
    if total_score < 18:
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
        if candidate.best_date and candidate.best_date.score >= 18:
            continue
        if candidate.page_score < 70:
            continue
        if not candidate.title_hits:
            continue
        nearby_dates: list[DateCandidate] = []
        for offset in [1, 2, 3, 4, -1]:
            nearby = page_by_no.get(candidate.page_no + offset)
            if nearby is None:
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


def read_pdf_pages(pdf_path: Path) -> tuple[list[PageRecord], str]:
    pages: list[PageRecord] = []
    error = ""
    try:
        doc = fitz.open(pdf_path)
        for page_index, page in enumerate(doc, start=1):
            try:
                text = page.get_text("text") or ""
                blocks_raw = page.get_text("blocks") or []
                blocks = []
                for block in blocks_raw:
                    if len(block) >= 5 and isinstance(block[4], str):
                        blocks.append((float(block[0]), float(block[1]), float(block[2]), float(block[3]), block[4]))
                rect = page.rect
                pages.append(PageRecord(page_index, text, normalize_text(text), blocks, rect.width, rect.height))
            except Exception as exc:
                error = f"page {page_index}: {exc}"
                rect = page.rect
                pages.append(PageRecord(page_index, "", "", [], rect.width, rect.height))
        doc.close()
    except Exception as exc:
        error = str(exc)
    return pages, error


def process_tasks(tasks: list[AssuranceTask], progress_every: int = 50) -> tuple[list[dict], list[dict]]:
    grouped: dict[str, list[AssuranceTask]] = defaultdict(list)
    for task in tasks:
        grouped[task.code].append(task)

    rows = []
    date_rows = []
    total_companies = len(grouped)
    started = time.perf_counter()

    for company_index, (code, company_tasks) in enumerate(grouped.items(), start=1):
        pdf_path = company_tasks[0].pdf_path
        pages, pdf_error = read_pdf_pages(pdf_path)
        total_pages = len(pages)
        total_chars = sum(len(page.text) for page in pages)

        for task in company_tasks:
            best: PageCandidate | None = None
            candidates = []
            for page in pages:
                candidate = score_page(page, task, total_pages)
                if candidate:
                    candidates.append(candidate)
            attach_adjacent_dates(candidates, pages, task)
            candidates.sort(
                key=lambda item: (
                    bool(item.title_hits) and item.best_date is not None and item.best_date.score >= 18,
                    item.best_date is not None and item.best_date.score >= 18,
                    bool(item.title_hits),
                    item.best_date is not None,
                    item.score,
                    item.date_score,
                    item.page_no,
                ),
                reverse=True,
            )
            if candidates:
                best = candidates[0]

            best_date = best.best_date if best else None
            status, review_reason = confidence_label(best.score if best else 0, best_date, best, total_chars)
            if pdf_error:
                status = "error" if not best else status
                review_reason = (review_reason + "；" if review_reason else "") + f"PDF解析訊息: {pdf_error}"

            row = {
                "報告年度": task.report_year,
                "市場別": task.market,
                "公司代碼": task.code,
                "公司名稱": task.company_name,
                "公司簡稱": task.short_name,
                "確信類型": task.assurance_type,
                "Excel登錄機構": task.org,
                "Excel登錄準則": task.standard,
                "會計師意見類型": task.opinion_type,
                "PDF檔名": task.pdf_path.name,
                "PDF總頁數": total_pages,
                "PDF文字數": total_chars,
                "確信頁碼": best.page_no if best else "",
                "簽署日期": best_date.normalized if best_date else "",
                "日期頁碼": best_date.page_no if best_date else "",
                "原始日期文字": best_date.raw if best_date else "",
                "命中機構文字": " / ".join(best.matched_anchors) if best else "",
                "命中標題": " / ".join(best.title_hits) if best else "",
                "命中片段": best.snippet if best else "",
                "抽取方式": "text_layer" if total_chars >= 300 else "ocr_needed",
                "信心分數": best.score if best else 0,
                "日期分數": best.date_score if best else 0,
                "狀態": status,
                "需複核原因": review_reason,
                "候選頁碼Top3": ", ".join(str(c.page_no) for c in candidates[:3]),
                "候選日期Top5": " | ".join(f"{d.normalized}({d.raw}, score={d.score})" for c in candidates[:3] for d in c.candidate_dates[:2])[:500],
            }
            rows.append(row)

            for rank, candidate in enumerate(candidates[:5], start=1):
                for date_rank, date_candidate in enumerate(candidate.candidate_dates[:6], start=1):
                    date_rows.append({
                        "公司代碼": task.code,
                        "公司簡稱": task.short_name,
                        "確信類型": task.assurance_type,
                        "Excel登錄機構": task.org,
                        "候選頁排名": rank,
                        "頁碼": candidate.page_no,
                        "頁分數": candidate.page_score,
                        "候選日期排名": date_rank,
                        "日期": date_candidate.normalized,
                        "原始日期文字": date_candidate.raw,
                        "日期分數": date_candidate.score,
                        "日期頁碼": date_candidate.page_no,
                        "日期位置": "" if date_candidate.block_y_ratio is None else round(date_candidate.block_y_ratio, 3),
                        "日期語境": date_candidate.context,
                    })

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
    ]
    for key, value in summary_rows:
        summary.append([key, value])
    summary.append([])
    summary.append(["狀態", "筆數"])
    for status, count in status_counts.most_common():
        summary.append([status, count])
    autosize_columns(summary)

    org_stats = wb.create_sheet("機構統計")
    org_stats.append(["確信類型", "Excel登錄機構", "任務數", "已萃取日期", "high", "medium", "low", "review", "ocr_needed", "error"])
    grouped = defaultdict(list)
    for row in rows:
        grouped[(row["確信類型"], row["Excel登錄機構"])].append(row)
    for (assurance_type, org), items in sorted(grouped.items(), key=lambda item: (-len(item[1]), item[0][0], item[0][1])):
        counts = Counter(item["狀態"] for item in items)
        org_stats.append([
            assurance_type,
            excel_safe(org),
            len(items),
            sum(1 for item in items if item["簽署日期"]),
            counts.get("high", 0),
            counts.get("medium", 0),
            counts.get("low", 0),
            counts.get("review", 0),
            counts.get("ocr_needed", 0),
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

    for sheet in wb.worksheets:
        for cell in sheet[1]:
            cell.font = Font(bold=True)
    wb.save(output_path)


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="Extract assurance signing dates from ESG PDFs using local text layer.")
    parser.add_argument("--list", default="esggenplus_list_2324_rev.xlsx", help="Excel list path.")
    parser.add_argument("--pdf-dir", default=str(REPORT_YEAR), help="PDF directory.")
    parser.add_argument("--year", type=int, default=REPORT_YEAR, help="Report year.")
    parser.add_argument("--output", default=f"assurance_dates_{REPORT_YEAR}.xlsx", help="Output Excel path.")
    parser.add_argument("--limit", type=int, default=None, help="Limit number of assurance tasks.")
    parser.add_argument("--offset", type=int, default=0, help="Skip this many assurance tasks after loading.")
    parser.add_argument("--codes", default="", help="Comma-separated company codes to process.")
    parser.add_argument("--progress-every", type=int, default=50, help="Progress interval by company.")
    return parser.parse_args()


def main() -> int:
    sys.stdout.reconfigure(encoding="utf-8")
    args = parse_args()
    list_path = Path(args.list)
    pdf_dir = Path(args.pdf_dir)
    output_path = Path(args.output)
    codes = {code.strip() for code in args.codes.split(",") if code.strip()} or None

    started_at = dt.datetime.now()
    t0 = time.perf_counter()
    tasks = load_tasks(list_path, pdf_dir, args.year, limit=args.limit, offset=args.offset, codes=codes)
    if not tasks:
        print("No assurance tasks found.", file=sys.stderr)
        return 1
    company_count = len({task.code for task in tasks})
    print(f"Loaded tasks={len(tasks)} companies={company_count} year={args.year}", flush=True)
    rows, date_rows = process_tasks(tasks, progress_every=args.progress_every)
    elapsed = time.perf_counter() - t0
    write_output(rows, date_rows, output_path, started_at, elapsed)

    statuses = Counter(row["狀態"] for row in rows)
    scores = [row["信心分數"] for row in rows]
    print(f"Output: {output_path.resolve()}", flush=True)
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
