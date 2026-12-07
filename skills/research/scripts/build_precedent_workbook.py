#!/usr/bin/env python3
"""Deterministic openpyxl Precedent Matrix Workbook compiler and standalone CLI.

Compiles FactSet/Bloomberg/CapIQ-ready structural precedent workbooks from Slinky
KB ``matrix_export`` or ``wire_rows`` JSON payloads: clean tickers (never literal
``"DELISTED"``), 10-digit zero-padded SEC CIKs, separate listing status badges,
native ``YYYY-MM-DD`` Excel episode date windows, factual Episode State &
Trajectory/8-K Milestones, operational mechanics, evidence counts, and clickable
EDGAR hyperlinks. KB XBRL financial columns/sections are strictly opt-in via
``include_financials=True`` / ``--include-financials``.

Requires ONLY the Python standard library and ``openpyxl`` so this script runs
identically inside an installed plugin directory, Claude Desktop's sandbox, or
local analyst environments without external package dependencies.
"""

from __future__ import annotations

import argparse
import io
import json
import math
import re
import sys
import textwrap
import zipfile
from abc import ABC, abstractmethod
from collections import Counter
from collections.abc import Callable, Mapping, Sequence
from dataclasses import dataclass
from datetime import date, datetime
from enum import Enum
from pathlib import Path
from typing import Any

from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.workbook import Workbook
from openpyxl.worksheet.formula import ArrayFormula
from openpyxl.worksheet.worksheet import Worksheet

# ── Institutional Styling Constants ──────────────────────────────────────────

FONT_FAMILY = "Calibri"

COLOR_TITLE = "1A1A1A"
COLOR_SUBTITLE = "5A5A5A"
COLOR_NAVY_HEADER_BG = "1F3864"
COLOR_HEADER_TEXT = "FFFFFF"
COLOR_SUBSECTION_BG = "F2F4F8"
COLOR_ZEBRA_BG = "FAFBFC"
COLOR_WHITE_BG = "FFFFFF"

COLOR_INPUT_BLUE = "0000FF"
COLOR_FORMULA_BLACK = "1A1A1A"
COLOR_CROSS_SHEET_GREEN = "008000"
COLOR_HYPERLINK_BLUE = "0B5394"

COLOR_BORDER_SUBTLE = "E0E0E0"
COLOR_BORDER_SUMMARY = "9A9A9A"

FMT_CURRENCY_M = '$#,##0.0"M"'
FMT_PERCENT = "0.0%"
FMT_BPS_DELTA = '+0" bps";-0" bps";0" bps"'
FMT_INT = "#,##0"
FMT_ISO_DATE = "YYYY-MM-DD"
FMT_TEXT = "@"

DETERMINISTIC_CREATED_AT = datetime(2026, 1, 1, 0, 0, 0)
_DETERMINISTIC_ZIP_TIMESTAMP = (2026, 1, 1, 0, 0, 0)
_DETERMINISTIC_ISO_UTC = "2026-01-01T00:00:00Z"

_SNAKE_TOKEN_MAP: dict[str, str] = {
    "m_and_a": "M&A",
    "r_and_d": "R&D",
    "sg_and_a": "SG&A",
    "fp_and_a": "FP&A",
}
_ACRONYM_WORDS: dict[str, str] = {
    "ai": "AI",
    "api": "API",
    "arr": "ARR",
    "b2b": "B2B",
    "b2c": "B2C",
    "bps": "bps",
    "capex": "CapEx",
    "ceo": "CEO",
    "cfo": "CFO",
    "cik": "CIK",
    "ebitda": "EBITDA",
    "edgar": "EDGAR",
    "erp": "ERP",
    "eps": "EPS",
    "eu": "EU",
    "ev": "EV",
    "fda": "FDA",
    "fcf": "FCF",
    "ftc": "FTC",
    "fy": "FY",
    "gaap": "GAAP",
    "gpu": "GPU",
    "ip": "IP",
    "ipo": "IPO",
    "ir": "IR",
    "it": "IT",
    "jv": "JV",
    "kpi": "KPI",
    "llm": "LLM",
    "ma": "M&A",
    "opex": "OpEx",
    "pe": "PE",
    "plg": "PLG",
    "q1": "Q1",
    "q2": "Q2",
    "q3": "Q3",
    "q4": "Q4",
    "rd": "R&D",
    "roi": "ROI",
    "roic": "ROIC",
    "saas": "SaaS",
    "sec": "SEC",
    "sic": "SIC",
    "sku": "SKU",
    "smb": "SMB",
    "uk": "UK",
    "us": "US",
    "usa": "USA",
    "xbrl": "XBRL",
}

_EMBEDDED_SNAKE_RE = re.compile(r"(?<![/\w.-])[a-z][a-z0-9]*(?:_[a-z0-9]+)+(?![/\w.-])")
_EDGAR_CIK_RE = re.compile(r"/edgar/data/0*(\d{1,10})(?:/|$)", re.IGNORECASE)
_PLAIN_CIK_RE = re.compile(r"^(?:CIK\s*)?0*(\d{1,10})$", re.IGNORECASE)

_NON_TICKER_SENTINELS: frozenset[str] = frozenset(
    {"DELISTED", "NONE", "NULL", "N/A", "NA", "UNKNOWN", "-", "--"}
)
_COMPANY_LEGAL_SUFFIX_RE = re.compile(
    r"(?:[,\s]+(?:inc\.?|incorporated|corp\.?|corporation|llc|l\.l\.c\.?|"
    r"lp|l\.p\.?|ltd\.?|limited|plc|co\.?))+$",
    re.IGNORECASE,
)

LISTING_ACTIVE_LABEL = "Active"
LISTING_ACTIVE_POST_CH11_LABEL = "Active (Post-Ch. 11)"
LISTING_DELISTED_LABEL = "Delisted / Acquired"
LISTING_BANKRUPT_DELISTED_LABEL = "Bankrupt / Delisted"
LISTING_ACQUIRED_DELISTED_LABEL = "Acquired / Delisted"
LISTING_DELISTED_ONLY_LABEL = "Delisted"
DELISTED_TICKER_LABEL = "DELISTED"

_FINANCIAL_INPUT_KEYS: tuple[str, ...] = (
    "pre_revenue_m",
    "post_revenue_m",
    "pre_op_margin_ratio",
    "post_op_margin_ratio",
    "pre_fcf_margin_ratio",
    "post_fcf_margin_ratio",
)


def _humanize_snake_match(match: re.Match[str]) -> str:
    token = match.group(0).lower()
    if token in _SNAKE_TOKEN_MAP:
        return _SNAKE_TOKEN_MAP[token]
    normalized = token
    for compound, replacement in _SNAKE_TOKEN_MAP.items():
        normalized = normalized.replace(compound, replacement)
    parts = [_ACRONYM_WORDS.get(part, part.capitalize()) for part in normalized.split("_") if part]
    return " ".join(parts) or match.group(0)


def humanize_label(value: Any) -> str | None:
    """Convert standalone, embedded, or sequence snake_case tokens into clean Title Case."""
    if isinstance(value, Sequence) and not isinstance(value, (str, bytes, bytearray)):
        items: list[str] = []
        seen: set[str] = set()
        for item in value:
            humanized = humanize_label(item)
            if humanized is not None:
                key = humanized.lower()
                if key not in seen:
                    seen.add(key)
                    items.append(humanized)
        return ", ".join(items) if items else None
    cleaned = clean_optional_str(value)
    if cleaned is None:
        return None
    lower = cleaned.lower()
    if lower in _SNAKE_TOKEN_MAP:
        return _SNAKE_TOKEN_MAP[lower]
    return _EMBEDDED_SNAKE_RE.sub(_humanize_snake_match, cleaned)


@dataclass(frozen=True)
class BadgePalette:
    """Foreground and fill hex pair for semantic institutional pills."""

    fill_hex: str
    font_hex: str
    bold: bool = True


BADGE_EXPANDED = BadgePalette(fill_hex="EDF7EF", font_hex="1E6B31")
BADGE_ADVERSE = BadgePalette(fill_hex="FDF2F4", font_hex="B00020")
BADGE_PIVOT = BadgePalette(fill_hex="FEF9EC", font_hex="8A6100")
BADGE_OUTSIDE_DOMAIN = BadgePalette(fill_hex="EEF3FA", font_hex="1F3864")
BADGE_NEUTRAL = BadgePalette(fill_hex="F2F4F8", font_hex="334155", bold=False)
BADGE_DELISTED = BadgePalette(fill_hex="F2F4F8", font_hex="5A5A5A", bold=False)

EPISODE_STATE_ACTIVE = "Active (<12m)"
EPISODE_STATE_DORMANT = "Dormant (>12m)"
EPISODE_STATE_REVERSED = "Reversed / Unwound"
EPISODE_STATE_MERGED = "Merged / Acquired"
EPISODE_STATE_WINDDOWN = "Wind-Down / Abandoned"
EPISODE_STATE_8K = "Factual 8-K Event"

EPISODE_STATE_BADGES: dict[str, BadgePalette] = {
    EPISODE_STATE_ACTIVE: BADGE_EXPANDED,
    EPISODE_STATE_DORMANT: BADGE_NEUTRAL,
    EPISODE_STATE_REVERSED: BADGE_PIVOT,
    EPISODE_STATE_MERGED: BADGE_OUTSIDE_DOMAIN,
    EPISODE_STATE_WINDDOWN: BADGE_ADVERSE,
    EPISODE_STATE_8K: BADGE_OUTSIDE_DOMAIN,
}

DOMAIN_DIRECT_PEER = "Direct Peer"
DOMAIN_OUTSIDE_INDUSTRY = "Outside-Industry"
DOMAIN_SMALL_SCALE = "Small-Scale Analogue"

DOMAIN_BADGES: dict[str, BadgePalette] = {
    DOMAIN_OUTSIDE_INDUSTRY: BADGE_OUTSIDE_DOMAIN,
    DOMAIN_DIRECT_PEER: BADGE_NEUTRAL,
    DOMAIN_SMALL_SCALE: BADGE_PIVOT,
}

LISTING_STATUS_BADGES: dict[str, BadgePalette] = {
    LISTING_ACTIVE_LABEL: BADGE_EXPANDED,
    LISTING_ACTIVE_POST_CH11_LABEL: BADGE_PIVOT,
    LISTING_DELISTED_LABEL: BADGE_DELISTED,
    LISTING_BANKRUPT_DELISTED_LABEL: BADGE_ADVERSE,
    LISTING_ACQUIRED_DELISTED_LABEL: BADGE_DELISTED,
    LISTING_DELISTED_ONLY_LABEL: BADGE_DELISTED,
}

STITCH_BADGES: dict[str, BadgePalette] = {
    "Mapped": BADGE_EXPANDED,
    "Awaiting Stitch": BADGE_PIVOT,
}

VERDICT_BADGES: dict[str, BadgePalette] = {
    "Supportive": BADGE_EXPANDED,
    "Aligned": BADGE_EXPANDED,
    "Favorable": BADGE_EXPANDED,
    "Confirmed": BADGE_EXPANDED,
    "Pass": BADGE_EXPANDED,
    "Holds": BADGE_EXPANDED,
    "Adverse": BADGE_ADVERSE,
    "Broken": BADGE_ADVERSE,
    "Breaks": BADGE_ADVERSE,
    "Unfavorable": BADGE_ADVERSE,
    "At Risk": BADGE_ADVERSE,
    "Violated": BADGE_ADVERSE,
    "Fail": BADGE_ADVERSE,
    "Mixed": BADGE_PIVOT,
    "Watch": BADGE_PIVOT,
    "Conditional": BADGE_PIVOT,
    "Unverified": BADGE_PIVOT,
    "Partial": BADGE_PIVOT,
}

EPISODE_STATE_CANONICAL_ROWS: tuple[tuple[str, tuple[str, ...], str], ...] = (
    (
        EPISODE_STATE_ACTIVE,
        ("active (<12m)", "active", "active_recent_lt_365d", "active_ongoing"),
        "Ongoing episode with material SEC disclosure activity within 12 months",
    ),
    (
        EPISODE_STATE_DORMANT,
        ("dormant (>12m)", "dormant", "stale_dormant_gt_365d", "dormant_ongoing"),
        "No subsequent SEC disclosure update for more than 12 months",
    ),
    (
        EPISODE_STATE_REVERSED,
        ("reversed / unwound", "reversed", "unwound", "reversal"),
        "Documented directional reversal or operational unwind in SEC trajectory",
    ),
    (
        EPISODE_STATE_MERGED,
        ("merged / acquired", "merged", "acquired"),
        "Issuer or unit acquired, merged, or taken private via SEC filing",
    ),
    (
        EPISODE_STATE_WINDDOWN,
        ("wind-down / abandoned", "wind-down", "abandoned", "terminated", "bankruptcy"),
        "Initiative discontinued, abandoned, delisted, or wound down",
    ),
    (
        EPISODE_STATE_8K,
        ("factual 8-k event", "8-k event", "factual_8k_event"),
        "Episode anchored by factual Form 8-K Item 2.01/2.05/2.06/1.02/1.03/5.01/3.01 event",
    ),
)

_EPISODE_STATE_ALIAS_MAP: dict[str, str] = {
    alias: canonical
    for canonical, aliases, _desc in EPISODE_STATE_CANONICAL_ROWS
    for alias in (canonical.lower(), *aliases)
}

LISTING_STATUS_CANONICAL_ROWS: tuple[tuple[str, str], ...] = (
    (
        LISTING_ACTIVE_LABEL,
        "Joinable directly via Ticker or 10-digit CIK in FactSet, Bloomberg, or CapIQ",
    ),
    (
        LISTING_DELISTED_LABEL,
        "Historical/acquired issuer — join via 10-digit CIK; blank Ticker prevents formula errors",
    ),
)

_CANONICAL_ISSUER_STATUS_MAP: dict[str, str] = {
    "active": LISTING_ACTIVE_LABEL,
    "active (post-ch. 11)": LISTING_ACTIVE_POST_CH11_LABEL,
    "active (post-ch 11)": LISTING_ACTIVE_POST_CH11_LABEL,
    "active (post-chapter 11)": LISTING_ACTIVE_POST_CH11_LABEL,
    "active_post_ch11": LISTING_ACTIVE_POST_CH11_LABEL,
    "bankrupt / delisted": LISTING_BANKRUPT_DELISTED_LABEL,
    "bankrupt/delisted": LISTING_BANKRUPT_DELISTED_LABEL,
    "bankrupt_delisted": LISTING_BANKRUPT_DELISTED_LABEL,
    "acquired / delisted": LISTING_ACQUIRED_DELISTED_LABEL,
    "acquired/delisted": LISTING_ACQUIRED_DELISTED_LABEL,
    "acquired_delisted": LISTING_ACQUIRED_DELISTED_LABEL,
    "delisted / acquired": LISTING_DELISTED_LABEL,
    "delisted/acquired": LISTING_DELISTED_LABEL,
    "delisted_acquired": LISTING_DELISTED_LABEL,
    "delisted": LISTING_DELISTED_ONLY_LABEL,
}

_EXTENDED_LISTING_STATUS_NOTES: dict[str, str] = {
    LISTING_ACTIVE_LABEL: (
        "Joinable directly via Ticker or 10-digit CIK in FactSet, Bloomberg, or CapIQ"
    ),
    LISTING_ACTIVE_POST_CH11_LABEL: (
        "Reorganized post-Ch. 11 active issuer — join via Ticker/CIK; verify pre/post-emergence continuity"
    ),
    LISTING_DELISTED_LABEL: (
        "Historical/acquired issuer — join via 10-digit CIK; blank Ticker prevents formula errors"
    ),
    LISTING_BANKRUPT_DELISTED_LABEL: (
        "Bankrupt/delisted issuer — join via 10-digit CIK; blank Ticker prevents formula errors"
    ),
    LISTING_ACQUIRED_DELISTED_LABEL: (
        "Acquired/delisted issuer — join via 10-digit CIK; blank Ticker prevents formula errors"
    ),
    LISTING_DELISTED_ONLY_LABEL: (
        "Delisted issuer — join via 10-digit CIK; blank Ticker prevents formula errors"
    ),
}

_EXTENDED_LISTING_STATUS_ORDER: tuple[str, ...] = (
    LISTING_ACTIVE_LABEL,
    LISTING_ACTIVE_POST_CH11_LABEL,
    LISTING_DELISTED_LABEL,
    LISTING_BANKRUPT_DELISTED_LABEL,
    LISTING_ACQUIRED_DELISTED_LABEL,
    LISTING_DELISTED_ONLY_LABEL,
)

DOMAIN_CANONICAL_ROWS: tuple[tuple[str, tuple[str, ...], str], ...] = (
    (
        DOMAIN_DIRECT_PEER,
        ("same", "direct peer", "direct_peer", "same_industry", "same-industry"),
        "Same-industry or direct vertical peer benchmark against the subject issuer",
    ),
    (
        DOMAIN_OUTSIDE_INDUSTRY,
        ("cross", "outside-industry", "outside_industry", "cross_industry", "cross-industry"),
        "Cross-industry structural analog sharing operating or capital-structure mechanics",
    ),
    (
        DOMAIN_SMALL_SCALE,
        (
            "small_scale",
            "small-scale",
            "small_scale_analogue",
            "small-scale analogue",
            "small scale analogue",
            "small_scale_analog",
            "small-scale analog",
        ),
        "Sub-scale issuer (<$25M revenue vs. >=$250M anchor) sharing structural mechanics",
    ),
)

_DOMAIN_ALIAS_MAP: dict[str, str] = {
    alias: canonical
    for canonical, aliases, _desc in DOMAIN_CANONICAL_ROWS
    for alias in (canonical.lower(), *aliases)
}

# Precedent Matrix column layout:
#   A..R (18 structural terminal-ready columns; always fixed across modes)
#   S..AA (9 optional KB XBRL financial columns; appended ONLY when include_financials=True)
_MATRIX_STRUCTURAL_COLUMN_KEYS: tuple[str, ...] = (
    "ticker",
    "cik",
    "listing_status",
    "company",
    "sic_code",
    "sic_industry",
    "domain",
    "start_date",
    "end_date",
    "case_label",
    "play",
    "vehicle",
    "catalyst",
    "episode_state",
    "trajectory_milestones",
    "operational_mechanics",
    "sec_filings",
    "primary_sec_filing",
)

_MATRIX_FINANCIAL_COLUMN_KEYS: tuple[str, ...] = (
    "period_basis",
    "pre_rev",
    "post_rev",
    "pre_op_margin",
    "post_op_margin",
    "op_margin_delta",
    "pre_fcf_margin",
    "post_fcf_margin",
    "fcf_margin_delta",
)

_MATRIX_ALL_COLUMN_KEYS: tuple[str, ...] = (
    _MATRIX_STRUCTURAL_COLUMN_KEYS + _MATRIX_FINANCIAL_COLUMN_KEYS
)

MATRIX_COLS: dict[str, str] = {
    key: get_column_letter(idx) for idx, key in enumerate(_MATRIX_ALL_COLUMN_KEYS, start=1)
}


class CellRole(Enum):
    """Wall Street font color role for cell values and formulas."""

    BODY_TEXT = COLOR_TITLE
    INPUT_BLUE = COLOR_INPUT_BLUE
    SAME_SHEET_FORMULA = COLOR_FORMULA_BLACK
    CROSS_SHEET_FORMULA = COLOR_CROSS_SHEET_GREEN
    HYPERLINK = COLOR_HYPERLINK_BLUE


# ── Pure Boundary Normalizers & Value Helpers ────────────────────────────────


def clean_optional_str(value: Any) -> str | None:
    """Return stripped non-empty string or ``None`` (never empty string)."""
    if value is None:
        return None
    text = str(value).strip()
    return text or None


def optional_number(value: Any) -> int | float | None:
    """Preserve numeric ``0``/``0.0`` while keeping ``None``/NaN/blank as ``None``."""
    if value is None or isinstance(value, bool):
        return None
    if isinstance(value, int):
        return value
    if isinstance(value, float):
        return value if math.isfinite(value) else None
    text = str(value).strip()
    if not text:
        return None
    try:
        parsed = float(text)
    except ValueError:
        return None
    if not math.isfinite(parsed):
        return None
    return int(parsed) if parsed.is_integer() and "." not in text else parsed


def optional_int(value: Any) -> int | None:
    """Return integer when present and numeric, otherwise ``None``."""
    num = optional_number(value)
    return int(round(num)) if num is not None else None


def normalize_cik(value: Any) -> str | None:
    """Normalize a numeric or string SEC CIK to a 10-digit zero-padded string."""
    if value is None or isinstance(value, bool):
        return None
    if isinstance(value, int):
        return str(value).zfill(10) if 0 < value <= 9_999_999_999 else None
    text = clean_optional_str(value)
    if text is None:
        return None
    match = _PLAIN_CIK_RE.match(text)
    if match is None:
        return None
    digits = match.group(1)
    return digits.zfill(10) if int(digits) > 0 else None


def extract_cik_from_url(url: Any) -> str | None:
    """Extract a 10-digit zero-padded SEC CIK from an EDGAR ``/edgar/data/<cik>/`` URL."""
    clean_url = clean_optional_str(url)
    if clean_url is None:
        return None
    match = _EDGAR_CIK_RE.search(clean_url)
    if match is None:
        return None
    digits = match.group(1)
    return digits.zfill(10) if int(digits) > 0 else None


def _normalize_arc_id(value: Any) -> str | None:
    """Normalize an ``arc_id`` (int or str) to a canonical non-empty string key."""
    if value is None or isinstance(value, bool):
        return None
    text = str(value).strip()
    return text or None


def resolve_row_cik(
    row: Mapping[str, Any],
    *,
    fallback_by_arc_id: Mapping[Any, str] | None = None,
) -> str | None:
    """Resolve 10-digit zero-padded CIK from explicit fields, EDGAR URLs, or arc lookup."""
    for key in ("cik", "filing_cik", "company_cik"):
        resolved = normalize_cik(row.get(key))
        if resolved is not None:
            return resolved
    for url_key in ("primary_sec_url", "sec_url", "source_url", "edgar_url", "filing_url", "url"):
        resolved = extract_cik_from_url(row.get(url_key))
        if resolved is not None:
            return resolved
    if fallback_by_arc_id is not None:
        arc_id = row.get("arc_id")
        if arc_id in fallback_by_arc_id:
            return fallback_by_arc_id[arc_id]
        norm_id = _normalize_arc_id(arc_id)
        if norm_id is not None and norm_id in fallback_by_arc_id:
            return fallback_by_arc_id[norm_id]
    return None


def parse_excel_date(value: Any) -> date | None:
    """Parse ISO ``YYYY-MM-DD`` strings or date/datetime values into native Excel ``date``."""
    if value is None or isinstance(value, bool):
        return None
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    text = clean_optional_str(value)
    if text is None or len(text) < 10:
        return None
    try:
        return date.fromisoformat(text[:10])
    except ValueError:
        return None


def format_sic_industry(row: Mapping[str, Any]) -> str | None:
    """Canonical ``Industry (SIC)`` cell string shared across Matrix & Sector tabs."""
    industry = humanize_label(row.get("sic_industry"))
    if industry is not None:
        return industry
    sic_code = clean_optional_str(row.get("sic_code"))
    if sic_code is not None:
        return f"SIC {sic_code}"
    return "Unclassified Industry" if bool(row) else None


def resolve_domain_label(row: Mapping[str, Any]) -> str | None:
    """Resolve canonical Domain badge from ``domain_label`` / ``match_domain``."""
    fallback: str | None = None
    for key in ("domain_label", "match_domain", "domain"):
        raw = clean_optional_str(row.get(key))
        if raw is None:
            continue
        low = raw.lower()
        canonical = _DOMAIN_ALIAS_MAP.get(low)
        if canonical is not None:
            return canonical
        if fallback is None:
            fallback = "Unclassified" if low in {"unknown", "unclassified"} else humanize_label(raw)
    return fallback


def _canonicalize_issuer_status(raw: Any) -> str | None:
    """Normalize a stored ``issuer_status`` or ``listing_status`` without flattening distinctions."""
    cleaned = clean_optional_str(raw)
    if cleaned is None:
        return None
    low = cleaned.lower()
    mapped = _CANONICAL_ISSUER_STATUS_MAP.get(low)
    if mapped is not None:
        return mapped
    if "active" in low and "inactive" not in low:
        if any(tok in low for tok in ("post-ch", "ch. 11", "ch 11", "chapter 11", "bankrupt")):
            return LISTING_ACTIVE_POST_CH11_LABEL
        return LISTING_ACTIVE_LABEL
    if "bankrupt" in low and "delist" in low:
        return LISTING_BANKRUPT_DELISTED_LABEL
    if "acquir" in low and "delist" in low:
        return (
            LISTING_ACQUIRED_DELISTED_LABEL
            if low.find("acquir") < low.find("delist")
            else LISTING_DELISTED_LABEL
        )
    if any(tok in low for tok in ("delist", "acquir", "defunct", "inactive", "merged", "bankrupt")):
        return LISTING_DELISTED_LABEL
    return humanize_label(cleaned)


def _is_delisted_status_label(label: str | None) -> bool:
    """Return ``True`` when a status label represents a delisted/acquired/bankrupt non-active issuer."""
    if label is None:
        return False
    low = label.lower()
    if "active" in low and "inactive" not in low:
        return False
    return any(
        tok in low for tok in ("delist", "acquir", "defunct", "inactive", "merged", "bankrupt")
    )


def _is_row_delisted(row: Mapping[str, Any]) -> bool:
    """Return ``True`` when row metadata marks the issuer as delisted, acquired, or defunct."""
    canonical_issuer = _canonicalize_issuer_status(row.get("issuer_status"))
    if canonical_issuer == LISTING_ACTIVE_POST_CH11_LABEL:
        return False
    if _is_delisted_status_label(canonical_issuer):
        return True
    for flag_key in ("is_defunct", "is_delisted_backfill"):
        raw_flag = row.get(flag_key)
        if raw_flag is True or (
            isinstance(raw_flag, str) and raw_flag.strip().lower() in {"true", "t", "1", "yes"}
        ):
            return True
    explicit = clean_optional_str(row.get("listing_status"))
    if _is_delisted_status_label(explicit):
        return True
    for key in ("clean_ticker", "ticker", "company_ticker"):
        raw_ticker = clean_optional_str(row.get(key))
        if raw_ticker is not None and raw_ticker.upper() == DELISTED_TICKER_LABEL:
            return True
    return False


def _has_explicit_blank_clean_ticker(row: Mapping[str, Any]) -> bool:
    """Return ``True`` when ``clean_ticker`` is explicitly present and blank/sentinel."""
    if "clean_ticker" not in row:
        return False
    candidate = clean_optional_str(row.get("clean_ticker"))
    return candidate is None or candidate.upper() in _NON_TICKER_SENTINELS


def format_clean_ticker(
    row: Mapping[str, Any],
    *,
    delisted_arc_ids: frozenset[Any] | set[Any] | None = None,
    delisted_ciks: frozenset[str] | set[str] | None = None,
    arc_cik_map: Mapping[Any, str] | None = None,
) -> str | None:
    """Return a clean terminal-joinable ticker or ``None`` (NEVER literal ``"DELISTED"``)."""
    if _is_row_delisted(row):
        return None
    if delisted_arc_ids:
        arc_id = row.get("arc_id")
        norm_id = _normalize_arc_id(arc_id)
        if (arc_id is not None and arc_id in delisted_arc_ids) or (
            norm_id is not None and norm_id in delisted_arc_ids
        ):
            return None
    if delisted_ciks:
        cik = resolve_row_cik(row, fallback_by_arc_id=arc_cik_map)
        if cik is not None and cik in delisted_ciks:
            return None
    if "clean_ticker" in row:
        candidate = clean_optional_str(row.get("clean_ticker"))
        if candidate is None or candidate.upper() in _NON_TICKER_SENTINELS:
            return None
        return candidate.upper()
    candidate = clean_optional_str(row.get("ticker")) or clean_optional_str(
        row.get("company_ticker")
    )
    if candidate is None or candidate.upper() in _NON_TICKER_SENTINELS:
        return None
    return candidate.upper()


# Backward-compatible alias keeping the public name while guaranteeing clean tickers.
format_ticker_display = format_clean_ticker


def resolve_listing_status(
    row: Mapping[str, Any],
    *,
    delisted_arc_ids: frozenset[Any] | set[Any] | None = None,
    delisted_ciks: frozenset[str] | set[str] | None = None,
    arc_cik_map: Mapping[Any, str] | None = None,
) -> str | None:
    """Return canonical corporate listing status cleanly outside the Ticker cell.

    Preserves canonical stored ``issuer_status`` values (such as
    ``"Active (Post-Ch. 11)"``, ``"Bankrupt / Delisted"``, ``"Acquired / Delisted"``,
    ``"Delisted"``, ``"Delisted / Acquired"``, and ``"Active"``) rather than
    flattening post-bankruptcy active or specific delisted statuses.
    """
    canonical_issuer = _canonicalize_issuer_status(row.get("issuer_status"))
    canonical_listing = _canonicalize_issuer_status(row.get("listing_status"))

    in_delisted_lookup = False
    if delisted_arc_ids:
        arc_id = row.get("arc_id")
        norm_id = _normalize_arc_id(arc_id)
        if (arc_id is not None and arc_id in delisted_arc_ids) or (
            norm_id is not None and norm_id in delisted_arc_ids
        ):
            in_delisted_lookup = True
    if not in_delisted_lookup and delisted_ciks:
        cik = resolve_row_cik(row, fallback_by_arc_id=arc_cik_map)
        if cik is not None and cik in delisted_ciks:
            in_delisted_lookup = True

    row_is_delisted = _is_row_delisted(row)

    if canonical_issuer is not None:
        if canonical_issuer == LISTING_ACTIVE_POST_CH11_LABEL:
            return LISTING_ACTIVE_POST_CH11_LABEL
        if _is_delisted_status_label(canonical_issuer):
            return canonical_issuer
        if canonical_issuer == LISTING_ACTIVE_LABEL and (row_is_delisted or in_delisted_lookup):
            return LISTING_DELISTED_LABEL
        return canonical_issuer

    if canonical_listing == LISTING_ACTIVE_POST_CH11_LABEL:
        return LISTING_ACTIVE_POST_CH11_LABEL
    if _is_delisted_status_label(canonical_listing):
        return canonical_listing

    if row_is_delisted or in_delisted_lookup:
        return LISTING_DELISTED_LABEL

    if canonical_listing is not None:
        return canonical_listing

    if (
        format_clean_ticker(
            row,
            delisted_arc_ids=delisted_arc_ids,
            delisted_ciks=delisted_ciks,
            arc_cik_map=arc_cik_map,
        )
        is not None
    ):
        return LISTING_ACTIVE_LABEL

    has_identity = bool(
        clean_optional_str(row.get("company"))
        or clean_optional_str(row.get("company_name"))
        or resolve_row_cik(row, fallback_by_arc_id=arc_cik_map) is not None
    )
    return LISTING_DELISTED_LABEL if has_identity else None


def effective_period_basis(row: Mapping[str, Any]) -> str | None:
    """Return ``period_basis`` ONLY when at least one KB financial metric is populated.

    Prevents empty-metric rows from inflating ``=COUNTIF`` denominators in the
    opt-in KB XBRL fiscal trajectory summary, and guards against pooling mixed
    FY/Q windows when ``basis_mismatch`` is True.
    """
    basis = clean_optional_str(row.get("period_basis"))
    if basis is None:
        return None
    has_any_metric = any(optional_number(row.get(key)) is not None for key in _FINANCIAL_INPUT_KEYS)
    if not has_any_metric:
        return None
    if row.get("basis_mismatch") is True and basis in {"FY", "Standalone Q"}:
        return "Mixed (Unpooled)"
    return basis


_TRAJECTORY_SPLIT_RE = re.compile(r"\s*(?:→|->|=>|[;,|])\s*")
_LEGACY_OUTCOME_TOKENS = (
    r"expanded\s*/\s*succeeded|expanded|succeeded|success|"
    r"pivoted|pivot|failed\s*/\s*abandoned|failed|failure|"
    r"wind[\s-]+down\s*/\s*abandoned|wind[\s-]+down|abandoned|"
    r"merged\s*/\s*acquired|merged\s*/\s*ongoing|merged|acquired|"
    r"reversed\s*/\s*unwound|reversed|unwound|terminated|bankruptcy|ongoing"
)
_LEGACY_OUTCOME_SUFFIX_RE = re.compile(
    rf"(?:\s*\((?:{_LEGACY_OUTCOME_TOKENS})\))+\s*$",
    re.IGNORECASE,
)
_LEGACY_OUTCOME_PREFIX_RE = re.compile(
    rf"^(?:{_LEGACY_OUTCOME_TOKENS})\s*[:\-–—]\s*",
    re.IGNORECASE,
)
_SYNTHETIC_SUBTITLE_RE = re.compile(
    r"(?:\b(?:expanded\s*/\s*succeeded|expanded\s*(?:·|\||/|[-–—])\s*ongoing|"
    r"pivoted|failed|succeeded|outcome\s+mix|success\s+rate|failure\s+rate)\b"
    r"|(?:^|[·|•,]\s*|\d+%?\s+)expanded(?:\s*(?:[·|•,/]|[-–—]|$)))",
    re.IGNORECASE,
)
_TRAJECTORY_TOKEN_NORMALIZER: dict[str, str] = {
    "expansion": "Expansion",
    "expand": "Expansion",
    "positive": "Expansion",
    "growth": "Expansion",
    "contraction": "Contraction",
    "contract": "Contraction",
    "negative": "Contraction",
    "adverse": "Contraction",
    "defensive": "Defensive",
    "retrenchment": "Defensive",
    "consolidation": "Consolidation",
    "pivot": "Pivot",
    "pivoted": "Pivot",
    "neutral": "Neutral",
    "mixed": "Mixed",
    "steady": "Steady",
    "reversal": "Contraction",
}


def normalize_factual_milestones(value: Any, *, max_items: int = 4) -> tuple[str, ...]:
    """Normalize ``factual_milestones`` from list/tuple/dicts/string into concise unique badges."""
    if value is None:
        return ()
    raw_items: list[str] = []
    if isinstance(value, str):
        for part in re.split(r"\s*(?:·|\||,|;)\s*", value):
            cleaned = clean_optional_str(part)
            if cleaned is not None:
                raw_items.append(cleaned)
    elif isinstance(value, Sequence) and not isinstance(value, (bytes, bytearray)):
        for item in value:
            if isinstance(item, Mapping):
                candidate = (
                    clean_optional_str(item.get("badge"))
                    or clean_optional_str(item.get("label"))
                    or clean_optional_str(item.get("name"))
                )
            else:
                candidate = clean_optional_str(item)
            if candidate is not None:
                raw_items.append(candidate)

    seen: set[str] = set()
    deduped: list[str] = []
    for item in raw_items:
        key = item.lower()
        if key in seen:
            continue
        seen.add(key)
        deduped.append(item)
        if len(deduped) >= max_items:
            break
    return tuple(deduped)


def compress_trajectory_sequence(raw_sequence: Any) -> str | None:
    """Collapse noisy multi-hop trajectory chains into a concise directional shape."""
    cleaned = clean_optional_str(raw_sequence)
    if cleaned is None:
        return None

    parts = [p.strip() for p in _TRAJECTORY_SPLIT_RE.split(cleaned) if p.strip()]
    if not parts:
        return None

    explicit_reversal = False
    normalized: list[str] = []
    for part in parts:
        base = re.sub(r"\s*\([^)]*\)\s*$", "", part).strip()
        if base.lower() in {"reversal", "reversing", "unwound"}:
            explicit_reversal = True
        label = _TRAJECTORY_TOKEN_NORMALIZER.get(base.lower()) or humanize_label(base) or base
        if not normalized or normalized[-1] != label:
            normalized.append(label)

    # Drop Neutral noise between directional states when non-neutral states exist
    non_neutral = [tok for tok in normalized if tok != "Neutral"]
    reduced = non_neutral if non_neutral else normalized

    collapsed: list[str] = []
    for tok in reduced:
        if not collapsed or collapsed[-1] != tok:
            collapsed.append(tok)

    if len(collapsed) == 1:
        if explicit_reversal:
            return f"{collapsed[0]} (reversed)"
        if collapsed[0] == "Pivot":
            return "Pivot (shifted)"
        return f"{collapsed[0]} (steady)"

    first, last = collapsed[0], collapsed[-1]
    if len(collapsed) > 3:
        # Summarize long ping-pong chains cleanly to opening -> peak/turning -> terminal
        mid = next((tok for tok in collapsed[1:-1] if tok not in {first, last}), None)
        chain = [first, mid, last] if mid is not None else [first, last]
    else:
        chain = collapsed

    shape_core = " → ".join(chain)
    if explicit_reversal:
        return f"{shape_core} (reversed)"
    if "Pivot" in chain:
        return f"{shape_core} (shifted)"
    if last == "Contraction":
        return f"{shape_core} (contracted)"
    return f"{shape_core} (inflected)"


_ADVERSE_8K_TOKENS: tuple[str, ...] = ("8-k 1.03", "8-k 2.05", "8-k 2.06", "8-k 3.01")


def _is_spurious_102_only_reversal(
    row: Mapping[str, Any],
    milestone_blob: str,
    traj_text: str,
    legacy_res: str,
) -> bool:
    """Return ``True`` when an upstream ``Reversed / Unwound`` tag came solely from 8-K 1.02."""
    return (
        row.get("has_reversal") is False
        and "8-k 1.02" in milestone_blob
        and not any(tok in milestone_blob for tok in _ADVERSE_8K_TOKENS)
        and "reversed" not in traj_text
        and "unwound" not in traj_text
        and not any(tok in legacy_res for tok in ("fail", "revers", "unwound"))
    )


def resolve_episode_state(
    row: Mapping[str, Any],
    *,
    reference_date: date | None = None,
) -> str | None:
    """Resolve one of the 6 canonical factual ``Episode State`` badges.

    Consumes canonical stored ``activity_status`` when present, keeps ``8-K 1.02``
    as a neutral factual milestone (never auto-classified as ``Reversed / Unwound``),
    and retains ``8-K 1.03`` / ``3.01`` / ``2.06`` / ``2.05`` as adverse/terminal signals.
    """
    has_reversal = row.get("has_reversal") is True
    milestones = normalize_factual_milestones(row.get("factual_milestones"))
    milestone_blob = " ".join(m.lower() for m in milestones)
    status = (clean_optional_str(row.get("status")) or "").lower()
    activity_status = (clean_optional_str(row.get("activity_status")) or "").lower()
    legacy_res = (
        clean_optional_str(row.get("resolution_type"))
        or clean_optional_str(row.get("outcome_label"))
        or ""
    ).lower()
    traj_text = (
        clean_optional_str(row.get("trajectory_shape"))
        or clean_optional_str(row.get("trajectory_and_milestones"))
        or ""
    ).lower()

    explicit = clean_optional_str(row.get("episode_state"))
    if explicit is not None:
        matched = _EPISODE_STATE_ALIAS_MAP.get(explicit.lower())
        if matched is not None:
            if matched == EPISODE_STATE_REVERSED and _is_spurious_102_only_reversal(
                row, milestone_blob, traj_text, legacy_res
            ):
                return EPISODE_STATE_8K
            return matched

    if (
        any(tok in legacy_res for tok in ("abandon", "wind-down", "wind_down", "terminat", "bankrupt"))
        or any(tok in status for tok in ("abandon", "wind-down", "wind_down", "terminat", "bankrupt"))
        or any(tok in activity_status for tok in ("abandon", "wind-down", "wind_down", "terminat", "bankrupt"))
        or "8-k 1.03" in milestone_blob
        or "8-k 3.01" in milestone_blob
    ):
        return EPISODE_STATE_WINDDOWN

    if (
        any(tok in legacy_res for tok in ("merged", "acquir"))
        or any(tok in status for tok in ("merged", "acquir"))
        or any(tok in activity_status for tok in ("merged", "acquir"))
        or "8-k 5.01" in milestone_blob
    ):
        return EPISODE_STATE_MERGED

    if (
        has_reversal
        or "reversed" in traj_text
        or "unwound" in traj_text
        or any(tok in legacy_res for tok in ("fail", "revers", "unwound"))
        or "8-k 2.06" in milestone_blob
    ):
        return EPISODE_STATE_REVERSED

    if milestones:
        return EPISODE_STATE_8K

    if activity_status:
        activity_mapped = _EPISODE_STATE_ALIAS_MAP.get(activity_status)
        if activity_mapped is not None:
            return activity_mapped
        if any(tok in activity_status for tok in ("dormant", "stale")):
            return EPISODE_STATE_DORMANT
        if any(tok in activity_status for tok in ("active", "ongoing")):
            return EPISODE_STATE_ACTIVE

    end_dt = parse_excel_date(row.get("end_date"))
    if end_dt is not None and reference_date is not None:
        return EPISODE_STATE_ACTIVE if (reference_date - end_dt).days <= 365 else EPISODE_STATE_DORMANT

    if any(tok in status for tok in ("dormant", "stale")):
        return EPISODE_STATE_DORMANT

    if any(tok in status for tok in ("active", "ongoing")):
        return EPISODE_STATE_ACTIVE

    has_identity = bool(
        clean_optional_str(row.get("company"))
        or format_clean_ticker(row) is not None
        or resolve_row_cik(row) is not None
        or row.get("arc_id") is not None
    )
    return EPISODE_STATE_DORMANT if has_identity else None


_TRAILING_TRAJECTORY_QUALIFIER_RE = re.compile(
    r"\s*\((?:pivoted|shifted|steady|inflected|contracted|oscillating)\)\s*$",
    re.IGNORECASE,
)


def _mark_shape_reversed(shape: str) -> str:
    """Attach ``(reversed)`` cleanly, replacing any trailing non-reversal parenthetical."""
    low = shape.lower()
    if "reversed" in low or "unwound" in low:
        return shape
    if _TRAILING_TRAJECTORY_QUALIFIER_RE.search(shape):
        return _TRAILING_TRAJECTORY_QUALIFIER_RE.sub(" (reversed)", shape)
    return f"{shape} (reversed)"


def _resolve_issuer_subsequent_note(
    row: Mapping[str, Any],
    *,
    existing_text: str | None = None,
) -> str | None:
    """Format an issuer-level subsequent event tag (e.g. post-arc bankruptcy) for Trajectory cells."""
    raw_event = clean_optional_str(row.get("issuer_subsequent_event"))
    if raw_event is None:
        term_type = clean_optional_str(row.get("terminal_event_type"))
        term_date = parse_excel_date(row.get("terminal_event_date"))
        end_dt = parse_excel_date(row.get("end_date"))
        if term_type is not None and term_date is not None and (end_dt is None or term_date > end_dt):
            label = humanize_label(term_type) or term_type
            raw_event = f"{label} ({term_date.isoformat()})"
    if raw_event is None:
        return None
    note = raw_event if raw_event.lower().startswith("issuer:") else f"Issuer: {raw_event}"
    if existing_text:
        low_existing = existing_text.lower()
        if note.lower() in low_existing or raw_event.lower() in low_existing:
            return None
    return note


def format_trajectory_and_milestones(
    row: Mapping[str, Any],
    *,
    reference_date: date | None = None,
) -> str | None:
    """Render concise ``Trajectory & Milestones`` cell without raw ping-pong chains."""
    raw_shape = clean_optional_str(row.get("trajectory_shape")) or clean_optional_str(
        row.get("trajectory")
    )
    if raw_shape is not None:
        arrow_count = raw_shape.count("→") + raw_shape.count("->")
        shape = compress_trajectory_sequence(raw_shape) if (arrow_count > 3 or len(raw_shape) > 90) else raw_shape
    else:
        shape = compress_trajectory_sequence(row.get("trajectory_sequence"))

    milestones = normalize_factual_milestones(row.get("factual_milestones"))
    has_reversal = row.get("has_reversal") is True
    episode_state = resolve_episode_state(row, reference_date=reference_date)
    needs_reversal_tag = has_reversal or episode_state == EPISODE_STATE_REVERSED

    # Prefer combined trajectory_and_milestones only when explicit components are absent
    if shape is None and not milestones:
        combined = clean_optional_str(row.get("trajectory_and_milestones"))
        if combined is not None:
            if needs_reversal_tag:
                head, sep, tail = combined.partition(" · ")
                marked_head = _mark_shape_reversed(head)
                base_text = f"{marked_head}{sep}{tail}" if sep else marked_head
            else:
                base_text = combined
            issuer_note = _resolve_issuer_subsequent_note(row, existing_text=base_text)
            return f"{base_text} · {issuer_note}" if issuer_note else base_text

    if needs_reversal_tag:
        shape = "Directional Reversal (reversed)" if shape is None else _mark_shape_reversed(shape)

    parts = [part for part in (shape, *milestones) if part]
    base_text = " · ".join(parts) if parts else None
    issuer_note = _resolve_issuer_subsequent_note(row, existing_text=base_text)
    if issuer_note is not None:
        return f"{base_text} · {issuer_note}" if base_text else issuer_note
    return base_text


def format_case_label(row: Mapping[str, Any]) -> str | None:
    """Return clean humanized case label stripped of legacy parenthetical outcome tags."""
    raw = humanize_label(row.get("case_label") or row.get("compressed_label"))
    if raw is None:
        return None
    cleaned = _LEGACY_OUTCOME_SUFFIX_RE.sub("", raw).strip()
    return cleaned or raw


def format_operational_mechanics(row: Mapping[str, Any]) -> str | None:
    """Return factual operational mechanics prose without synthetic outcome prefixes."""
    raw = (
        clean_optional_str(row.get("operational_mechanics"))
        or clean_optional_str(row.get("mechanics_summary"))
        or clean_optional_str(row.get("narrative_summary"))
        or clean_optional_str(row.get("outcome_summary"))
        or clean_optional_str(row.get("evidence_snippet"))
        or clean_optional_str(row.get("summary"))
        or clean_optional_str(row.get("narrative"))
        or clean_optional_str(row.get("arc_summary"))
    )
    if raw is None:
        return None
    stripped = _LEGACY_OUTCOME_PREFIX_RE.sub("", raw).strip()
    return stripped or raw


def format_form_and_milestone(row: Mapping[str, Any]) -> str | None:
    """Format SEC Filing Trail ``Form & Section`` with concise factual 8-K milestone tag."""
    base = clean_optional_str(row.get("form_and_section"))
    milestone = clean_optional_str(row.get("factual_milestone"))
    if base and milestone:
        if milestone.lower() in base.lower():
            return base
        short_tag = re.sub(r"^8-K\s+\d+\.\d+\s*", "", milestone, flags=re.IGNORECASE).strip()
        if short_tag and short_tag.lower() not in base.lower():
            return f"{base} ({short_tag})"
        return base
    return base or milestone


def _sanitize_cohort_subtitle(raw_subtitle: Any, fallback: str) -> str:
    """Drop legacy synthetic outcome mix subtitles in favor of clean factual copy."""
    cleaned = humanize_label(raw_subtitle)
    if cleaned is None or _SYNTHETIC_SUBTITLE_RE.search(cleaned):
        return fallback
    return cleaned


def _escape_excel_string(text: str, *, max_len: int = 240) -> str:
    compact = " ".join(text.splitlines()).strip()
    clipped = compact[:max_len]
    return clipped.replace('"', '""')


def build_hyperlink_formula(
    url: Any, label: Any, *, fallback_label: str = "SEC Filing"
) -> str | None:
    """Build Excel ``=HYPERLINK("url","label")`` when a URL is present."""
    clean_url = clean_optional_str(url)
    if clean_url is None:
        return None
    display = clean_optional_str(label) or fallback_label
    safe_url = _escape_excel_string(clean_url, max_len=2000)
    safe_label = _escape_excel_string(display, max_len=240)
    return f'=HYPERLINK("{safe_url}","{safe_label}")'


def primary_filing_display_label(row: Mapping[str, Any]) -> str | None:
    """Human-readable label for Precedent Matrix Primary SEC Filing link."""
    form = clean_optional_str(row.get("primary_filing_form"))
    fdate = clean_optional_str(row.get("primary_filing_date"))
    accession = clean_optional_str(row.get("primary_accession"))
    if form and fdate:
        return f"{form} ({fdate})"
    return form or accession or fdate


def wire_precedent_count(row: Mapping[str, Any]) -> int | None:
    """Extract cohort precedent count across wire schema casing aliases."""
    for key in ("precedent_count", "precedent_Count", "cohort_arc_count"):
        val = optional_int(row.get(key))
        if val is not None:
            return val
    return None


def lookup_case_insensitive_count(
    counts: Mapping[str, Any] | None,
    aliases: Sequence[str],
    *,
    has_cohort_pool: bool,
) -> int | None:
    """Resolve full-cohort episode-state or domain count across deduplicated aliases."""
    if not counts:
        return 0 if has_cohort_pool else None
    lowered = {str(k).strip().lower(): optional_int(v) for k, v in counts.items()}
    total = 0
    matched = False
    seen_aliases: set[str] = set()
    for alias in aliases:
        norm = str(alias).strip().lower()
        if not norm or norm in seen_aliases:
            continue
        seen_aliases.add(norm)
        candidate = lowered.get(norm)
        if candidate is not None:
            total += candidate
            matched = True
    if matched:
        return total
    return 0 if has_cohort_pool else None


def _normalize_company_name(value: Any) -> str | None:
    """Normalize a company name for defensive client-side deduplication."""
    text = clean_optional_str(value)
    if text is None:
        return None
    stripped = _COMPANY_LEGAL_SUFFIX_RE.sub("", text).strip()
    normalized = re.sub(r"[^a-z0-9]+", " ", stripped.lower()).strip()
    return normalized or re.sub(r"[^a-z0-9]+", " ", text.lower()).strip() or text.lower()


def _raw_non_sentinel_ticker(row: Mapping[str, Any]) -> str | None:
    """Extract uppercased non-sentinel ticker from ``clean_ticker`` / ``ticker``."""
    for key in ("clean_ticker", "ticker", "company_ticker"):
        candidate = clean_optional_str(row.get(key))
        if candidate is not None and candidate.upper() not in _NON_TICKER_SENTINELS:
            return candidate.upper()
    return None


def _is_self_precedent_row(
    row: Mapping[str, Any],
    anchor_context: Mapping[str, Any] | None,
) -> bool:
    """Return ``True`` when a precedent row matches the subject ``anchor_context``."""
    if not anchor_context:
        return False

    anchor_cik = resolve_row_cik(anchor_context)
    row_cik = resolve_row_cik(row)
    if anchor_cik is not None and row_cik is not None and row_cik == anchor_cik:
        return True

    anchor_company_id = clean_optional_str(anchor_context.get("company_id"))
    row_company_id = clean_optional_str(row.get("company_id"))
    if (
        anchor_company_id is not None
        and row_company_id is not None
        and row_company_id.lower() == anchor_company_id.lower()
    ):
        return True

    distinct_ciks = (
        anchor_cik is not None and row_cik is not None and anchor_cik != row_cik
    )
    if distinct_ciks:
        return False

    anchor_ticker = _raw_non_sentinel_ticker(anchor_context)
    row_ticker = _raw_non_sentinel_ticker(row)
    if anchor_ticker is not None and row_ticker is not None and row_ticker == anchor_ticker:
        return True

    anchor_name = _normalize_company_name(
        anchor_context.get("company") or anchor_context.get("company_name")
    )
    row_name = _normalize_company_name(row.get("company") or row.get("company_name"))
    return anchor_name is not None and row_name is not None and row_name == anchor_name


def _company_dedup_identity(row: Mapping[str, Any]) -> str | None:
    """Return a canonical company identity key for checking single-company timeline mode."""
    cik = resolve_row_cik(row)
    if cik is not None:
        return f"cik:{cik}"
    cid = clean_optional_str(row.get("company_id"))
    if cid is not None:
        return f"cid:{cid.lower()}"
    if not _is_row_delisted(row):
        ticker = _raw_non_sentinel_ticker(row)
        if ticker is not None:
            return f"tkr:{ticker}"
    name = _normalize_company_name(row.get("company") or row.get("company_name"))
    return f"name:{name}" if name is not None else None


def _is_curated_payload(raw_payload: Mapping[str, Any]) -> bool:
    """Return ``True`` for curated ``arcs`` / ``arc_details`` payloads without ``matrix_export``."""
    if isinstance(raw_payload.get("matrix_export"), Mapping):
        return False
    if _coerce_dict_list(raw_payload.get("precedent_rows")):
        return False
    return bool(
        _coerce_dict_list(raw_payload.get("arcs"))
        or _coerce_dict_list(raw_payload.get("arc_details"))
        or _coerce_dict_list(raw_payload.get("details"))
    )


def _dedup_precedent_rows(
    precedent_rows: Sequence[Mapping[str, Any]],
    anchor_context: Mapping[str, Any] | None,
    *,
    allow_multi_arc_per_issuer: bool = False,
) -> tuple[tuple[Mapping[str, Any], ...], tuple[str, ...]]:
    """Filter self-precedent and duplicate rows while preserving rank order.

    In curated mode (explicitly supplied ``arcs`` / ``arc_details`` without raw
    ``matrix_export``), when ``allow_multi_arc_per_issuer=True``, or in explicit
    single-issuer timelines (``anchor_context is None`` and ``<=1`` company),
    deduplication operates strictly by normalized ``arc_id`` so distinct episodes
    for the same issuer (e.g., fab build + Chapter 11) are never silently dropped.
    """
    dropped_arc_ids: list[str] = []
    dropped_arc_id_set: set[str] = set()

    def _record_dropped(raw_aid: Any) -> None:
        norm_id = _normalize_arc_id(raw_aid)
        if norm_id is not None and norm_id not in dropped_arc_id_set:
            dropped_arc_id_set.add(norm_id)
            dropped_arc_ids.append(norm_id)

    non_anchor_rows: list[Mapping[str, Any]] = []
    for row in precedent_rows:
        if _is_self_precedent_row(row, anchor_context):
            _record_dropped(row.get("arc_id"))
        else:
            non_anchor_rows.append(row)

    distinct_companies = {
        ident for ident in (_company_dedup_identity(r) for r in non_anchor_rows) if ident is not None
    }
    single_company_timeline = anchor_context is None and len(distinct_companies) <= 1
    dedup_by_arc_only = allow_multi_arc_per_issuer or single_company_timeline

    kept: list[Mapping[str, Any]] = []
    seen_arc_ids: set[str] = set()
    seen_ciks: set[str] = set()
    seen_company_ids: set[str] = set()
    seen_tickers: dict[str, str | None] = {}
    seen_names: dict[str, str | None] = {}

    for row in non_anchor_rows:
        norm_arc_id = _normalize_arc_id(row.get("arc_id"))
        row_cik = resolve_row_cik(row)
        raw_cid = clean_optional_str(row.get("company_id"))
        row_company_id = raw_cid.lower() if raw_cid is not None else None
        row_ticker = None if _is_row_delisted(row) else _raw_non_sentinel_ticker(row)
        row_name = _normalize_company_name(row.get("company") or row.get("company_name"))

        is_dup = False
        if norm_arc_id is not None and norm_arc_id in seen_arc_ids:
            is_dup = True
        elif not dedup_by_arc_only:
            if row_cik is not None and row_cik in seen_ciks:
                is_dup = True
            elif row_company_id is not None and row_company_id in seen_company_ids:
                is_dup = True
            elif row_ticker is not None and row_ticker in seen_tickers:
                prior_cik = seen_tickers[row_ticker]
                if prior_cik is None or row_cik is None or prior_cik == row_cik:
                    is_dup = True
            elif row_name is not None and row_name in seen_names:
                prior_cik = seen_names[row_name]
                if prior_cik is None or row_cik is None or prior_cik == row_cik:
                    is_dup = True

        if is_dup:
            _record_dropped(row.get("arc_id"))
            continue

        kept.append(row)
        if norm_arc_id is not None:
            seen_arc_ids.add(norm_arc_id)
        if row_cik is not None:
            seen_ciks.add(row_cik)
        if row_company_id is not None:
            seen_company_ids.add(row_company_id)
        if row_ticker is not None and row_ticker not in seen_tickers:
            seen_tickers[row_ticker] = row_cik
        if row_name is not None and row_name not in seen_names:
            seen_names[row_name] = row_cik

    return tuple(kept), tuple(dropped_arc_ids)


# ── Normalized Immutable Payload Model ───────────────────────────────────────


@dataclass(frozen=True)
class WorkbookPayload:
    """Validated, normalized Precedent Matrix Workbook input contract."""

    cohort_header: Mapping[str, Any]
    anchor_context: Mapping[str, Any] | None
    precedent_rows: tuple[Mapping[str, Any], ...]
    filing_trail_rows: tuple[Mapping[str, Any], ...]
    condition_rows: tuple[Mapping[str, Any], ...]
    wire_rows: tuple[Mapping[str, Any], ...]
    domain_counts: Mapping[str, Any]
    episode_state_counts: Mapping[str, Any]
    arc_cik_map: Mapping[str, str]
    arc_filing_counts: Mapping[str, int]
    delisted_arc_ids: frozenset[str] = frozenset()
    delisted_ciks: frozenset[str] = frozenset()
    reference_date: date = DETERMINISTIC_CREATED_AT.date()
    raw_precedent_count: int | None = None
    dropped_count: int = 0
    dropped_arc_ids: tuple[str, ...] = ()

    @property
    def matrix_last_row(self) -> int:
        """Last Precedent Matrix data row index (Row 5 minimum for formula ranges)."""
        return max(5, 4 + len(self.precedent_rows))


def _coerce_dict_list(raw: Any) -> tuple[Mapping[str, Any], ...]:
    if not isinstance(raw, Sequence) or isinstance(raw, (str, bytes)):
        return ()
    return tuple(item for item in raw if isinstance(item, Mapping))


def _extract_condition_rows(
    raw_payload: Mapping[str, Any],
    matrix_block: Mapping[str, Any],
    override_conditions: Sequence[Mapping[str, Any]] | Mapping[str, Any] | None,
) -> tuple[Mapping[str, Any], ...]:
    if isinstance(override_conditions, Mapping):
        return _coerce_dict_list(override_conditions.get("condition_rows"))
    if override_conditions is not None:
        return _coerce_dict_list(override_conditions)
    nested = _coerce_dict_list(matrix_block.get("condition_rows"))
    return nested or _coerce_dict_list(raw_payload.get("condition_rows"))


def _build_arc_lookups(
    raw_payload: Mapping[str, Any],
    precedent_rows: Sequence[Mapping[str, Any]],
    filing_trail_rows: Sequence[Mapping[str, Any]],
    wire_rows: Sequence[Mapping[str, Any]] = (),
) -> tuple[dict[str, str], dict[str, int], frozenset[str], frozenset[str]]:
    """Build deterministic ``arc_id -> cik``, filing-count, and delisted lookups."""
    arc_cik_map: dict[str, str] = {}
    arc_filing_counts: dict[str, int] = {}
    delisted_arc_ids: set[str] = set()
    delisted_ciks: set[str] = set()

    trail_counter: Counter[str] = Counter(
        norm_id
        for row in filing_trail_rows
        if (norm_id := _normalize_arc_id(row.get("arc_id"))) is not None
    )
    for arc_id, cnt in trail_counter.items():
        if cnt > 0:
            arc_filing_counts[arc_id] = cnt

    def _record_delisted(row: Mapping[str, Any], cik: str | None) -> None:
        if not (_is_row_delisted(row) or _has_explicit_blank_clean_ticker(row)):
            return
        norm_id = _normalize_arc_id(
            row.get("arc_id") if row.get("arc_id") is not None else row.get("id")
        )
        if norm_id is not None:
            delisted_arc_ids.add(norm_id)
        if cik is not None:
            delisted_ciks.add(cik)

    for arc in (
        *_coerce_dict_list(raw_payload.get("arcs")),
        *_coerce_dict_list(raw_payload.get("arc_details")),
    ):
        arc_id = _normalize_arc_id(
            arc.get("arc_id") if arc.get("arc_id") is not None else arc.get("id")
        )
        cik = resolve_row_cik(arc)
        if arc_id is not None and cik is not None:
            arc_cik_map[arc_id] = cik
        _record_delisted(arc, cik)
        if arc_id is not None:
            sit_count = optional_int(arc.get("sec_filing_count") or arc.get("situation_count"))
            if sit_count is not None and sit_count > 0:
                arc_filing_counts[arc_id] = sit_count

    for row in precedent_rows:
        arc_id = _normalize_arc_id(row.get("arc_id"))
        cik = resolve_row_cik(row)
        if arc_id is not None and cik is not None:
            arc_cik_map[arc_id] = cik
        _record_delisted(row, cik)
        if arc_id is not None:
            for count_key in ("sec_filing_count", "situation_count", "milestone_count"):
                cnt = optional_int(row.get(count_key))
                if cnt is not None and cnt > 0:
                    arc_filing_counts[arc_id] = cnt
                    break

    for trail_row in filing_trail_rows:
        arc_id = _normalize_arc_id(trail_row.get("arc_id"))
        cik = resolve_row_cik(trail_row, fallback_by_arc_id=arc_cik_map)
        if arc_id is not None and arc_id not in arc_cik_map and cik is not None:
            arc_cik_map[arc_id] = cik
        _record_delisted(trail_row, cik)

    for wire_row in wire_rows:
        cik = resolve_row_cik(wire_row, fallback_by_arc_id=arc_cik_map)
        _record_delisted(wire_row, cik)

    # Propagate delisted_arc_ids -> delisted_ciks for any arc whose CIK was learned in a later pass
    for arc_id in delisted_arc_ids:
        mapped_cik = arc_cik_map.get(arc_id)
        if mapped_cik is not None:
            delisted_ciks.add(mapped_cik)

    return arc_cik_map, arc_filing_counts, frozenset(delisted_arc_ids), frozenset(delisted_ciks)


def _extract_domain_counts(
    raw_payload: Mapping[str, Any],
    cohort_header: Mapping[str, Any],
) -> Mapping[str, Any]:
    header_domains = cohort_header.get("domain_counts")
    if isinstance(header_domains, Mapping) and bool(header_domains):
        return header_domains
    base_rates = raw_payload.get("cohort_base_rates")
    if isinstance(base_rates, Mapping):
        base_domains = base_rates.get("domain_counts")
        if isinstance(base_domains, Mapping) and bool(base_domains):
            return base_domains
    return {}


def _extract_episode_state_counts(
    raw_payload: Mapping[str, Any],
    cohort_header: Mapping[str, Any],
) -> Mapping[str, Any]:
    header_states = cohort_header.get("episode_state_counts")
    if isinstance(header_states, Mapping) and bool(header_states):
        return header_states
    base_rates = raw_payload.get("cohort_base_rates")
    if isinstance(base_rates, Mapping):
        base_states = base_rates.get("episode_state_counts")
        if isinstance(base_states, Mapping) and bool(base_states):
            return base_states
    return {}


def _resolve_reference_date(
    cohort_header: Mapping[str, Any],
    precedent_rows: Sequence[Mapping[str, Any]],
    filing_trail_rows: Sequence[Mapping[str, Any]],
    wire_rows: Sequence[Mapping[str, Any]],
) -> date:
    """Compute a deterministic reference date for legacy <12m vs >12m fallback."""
    explicit = parse_excel_date(cohort_header.get("as_of_date"))
    if explicit is not None:
        return explicit
    observed: list[date] = []
    for row in precedent_rows:
        for key in ("end_date", "primary_filing_date", "start_date"):
            parsed = parse_excel_date(row.get(key))
            if parsed is not None:
                observed.append(parsed)
    for row in (*filing_trail_rows, *wire_rows):
        parsed = parse_excel_date(row.get("filing_date"))
        if parsed is not None:
            observed.append(parsed)
    return max(observed) if observed else DETERMINISTIC_CREATED_AT.date()


_COARSE_UMBRELLA_INDUSTRY_TAGS: frozenset[str] = frozenset(
    {
        "manufacturing_industrial",
        "business_services",
        "professional_services",
        "consumer_goods",
        "technology",
        "industrials",
        "services",
        "other",
        "unknown",
        "unclassified",
    }
)


def _normalize_sic_code(value: Any) -> str | None:
    """Normalize a 1-to-4-digit SIC code into a 4-digit zero-padded string."""
    if value is None or isinstance(value, bool):
        return None
    if isinstance(value, int):
        return f"{value:04d}" if 1 <= value <= 9999 else None
    if isinstance(value, float):
        if math.isfinite(value) and value.is_integer():
            code = int(value)
            return f"{code:04d}" if 1 <= code <= 9999 else None
        return None
    raw = clean_optional_str(value)
    if raw is None:
        return None
    dec_match = re.fullmatch(r"(\d+)\.0+", raw)
    if dec_match is not None:
        raw = dec_match.group(1)
    if not re.fullmatch(r"\d{1,4}", raw):
        return None
    code = int(raw)
    return f"{code:04d}" if 1 <= code <= 9999 else None


def _extract_tag_set(value: Any) -> set[str]:
    """Normalize a string or sequence of snake_case industry tags to a lowercase set."""
    if isinstance(value, str):
        cleaned = clean_optional_str(value)
        if cleaned is None:
            return set()
        norm = re.sub(r"[\s\-/]+", "_", cleaned.lower()).strip("_")
        return {norm} if norm else set()
    if isinstance(value, Sequence) and not isinstance(value, (bytes, bytearray)):
        tags: set[str] = set()
        for item in value:
            cleaned = clean_optional_str(item)
            if cleaned is not None:
                norm = re.sub(r"[\s\-/]+", "_", cleaned.lower()).strip("_")
                if norm:
                    tags.add(norm)
        return tags
    return set()


def _first_optional_number(mapping: Mapping[str, Any], keys: Sequence[str]) -> int | float | None:
    for key in keys:
        val = optional_number(mapping.get(key))
        if val is not None:
            return val
    return None


def _is_small_scale_analogue(
    row: Mapping[str, Any],
    anchor_context: Mapping[str, Any],
) -> bool:
    """Return ``True`` when row revenue (<$25M) is sub-scale vs. an institutional anchor (>=$250M)."""
    anchor_rev = _first_optional_number(
        anchor_context, ("revenue_m", "anchor_max_revenue_m", "pre_revenue_m")
    )
    row_rev = _first_optional_number(row, ("revenue_m", "post_revenue_m", "pre_revenue_m"))
    if anchor_rev is None or row_rev is None:
        return False
    return anchor_rev >= 250.0 and 0 <= row_rev < 25.0


def _infer_domain_from_anchor(
    row: Mapping[str, Any],
    anchor_context: Mapping[str, Any] | None,
) -> str | None:
    """Infer ``Direct Peer`` / ``Outside-Industry`` / ``Small-Scale Analogue`` when unset.

    Requires an exact 4-digit SIC match OR specific (non-umbrella) ``baseline_industry``
    overlap for ``Direct Peer``. Never lumps unrelated 2-digit SIC prefixes (e.g. ``36xx``).
    """
    if not anchor_context:
        return None
    if _is_small_scale_analogue(row, anchor_context):
        return DOMAIN_SMALL_SCALE

    anchor_sic = _normalize_sic_code(anchor_context.get("sic_code"))
    row_sic = _normalize_sic_code(row.get("sic_code"))
    if anchor_sic is not None and row_sic is not None and anchor_sic == row_sic:
        return DOMAIN_DIRECT_PEER

    raw_anchor_tags = _extract_tag_set(anchor_context.get("baseline_industry"))
    raw_row_tags = _extract_tag_set(
        row.get("baseline_industry") or row.get("company_baseline_industry")
    )
    specific_anchor_tags = raw_anchor_tags - _COARSE_UMBRELLA_INDUSTRY_TAGS
    specific_row_tags = raw_row_tags - _COARSE_UMBRELLA_INDUSTRY_TAGS
    if specific_anchor_tags and specific_row_tags and (specific_anchor_tags & specific_row_tags):
        return DOMAIN_DIRECT_PEER

    if (anchor_sic is not None and row_sic is not None) or (raw_anchor_tags and raw_row_tags):
        return DOMAIN_OUTSIDE_INDUSTRY
    return None


def _extract_situation_url(sit: Mapping[str, Any]) -> str | None:
    return (
        clean_optional_str(sit.get("sec_url"))
        or clean_optional_str(sit.get("filing_url"))
        or clean_optional_str(sit.get("edgar_url"))
        or clean_optional_str(sit.get("url"))
    )


def _extract_situation_form(sit: Mapping[str, Any]) -> str | None:
    return (
        clean_optional_str(sit.get("filing_type"))
        or clean_optional_str(sit.get("form_type"))
        or clean_optional_str(sit.get("filing_form"))
    )


def _extract_situation_date(sit: Mapping[str, Any]) -> str | None:
    return (
        clean_optional_str(sit.get("filing_date"))
        or clean_optional_str(sit.get("effective_date"))
        or clean_optional_str(sit.get("filed_at"))
    )


def _format_situation_form_and_section(sit: Mapping[str, Any]) -> str | None:
    explicit = clean_optional_str(sit.get("form_and_section"))
    if explicit is not None:
        return explicit
    form_type = _extract_situation_form(sit)
    item_type = clean_optional_str(sit.get("item_type") or sit.get("section"))
    if form_type and item_type:
        return f"{form_type} | {item_type}"
    return form_type or item_type


def _is_empty_merge_value(value: Any) -> bool:
    """Return ``True`` when a field value is empty and must not clobber hydrated detail data."""
    if value is None:
        return True
    if isinstance(value, str):
        return not value.strip()
    if isinstance(value, (list, tuple, dict, set)):
        return len(value) == 0
    return False


def _is_edgar_url(url: str | None) -> bool:
    if not url:
        return False
    low = url.lower()
    return "sec.gov/" in low or "/edgar/data/" in low


def _extract_first_source_url(record: Mapping[str, Any]) -> str | None:
    raw_urls = record.get("source_urls")
    if isinstance(raw_urls, Sequence) and not isinstance(raw_urls, (str, bytes)):
        for item in raw_urls:
            cleaned = clean_optional_str(item)
            if cleaned is not None:
                return cleaned
    return None


def _extract_arc_details_map(
    raw_payload: Mapping[str, Any],
    matrix_block: Mapping[str, Any],
) -> dict[str, Mapping[str, Any]]:
    """Index optional ``arc_details`` / ``details`` records by normalized ``str(arc_id)``."""
    details_by_id: dict[str, Mapping[str, Any]] = {}
    for source in (
        matrix_block.get("arc_details"),
        raw_payload.get("arc_details"),
        raw_payload.get("details"),
    ):
        for item in _coerce_dict_list(source):
            aid = _normalize_arc_id(
                item.get("arc_id") if item.get("arc_id") is not None else item.get("id")
            )
            if aid is not None and aid not in details_by_id:
                details_by_id[aid] = item
    return details_by_id


def _normalize_arc_record_to_precedent_row(
    row: Mapping[str, Any],
    *,
    detail_arc: Mapping[str, Any] | None = None,
    anchor_context: Mapping[str, Any] | None = None,
) -> dict[str, Any]:
    """Normalize ``arc_finder`` / ``get_arc_details`` / ``matrix_export`` rows onto one schema."""
    merged: dict[str, Any] = dict(detail_arc) if detail_arc else {}
    for key, val in row.items():
        if detail_arc and key in merged and not _is_empty_merge_value(merged[key]):
            if _is_empty_merge_value(val):
                continue
        merged[key] = val

    if detail_arc:
        detail_sits = _coerce_dict_list(detail_arc.get("situations"))
        row_sits = _coerce_dict_list(row.get("situations"))
        if detail_sits and len(detail_sits) >= len(row_sits):
            merged["situations"] = list(detail_sits)
        elif row_sits:
            merged["situations"] = list(row_sits)

        for rich_text_key in ("compressed_label", "narrative_summary"):
            detail_text = clean_optional_str(detail_arc.get(rich_text_key))
            row_text = clean_optional_str(row.get(rich_text_key))
            if detail_text is not None and (
                row_text is None or len(detail_text) >= len(row_text)
            ):
                merged[rich_text_key] = detail_text

        detail_issuer_status = _canonicalize_issuer_status(detail_arc.get("issuer_status"))
        row_issuer_status = _canonicalize_issuer_status(row.get("issuer_status"))
        if detail_issuer_status is not None and (
            row_issuer_status is None
            or (
                row_issuer_status == LISTING_ACTIVE_LABEL
                and detail_issuer_status != LISTING_ACTIVE_LABEL
            )
        ):
            merged["issuer_status"] = detail_issuer_status

    canonical_issuer_status = _canonicalize_issuer_status(merged.get("issuer_status"))
    if canonical_issuer_status is not None:
        merged["issuer_status"] = canonical_issuer_status

    for canonical_key in (
        "activity_status",
        "terminal_event_type",
        "terminal_event_date",
        "issuer_subsequent_event",
    ):
        cleaned_val = clean_optional_str(merged.get(canonical_key))
        if cleaned_val is not None:
            merged[canonical_key] = cleaned_val

    if merged.get("arc_id") is None and merged.get("id") is not None:
        merged["arc_id"] = merged["id"]
    if not clean_optional_str(merged.get("company")):
        comp = clean_optional_str(merged.get("company_name"))
        if comp is not None:
            merged["company"] = comp
    if not clean_optional_str(merged.get("ticker")):
        tkr = clean_optional_str(merged.get("company_ticker"))
        if tkr is not None:
            merged["ticker"] = tkr

    cik = resolve_row_cik(merged)
    if cik is not None:
        merged["cik"] = cik

    if not clean_optional_str(merged.get("sic_industry")):
        fallback_ind = clean_optional_str(merged.get("company_industry"))
        if fallback_ind is None:
            tags = _extract_tag_set(
                merged.get("baseline_industry") or merged.get("company_baseline_industry")
            )
            if tags:
                fallback_ind = sorted(tags)[0]
        if fallback_ind is not None:
            merged["sic_industry"] = fallback_ind

    if not clean_optional_str(merged.get("case_label")):
        case_lbl = clean_optional_str(merged.get("compressed_label")) or clean_optional_str(
            merged.get("title")
        )
        if case_lbl is not None:
            merged["case_label"] = case_lbl
    if not clean_optional_str(merged.get("play_label")) and merged.get("mechanism"):
        merged["play_label"] = merged["mechanism"]
    if not clean_optional_str(merged.get("vehicle_label")) and merged.get("execution_vehicle"):
        merged["vehicle_label"] = merged["execution_vehicle"]
    if not clean_optional_str(merged.get("catalyst_label")) and merged.get("catalyst"):
        merged["catalyst_label"] = merged["catalyst"]
    if not clean_optional_str(merged.get("trajectory_shape")) and clean_optional_str(
        merged.get("trajectory")
    ):
        merged["trajectory_shape"] = merged["trajectory"]

    raw_situations = _coerce_dict_list(merged.get("situations"))
    situations = tuple(
        sit
        for _d, _i, sit in sorted(
            (
                (_extract_situation_date(sit) or "", idx, sit)
                for idx, sit in enumerate(raw_situations)
            ),
            key=lambda entry: (entry[0], entry[1]),
        )
    )
    if situations:
        merged["situations"] = list(situations)

    primary_sit: Mapping[str, Any] | None = None
    if situations:
        for sit in reversed(situations):
            if _is_edgar_url(_extract_situation_url(sit)):
                primary_sit = sit
                break
        if primary_sit is None:
            for sit in reversed(situations):
                if _extract_situation_url(sit) is not None:
                    primary_sit = sit
                    break
        if primary_sit is None:
            primary_sit = situations[-1]

    has_explicit_primary_url = clean_optional_str(merged.get("primary_sec_url")) is not None
    used_arc_fallback_url = False
    if not has_explicit_primary_url:
        sit_url = _extract_situation_url(primary_sit) if primary_sit is not None else None
        if sit_url is not None:
            merged["primary_sec_url"] = sit_url
        else:
            fallback_url = (
                clean_optional_str(merged.get("edgar_url"))
                or clean_optional_str(merged.get("sec_url"))
                or clean_optional_str(merged.get("source_url"))
                or clean_optional_str(merged.get("filing_url"))
                or clean_optional_str(merged.get("url"))
                or _extract_first_source_url(merged)
            )
            if fallback_url is not None:
                merged["primary_sec_url"] = fallback_url
                used_arc_fallback_url = True

    if primary_sit is not None and not used_arc_fallback_url:
        if not clean_optional_str(merged.get("primary_filing_form")):
            form_val = _extract_situation_form(primary_sit)
            if form_val is not None:
                merged["primary_filing_form"] = form_val
        if not clean_optional_str(merged.get("primary_filing_date")):
            fdate = _extract_situation_date(primary_sit)
            if fdate is not None:
                merged["primary_filing_date"] = fdate
        if not clean_optional_str(merged.get("primary_accession")):
            acc = clean_optional_str(primary_sit.get("accession_number"))
            if acc is not None:
                merged["primary_accession"] = acc

    if situations:
        if format_operational_mechanics(merged) is None:
            first_action = next(
                (
                    clean_optional_str(s.get("action"))
                    for s in situations
                    if clean_optional_str(s.get("action"))
                ),
                None,
            )
            if first_action is not None:
                merged["operational_mechanics"] = first_action
        if optional_int(merged.get("sec_filing_count")) is None and optional_int(
            merged.get("situation_count")
        ) is None:
            merged["sec_filing_count"] = len(situations)

    if resolve_domain_label(merged) is None:
        inferred = _infer_domain_from_anchor(merged, anchor_context)
        if inferred is not None:
            merged["domain_label"] = inferred

    return merged


def _synthesize_filing_trail_from_arcs(
    precedent_rows: Sequence[Mapping[str, Any]],
) -> tuple[dict[str, Any], ...]:
    """Synthesize chronological ``SEC Filing Trail`` rows from hydrated arc ``situations``."""
    trail: list[dict[str, Any]] = []
    for prow in precedent_rows:
        situations = _coerce_dict_list(prow.get("situations"))
        if not situations:
            continue
        arc_rows: list[tuple[str, int, dict[str, Any]]] = []
        prow_cik = resolve_row_cik(prow)
        is_delisted = _is_row_delisted(prow)
        resolved_clean_ticker = None if is_delisted else format_clean_ticker(prow)
        for idx, sit in enumerate(situations):
            fdate = _extract_situation_date(sit)
            sec_url = _extract_situation_url(sit)
            sit_cik = resolve_row_cik(sit) or extract_cik_from_url(sec_url) or prow_cik
            item = {
                "arc_id": prow.get("arc_id"),
                "ticker": None if is_delisted else prow.get("ticker"),
                "clean_ticker": resolved_clean_ticker,
                "is_defunct": is_delisted,
                "cik": sit_cik,
                "company": clean_optional_str(prow.get("company")),
                "case_label": format_case_label(prow),
                "filing_date": fdate,
                "form_and_section": _format_situation_form_and_section(sit),
                "factual_milestone": clean_optional_str(sit.get("factual_milestone")),
                "stage_label": clean_optional_str(
                    sit.get("stage_label") or sit.get("progress_stage")
                ),
                "direction_label": clean_optional_str(
                    sit.get("direction_label") or sit.get("outcome_direction")
                ),
                "action": clean_optional_str(sit.get("action")),
                "motivation": clean_optional_str(sit.get("motivation")),
                "accession_number": clean_optional_str(sit.get("accession_number")),
                "sec_url": sec_url,
            }
            arc_rows.append((fdate or "", idx, item))
        arc_rows.sort(key=lambda entry: (entry[0], entry[1]))
        trail.extend(item for _, _, item in arc_rows)
    return tuple(trail)


def _count_loaded_domains(precedent_rows: Sequence[Mapping[str, Any]]) -> dict[str, int]:
    """Count canonical ``Domain`` labels across the final deduplicated ``Precedent Matrix`` rows."""
    counts: dict[str, int] = {lbl: 0 for lbl, _aliases, _desc in DOMAIN_CANONICAL_ROWS}
    for row in precedent_rows:
        label = resolve_domain_label(row)
        if label in counts:
            counts[label] += 1
    return counts


def _count_loaded_episode_states(
    precedent_rows: Sequence[Mapping[str, Any]],
    *,
    reference_date: date,
) -> dict[str, int]:
    """Count canonical ``Episode State`` labels across final ``Precedent Matrix`` rows."""
    counts: dict[str, int] = {lbl: 0 for lbl, _aliases, _desc in EPISODE_STATE_CANONICAL_ROWS}
    for row in precedent_rows:
        state = resolve_episode_state(row, reference_date=reference_date)
        if state in counts:
            counts[state] += 1
    return counts


def normalize_workbook_payload(
    raw_payload: Mapping[str, Any],
    *,
    condition_rows: Sequence[Mapping[str, Any]] | Mapping[str, Any] | None = None,
    allow_multi_arc_per_issuer: bool = False,
) -> WorkbookPayload:
    """Validate input JSON contract and enforce the 'Absence is never zero' guardrail."""
    if not isinstance(raw_payload, Mapping):
        raise ValueError("Workbook payload must be a JSON object (dict).")

    nested_export = raw_payload.get("matrix_export")
    matrix_block: Mapping[str, Any] = (
        nested_export if isinstance(nested_export, Mapping) else raw_payload
    )

    raw_anchor = matrix_block.get("anchor_context")
    if raw_anchor is None:
        raw_anchor = raw_payload.get("anchor_context")
    anchor_context: dict[str, Any] | None = (
        dict(raw_anchor) if isinstance(raw_anchor, Mapping) and bool(raw_anchor) else None
    )
    if anchor_context is not None:
        if not clean_optional_str(anchor_context.get("company")):
            comp = clean_optional_str(anchor_context.get("company_name"))
            if comp is not None:
                anchor_context["company"] = comp
        if not clean_optional_str(anchor_context.get("ticker")):
            tkr = clean_optional_str(anchor_context.get("company_ticker"))
            if tkr is not None:
                anchor_context["ticker"] = tkr

    arc_details_map = _extract_arc_details_map(raw_payload, matrix_block)
    raw_source_rows = (
        _coerce_dict_list(matrix_block.get("precedent_rows"))
        or _coerce_dict_list(matrix_block.get("arcs"))
        or _coerce_dict_list(raw_payload.get("arcs"))
        or _coerce_dict_list(raw_payload.get("results"))
        or _coerce_dict_list(raw_payload.get("arc_details"))
        or _coerce_dict_list(raw_payload.get("details"))
    )
    matched_detail_ids: set[str] = set()
    normalized_rows: list[dict[str, Any]] = []
    for row in raw_source_rows:
        row_aid = _normalize_arc_id(
            row.get("arc_id") if row.get("arc_id") is not None else row.get("id")
        )
        detail_arc = arc_details_map.get(row_aid) if row_aid is not None else None
        if row_aid is not None and detail_arc is not None:
            matched_detail_ids.add(row_aid)
        normalized_rows.append(
            _normalize_arc_record_to_precedent_row(
                row,
                detail_arc=detail_arc,
                anchor_context=anchor_context,
            )
        )
    for detail_aid, detail_arc in arc_details_map.items():
        if detail_aid not in matched_detail_ids:
            normalized_rows.append(
                _normalize_arc_record_to_precedent_row(
                    detail_arc,
                    detail_arc=None,
                    anchor_context=anchor_context,
                )
            )
    raw_precedent_rows = tuple(normalized_rows)
    wire_rows = _coerce_dict_list(matrix_block.get("wire_rows")) or _coerce_dict_list(
        raw_payload.get("wire_rows")
    )

    raw_header = matrix_block.get("cohort_header")
    fallback_summary = raw_payload.get("cohort_summary")
    fallback_base_rates = raw_payload.get("cohort_base_rates")
    if isinstance(raw_header, Mapping):
        cohort_header: dict[str, Any] = dict(raw_header)
    elif isinstance(fallback_summary, Mapping):
        cohort_header = dict(fallback_summary)
    elif isinstance(fallback_base_rates, Mapping):
        cohort_header = dict(fallback_base_rates)
    else:
        cohort_header = {}

    effective_allow_multi = allow_multi_arc_per_issuer or _is_curated_payload(raw_payload)
    precedent_rows, dropped_arc_ids = _dedup_precedent_rows(
        raw_precedent_rows,
        anchor_context,
        allow_multi_arc_per_issuer=effective_allow_multi,
    )
    dropped_count = len(raw_precedent_rows) - len(precedent_rows)

    if not precedent_rows and not wire_rows:
        raise ValueError(
            "Refusing to build an empty Precedent Workbook: both precedent_rows and "
            "wire_rows are empty (absence is never zero)."
        )

    if precedent_rows:
        if not clean_optional_str(cohort_header.get("title")):
            query_title = clean_optional_str(raw_payload.get("query"))
            anchor_name = clean_optional_str((anchor_context or {}).get("company"))
            if anchor_name:
                cohort_header["title"] = f"{anchor_name} — Curated Structural Precedent Comps"
            elif query_title:
                cohort_header["title"] = f"Structural Precedent Comps — {query_title[:90]}"
        if optional_int(cohort_header.get("total_matching_arcs")) is None:
            fallback_total = optional_int(cohort_header.get("total_arcs"))
            cohort_header["total_matching_arcs"] = (
                fallback_total if fallback_total is not None else len(precedent_rows)
            )

    raw_trail_rows = _coerce_dict_list(
        matrix_block.get("filing_trail_rows")
    ) or _coerce_dict_list(raw_payload.get("filing_trail_rows"))
    if not raw_trail_rows and precedent_rows:
        raw_trail_rows = _synthesize_filing_trail_from_arcs(precedent_rows)

    kept_arc_ids = {
        norm_id
        for row in precedent_rows
        if (norm_id := _normalize_arc_id(row.get("arc_id"))) is not None
    }
    excluded_trail_arc_ids = frozenset(dropped_arc_ids) - kept_arc_ids
    if excluded_trail_arc_ids:
        filing_trail_rows = tuple(
            row
            for row in raw_trail_rows
            if (norm_id := _normalize_arc_id(row.get("arc_id"))) is None
            or norm_id not in excluded_trail_arc_ids
        )
    else:
        filing_trail_rows = raw_trail_rows

    resolved_conditions = _extract_condition_rows(raw_payload, matrix_block, condition_rows)
    domain_counts = _extract_domain_counts(raw_payload, cohort_header)
    episode_state_counts = _extract_episode_state_counts(raw_payload, cohort_header)
    arc_cik_map, arc_filing_counts, delisted_arc_ids, delisted_ciks = _build_arc_lookups(
        raw_payload, precedent_rows, filing_trail_rows, wire_rows
    )
    reference_date = _resolve_reference_date(
        cohort_header, precedent_rows, filing_trail_rows, wire_rows
    )

    raw_precedent_count = len(raw_precedent_rows)
    total_matching = optional_int(cohort_header.get("total_matching_arcs"))
    is_loaded_only_pool = total_matching is None or total_matching <= raw_precedent_count

    if episode_state_counts and is_loaded_only_pool:
        state_sum = sum(
            lookup_case_insensitive_count(
                episode_state_counts,
                (state_label, *aliases),
                has_cohort_pool=True,
            )
            or 0
            for state_label, aliases, _desc in EPISODE_STATE_CANONICAL_ROWS
        )
        if state_sum <= raw_precedent_count and (
            len(precedent_rows) < raw_precedent_count
            or any(
                (
                    lookup_case_insensitive_count(
                        episode_state_counts,
                        (state_label, *aliases),
                        has_cohort_pool=True,
                    )
                    or 0
                )
                != loaded_cnt
                for (state_label, aliases, _desc), loaded_cnt in zip(
                    EPISODE_STATE_CANONICAL_ROWS,
                    (
                        _count_loaded_episode_states(
                            precedent_rows, reference_date=reference_date
                        )[lbl]
                        for lbl, _, _ in EPISODE_STATE_CANONICAL_ROWS
                    ),
                    strict=True,
                )
            )
        ):
            episode_state_counts = _count_loaded_episode_states(
                precedent_rows, reference_date=reference_date
            )

    if domain_counts and is_loaded_only_pool:
        loaded_domains = _count_loaded_domains(precedent_rows)
        domain_sum = sum(
            lookup_case_insensitive_count(
                domain_counts,
                (domain_label, *aliases),
                has_cohort_pool=True,
            )
            or 0
            for domain_label, aliases, _desc in DOMAIN_CANONICAL_ROWS
        )
        if domain_sum <= raw_precedent_count and (
            len(precedent_rows) < raw_precedent_count
            or any(
                (
                    lookup_case_insensitive_count(
                        domain_counts,
                        (domain_label, *aliases),
                        has_cohort_pool=True,
                    )
                    or 0
                )
                != loaded_domains[domain_label]
                for domain_label, aliases, _desc in DOMAIN_CANONICAL_ROWS
            )
        ):
            domain_counts = loaded_domains

    return WorkbookPayload(
        cohort_header=cohort_header,
        anchor_context=anchor_context,
        precedent_rows=precedent_rows,
        filing_trail_rows=filing_trail_rows,
        condition_rows=resolved_conditions,
        wire_rows=wire_rows,
        domain_counts=domain_counts,
        episode_state_counts=episode_state_counts,
        arc_cik_map=arc_cik_map,
        arc_filing_counts=arc_filing_counts,
        delisted_arc_ids=delisted_arc_ids,
        delisted_ciks=delisted_ciks,
        reference_date=reference_date,
        raw_precedent_count=raw_precedent_count,
        dropped_count=dropped_count,
        dropped_arc_ids=dropped_arc_ids,
    )


# ── Institutional Worksheet Theme & Declarative Column Strategies ────────────


class InstitutionalTheme:
    """Centralized openpyxl style factory enforcing the Wall Street styling contract."""

    def __init__(self) -> None:
        thin_subtle = Side(style="thin", color=COLOR_BORDER_SUBTLE)
        summary_top = Side(style="thin", color=COLOR_BORDER_SUMMARY)
        summary_bottom = Side(style="double", color=COLOR_BORDER_SUMMARY)
        header_side = Side(style="thin", color=COLOR_NAVY_HEADER_BG)

        self.cell_border = Border(
            left=thin_subtle,
            right=thin_subtle,
            top=thin_subtle,
            bottom=thin_subtle,
        )
        self.summary_border = Border(
            left=thin_subtle,
            right=thin_subtle,
            top=summary_top,
            bottom=summary_bottom,
        )
        self.header_border = Border(
            left=header_side,
            right=header_side,
            top=header_side,
            bottom=header_side,
        )

        self.title_font = Font(name=FONT_FAMILY, size=15, bold=True, color=COLOR_TITLE)
        self.subtitle_font = Font(name=FONT_FAMILY, size=10, italic=True, color=COLOR_SUBTITLE)
        self.header_font = Font(name=FONT_FAMILY, size=10, bold=True, color=COLOR_HEADER_TEXT)
        self.banner_font = Font(name=FONT_FAMILY, size=10, bold=True, color=COLOR_NAVY_HEADER_BG)

        self.header_fill = PatternFill(
            fill_type="solid",
            start_color=COLOR_NAVY_HEADER_BG,
            end_color=COLOR_NAVY_HEADER_BG,
        )
        self.banner_fill = PatternFill(
            fill_type="solid",
            start_color=COLOR_SUBSECTION_BG,
            end_color=COLOR_SUBSECTION_BG,
        )
        self._zebra_fills: dict[bool, PatternFill] = {
            False: PatternFill(
                fill_type="solid",
                start_color=COLOR_WHITE_BG,
                end_color=COLOR_WHITE_BG,
            ),
            True: PatternFill(
                fill_type="solid",
                start_color=COLOR_ZEBRA_BG,
                end_color=COLOR_ZEBRA_BG,
            ),
        }
        self._font_cache: dict[tuple[int, str, bool, bool], Font] = {}
        self._fill_cache: dict[str, PatternFill] = {}
        self._align_cache: dict[tuple[str, str, bool], Alignment] = {}

    def font(
        self,
        *,
        size: int = 10,
        color: str = COLOR_TITLE,
        bold: bool = False,
        underline: bool = False,
    ) -> Font:
        key = (size, color, bold, underline)
        underline_styles: dict[bool, str | None] = {False: None, True: "single"}
        return self._font_cache.setdefault(
            key,
            Font(
                name=FONT_FAMILY,
                size=size,
                bold=bold,
                color=color,
                underline=underline_styles[underline],
            ),
        )

    def solid_fill(self, hex_color: str) -> PatternFill:
        return self._fill_cache.setdefault(
            hex_color,
            PatternFill(fill_type="solid", start_color=hex_color, end_color=hex_color),
        )

    def row_fill(self, is_zebra: bool) -> PatternFill:
        return self._zebra_fills[is_zebra]

    def alignment(
        self,
        horizontal: str = "left",
        *,
        vertical: str = "center",
        wrap_text: bool = True,
    ) -> Alignment:
        key = (horizontal, vertical, wrap_text)
        return self._align_cache.setdefault(
            key,
            Alignment(horizontal=horizontal, vertical=vertical, wrap_text=wrap_text),
        )


@dataclass(frozen=True)
class RenderedCell:
    """Value and presentation metadata produced by a column strategy."""

    value: Any
    role: CellRole = CellRole.BODY_TEXT
    number_format: str | None = None
    badge: BadgePalette | None = None
    bold: bool = False
    underline: bool = False
    display_hint: str | None = None


class ColumnStrategy(ABC):
    """Polymorphic table column renderer eliminating per-column branching."""

    def __init__(
        self,
        header: str,
        *,
        min_width: int = 11,
        max_width: int = 36,
        horizontal: str = "left",
        wrap_text: bool = True,
    ) -> None:
        self.header = header
        self.min_width = min_width
        self.max_width = max_width
        self.horizontal = horizontal
        self.wrap_text = wrap_text

    @abstractmethod
    def evaluate(self, row: Mapping[str, Any], excel_row: int) -> RenderedCell:
        """Produce value and styling metadata for a single worksheet cell."""


class TextColumn(ColumnStrategy):
    """Plain-text, code-formatted (``@``), or humanized categorical column."""

    def __init__(
        self,
        header: str,
        extractor: Callable[[Mapping[str, Any]], str | None],
        *,
        min_width: int = 11,
        max_width: int = 38,
        horizontal: str = "left",
        wrap_text: bool = True,
        bold: bool = False,
        number_format: str | None = None,
    ) -> None:
        super().__init__(
            header,
            min_width=min_width,
            max_width=max_width,
            horizontal=horizontal,
            wrap_text=wrap_text,
        )
        self._extractor = extractor
        self._bold = bold
        self._number_format = number_format

    def evaluate(self, row: Mapping[str, Any], excel_row: int) -> RenderedCell:
        val = self._extractor(row)
        return RenderedCell(
            value=val,
            role=CellRole.BODY_TEXT,
            number_format=self._number_format,
            bold=self._bold,
        )


class TickerColumn(ColumnStrategy):
    """Terminal-safe Ticker column: bold clean symbol or blank ``None`` (never ``DELISTED``)."""

    def __init__(
        self,
        header: str = "Ticker",
        *,
        delisted_arc_ids: frozenset[Any] | None = None,
        delisted_ciks: frozenset[str] | None = None,
        arc_cik_map: Mapping[Any, str] | None = None,
        min_width: int = 10,
        max_width: int = 12,
    ) -> None:
        super().__init__(
            header,
            min_width=min_width,
            max_width=max_width,
            horizontal="center",
            wrap_text=False,
        )
        self._delisted_arc_ids = delisted_arc_ids
        self._delisted_ciks = delisted_ciks
        self._arc_cik_map = arc_cik_map

    def evaluate(self, row: Mapping[str, Any], excel_row: int) -> RenderedCell:
        val = format_clean_ticker(
            row,
            delisted_arc_ids=self._delisted_arc_ids,
            delisted_ciks=self._delisted_ciks,
            arc_cik_map=self._arc_cik_map,
        )
        return RenderedCell(
            value=val,
            role=CellRole.BODY_TEXT,
            number_format=FMT_TEXT,
            bold=val is not None,
        )


class DateColumn(ColumnStrategy):
    """Native Excel date column (``YYYY-MM-DD``) ready for ``=BDH`` / ``=FDS`` references."""

    def __init__(
        self,
        header: str,
        extractor: Callable[[Mapping[str, Any]], date | None],
        *,
        min_width: int = 14,
        max_width: int = 16,
    ) -> None:
        super().__init__(
            header,
            min_width=min_width,
            max_width=max_width,
            horizontal="center",
            wrap_text=False,
        )
        self._extractor = extractor
        self._number_format = FMT_ISO_DATE

    def evaluate(self, row: Mapping[str, Any], excel_row: int) -> RenderedCell:
        val = self._extractor(row)
        return RenderedCell(
            value=val,
            role=CellRole.BODY_TEXT,
            number_format=FMT_ISO_DATE,
            display_hint="2026-12-31",
        )


class BadgeColumn(ColumnStrategy):
    """Semantic status pill column backed by a palette lookup table."""

    def __init__(
        self,
        header: str,
        extractor: Callable[[Mapping[str, Any]], str | None],
        badges: Mapping[str, BadgePalette],
        *,
        min_width: int = 15,
        max_width: int = 24,
        horizontal: str = "center",
    ) -> None:
        super().__init__(
            header,
            min_width=min_width,
            max_width=max_width,
            horizontal=horizontal,
            wrap_text=True,
        )
        self._extractor = extractor
        self._badges = {k.lower(): v for k, v in badges.items()}

    def evaluate(self, row: Mapping[str, Any], excel_row: int) -> RenderedCell:
        label = self._extractor(row)
        badge = self._badges.get((label or "").lower())
        return RenderedCell(value=label, role=CellRole.BODY_TEXT, badge=badge)


class NumericInputColumn(ColumnStrategy):
    """Hardcoded numeric input column styled in Wall Street Blue (#0000FF)."""

    def __init__(
        self,
        header: str,
        extractor: Callable[[Mapping[str, Any]], int | float | None],
        number_format: str,
        *,
        min_width: int = 13,
        max_width: int = 18,
        display_hint: str = "123,456.0M",
    ) -> None:
        super().__init__(
            header,
            min_width=min_width,
            max_width=max_width,
            horizontal="right",
            wrap_text=False,
        )
        self._extractor = extractor
        self._number_format = number_format
        self._display_hint = display_hint

    def evaluate(self, row: Mapping[str, Any], excel_row: int) -> RenderedCell:
        val = self._extractor(row)
        return RenderedCell(
            value=val,
            role=CellRole.INPUT_BLUE,
            number_format=self._number_format,
            display_hint=self._display_hint,
        )


class FormulaColumn(ColumnStrategy):
    """Live Excel formula column styled in Black (same-sheet) or Green (cross-sheet)."""

    def __init__(
        self,
        header: str,
        formula_fn: Callable[[Mapping[str, Any], int], str | None],
        *,
        role: CellRole,
        number_format: str,
        min_width: int = 15,
        max_width: int = 22,
    ) -> None:
        super().__init__(
            header,
            min_width=min_width,
            max_width=max_width,
            horizontal="right",
            wrap_text=False,
        )
        self._formula_fn = formula_fn
        self._role = role
        self._number_format = number_format

    def evaluate(self, row: Mapping[str, Any], excel_row: int) -> RenderedCell:
        formula = self._formula_fn(row, excel_row)
        return RenderedCell(
            value=formula,
            role=self._role,
            number_format=self._number_format,
            display_hint="+1,250 bps",
        )


class HyperlinkColumn(ColumnStrategy):
    """Clickable ``=HYPERLINK(url, label)`` column styled in underlined #0B5394."""

    _BUILDERS: dict[bool, Callable[[str | None, str | None], RenderedCell]] = {
        True: lambda formula, display: RenderedCell(
            value=formula,
            role=CellRole.HYPERLINK,
            underline=True,
            display_hint=display or "SEC Filing",
        ),
        False: lambda _formula, display: RenderedCell(
            value=display,
            role=CellRole.BODY_TEXT,
            underline=False,
            display_hint=display,
        ),
    }

    def __init__(
        self,
        header: str,
        url_extractor: Callable[[Mapping[str, Any]], str | None],
        label_extractor: Callable[[Mapping[str, Any]], str | None],
        *,
        fallback_label: str = "SEC Filing",
        min_width: int = 18,
        max_width: int = 28,
    ) -> None:
        super().__init__(
            header,
            min_width=min_width,
            max_width=max_width,
            horizontal="center",
            wrap_text=False,
        )
        self._url_extractor = url_extractor
        self._label_extractor = label_extractor
        self._fallback_label = fallback_label

    def evaluate(self, row: Mapping[str, Any], excel_row: int) -> RenderedCell:
        url = self._url_extractor(row)
        label = self._label_extractor(row)
        formula = build_hyperlink_formula(url, label, fallback_label=self._fallback_label)
        builder = self._BUILDERS[formula is not None]
        return builder(formula, label)


# ── Worksheet Layout Primitives ──────────────────────────────────────────────


def configure_institutional_sheet(ws: Worksheet, *, freeze_cell: str | None = None) -> None:
    """Enforce hidden gridlines, landscape print fit, and freeze panes."""
    ws.views.sheetView[0].showGridLines = False
    ws.sheet_view.showGridLines = False
    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
    ws.page_setup.paperSize = ws.PAPERSIZE_LETTER
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.freeze_panes = freeze_cell


def estimate_wrapped_line_count(
    text: str | None,
    col_width: float,
    *,
    bold: bool = False,
) -> int:
    """Conservatively count Excel wrapped lines using word-boundary wrapping."""
    if not text:
        return 1
    scale = 0.80 if bold else 0.86
    effective_width = max(10, int((col_width - 2.5) * scale))
    total_lines = 0
    for paragraph in str(text).splitlines():
        stripped = paragraph.strip()
        if not stripped:
            total_lines += 1
            continue
        wrapped = textwrap.wrap(
            stripped,
            width=effective_width,
            break_long_words=True,
            break_on_hyphens=True,
        )
        total_lines += max(1, len(wrapped))
    return max(1, total_lines)


def estimate_wrapped_row_height(
    line_count: int,
    *,
    font_size: int = 10,
    min_height: float = 22.0,
    max_height: float = 390.0,
) -> float:
    """Convert wrapped line count into Excel row height (pt) under Excel's 409 pt cap."""
    line_pt = 14.0 if font_size <= 9 else 15.5
    return max(min_height, min(max_height, line_count * line_pt + 10.0))


def _settled_column_width(ws: Worksheet, col_idx: int, *, fallback: float = 16.0) -> float:
    raw = ws.column_dimensions[get_column_letter(col_idx)].width
    return float(raw) if raw is not None and raw > 0 else fallback


def update_banner_subtitle_height(ws: Worksheet, subtitle: str, span_cols: int) -> None:
    """Size Row 2 merged subtitle height from settled widths across ``span_cols``."""
    total_width = sum(
        _settled_column_width(ws, col_idx, fallback=16.0)
        for col_idx in range(1, max(1, span_cols) + 1)
    )
    lines = estimate_wrapped_line_count(subtitle, total_width, bold=False)
    ws.row_dimensions[2].height = estimate_wrapped_row_height(
        lines,
        font_size=10,
        min_height=19.0,
        max_height=120.0,
    )


def update_header_row_height(
    ws: Worksheet,
    row: int,
    headers: Sequence[str],
    widths: Sequence[float] | None = None,
) -> None:
    """Dynamically size a Navy header row when any column header wraps."""
    resolved_widths = (
        list(widths)
        if widths is not None
        else [_settled_column_width(ws, idx, fallback=16.0) for idx in range(1, len(headers) + 1)]
    )
    max_lines = max(
        (
            estimate_wrapped_line_count(header, col_w, bold=True)
            for header, col_w in zip(headers, resolved_widths, strict=True)
        ),
        default=1,
    )
    ws.row_dimensions[row].height = estimate_wrapped_row_height(
        max_lines,
        font_size=10,
        min_height=26.0,
        max_height=72.0,
    )


def size_wrapped_rows(
    ws: Worksheet,
    row_text_specs: Sequence[tuple[int, Sequence[tuple[int, str | None, bool]]]],
    *,
    font_size: int = 10,
    min_height: float = 22.0,
) -> None:
    """Size manually rendered card/summary rows from settled worksheet column widths."""
    for row_idx, cell_specs in row_text_specs:
        max_lines = 1
        for col_idx, text, is_bold in cell_specs:
            if not text:
                continue
            col_w = _settled_column_width(ws, col_idx, fallback=16.0)
            max_lines = max(max_lines, estimate_wrapped_line_count(text, col_w, bold=is_bold))
        ws.row_dimensions[row_idx].height = estimate_wrapped_row_height(
            max_lines,
            font_size=font_size,
            min_height=min_height,
        )


def write_sheet_banner(
    ws: Worksheet,
    theme: InstitutionalTheme,
    *,
    title: str,
    subtitle: str,
    span_cols: int,
) -> None:
    """Render Row 1 institutional title and Row 2 italic subtitle."""
    end_col = get_column_letter(max(1, span_cols))
    ws.merge_cells(f"A1:{end_col}1")
    ws.merge_cells(f"A2:{end_col}2")

    title_cell = ws.cell(row=1, column=1, value=title)
    title_cell.font = theme.title_font
    title_cell.alignment = theme.alignment("left", vertical="center", wrap_text=False)
    ws.row_dimensions[1].height = 26

    sub_cell = ws.cell(row=2, column=1, value=subtitle)
    sub_cell.font = theme.subtitle_font
    sub_cell.alignment = theme.alignment("left", vertical="center", wrap_text=True)
    update_banner_subtitle_height(ws, subtitle, span_cols)
    ws.row_dimensions[3].height = 8


def write_subsection_banner(
    ws: Worksheet,
    theme: InstitutionalTheme,
    *,
    row: int,
    text: str,
    span_cols: int,
) -> None:
    """Render a subtle #F2F4F8 institutional sub-section banner across ``span_cols``."""
    end_col = get_column_letter(max(1, span_cols))
    ws.merge_cells(f"A{row}:{end_col}{row}")
    for col_idx in range(1, span_cols + 1):
        cell = ws.cell(row=row, column=col_idx)
        cell.fill = theme.banner_fill
        cell.border = theme.cell_border
    anchor = ws.cell(row=row, column=1, value=text)
    anchor.font = theme.banner_font
    anchor.alignment = theme.alignment("left", vertical="center", wrap_text=False)
    ws.row_dimensions[row].height = 22


def write_navy_headers(
    ws: Worksheet,
    theme: InstitutionalTheme,
    *,
    row: int,
    headers: Sequence[tuple[str, str]],
) -> None:
    """Render #1F3864 Navy table column headers."""
    for col_idx, (header_text, horizontal) in enumerate(headers, start=1):
        cell = ws.cell(row=row, column=col_idx, value=header_text)
        cell.font = theme.header_font
        cell.fill = theme.header_fill
        cell.border = theme.header_border
        cell.alignment = theme.alignment(horizontal, vertical="center", wrap_text=True)
    ws.row_dimensions[row].height = 26


def apply_rendered_cell(
    ws: Worksheet,
    theme: InstitutionalTheme,
    *,
    row: int,
    col: int,
    rendered: RenderedCell,
    font_size: int = 10,
    horizontal: str = "left",
    wrap_text: bool = True,
    is_zebra: bool = False,
    is_summary: bool = False,
) -> None:
    """Write ``rendered.value`` (keeping ``None`` as ``None``) with full formatting."""
    cell = ws.cell(row=row, column=col, value=rendered.value)
    badge = rendered.badge
    font_color = badge.font_hex if badge is not None else rendered.role.value
    bold = badge.bold if badge is not None else rendered.bold
    fill = theme.solid_fill(badge.fill_hex) if badge is not None else theme.row_fill(is_zebra)

    cell.font = theme.font(
        size=font_size,
        color=font_color,
        bold=bold,
        underline=rendered.underline,
    )
    cell.fill = fill
    cell.border = theme.summary_border if is_summary else theme.cell_border
    cell.alignment = theme.alignment(
        horizontal,
        vertical="top" if wrap_text else "center",
        wrap_text=wrap_text,
    )
    if rendered.number_format is not None:
        cell.number_format = rendered.number_format


def render_strategy_table(
    ws: Worksheet,
    theme: InstitutionalTheme,
    *,
    header_row: int,
    columns: Sequence[ColumnStrategy],
    rows: Sequence[Mapping[str, Any]],
    font_size: int = 10,
    enable_autofilter: bool = True,
) -> int:
    """Render a full table using two-pass declarative ``ColumnStrategy`` layout.

    Pass 1 evaluates all cells and settles final column widths across headers and rows.
    Pass 2 applies final column widths, writes cells, and computes accurate word-wrapped
    row heights using the settled widths so multi-sentence prose is never clipped.
    """
    width_tracker = [
        float(max(col.min_width, min(col.max_width, len(col.header) + 4))) for col in columns
    ]

    effective_rows: Sequence[Mapping[str, Any]] = rows or ({},)
    has_real_rows = bool(rows)
    start_data_row = header_row + 1

    # Pass 1: Evaluate cells and settle final column widths
    evaluated_rows: list[tuple[int, bool, list[RenderedCell]]] = []
    for offset, record in enumerate(effective_rows):
        excel_row = start_data_row + offset
        is_zebra = (offset % 2) == 1
        row_cells: list[RenderedCell] = []
        for col_zero, col_spec in enumerate(columns):
            rendered = (
                col_spec.evaluate(record, excel_row)
                if has_real_rows
                else _blank_placeholder_cell(col_spec)
            )
            row_cells.append(rendered)
            sample = _display_sample_text(rendered)
            desired_width = min(col_spec.max_width, max(col_spec.min_width, len(sample) + 3))
            width_tracker[col_zero] = max(width_tracker[col_zero], float(desired_width))
        evaluated_rows.append((excel_row, is_zebra, row_cells))

    # Pass 2: Apply final column widths, write headers & cells, size row heights accurately
    for col_zero, width in enumerate(width_tracker):
        ws.column_dimensions[get_column_letter(col_zero + 1)].width = width

    write_navy_headers(
        ws,
        theme,
        row=header_row,
        headers=[(col.header, col.horizontal) for col in columns],
    )
    update_header_row_height(
        ws,
        header_row,
        [col.header for col in columns],
        widths=width_tracker,
    )

    for excel_row, is_zebra, row_cells in evaluated_rows:
        max_wrapped_lines = 1
        for col_zero, (col_spec, rendered) in enumerate(zip(columns, row_cells, strict=True)):
            apply_rendered_cell(
                ws,
                theme,
                row=excel_row,
                col=col_zero + 1,
                rendered=rendered,
                font_size=font_size,
                horizontal=col_spec.horizontal,
                wrap_text=col_spec.wrap_text,
                is_zebra=is_zebra,
            )
            sample = _display_sample_text(rendered)
            if col_spec.wrap_text and sample:
                is_bold = rendered.badge.bold if rendered.badge is not None else rendered.bold
                est_lines = estimate_wrapped_line_count(
                    sample,
                    width_tracker[col_zero],
                    bold=is_bold,
                )
                max_wrapped_lines = max(max_wrapped_lines, est_lines)

        ws.row_dimensions[excel_row].height = estimate_wrapped_row_height(
            max_wrapped_lines,
            font_size=font_size,
        )

    last_row = start_data_row + len(effective_rows) - 1
    if enable_autofilter:
        end_letter = get_column_letter(len(columns))
        ws.auto_filter.ref = f"A{header_row}:{end_letter}{last_row}"

    return last_row


def _blank_placeholder_cell(col_spec: ColumnStrategy) -> RenderedCell:
    """Blank ('Absence is never zero') cell preserving column number mask."""
    number_format = getattr(col_spec, "_number_format", None)
    return RenderedCell(value=None, role=CellRole.BODY_TEXT, number_format=number_format)


def _display_sample_text(rendered: RenderedCell) -> str:
    if rendered.display_hint is not None:
        return rendered.display_hint
    if rendered.value is None or isinstance(rendered.value, ArrayFormula):
        return ""
    raw = str(rendered.value)
    return "" if raw.startswith("=") else raw


def _build_mean_trajectory_formula(
    _cell_ref: str,
    matrix_col: str,
    last_matrix_row: int,
    basis_token: str,
) -> str:
    """Build an unpooled cross-sheet ``AVERAGEIFS`` formula for a fiscal basis."""
    basis_col = MATRIX_COLS["period_basis"]
    return (
        f"=IFERROR(AVERAGEIFS('Precedent Matrix'!{matrix_col}$5:{matrix_col}${last_matrix_row}, "
        f'\'Precedent Matrix\'!${basis_col}$5:${basis_col}${last_matrix_row}, "{basis_token}"), "")'
    )


def _build_median_trajectory_formula(
    cell_ref: str,
    matrix_col: str,
    last_matrix_row: int,
    basis_token: str,
) -> ArrayFormula:
    """Build an Excel CSE-safe ``ArrayFormula`` for conditional unpooled ``MEDIAN``.

    Emits OOXML ``t="array"`` with ``ref=cell_ref`` so Excel evaluates the nested
    ``IF(basis, IF(ISNUMBER(metric), metric))`` array cleanly without implicit
    intersection ``#VALUE!`` errors, ignores blank/missing cells (preventing blank
    coercion to ``0``), and preserves genuine measured zeros.
    """
    basis_col = MATRIX_COLS["period_basis"]
    basis_range = f"'Precedent Matrix'!${basis_col}$5:${basis_col}${last_matrix_row}"
    metric_range = f"'Precedent Matrix'!{matrix_col}$5:{matrix_col}${last_matrix_row}"
    formula_text = (
        f'=IFERROR(MEDIAN(IF({basis_range}="{basis_token}", '
        f'IF(ISNUMBER({metric_range}), {metric_range}))), "")'
    )
    return ArrayFormula(ref=cell_ref, text=formula_text)


# ── Polymorphic Sheet Hierarchy ──────────────────────────────────────────────


class WorkbookSheet(ABC):
    """Abstract base worksheet renderer in the Precedent Workbook."""

    sheet_title: str

    @abstractmethod
    def render(
        self,
        wb: Workbook,
        payload: WorkbookPayload,
        theme: InstitutionalTheme,
        *,
        include_financials: bool = False,
    ) -> Worksheet:
        """Create and populate this worksheet on ``wb``."""


class ContextSheetStrategy(WorkbookSheet, ABC):
    """Polymorphic Strategy for the 4th mode-dependent context worksheet."""

    mode: str
    sheet_position: int

    @abstractmethod
    def matches(self, payload: WorkbookPayload) -> bool:
        """Return ``True`` when this context strategy governs ``payload``."""


# ── Universal Spine Sheet 1: Cohort Summary ─────────────────────────────────


def _extract_concluded_cases(header: Mapping[str, Any]) -> int | None:
    """Read concluded outcome count with backward compatibility for legacy terminal_arcs."""
    concluded = optional_int(header.get("concluded_outcomes"))
    if concluded is not None:
        return concluded
    return optional_int(header.get("terminal_arcs"))


class CohortSummarySheet(WorkbookSheet):
    """100%-populated structural cohort summary (+ optional opt-in KB XBRL block)."""

    sheet_title = "Cohort Summary"

    _STRUCTURAL_COLUMN_WIDTHS: tuple[int, ...] = (42, 16, 18, 58)
    _FINANCIAL_EXTRA_WIDTHS: tuple[int, ...] = (18, 18, 19, 18, 18, 19)

    _TRAJECTORY_METRICS: tuple[tuple[str, str, str], ...] = (
        ("Pre Rev ($M)", MATRIX_COLS["pre_rev"], FMT_CURRENCY_M),
        ("Post Rev ($M)", MATRIX_COLS["post_rev"], FMT_CURRENCY_M),
        ("Pre Op Margin", MATRIX_COLS["pre_op_margin"], FMT_PERCENT),
        ("Post Op Margin", MATRIX_COLS["post_op_margin"], FMT_PERCENT),
        ("Op Margin Delta", MATRIX_COLS["op_margin_delta"], FMT_BPS_DELTA),
        ("Pre FCF Margin", MATRIX_COLS["pre_fcf_margin"], FMT_PERCENT),
        ("Post FCF Margin", MATRIX_COLS["post_fcf_margin"], FMT_PERCENT),
        ("FCF Margin Delta", MATRIX_COLS["fcf_margin_delta"], FMT_BPS_DELTA),
    )

    _TRAJECTORY_ROWS: tuple[
        tuple[str, str, Callable[[str, str, int, str], Any]],
        ...,
    ] = (
        ("Annual Basis (FY) — Mean", "FY", _build_mean_trajectory_formula),
        ("Annual Basis (FY) — Median", "FY", _build_median_trajectory_formula),
        ("Standalone Quarterly Basis (Q) — Mean", "Standalone Q", _build_mean_trajectory_formula),
        (
            "Standalone Quarterly Basis (Q) — Median",
            "Standalone Q",
            _build_median_trajectory_formula,
        ),
    )

    def render(
        self,
        wb: Workbook,
        payload: WorkbookPayload,
        theme: InstitutionalTheme,
        *,
        include_financials: bool = False,
    ) -> Worksheet:
        ws = wb.create_sheet(title=self.sheet_title)
        configure_institutional_sheet(ws, freeze_cell=None)

        header = payload.cohort_header
        title = (
            humanize_label(header.get("title"))
            or "Historical SEC Precedent Cohort — Structural Summary"
        )
        default_subtitle = (
            "Full matching SEC precedent cohort paired with live Loaded Matrix formulas "
            "(Episode State, Listing Status, Domain Mix, Inflections & 8-K Milestones, "
            "and opt-in unpooled FY vs. Q KB XBRL context)"
            if include_financials
            else "Full matching SEC precedent cohort paired with live Loaded Matrix formulas "
            "(Episode State, Listing Status, Domain Mix, and Documented Inflections & 8-K Milestones)"
        )
        subtitle = _sanitize_cohort_subtitle(header.get("subtitle"), default_subtitle)

        span_cols = 10 if include_financials else 4
        self._apply_column_widths(ws, include_financials=include_financials)
        write_sheet_banner(ws, theme, title=title, subtitle=subtitle, span_cols=span_cols)

        next_row = self._render_pool_denominator_block(ws, payload, theme, start_row=4)
        matrix_total_row, next_row = self._render_episode_state_block(
            ws, payload, theme, start_row=next_row
        )
        next_row = self._render_listing_status_block(ws, payload, theme, start_row=next_row)
        next_row = self._render_domain_mix_block(ws, payload, theme, start_row=next_row)
        next_row = self._render_inflections_and_8k_block(
            ws,
            payload,
            theme,
            start_row=next_row,
            matrix_total_row=matrix_total_row,
        )

        if include_financials:
            ws.row_dimensions[next_row - 1].height = 10
            self._render_unpooled_trajectory_block(ws, payload, theme, start_row=next_row)

        return ws

    @staticmethod
    def _resolve_episode_state_pool(
        payload: WorkbookPayload,
    ) -> tuple[dict[str, int], bool]:
        total_matching = optional_int(payload.cohort_header.get("total_matching_arcs"))
        loaded_count = len(payload.precedent_rows)
        raw_loaded_count = max(loaded_count, payload.raw_precedent_count or loaded_count)
        deduped_state_counts: dict[str, int] = (
            {
                state_label: lookup_case_insensitive_count(
                    payload.episode_state_counts,
                    (state_label, *aliases),
                    has_cohort_pool=True,
                )
                or 0
                for state_label, aliases, _desc in EPISODE_STATE_CANONICAL_ROWS
            }
            if payload.episode_state_counts
            else {}
        )
        state_counts_total = sum(deduped_state_counts.values())
        loaded_state_counts = _count_loaded_episode_states(
            payload.precedent_rows, reference_date=payload.reference_date
        )
        subset_consistent = bool(deduped_state_counts) and all(
            deduped_state_counts[lbl] >= loaded_state_counts.get(lbl, 0)
            for lbl, _aliases, _desc in EPISODE_STATE_CANONICAL_ROWS
        )
        has_state_pool = (
            bool(payload.episode_state_counts)
            and state_counts_total > 0
            and subset_consistent
            and (
                total_matching is None
                or total_matching <= raw_loaded_count
                or state_counts_total > raw_loaded_count
            )
        )
        return deduped_state_counts, has_state_pool

    def _render_pool_denominator_block(
        self,
        ws: Worksheet,
        payload: WorkbookPayload,
        theme: InstitutionalTheme,
        *,
        start_row: int,
    ) -> int:
        last = payload.matrix_last_row
        state_col = MATRIX_COLS["episode_state"]
        state_range = f"'Precedent Matrix'!${state_col}$5:${state_col}${last}"
        company_col = MATRIX_COLS["company"]
        company_range = f"'Precedent Matrix'!${company_col}$5:${company_col}${last}"

        header = payload.cohort_header
        ongoing = header.get("ongoing_breakdown")
        ongoing_map: Mapping[str, Any] = ongoing if isinstance(ongoing, Mapping) else {}

        total_cases = optional_int(header.get("total_matching_arcs"))
        concluded_cases = _extract_concluded_cases(header)
        active_ongoing = optional_int(
            ongoing_map.get("active_recent_lt_365d", ongoing_map.get("active_ongoing"))
        )
        dormant_ongoing = optional_int(
            ongoing_map.get("stale_dormant_gt_365d", ongoing_map.get("dormant_ongoing"))
        )

        derived_from_matrix = (
            active_ongoing is None and dormant_ongoing is None and concluded_cases is None
        )

        deduped_state_counts, has_state_pool = self._resolve_episode_state_pool(payload)
        state_total = sum(deduped_state_counts.values())
        is_reconciled = (
            has_state_pool
            and active_ongoing is not None
            and dormant_ongoing is not None
            and total_cases is not None
            and total_cases == state_total
            and active_ongoing == deduped_state_counts.get(EPISODE_STATE_ACTIVE)
            and dormant_ongoing == deduped_state_counts.get(EPISODE_STATE_DORMANT)
        )
        if derived_from_matrix:
            active_label = "Active (<12m) — Unreversed Ongoing"
            active_note = (
                "Live count of Active (<12m) cases in Precedent Matrix (reconciled below)"
            )
            dormant_label = "Dormant (>12m) — Unreversed Ongoing"
            dormant_note = (
                "Live count of Dormant (>12m) cases in Precedent Matrix (reconciled below)"
            )
            closure_label = "Reversed, 8-K & Closure Transitions"
            closure_note = (
                "Live count of Reversed, Merged, Wind-Down, and Factual 8-K cases "
                "in Precedent Matrix"
            )
        elif is_reconciled:
            active_label = "Active (<12m) — Unreversed Ongoing"
            active_note = (
                "Ongoing (<12m) cases without reversal or 8-K escalation (reconciled below)"
            )
            dormant_label = "Dormant (>12m) — Unreversed Ongoing"
            dormant_note = (
                "Ongoing (>12m) cases without reversal or 8-K escalation (reconciled below)"
            )
            terminal_only = deduped_state_counts.get(
                EPISODE_STATE_MERGED, 0
            ) + deduped_state_counts.get(EPISODE_STATE_WINDDOWN, 0)
            if concluded_cases is not None and concluded_cases > terminal_only:
                closure_label = "Reversed, 8-K & Closure Transitions"
                closure_note = (
                    "Episodes with documented reversals, 8-K events, or formal closure filings"
                )
            else:
                closure_label = "Documented Closures / Transitions"
                closure_note = (
                    "Episodes with formal corporate transition, merger, unwind, or closure filings"
                )
        else:
            active_label = "Ongoing — Recent Filing (<12m)"
            active_note = (
                "Unconcluded ('Ongoing') SEC cases <12m since filing (pre-reversal / 8-K split)"
            )
            dormant_label = "Ongoing — Dormant (>12m)"
            dormant_note = (
                "Unconcluded ('Ongoing') SEC cases >12m since filing (pre-reversal / 8-K split)"
            )
            closure_label = "Documented Closures / Transitions"
            closure_note = (
                "Episodes with formal corporate transition, merger, unwind, or closure filings"
            )

        total_val: int | str = (
            total_cases if total_cases is not None else f"=COUNTA({company_range})"
        )
        total_role = (
            CellRole.INPUT_BLUE if total_cases is not None else CellRole.CROSS_SHEET_FORMULA
        )
        active_val: int | str = (
            active_ongoing
            if active_ongoing is not None
            else f'=COUNTIF({state_range}, "{EPISODE_STATE_ACTIVE}")'
        )
        active_role = (
            CellRole.INPUT_BLUE if active_ongoing is not None else CellRole.CROSS_SHEET_FORMULA
        )
        dormant_val: int | str = (
            dormant_ongoing
            if dormant_ongoing is not None
            else f'=COUNTIF({state_range}, "{EPISODE_STATE_DORMANT}")'
        )
        dormant_role = (
            CellRole.INPUT_BLUE if dormant_ongoing is not None else CellRole.CROSS_SHEET_FORMULA
        )
        closures_val: int | str = (
            concluded_cases
            if concluded_cases is not None
            else (
                f'=COUNTIF({state_range}, "{EPISODE_STATE_REVERSED}")+'
                f'COUNTIF({state_range}, "{EPISODE_STATE_MERGED}")+'
                f'COUNTIF({state_range}, "{EPISODE_STATE_WINDDOWN}")+'
                f'COUNTIF({state_range}, "{EPISODE_STATE_8K}")'
            )
        )
        closures_role = (
            CellRole.INPUT_BLUE if concluded_cases is not None else CellRole.CROSS_SHEET_FORMULA
        )

        header_row = start_row + 1
        first_data_row = start_row + 2
        total_ref = f"$B${first_data_row}"

        write_subsection_banner(
            ws,
            theme,
            row=start_row,
            text="Matching Historical SEC Precedent Cohort (Full Cohort Activity)",
            span_cols=4,
        )
        write_navy_headers(
            ws,
            theme,
            row=header_row,
            headers=(
                ("Cohort Activity Group", "left"),
                ("Full Cohort Cases", "right"),
                ("Share of Cohort", "right"),
                ("Scope & Definition", "left"),
            ),
        )

        pool_rows: tuple[tuple[str, int | str, CellRole, str, str], ...] = (
            (
                "Total Historical SEC Cases",
                total_val,
                total_role,
                f'=IF(ISNUMBER(B{first_data_row}),1,"")',
                "All confirmed historical SEC precedent episodes matching the query criteria",
            ),
            (
                active_label,
                active_val,
                active_role,
                f'=IF(AND(ISNUMBER(B{first_data_row + 1}),{total_ref}>0),B{first_data_row + 1}/{total_ref},"")',
                active_note,
            ),
            (
                dormant_label,
                dormant_val,
                dormant_role,
                f'=IF(AND(ISNUMBER(B{first_data_row + 2}),{total_ref}>0),B{first_data_row + 2}/{total_ref},"")',
                dormant_note,
            ),
            (
                closure_label,
                closures_val,
                closures_role,
                f'=IF(AND(ISNUMBER(B{first_data_row + 3}),{total_ref}>0),B{first_data_row + 3}/{total_ref},"")',
                closure_note,
            ),
        )

        for idx, (label, count_val, count_role, share_formula, note) in enumerate(pool_rows):
            r = first_data_row + idx
            zebra = (idx % 2) == 1
            apply_rendered_cell(
                ws,
                theme,
                row=r,
                col=1,
                rendered=RenderedCell(value=label, bold=(idx == 0)),
                is_zebra=zebra,
            )
            apply_rendered_cell(
                ws,
                theme,
                row=r,
                col=2,
                rendered=RenderedCell(
                    value=count_val,
                    role=count_role,
                    number_format=FMT_INT,
                    bold=(idx == 0),
                ),
                horizontal="right",
                wrap_text=False,
                is_zebra=zebra,
            )
            apply_rendered_cell(
                ws,
                theme,
                row=r,
                col=3,
                rendered=RenderedCell(
                    value=share_formula,
                    role=CellRole.SAME_SHEET_FORMULA,
                    number_format=FMT_PERCENT,
                ),
                horizontal="right",
                wrap_text=False,
                is_zebra=zebra,
            )
            apply_rendered_cell(
                ws,
                theme,
                row=r,
                col=4,
                rendered=RenderedCell(value=note),
                is_zebra=zebra,
            )
            pool_lines = max(
                estimate_wrapped_line_count(
                    label, self._STRUCTURAL_COLUMN_WIDTHS[0], bold=(idx == 0)
                ),
                estimate_wrapped_line_count(note, self._STRUCTURAL_COLUMN_WIDTHS[3], bold=False),
            )
            ws.row_dimensions[r].height = estimate_wrapped_row_height(
                pool_lines,
                font_size=10,
                min_height=22.0,
            )

        spacer_row = first_data_row + len(pool_rows)
        ws.row_dimensions[spacer_row].height = 10
        return spacer_row + 1

    def _render_episode_state_block(
        self,
        ws: Worksheet,
        payload: WorkbookPayload,
        theme: InstitutionalTheme,
        *,
        start_row: int,
    ) -> tuple[int, int]:
        last = payload.matrix_last_row
        state_col = MATRIX_COLS["episode_state"]
        deduped_state_counts, has_state_pool = self._resolve_episode_state_pool(payload)
        header_row = start_row + 1
        first_data_row = start_row + 2
        total_row = first_data_row + len(EPISODE_STATE_CANONICAL_ROWS)

        write_subsection_banner(
            ws,
            theme,
            row=start_row,
            text="Episode State Mix (Factual SEC Status & Activity — Loaded Precedent Matrix)",
            span_cols=4,
        )
        col_d_header = ("Full Cohort Cases", "right") if has_state_pool else ("Factual Definition", "left")
        write_navy_headers(
            ws,
            theme,
            row=header_row,
            headers=(
                ("Episode State", "left"),
                ("Loaded Cases", "right"),
                ("Loaded Matrix Share", "right"),
                col_d_header,
            ),
        )

        for idx, (state_label, _aliases, definition) in enumerate(EPISODE_STATE_CANONICAL_ROWS):
            r = first_data_row + idx
            zebra = (idx % 2) == 1
            count_formula = (
                f"=COUNTIF('Precedent Matrix'!${state_col}$5:${state_col}${last}, "
                f'"{state_label}")'
            )
            share_formula = f'=IFERROR(B{r}/$B${total_row},"")'

            apply_rendered_cell(
                ws,
                theme,
                row=r,
                col=1,
                rendered=RenderedCell(
                    value=state_label,
                    badge=EPISODE_STATE_BADGES.get(state_label),
                ),
                horizontal="left",
                is_zebra=zebra,
            )
            apply_rendered_cell(
                ws,
                theme,
                row=r,
                col=2,
                rendered=RenderedCell(
                    value=count_formula,
                    role=CellRole.CROSS_SHEET_FORMULA,
                    number_format=FMT_INT,
                ),
                horizontal="right",
                wrap_text=False,
                is_zebra=zebra,
            )
            apply_rendered_cell(
                ws,
                theme,
                row=r,
                col=3,
                rendered=RenderedCell(
                    value=share_formula,
                    role=CellRole.SAME_SHEET_FORMULA,
                    number_format=FMT_PERCENT,
                ),
                horizontal="right",
                wrap_text=False,
                is_zebra=zebra,
            )
            if has_state_pool:
                cohort_count = deduped_state_counts[state_label]
                apply_rendered_cell(
                    ws,
                    theme,
                    row=r,
                    col=4,
                    rendered=RenderedCell(
                        value=cohort_count,
                        role=CellRole.INPUT_BLUE,
                        number_format=FMT_INT,
                    ),
                    horizontal="right",
                    wrap_text=False,
                    is_zebra=zebra,
                )
                ws.row_dimensions[r].height = 21
            else:
                apply_rendered_cell(
                    ws,
                    theme,
                    row=r,
                    col=4,
                    rendered=RenderedCell(value=definition),
                    is_zebra=zebra,
                )
                lines = estimate_wrapped_line_count(
                    definition, self._STRUCTURAL_COLUMN_WIDTHS[3], bold=False
                )
                ws.row_dimensions[r].height = estimate_wrapped_row_height(
                    lines, font_size=10, min_height=22.0
                )

        last_data_row = total_row - 1
        apply_rendered_cell(
            ws,
            theme,
            row=total_row,
            col=1,
            rendered=RenderedCell(value="Total Loaded Precedents", bold=True),
            is_summary=True,
        )
        apply_rendered_cell(
            ws,
            theme,
            row=total_row,
            col=2,
            rendered=RenderedCell(
                value=f"=SUM(B{first_data_row}:B{last_data_row})",
                role=CellRole.SAME_SHEET_FORMULA,
                number_format=FMT_INT,
                bold=True,
            ),
            horizontal="right",
            wrap_text=False,
            is_summary=True,
        )
        apply_rendered_cell(
            ws,
            theme,
            row=total_row,
            col=3,
            rendered=RenderedCell(
                value=f'=IF($B${total_row}>0,SUM(C{first_data_row}:C{last_data_row}),"")',
                role=CellRole.SAME_SHEET_FORMULA,
                number_format=FMT_PERCENT,
                bold=True,
            ),
            horizontal="right",
            wrap_text=False,
            is_summary=True,
        )
        if has_state_pool:
            apply_rendered_cell(
                ws,
                theme,
                row=total_row,
                col=4,
                rendered=RenderedCell(
                    value=f'=IF(COUNT(D{first_data_row}:D{last_data_row})>0,'
                    f'SUM(D{first_data_row}:D{last_data_row}),"")',
                    role=CellRole.SAME_SHEET_FORMULA,
                    number_format=FMT_INT,
                    bold=True,
                ),
                horizontal="right",
                wrap_text=False,
                is_summary=True,
            )
        else:
            apply_rendered_cell(
                ws,
                theme,
                row=total_row,
                col=4,
                rendered=RenderedCell(value=None),
                is_summary=True,
            )
        ws.row_dimensions[total_row].height = 22
        spacer_row = total_row + 1
        ws.row_dimensions[spacer_row].height = 10
        return total_row, spacer_row + 1

    @staticmethod
    def _resolve_listing_status_rows(payload: WorkbookPayload) -> tuple[tuple[str, str], ...]:
        """Build reconciled ``Listing Status Mix`` rows covering every non-blank matrix status."""
        observed: set[str] = set()
        for row in payload.precedent_rows:
            status = resolve_listing_status(
                row,
                delisted_arc_ids=payload.delisted_arc_ids,
                delisted_ciks=payload.delisted_ciks,
                arc_cik_map=payload.arc_cik_map,
            )
            if status is not None:
                observed.add(status)

        base_labels = {label for label, _note in LISTING_STATUS_CANONICAL_ROWS}
        if not (observed - base_labels):
            return LISTING_STATUS_CANONICAL_ROWS

        ordered_labels: list[str] = [
            label
            for label in _EXTENDED_LISTING_STATUS_ORDER
            if label in base_labels or label in observed
        ]
        for extra in sorted(observed - set(ordered_labels)):
            ordered_labels.append(extra)

        return tuple(
            (
                label,
                _EXTENDED_LISTING_STATUS_NOTES.get(
                    label,
                    "Factual issuer corporate status — reconcile via 10-digit SEC CIK",
                ),
            )
            for label in ordered_labels
        )

    def _render_listing_status_block(
        self,
        ws: Worksheet,
        payload: WorkbookPayload,
        theme: InstitutionalTheme,
        *,
        start_row: int,
    ) -> int:
        last = payload.matrix_last_row
        status_col = MATRIX_COLS["listing_status"]
        status_rows = self._resolve_listing_status_rows(payload)
        header_row = start_row + 1
        first_data_row = start_row + 2
        total_row = first_data_row + len(status_rows)

        write_subsection_banner(
            ws,
            theme,
            row=start_row,
            text="Listing Status Mix (Active vs. Delisted / Acquired — Anti-Survivorship Coverage)",
            span_cols=4,
        )
        write_navy_headers(
            ws,
            theme,
            row=header_row,
            headers=(
                ("Listing Status", "left"),
                ("Loaded Cases", "right"),
                ("Loaded Matrix Share", "right"),
                ("Terminal Join Guidance", "left"),
            ),
        )

        for idx, (status_label, note) in enumerate(status_rows):
            r = first_data_row + idx
            zebra = (idx % 2) == 1
            count_formula = (
                f"=COUNTIF('Precedent Matrix'!${status_col}$5:${status_col}${last}, "
                f'"{status_label}")'
            )
            share_formula = f'=IFERROR(B{r}/$B${total_row},"")'

            apply_rendered_cell(
                ws,
                theme,
                row=r,
                col=1,
                rendered=RenderedCell(
                    value=status_label,
                    badge=LISTING_STATUS_BADGES.get(status_label),
                ),
                horizontal="left",
                is_zebra=zebra,
            )
            apply_rendered_cell(
                ws,
                theme,
                row=r,
                col=2,
                rendered=RenderedCell(
                    value=count_formula,
                    role=CellRole.CROSS_SHEET_FORMULA,
                    number_format=FMT_INT,
                ),
                horizontal="right",
                wrap_text=False,
                is_zebra=zebra,
            )
            apply_rendered_cell(
                ws,
                theme,
                row=r,
                col=3,
                rendered=RenderedCell(
                    value=share_formula,
                    role=CellRole.SAME_SHEET_FORMULA,
                    number_format=FMT_PERCENT,
                ),
                horizontal="right",
                wrap_text=False,
                is_zebra=zebra,
            )
            apply_rendered_cell(
                ws,
                theme,
                row=r,
                col=4,
                rendered=RenderedCell(value=note),
                is_zebra=zebra,
            )
            lines = estimate_wrapped_line_count(note, self._STRUCTURAL_COLUMN_WIDTHS[3], bold=False)
            ws.row_dimensions[r].height = estimate_wrapped_row_height(
                lines, font_size=10, min_height=22.0
            )

        last_data_row = total_row - 1
        apply_rendered_cell(
            ws,
            theme,
            row=total_row,
            col=1,
            rendered=RenderedCell(value="Total Loaded Precedents", bold=True),
            is_summary=True,
        )
        apply_rendered_cell(
            ws,
            theme,
            row=total_row,
            col=2,
            rendered=RenderedCell(
                value=f"=SUM(B{first_data_row}:B{last_data_row})",
                role=CellRole.SAME_SHEET_FORMULA,
                number_format=FMT_INT,
                bold=True,
            ),
            horizontal="right",
            wrap_text=False,
            is_summary=True,
        )
        apply_rendered_cell(
            ws,
            theme,
            row=total_row,
            col=3,
            rendered=RenderedCell(
                value=f'=IF($B${total_row}>0,SUM(C{first_data_row}:C{last_data_row}),"")',
                role=CellRole.SAME_SHEET_FORMULA,
                number_format=FMT_PERCENT,
                bold=True,
            ),
            horizontal="right",
            wrap_text=False,
            is_summary=True,
        )
        apply_rendered_cell(
            ws,
            theme,
            row=total_row,
            col=4,
            rendered=RenderedCell(value=None),
            is_summary=True,
        )
        ws.row_dimensions[total_row].height = 22
        spacer_row = total_row + 1
        ws.row_dimensions[spacer_row].height = 10
        return spacer_row + 1

    def _render_domain_mix_block(
        self,
        ws: Worksheet,
        payload: WorkbookPayload,
        theme: InstitutionalTheme,
        *,
        start_row: int,
    ) -> int:
        last = payload.matrix_last_row
        domain_col = MATRIX_COLS["domain"]
        header_row = start_row + 1
        first_data_row = start_row + 2
        total_row = first_data_row + len(DOMAIN_CANONICAL_ROWS)
        total_matching = optional_int(payload.cohort_header.get("total_matching_arcs"))
        loaded_count = len(payload.precedent_rows)
        raw_loaded_count = max(loaded_count, payload.raw_precedent_count or loaded_count)
        deduped_domain_counts: dict[str, int] = (
            {
                domain_label: lookup_case_insensitive_count(
                    payload.domain_counts,
                    (domain_label, *aliases),
                    has_cohort_pool=True,
                )
                or 0
                for domain_label, aliases, _desc in DOMAIN_CANONICAL_ROWS
            }
            if payload.domain_counts
            else {}
        )
        domain_counts_total = sum(deduped_domain_counts.values())
        loaded_domain_counts = _count_loaded_domains(payload.precedent_rows)
        subset_consistent = bool(deduped_domain_counts) and all(
            deduped_domain_counts.get(lbl, 0) >= loaded_domain_counts.get(lbl, 0)
            for lbl, _aliases, _desc in DOMAIN_CANONICAL_ROWS
        )
        total_consistent = bool(deduped_domain_counts) and (
            total_matching is None
            or (
                domain_counts_total <= total_matching
                and (
                    total_matching > loaded_count
                    or all(
                        deduped_domain_counts.get(lbl, 0) == loaded_domain_counts.get(lbl, 0)
                        for lbl, _aliases, _desc in DOMAIN_CANONICAL_ROWS
                    )
                )
            )
        )
        has_domain_pool = (
            bool(payload.domain_counts)
            and domain_counts_total > 0
            and subset_consistent
            and total_consistent
            and (
                total_matching is None
                or total_matching <= raw_loaded_count
                or domain_counts_total > raw_loaded_count
            )
        )

        write_subsection_banner(
            ws,
            theme,
            row=start_row,
            text="Domain Mix (Direct Peer, Outside-Industry & Small-Scale Analogues)",
            span_cols=4,
        )
        col_d_header = ("Full Cohort Cases", "right") if has_domain_pool else ("Structural Analog Scope", "left")
        write_navy_headers(
            ws,
            theme,
            row=header_row,
            headers=(
                ("Domain", "left"),
                ("Loaded Cases", "right"),
                ("Loaded Matrix Share", "right"),
                col_d_header,
            ),
        )

        for idx, (domain_label, aliases, scope_note) in enumerate(DOMAIN_CANONICAL_ROWS):
            r = first_data_row + idx
            zebra = (idx % 2) == 1
            count_formula = (
                f"=COUNTIF('Precedent Matrix'!${domain_col}$5:${domain_col}${last}, "
                f'"{domain_label}")'
            )
            share_formula = f'=IFERROR(B{r}/$B${total_row},"")'

            apply_rendered_cell(
                ws,
                theme,
                row=r,
                col=1,
                rendered=RenderedCell(
                    value=domain_label,
                    badge=DOMAIN_BADGES.get(domain_label),
                ),
                horizontal="left",
                is_zebra=zebra,
            )
            apply_rendered_cell(
                ws,
                theme,
                row=r,
                col=2,
                rendered=RenderedCell(
                    value=count_formula,
                    role=CellRole.CROSS_SHEET_FORMULA,
                    number_format=FMT_INT,
                ),
                horizontal="right",
                wrap_text=False,
                is_zebra=zebra,
            )
            apply_rendered_cell(
                ws,
                theme,
                row=r,
                col=3,
                rendered=RenderedCell(
                    value=share_formula,
                    role=CellRole.SAME_SHEET_FORMULA,
                    number_format=FMT_PERCENT,
                ),
                horizontal="right",
                wrap_text=False,
                is_zebra=zebra,
            )
            if has_domain_pool:
                cohort_count = deduped_domain_counts[domain_label]
                apply_rendered_cell(
                    ws,
                    theme,
                    row=r,
                    col=4,
                    rendered=RenderedCell(
                        value=cohort_count,
                        role=CellRole.INPUT_BLUE,
                        number_format=FMT_INT,
                    ),
                    horizontal="right",
                    wrap_text=False,
                    is_zebra=zebra,
                )
                ws.row_dimensions[r].height = 21
            else:
                apply_rendered_cell(
                    ws,
                    theme,
                    row=r,
                    col=4,
                    rendered=RenderedCell(value=scope_note),
                    is_zebra=zebra,
                )
                lines = estimate_wrapped_line_count(
                    scope_note, self._STRUCTURAL_COLUMN_WIDTHS[3], bold=False
                )
                ws.row_dimensions[r].height = estimate_wrapped_row_height(
                    lines, font_size=10, min_height=22.0
                )

        last_data_row = total_row - 1
        apply_rendered_cell(
            ws,
            theme,
            row=total_row,
            col=1,
            rendered=RenderedCell(value="Total Loaded Precedents", bold=True),
            is_summary=True,
        )
        apply_rendered_cell(
            ws,
            theme,
            row=total_row,
            col=2,
            rendered=RenderedCell(
                value=f"=SUM(B{first_data_row}:B{last_data_row})",
                role=CellRole.SAME_SHEET_FORMULA,
                number_format=FMT_INT,
                bold=True,
            ),
            horizontal="right",
            wrap_text=False,
            is_summary=True,
        )
        apply_rendered_cell(
            ws,
            theme,
            row=total_row,
            col=3,
            rendered=RenderedCell(
                value=f'=IF($B${total_row}>0,SUM(C{first_data_row}:C{last_data_row}),"")',
                role=CellRole.SAME_SHEET_FORMULA,
                number_format=FMT_PERCENT,
                bold=True,
            ),
            horizontal="right",
            wrap_text=False,
            is_summary=True,
        )
        if has_domain_pool:
            apply_rendered_cell(
                ws,
                theme,
                row=total_row,
                col=4,
                rendered=RenderedCell(
                    value=f'=IF(COUNT(D{first_data_row}:D{last_data_row})>0,'
                    f'SUM(D{first_data_row}:D{last_data_row}),"")',
                    role=CellRole.SAME_SHEET_FORMULA,
                    number_format=FMT_INT,
                    bold=True,
                ),
                horizontal="right",
                wrap_text=False,
                is_summary=True,
            )
        else:
            apply_rendered_cell(
                ws,
                theme,
                row=total_row,
                col=4,
                rendered=RenderedCell(value=None),
                is_summary=True,
            )
        ws.row_dimensions[total_row].height = 22
        spacer_row = total_row + 1
        ws.row_dimensions[spacer_row].height = 10
        return spacer_row + 1

    def _render_inflections_and_8k_block(
        self,
        ws: Worksheet,
        payload: WorkbookPayload,
        theme: InstitutionalTheme,
        *,
        start_row: int,
        matrix_total_row: int,
    ) -> int:
        last = payload.matrix_last_row
        traj_col = MATRIX_COLS["trajectory_milestones"]
        filings_col = MATRIX_COLS["sec_filings"]
        header_row = start_row + 1
        first_data_row = start_row + 2

        write_subsection_banner(
            ws,
            theme,
            row=start_row,
            text="Documented Inflections & 8-K Milestones (Loaded Precedent Matrix Coverage)",
            span_cols=4,
        )
        write_navy_headers(
            ws,
            theme,
            row=header_row,
            headers=(
                ("Factual Signal / Milestone", "left"),
                ("Loaded Cases", "right"),
                ("Share of Matrix", "right"),
                ("SEC Evidence Scope (Non-Exclusive Indicators)", "left"),
            ),
        )

        milestone_rows: tuple[tuple[str, str, str], ...] = (
            (
                "Documented Reversals",
                f'=COUNTIF(\'Precedent Matrix\'!${traj_col}$5:${traj_col}${last}, "*reversed*")',
                "Episodes with documented directional reversal or unwind in SEC trajectory",
            ),
            (
                "Directional Inflections",
                f'=COUNTIF(\'Precedent Matrix\'!${traj_col}$5:${traj_col}${last}, "*inflected*")+'
                f'COUNTIF(\'Precedent Matrix\'!${traj_col}$5:${traj_col}${last}, "*shifted*")',
                "Episodes shifting posture or pivoting strategically (inflected/shifted) without full unwind",
            ),
            (
                "Factual 8-K Material Events",
                f'=COUNTIF(\'Precedent Matrix\'!${traj_col}$5:${traj_col}${last}, "*8-K*")',
                "Episodes backed by Form 8-K Item 2.01, 2.05, 2.06, 1.02, 1.03, 5.01, or 3.01",
            ),
            (
                "Multi-Filing Trails (>=3 SEC Filings)",
                f'=COUNTIF(\'Precedent Matrix\'!${filings_col}$5:${filings_col}${last}, ">=3")',
                "Multi-period SEC disclosure trails with at least 3 non-procedural filings",
            ),
        )

        for idx, (label, count_formula, note) in enumerate(milestone_rows):
            r = first_data_row + idx
            zebra = (idx % 2) == 1
            share_formula = f'=IFERROR(B{r}/$B${matrix_total_row},"")'

            apply_rendered_cell(
                ws,
                theme,
                row=r,
                col=1,
                rendered=RenderedCell(value=label, bold=True),
                is_zebra=zebra,
            )
            apply_rendered_cell(
                ws,
                theme,
                row=r,
                col=2,
                rendered=RenderedCell(
                    value=count_formula,
                    role=CellRole.CROSS_SHEET_FORMULA,
                    number_format=FMT_INT,
                ),
                horizontal="right",
                wrap_text=False,
                is_zebra=zebra,
            )
            apply_rendered_cell(
                ws,
                theme,
                row=r,
                col=3,
                rendered=RenderedCell(
                    value=share_formula,
                    role=CellRole.SAME_SHEET_FORMULA,
                    number_format=FMT_PERCENT,
                ),
                horizontal="right",
                wrap_text=False,
                is_zebra=zebra,
            )
            apply_rendered_cell(
                ws,
                theme,
                row=r,
                col=4,
                rendered=RenderedCell(value=note),
                is_zebra=zebra,
            )
            lines = estimate_wrapped_line_count(note, self._STRUCTURAL_COLUMN_WIDTHS[3], bold=False)
            ws.row_dimensions[r].height = estimate_wrapped_row_height(
                lines, font_size=10, min_height=22.0
            )

        spacer_row = first_data_row + len(milestone_rows)
        ws.row_dimensions[spacer_row].height = 10
        return spacer_row + 1

    def _render_unpooled_trajectory_block(
        self,
        ws: Worksheet,
        payload: WorkbookPayload,
        theme: InstitutionalTheme,
        *,
        start_row: int,
    ) -> None:
        last = payload.matrix_last_row
        header_row = start_row + 1
        first_data_row = start_row + 2

        write_subsection_banner(
            ws,
            theme,
            row=start_row,
            text=(
                "Optional KB XBRL Fiscal Trajectory Summary "
                "(Directional Only — Annual FY and Standalone Quarterly Never Pooled)"
            ),
            span_cols=10,
        )
        headers: list[tuple[str, str]] = [
            ("Fiscal Period Basis", "left"),
            ("Measured Cases", "right"),
        ] + [(hdr, "right") for hdr, _col, _fmt in self._TRAJECTORY_METRICS]
        write_navy_headers(ws, theme, row=header_row, headers=headers)

        basis_col = MATRIX_COLS["period_basis"]
        for idx, (row_label, basis_token, formula_builder) in enumerate(self._TRAJECTORY_ROWS):
            r = first_data_row + idx
            zebra = (idx % 2) == 1
            apply_rendered_cell(
                ws,
                theme,
                row=r,
                col=1,
                rendered=RenderedCell(value=row_label, bold=True),
                is_zebra=zebra,
            )
            count_formula = (
                f"=COUNTIF('Precedent Matrix'!${basis_col}$5:${basis_col}${last}, "
                f'"{basis_token}")'
            )
            apply_rendered_cell(
                ws,
                theme,
                row=r,
                col=2,
                rendered=RenderedCell(
                    value=count_formula,
                    role=CellRole.CROSS_SHEET_FORMULA,
                    number_format=FMT_INT,
                ),
                horizontal="right",
                wrap_text=False,
                is_zebra=zebra,
            )
            for metric_offset, (_hdr, matrix_col, num_fmt) in enumerate(self._TRAJECTORY_METRICS):
                col_idx = 3 + metric_offset
                cell_ref = f"{get_column_letter(col_idx)}{r}"
                stat_formula = formula_builder(cell_ref, matrix_col, last, basis_token)
                apply_rendered_cell(
                    ws,
                    theme,
                    row=r,
                    col=col_idx,
                    rendered=RenderedCell(
                        value=stat_formula,
                        role=CellRole.CROSS_SHEET_FORMULA,
                        number_format=num_fmt,
                    ),
                    horizontal="right",
                    wrap_text=False,
                    is_zebra=zebra,
                )
            ws.row_dimensions[r].height = 21

    @classmethod
    def _apply_column_widths(cls, ws: Worksheet, *, include_financials: bool) -> None:
        widths = (
            cls._STRUCTURAL_COLUMN_WIDTHS + cls._FINANCIAL_EXTRA_WIDTHS
            if include_financials
            else cls._STRUCTURAL_COLUMN_WIDTHS
        )
        for idx, width in enumerate(widths, start=1):
            ws.column_dimensions[get_column_letter(idx)].width = width


# ── Universal Spine Sheet 2: Precedent Matrix ────────────────────────────────


class PrecedentMatrixSheet(WorkbookSheet):
    """Terminal-ready structural Precedent Matrix (A..R default; S..AA opt-in KB XBRL)."""

    sheet_title = "Precedent Matrix"

    def _columns(
        self,
        payload: WorkbookPayload,
        *,
        include_financials: bool,
    ) -> tuple[ColumnStrategy, ...]:
        arc_cik_map = payload.arc_cik_map
        arc_filing_counts = payload.arc_filing_counts
        ref_date = payload.reference_date

        pre_op_col = MATRIX_COLS["pre_op_margin"]
        post_op_col = MATRIX_COLS["post_op_margin"]
        pre_fcf_col = MATRIX_COLS["pre_fcf_margin"]
        post_fcf_col = MATRIX_COLS["post_fcf_margin"]

        def _extract_filing_count(row: Mapping[str, Any]) -> int | None:
            for key in ("sec_filing_count", "situation_count", "milestone_count"):
                val = optional_int(row.get(key))
                if val is not None and val > 0:
                    return val
            norm_id = _normalize_arc_id(row.get("arc_id"))
            if norm_id is not None and norm_id in arc_filing_counts:
                return arc_filing_counts[norm_id]
            raw_id = row.get("arc_id")
            return arc_filing_counts.get(raw_id) if raw_id is not None else None

        by_key: dict[str, ColumnStrategy] = {
            "ticker": TickerColumn(
                delisted_arc_ids=payload.delisted_arc_ids,
                delisted_ciks=payload.delisted_ciks,
                arc_cik_map=arc_cik_map,
            ),
            "cik": TextColumn(
                "CIK",
                lambda r: resolve_row_cik(r, fallback_by_arc_id=arc_cik_map),
                min_width=13,
                max_width=14,
                horizontal="center",
                wrap_text=False,
                number_format=FMT_TEXT,
            ),
            "listing_status": BadgeColumn(
                "Listing Status",
                lambda r: resolve_listing_status(
                    r,
                    delisted_arc_ids=payload.delisted_arc_ids,
                    delisted_ciks=payload.delisted_ciks,
                    arc_cik_map=arc_cik_map,
                ),
                LISTING_STATUS_BADGES,
                min_width=18,
                max_width=24,
            ),
            "company": TextColumn(
                "Company",
                lambda r: clean_optional_str(r.get("company")),
                min_width=18,
                max_width=30,
            ),
            "sic_code": TextColumn(
                "SIC Code",
                lambda r: clean_optional_str(r.get("sic_code")),
                min_width=10,
                max_width=11,
                horizontal="center",
                wrap_text=False,
                number_format=FMT_TEXT,
            ),
            "sic_industry": TextColumn(
                "Industry (SIC)",
                format_sic_industry,
                min_width=20,
                max_width=32,
            ),
            "domain": BadgeColumn(
                "Domain",
                resolve_domain_label,
                DOMAIN_BADGES,
                min_width=18,
                max_width=24,
            ),
            "start_date": DateColumn(
                "Episode Start Date",
                lambda r: parse_excel_date(r.get("start_date")),
            ),
            "end_date": DateColumn(
                "Episode End Date",
                lambda r: parse_excel_date(r.get("end_date")),
            ),
            "case_label": TextColumn(
                "Precedent Case",
                format_case_label,
                min_width=24,
                max_width=40,
            ),
            "play": TextColumn(
                "Strategic Play",
                lambda r: humanize_label(r.get("play_label")),
                min_width=18,
                max_width=26,
            ),
            "vehicle": TextColumn(
                "Execution Vehicle",
                lambda r: humanize_label(r.get("vehicle_label")),
                min_width=16,
                max_width=24,
            ),
            "catalyst": TextColumn(
                "Catalyst",
                lambda r: humanize_label(r.get("catalyst_label")),
                min_width=16,
                max_width=24,
            ),
            "episode_state": BadgeColumn(
                "Episode State",
                lambda r: resolve_episode_state(r, reference_date=ref_date),
                EPISODE_STATE_BADGES,
                min_width=20,
                max_width=24,
            ),
            "trajectory_milestones": TextColumn(
                "Trajectory & Milestones",
                lambda r: format_trajectory_and_milestones(r, reference_date=ref_date),
                min_width=30,
                max_width=48,
            ),
            "operational_mechanics": TextColumn(
                "Operational Mechanics",
                format_operational_mechanics,
                min_width=40,
                max_width=64,
            ),
            "sec_filings": NumericInputColumn(
                "SEC Filings",
                _extract_filing_count,
                FMT_INT,
                min_width=12,
                max_width=14,
                display_hint="1,234",
            ),
            "primary_sec_filing": HyperlinkColumn(
                "Primary SEC Filing",
                lambda r: clean_optional_str(r.get("primary_sec_url")),
                primary_filing_display_label,
                fallback_label="SEC Filing",
                min_width=18,
                max_width=24,
            ),
            "period_basis": TextColumn(
                "Period Basis",
                effective_period_basis,
                min_width=13,
                max_width=16,
                horizontal="center",
                wrap_text=False,
            ),
            "pre_rev": NumericInputColumn(
                "Pre Rev ($M)",
                lambda r: optional_number(r.get("pre_revenue_m")),
                FMT_CURRENCY_M,
            ),
            "post_rev": NumericInputColumn(
                "Post Rev ($M)",
                lambda r: optional_number(r.get("post_revenue_m")),
                FMT_CURRENCY_M,
            ),
            "pre_op_margin": NumericInputColumn(
                "Pre Op Margin",
                lambda r: optional_number(r.get("pre_op_margin_ratio")),
                FMT_PERCENT,
            ),
            "post_op_margin": NumericInputColumn(
                "Post Op Margin",
                lambda r: optional_number(r.get("post_op_margin_ratio")),
                FMT_PERCENT,
            ),
            "op_margin_delta": FormulaColumn(
                "Op Margin Delta (bps)",
                lambda _r, row_idx: (
                    f"=IF(AND(ISNUMBER({pre_op_col}{row_idx}),ISNUMBER({post_op_col}{row_idx})),"
                    f'ROUND(({post_op_col}{row_idx}-{pre_op_col}{row_idx})*10000,0),"")'
                ),
                role=CellRole.SAME_SHEET_FORMULA,
                number_format=FMT_BPS_DELTA,
            ),
            "pre_fcf_margin": NumericInputColumn(
                "Pre FCF Margin",
                lambda r: optional_number(r.get("pre_fcf_margin_ratio")),
                FMT_PERCENT,
            ),
            "post_fcf_margin": NumericInputColumn(
                "Post FCF Margin",
                lambda r: optional_number(r.get("post_fcf_margin_ratio")),
                FMT_PERCENT,
            ),
            "fcf_margin_delta": FormulaColumn(
                "FCF Margin Delta (bps)",
                lambda _r, row_idx: (
                    f"=IF(AND(ISNUMBER({pre_fcf_col}{row_idx}),ISNUMBER({post_fcf_col}{row_idx})),"
                    f'ROUND(({post_fcf_col}{row_idx}-{pre_fcf_col}{row_idx})*10000,0),"")'
                ),
                role=CellRole.SAME_SHEET_FORMULA,
                number_format=FMT_BPS_DELTA,
            ),
        }
        active_keys = (
            _MATRIX_ALL_COLUMN_KEYS if include_financials else _MATRIX_STRUCTURAL_COLUMN_KEYS
        )
        return tuple(by_key[key] for key in active_keys)

    def render(
        self,
        wb: Workbook,
        payload: WorkbookPayload,
        theme: InstitutionalTheme,
        *,
        include_financials: bool = False,
    ) -> Worksheet:
        ws = wb.create_sheet(title=self.sheet_title)
        configure_institutional_sheet(ws, freeze_cell="E5")

        columns = self._columns(payload, include_financials=include_financials)
        title = (
            humanize_label(payload.cohort_header.get("title")) or "SEC Precedent Comparison Matrix"
        )
        subtitle = (
            "FactSet/Bloomberg/CapIQ-ready structural precedent comps — clean tickers, 10-digit "
            "CIKs, native YYYY-MM-DD episode date windows, Episode State, Trajectory & 8-K "
            "Milestones, EDGAR trails, plus opt-in directional KB XBRL financials in Columns "
            "S:AA (blank = unmeasured)"
            if include_financials
            else "FactSet/Bloomberg/CapIQ-ready structural precedent comps — clean tickers (blank "
            "if delisted/unmapped), 10-digit CIKs, native YYYY-MM-DD episode date windows "
            "(Columns H:I), Episode State, Trajectory & 8-K Milestones, operational mechanics, "
            "and clickable EDGAR links"
        )
        write_sheet_banner(ws, theme, title=title, subtitle=subtitle, span_cols=len(columns))
        render_strategy_table(
            ws,
            theme,
            header_row=4,
            columns=columns,
            rows=payload.precedent_rows,
            font_size=10,
            enable_autofilter=True,
        )
        update_banner_subtitle_height(ws, subtitle, len(columns))
        return ws


# ── Universal Spine Sheet 3: SEC Filing Trail ────────────────────────────────


class FilingTrailSheet(WorkbookSheet):
    """Columns A..K chronological SEC milestone filing trail with 10-digit CIK & EDGAR links."""

    sheet_title = "SEC Filing Trail"

    def _columns(self, payload: WorkbookPayload) -> tuple[ColumnStrategy, ...]:
        arc_cik_map = payload.arc_cik_map
        return (
            TickerColumn(
                delisted_arc_ids=payload.delisted_arc_ids,
                delisted_ciks=payload.delisted_ciks,
                arc_cik_map=arc_cik_map,
            ),
            TextColumn(
                "CIK",
                lambda r: resolve_row_cik(r, fallback_by_arc_id=arc_cik_map),
                min_width=13,
                max_width=14,
                horizontal="center",
                wrap_text=False,
                number_format=FMT_TEXT,
            ),
            TextColumn(
                "Company",
                lambda r: clean_optional_str(r.get("company")),
                min_width=16,
                max_width=26,
            ),
            TextColumn(
                "Precedent Case",
                format_case_label,
                min_width=22,
                max_width=38,
            ),
            DateColumn(
                "Filing Date",
                lambda r: parse_excel_date(r.get("filing_date")),
            ),
            TextColumn(
                "Form & Section",
                format_form_and_milestone,
                min_width=16,
                max_width=28,
            ),
            TextColumn(
                "Stage",
                lambda r: humanize_label(r.get("stage_label")),
                min_width=13,
                max_width=18,
                horizontal="center",
                wrap_text=False,
            ),
            TextColumn(
                "Direction",
                lambda r: humanize_label(r.get("direction_label")),
                min_width=13,
                max_width=18,
                horizontal="center",
                wrap_text=False,
            ),
            TextColumn(
                "Disclosed Action",
                lambda r: clean_optional_str(r.get("action")),
                min_width=38,
                max_width=62,
            ),
            TextColumn(
                "Stated Motivation",
                lambda r: clean_optional_str(r.get("motivation")),
                min_width=34,
                max_width=56,
            ),
            HyperlinkColumn(
                "SEC Filing Link",
                lambda r: clean_optional_str(r.get("sec_url")),
                lambda r: (
                    clean_optional_str(r.get("accession_number"))
                    or clean_optional_str(r.get("form_and_section"))
                ),
                fallback_label="EDGAR Filing",
                min_width=20,
                max_width=26,
            ),
        )

    def render(
        self,
        wb: Workbook,
        payload: WorkbookPayload,
        theme: InstitutionalTheme,
        *,
        include_financials: bool = False,
    ) -> Worksheet:
        ws = wb.create_sheet(title=self.sheet_title)
        configure_institutional_sheet(ws, freeze_cell="D5")

        columns = self._columns(payload)
        subtitle = (
            "Chronological non-procedural SEC filing milestones backing the loaded "
            "precedent cases with 10-digit CIKs and direct EDGAR accession links"
        )
        write_sheet_banner(
            ws,
            theme,
            title="SEC Milestone Filing Provenance Trail",
            subtitle=subtitle,
            span_cols=len(columns),
        )
        render_strategy_table(
            ws,
            theme,
            header_row=4,
            columns=columns,
            rows=payload.filing_trail_rows,
            font_size=9,
            enable_autofilter=True,
        )
        update_banner_subtitle_height(ws, subtitle, len(columns))
        return ws


# ── Context Strategy 1: Disclosure Wire (Mode A Watchlist Triage, Sheet 1) ──


class DisclosureWireSheet(ContextSheetStrategy):
    """Placed as Sheet 1 when ``wire_rows`` is non-empty (Mode A watchlist triage)."""

    mode = "wire"
    sheet_title = "Disclosure Wire"
    sheet_position = 0

    def matches(self, payload: WorkbookPayload) -> bool:
        return bool(payload.wire_rows)

    def _columns(self, payload: WorkbookPayload) -> tuple[ColumnStrategy, ...]:
        arc_cik_map = payload.arc_cik_map
        return (
            TickerColumn(
                delisted_arc_ids=payload.delisted_arc_ids,
                delisted_ciks=payload.delisted_ciks,
                arc_cik_map=arc_cik_map,
            ),
            TextColumn(
                "CIK",
                lambda r: resolve_row_cik(r, fallback_by_arc_id=arc_cik_map),
                min_width=13,
                max_width=14,
                horizontal="center",
                wrap_text=False,
                number_format=FMT_TEXT,
            ),
            TextColumn(
                "Company",
                lambda r: clean_optional_str(r.get("company")),
                min_width=18,
                max_width=28,
            ),
            TextColumn(
                "Industry (SIC)",
                format_sic_industry,
                min_width=18,
                max_width=28,
            ),
            DateColumn(
                "Filing Date",
                lambda r: parse_excel_date(r.get("filing_date")),
            ),
            TextColumn(
                "Form & Section",
                lambda r: clean_optional_str(r.get("form_and_section")),
                min_width=16,
                max_width=24,
            ),
            BadgeColumn(
                "Stitch Status",
                lambda r: humanize_label(r.get("stitch_state")),
                STITCH_BADGES,
                min_width=16,
                max_width=20,
            ),
            TextColumn(
                "Strategic Play",
                lambda r: humanize_label(r.get("play_label")),
                min_width=18,
                max_width=26,
            ),
            TextColumn(
                "Execution Vehicle",
                lambda r: humanize_label(r.get("vehicle_label")),
                min_width=16,
                max_width=24,
            ),
            TextColumn(
                "Catalyst",
                lambda r: humanize_label(r.get("catalyst_label")),
                min_width=16,
                max_width=24,
            ),
            NumericInputColumn(
                "Cohort Precedents",
                wire_precedent_count,
                FMT_INT,
                min_width=16,
                max_width=19,
                display_hint="1,234",
            ),
            TextColumn(
                "Disclosed Action",
                lambda r: clean_optional_str(r.get("action")),
                min_width=38,
                max_width=62,
            ),
            TextColumn(
                "Stated Motivation",
                lambda r: clean_optional_str(r.get("motivation")),
                min_width=34,
                max_width=56,
            ),
            HyperlinkColumn(
                "SEC Filing Link",
                lambda r: clean_optional_str(r.get("sec_url")),
                lambda r: (
                    clean_optional_str(r.get("accession_number"))
                    or clean_optional_str(r.get("form_and_section"))
                ),
                fallback_label="EDGAR Filing",
                min_width=20,
                max_width=26,
            ),
        )

    def render(
        self,
        wb: Workbook,
        payload: WorkbookPayload,
        theme: InstitutionalTheme,
        *,
        include_financials: bool = False,
    ) -> Worksheet:
        ws = wb.create_sheet(title=self.sheet_title)
        configure_institutional_sheet(ws, freeze_cell="D5")

        columns = self._columns(payload)
        subtitle = (
            "Material recent SEC disclosures classified by 10-digit CIK, cohort stitch state, "
            "matched precedent depth, and direct EDGAR accession links"
        )
        write_sheet_banner(
            ws,
            theme,
            title="SEC Disclosure Wire — Recent Filing Situations & Cohort Triage",
            subtitle=subtitle,
            span_cols=len(columns),
        )
        render_strategy_table(
            ws,
            theme,
            header_row=4,
            columns=columns,
            rows=payload.wire_rows,
            font_size=10,
            enable_autofilter=True,
        )
        update_banner_subtitle_height(ws, subtitle, len(columns))
        return ws


# ── Context Strategy 2: Condition Scorecard (Mode B Subject Stress-Test, Sheet 3)


@dataclass(frozen=True)
class _AnchorMetricRowSpec:
    """Declarative row spec for the opt-in Subject Company Unpooled Financial Card."""

    label: str
    key: str
    number_format: str
    note: str

    def benchmark_rendered_cell(self, last_matrix_row: int, excel_row: int) -> RenderedCell:
        return RenderedCell(
            value=None,
            role=CellRole.BODY_TEXT,
            number_format=self.number_format,
        )


@dataclass(frozen=True)
class _BenchmarkedAnchorMetricRowSpec(_AnchorMetricRowSpec):
    """Opt-in anchor metric row paired with a live same-basis Precedent Matrix benchmark."""

    matrix_col: str

    def benchmark_rendered_cell(self, last_matrix_row: int, excel_row: int) -> RenderedCell:
        basis_col = MATRIX_COLS["period_basis"]
        formula = (
            f"=IFERROR(AVERAGEIFS('Precedent Matrix'!{self.matrix_col}$5:"
            f"{self.matrix_col}${last_matrix_row}, "
            f"'Precedent Matrix'!${basis_col}$5:${basis_col}${last_matrix_row}, C{excel_row}), \"\")"
        )
        return RenderedCell(
            value=formula,
            role=CellRole.CROSS_SHEET_FORMULA,
            number_format=self.number_format,
        )


class ConditionScorecardSheet(ContextSheetStrategy):
    """Placed as Sheet 3 when ``anchor_context`` or ``condition_rows`` is non-empty."""

    mode = "anchor"
    sheet_title = "Condition Scorecard"
    sheet_position = 2

    _CARD_HEADERS: tuple[tuple[str, str], ...] = (
        ("Subject Baseline Metric", "left"),
        ("Subject Value", "right"),
        ("Period Basis", "center"),
        ("Same-Basis Precedent Avg", "right"),
        ("Reporting Window & Definition", "left"),
    )

    _METRIC_SPECS: tuple[_AnchorMetricRowSpec, ...] = (
        _BenchmarkedAnchorMetricRowSpec(
            "Revenue ($M)",
            "revenue_m",
            FMT_CURRENCY_M,
            "Latest reported period revenue (USD millions, unpooled)",
            matrix_col=MATRIX_COLS["pre_rev"],
        ),
        _BenchmarkedAnchorMetricRowSpec(
            "Operating Margin",
            "operating_margin_ratio",
            FMT_PERCENT,
            "Operating income / revenue on locked period basis",
            matrix_col=MATRIX_COLS["pre_op_margin"],
        ),
        _AnchorMetricRowSpec(
            "Free Cash Flow ($M)",
            "fcf_m",
            FMT_CURRENCY_M,
            "Operating cash flow less capital expenditures (USD millions)",
        ),
        _BenchmarkedAnchorMetricRowSpec(
            "FCF Margin",
            "fcf_margin_ratio",
            FMT_PERCENT,
            "Free cash flow / revenue on locked period basis",
            matrix_col=MATRIX_COLS["pre_fcf_margin"],
        ),
        _AnchorMetricRowSpec(
            "Cash & Equivalents ($M)",
            "cash_m",
            FMT_CURRENCY_M,
            "Balance sheet cash and short-term investments (USD millions)",
        ),
        _AnchorMetricRowSpec(
            "Total Debt ($M)",
            "total_debt_m",
            FMT_CURRENCY_M,
            "Short-term plus long-term debt obligations (USD millions)",
        ),
        _AnchorMetricRowSpec(
            "Debt / Total Assets",
            "debt_to_assets_ratio",
            FMT_PERCENT,
            "Total debt / total assets balance-sheet leverage ratio",
        ),
    )

    _PROFILE_HEADERS: tuple[tuple[str, str], ...] = (
        ("Profile Attribute", "left"),
        ("Anchor Value", "left"),
        ("Identifier / Classification", "center"),
        ("Cohort Count", "right"),
        ("Terminal Join & Structural Reference", "left"),
    )

    _EMPTY_CONDITION_PLACEHOLDER: tuple[Mapping[str, Any], ...] = (
        {
            "condition": "Condition Transfer Pending Analyst Input",
            "precedent_benchmark": (
                "Inspect Episode State, Trajectory & 8-K Milestones in Precedent Matrix"
            ),
            "anchor_status": (
                "Pass --conditions-json <file> or populate enabling/blocking conditions directly"
            ),
            "verdict": "Unverified",
            "evidence": (
                "Compare anchor constraints against contrasting reversals, factual 8-K "
                "milestones, and direct vs. outside-industry comps in SEC Filing Trail."
            ),
        },
    )

    def matches(self, payload: WorkbookPayload) -> bool:
        return payload.anchor_context is not None or bool(payload.condition_rows)

    @staticmethod
    def _resolve_strategic_play(payload: WorkbookPayload) -> str:
        header = payload.cohort_header
        for key in ("strategic_play", "play_label", "mechanism"):
            val = header.get(key)
            if isinstance(val, Sequence) and not isinstance(val, (str, bytes)):
                cleaned = [humanize_label(v) for v in val if humanize_label(v)]
                if cleaned:
                    return ", ".join(cleaned[:2])
            else:
                cleaned_str = humanize_label(val)
                if cleaned_str is not None:
                    return cleaned_str
        plays = [
            lbl
            for row in payload.precedent_rows
            if (lbl := humanize_label(row.get("play_label"))) is not None
        ]
        if plays:
            return Counter(plays).most_common(1)[0][0]
        return "Multi-Mechanism Structural Cohort"

    def _render_anchor_structural_profile(
        self,
        ws: Worksheet,
        payload: WorkbookPayload,
        anchor: Mapping[str, Any],
        theme: InstitutionalTheme,
        *,
        start_row: int,
    ) -> tuple[int, list[tuple[int, tuple[tuple[int, str | None, bool], ...]]]]:
        last = payload.matrix_last_row
        company_col = MATRIX_COLS["company"]
        domain_col = MATRIX_COLS["domain"]

        ticker = format_clean_ticker(
            anchor,
            delisted_arc_ids=payload.delisted_arc_ids,
            delisted_ciks=payload.delisted_ciks,
            arc_cik_map=payload.arc_cik_map,
        )
        cik = resolve_row_cik(anchor)
        company = clean_optional_str(anchor.get("company") or anchor.get("company_name"))
        listing_status = resolve_listing_status(
            anchor,
            delisted_arc_ids=payload.delisted_arc_ids,
            delisted_ciks=payload.delisted_ciks,
            arc_cik_map=payload.arc_cik_map,
        )
        sic_code = clean_optional_str(anchor.get("sic_code"))
        sic_industry = format_sic_industry(anchor)
        baseline_ind = humanize_label(anchor.get("baseline_industry")) or "Unclassified"
        strategic_play = self._resolve_strategic_play(payload)
        full_cohort_size = optional_int(payload.cohort_header.get("total_matching_arcs"))

        write_subsection_banner(
            ws,
            theme,
            row=start_row,
            text="Anchor Structural Profile",
            span_cols=5,
        )
        write_navy_headers(
            ws,
            theme,
            row=start_row + 1,
            headers=self._PROFILE_HEADERS,
        )

        loaded_formula = f"=COUNTA('Precedent Matrix'!${company_col}$5:${company_col}${last})"
        direct_peer_formula = (
            f'=COUNTIF(\'Precedent Matrix\'!${domain_col}$5:${domain_col}${last}, "Direct Peer")'
        )
        outside_formula = (
            f"=COUNTIF('Precedent Matrix'!${domain_col}$5:${domain_col}${last}, "
            '"Outside-Industry")'
        )

        profile_rows: tuple[
            tuple[str, RenderedCell, RenderedCell, RenderedCell, str],
            ...,
        ] = (
            (
                "Subject Issuer & Ticker",
                RenderedCell(value=company or ticker or "Subject Anchor", bold=True),
                RenderedCell(value=ticker, number_format=FMT_TEXT, bold=ticker is not None),
                RenderedCell(
                    value=loaded_formula,
                    role=CellRole.CROSS_SHEET_FORMULA,
                    number_format=FMT_INT,
                    bold=True,
                ),
                "Loaded precedent comps in Precedent Matrix; join active ticker or 10-digit CIK",
            ),
            (
                "SEC CIK (10-Digit) & Listing",
                RenderedCell(
                    value=cik or "Unmapped",
                    number_format=FMT_TEXT,
                    bold=cik is not None,
                ),
                RenderedCell(
                    value=listing_status,
                    badge=LISTING_STATUS_BADGES.get(listing_status or ""),
                ),
                RenderedCell(
                    value=direct_peer_formula,
                    role=CellRole.CROSS_SHEET_FORMULA,
                    number_format=FMT_INT,
                ),
                "Direct Peer cases loaded; zero-padded 10-digit EDGAR Central Index Key",
            ),
            (
                "Industry (SIC) & Code",
                RenderedCell(value=sic_industry or "Unclassified"),
                RenderedCell(value=sic_code, number_format=FMT_TEXT),
                RenderedCell(
                    value=outside_formula,
                    role=CellRole.CROSS_SHEET_FORMULA,
                    number_format=FMT_INT,
                ),
                "Outside-Industry structural analogs loaded; primary SIC classification",
            ),
            (
                "Domain & Strategic Play",
                RenderedCell(value=baseline_ind),
                RenderedCell(value=strategic_play),
                RenderedCell(
                    value=full_cohort_size
                    if full_cohort_size is not None
                    else loaded_formula,
                    role=CellRole.INPUT_BLUE
                    if full_cohort_size is not None
                    else CellRole.CROSS_SHEET_FORMULA,
                    number_format=FMT_INT,
                ),
                "Full matching SEC cohort size backing the structural precedent play",
            ),
        )

        row_specs: list[tuple[int, tuple[tuple[int, str | None, bool], ...]]] = []
        for idx, (attr_label, val_cell, code_cell, count_cell, ref_note) in enumerate(profile_rows):
            r = start_row + 2 + idx
            zebra = (idx % 2) == 1
            apply_rendered_cell(
                ws,
                theme,
                row=r,
                col=1,
                rendered=RenderedCell(value=attr_label, bold=True),
                is_zebra=zebra,
            )
            apply_rendered_cell(
                ws,
                theme,
                row=r,
                col=2,
                rendered=val_cell,
                horizontal="left",
                is_zebra=zebra,
            )
            apply_rendered_cell(
                ws,
                theme,
                row=r,
                col=3,
                rendered=code_cell,
                horizontal="center",
                wrap_text=True,
                is_zebra=zebra,
            )
            apply_rendered_cell(
                ws,
                theme,
                row=r,
                col=4,
                rendered=count_cell,
                horizontal="right",
                wrap_text=False,
                is_zebra=zebra,
            )
            apply_rendered_cell(
                ws,
                theme,
                row=r,
                col=5,
                rendered=RenderedCell(value=ref_note),
                is_zebra=zebra,
            )
            row_specs.append(
                (
                    r,
                    (
                        (1, attr_label, True),
                        (2, clean_optional_str(val_cell.value), val_cell.bold),
                        (3, clean_optional_str(code_cell.value), code_cell.bold),
                        (5, ref_note, False),
                    ),
                )
            )

        last_profile_row = start_row + 1 + len(profile_rows)
        return last_profile_row, row_specs

    def _condition_columns(self) -> tuple[ColumnStrategy, ...]:
        return (
            TextColumn(
                "Transfer Condition",
                lambda r: clean_optional_str(r.get("condition")),
                min_width=24,
                max_width=32,
                bold=True,
            ),
            TextColumn(
                "Precedent Benchmark",
                lambda r: clean_optional_str(r.get("precedent_benchmark")),
                min_width=24,
                max_width=36,
            ),
            TextColumn(
                "Subject Anchor Status",
                lambda r: clean_optional_str(r.get("anchor_status")),
                min_width=24,
                max_width=36,
            ),
            BadgeColumn(
                "Transfer Verdict",
                lambda r: humanize_label(r.get("verdict")),
                VERDICT_BADGES,
                min_width=16,
                max_width=22,
            ),
            TextColumn(
                "Filing & Cohort Evidence",
                lambda r: clean_optional_str(r.get("evidence")),
                min_width=36,
                max_width=58,
            ),
        )

    def render(
        self,
        wb: Workbook,
        payload: WorkbookPayload,
        theme: InstitutionalTheme,
        *,
        include_financials: bool = False,
    ) -> Worksheet:
        ws = wb.create_sheet(title=self.sheet_title)
        configure_institutional_sheet(ws, freeze_cell=None)

        anchor: Mapping[str, Any] = payload.anchor_context or {}
        ticker = format_clean_ticker(
            anchor,
            delisted_arc_ids=payload.delisted_arc_ids,
            delisted_ciks=payload.delisted_ciks,
            arc_cik_map=payload.arc_cik_map,
        )
        cik = resolve_row_cik(anchor)
        company = clean_optional_str(anchor.get("company") or anchor.get("company_name"))
        sic_code = clean_optional_str(anchor.get("sic_code"))
        sic_industry = format_sic_industry(anchor)
        baseline_ind = humanize_label(anchor.get("baseline_industry"))

        entity_parts = [p for p in (ticker, company) if p]
        title_prefix = " — ".join(entity_parts) or "Subject Anchor"
        sic_display = (
            f"{sic_code} ({sic_industry})"
            if sic_code and sic_industry and sic_industry != f"SIC {sic_code}"
            else (sic_industry or sic_code or "Unclassified")
        )
        subtitle = (
            f"Ticker: {ticker or 'Unmapped'} | "
            f"CIK: {cik or 'Unmapped'} | "
            f"SIC: {sic_display} | "
            f"Domain: {baseline_ind or 'Unclassified'}"
        )
        write_sheet_banner(
            ws,
            theme,
            title=f"{title_prefix} | Precedent Condition Scorecard",
            subtitle=subtitle,
            span_cols=5,
        )

        last_profile_row, profile_row_specs = self._render_anchor_structural_profile(
            ws, payload, anchor, theme, start_row=4
        )
        profile_spacer_row = last_profile_row + 1
        ws.row_dimensions[profile_spacer_row].height = 10

        cond_banner_row = profile_spacer_row + 1
        write_subsection_banner(
            ws,
            theme,
            row=cond_banner_row,
            text="Precedent Condition Transfer Scorecard",
            span_cols=5,
        )
        effective_conditions = payload.condition_rows or self._EMPTY_CONDITION_PLACEHOLDER
        last_condition_row = render_strategy_table(
            ws,
            theme,
            header_row=cond_banner_row + 1,
            columns=self._condition_columns(),
            rows=effective_conditions,
            font_size=10,
            enable_autofilter=False,
        )

        # Size Anchor Structural Profile header & rows against settled 5-column widths
        update_header_row_height(ws, 5, [hdr for hdr, _align in self._PROFILE_HEADERS])
        size_wrapped_rows(ws, profile_row_specs, font_size=10, min_height=22.0)

        if include_financials:
            spacer_row = last_condition_row + 1
            ws.row_dimensions[spacer_row].height = 10
            card_start_row = spacer_row + 1
            card_row_specs = self._render_optional_kb_financial_card(
                ws, payload, anchor, theme, start_row=card_start_row
            )
            update_header_row_height(
                ws, card_start_row + 1, [hdr for hdr, _align in self._CARD_HEADERS]
            )
            size_wrapped_rows(ws, card_row_specs, font_size=10, min_height=22.0)

        update_banner_subtitle_height(ws, subtitle, 5)
        return ws

    def _render_optional_kb_financial_card(
        self,
        ws: Worksheet,
        payload: WorkbookPayload,
        anchor: Mapping[str, Any],
        theme: InstitutionalTheme,
        *,
        start_row: int,
    ) -> list[tuple[int, tuple[tuple[int, str | None, bool], ...]]]:
        last = payload.matrix_last_row
        period_basis = clean_optional_str(anchor.get("period_basis"))
        latest_period = clean_optional_str(anchor.get("latest_period"))

        write_subsection_banner(
            ws,
            theme,
            row=start_row,
            text=(
                "Optional KB XBRL Subject Financial Snapshot "
                "(Directional Context — Strictly Unpooled Period Basis)"
            ),
            span_cols=5,
        )
        write_navy_headers(
            ws,
            theme,
            row=start_row + 1,
            headers=self._CARD_HEADERS,
        )

        window_prefix = f"{latest_period}: " if latest_period else ""
        card_row_specs: list[tuple[int, tuple[tuple[int, str | None, bool], ...]]] = []
        for idx, spec in enumerate(self._METRIC_SPECS):
            r = start_row + 2 + idx
            zebra = (idx % 2) == 1
            metric_val = optional_number(anchor.get(spec.key))
            bench_cell = spec.benchmark_rendered_cell(last, r)
            window_note = f"{window_prefix}{spec.note}"

            apply_rendered_cell(
                ws,
                theme,
                row=r,
                col=1,
                rendered=RenderedCell(value=spec.label, bold=True),
                is_zebra=zebra,
            )
            apply_rendered_cell(
                ws,
                theme,
                row=r,
                col=2,
                rendered=RenderedCell(
                    value=metric_val,
                    role=CellRole.INPUT_BLUE,
                    number_format=spec.number_format,
                ),
                horizontal="right",
                wrap_text=False,
                is_zebra=zebra,
            )
            apply_rendered_cell(
                ws,
                theme,
                row=r,
                col=3,
                rendered=RenderedCell(value=period_basis),
                horizontal="center",
                wrap_text=False,
                is_zebra=zebra,
            )
            apply_rendered_cell(
                ws,
                theme,
                row=r,
                col=4,
                rendered=bench_cell,
                horizontal="right",
                wrap_text=False,
                is_zebra=zebra,
            )
            apply_rendered_cell(
                ws,
                theme,
                row=r,
                col=5,
                rendered=RenderedCell(value=window_note),
                is_zebra=zebra,
            )
            card_row_specs.append((r, ((1, spec.label, True), (5, window_note, False))))

        return card_row_specs


# Backward-compatible class alias for callers importing the legacy symbol.
AnchorScorecardSheet = ConditionScorecardSheet


# ── Context Strategy 3: Sector Breakdown (Mode C Top-Down Sweep, Sheet 3) ───


class SectorBreakdownSheet(ContextSheetStrategy):
    """Placed as Sheet 3 on anchor-less Mode C sweeps with live ``=COUNTIFS`` formulas."""

    mode = "sweep"
    sheet_title = "Sector Breakdown"
    sheet_position = 2

    def matches(self, payload: WorkbookPayload) -> bool:
        return True

    @staticmethod
    def _distinct_sectors(precedent_rows: Sequence[Mapping[str, Any]]) -> list[str]:
        counts: Counter[str] = Counter(filter(None, map(format_sic_industry, precedent_rows)))
        ordered = sorted(counts.items(), key=lambda item: (-item[1], item[0]))
        return [sector for sector, _cnt in ordered]

    def _columns(self, last_matrix_row: int, total_row: int) -> tuple[ColumnStrategy, ...]:
        ind_col = MATRIX_COLS["sic_industry"]
        state_col = MATRIX_COLS["episode_state"]
        traj_col = MATRIX_COLS["trajectory_milestones"]
        listing_col = MATRIX_COLS["listing_status"]
        ind_range = f"'Precedent Matrix'!${ind_col}$5:${ind_col}${last_matrix_row}"
        state_range = f"'Precedent Matrix'!${state_col}$5:${state_col}${last_matrix_row}"
        traj_range = f"'Precedent Matrix'!${traj_col}$5:${traj_col}${last_matrix_row}"
        listing_range = f"'Precedent Matrix'!${listing_col}$5:${listing_col}${last_matrix_row}"
        return (
            TextColumn(
                "Industry (SIC)",
                lambda r: clean_optional_str(r.get("industry")),
                min_width=24,
                max_width=38,
                bold=True,
            ),
            FormulaColumn(
                "Cases",
                lambda _r, row_idx: f"=COUNTIFS({ind_range}, $A{row_idx})",
                role=CellRole.CROSS_SHEET_FORMULA,
                number_format=FMT_INT,
                min_width=12,
                max_width=15,
            ),
            FormulaColumn(
                "Matrix Share",
                lambda _r, row_idx: f'=IFERROR(B{row_idx}/$B${total_row},"")',
                role=CellRole.SAME_SHEET_FORMULA,
                number_format=FMT_PERCENT,
                min_width=14,
                max_width=16,
            ),
            FormulaColumn(
                "Active (<12m)",
                lambda _r, row_idx: (
                    f'=COUNTIFS({ind_range}, $A{row_idx}, {state_range}, "{EPISODE_STATE_ACTIVE}")'
                ),
                role=CellRole.CROSS_SHEET_FORMULA,
                number_format=FMT_INT,
                min_width=15,
                max_width=18,
            ),
            FormulaColumn(
                "Dormant (>12m)",
                lambda _r, row_idx: (
                    f'=COUNTIFS({ind_range}, $A{row_idx}, {state_range}, "{EPISODE_STATE_DORMANT}")'
                ),
                role=CellRole.CROSS_SHEET_FORMULA,
                number_format=FMT_INT,
                min_width=16,
                max_width=19,
            ),
            FormulaColumn(
                "Reversed / Wind-Down",
                lambda _r, row_idx: (
                    f'=COUNTIFS({ind_range}, $A{row_idx}, {state_range}, "{EPISODE_STATE_REVERSED}")+'
                    f'COUNTIFS({ind_range}, $A{row_idx}, {state_range}, "{EPISODE_STATE_WINDDOWN}")'
                ),
                role=CellRole.CROSS_SHEET_FORMULA,
                number_format=FMT_INT,
                min_width=20,
                max_width=24,
            ),
            FormulaColumn(
                "Merged / 8-K Event",
                lambda _r, row_idx: (
                    f'=COUNTIFS({ind_range}, $A{row_idx}, {state_range}, "{EPISODE_STATE_MERGED}")+'
                    f'COUNTIFS({ind_range}, $A{row_idx}, {state_range}, "{EPISODE_STATE_8K}")'
                ),
                role=CellRole.CROSS_SHEET_FORMULA,
                number_format=FMT_INT,
                min_width=18,
                max_width=22,
            ),
            FormulaColumn(
                "8-K Milestones",
                lambda _r, row_idx: (
                    f'=COUNTIFS({ind_range}, $A{row_idx}, {traj_range}, "*8-K*")'
                ),
                role=CellRole.CROSS_SHEET_FORMULA,
                number_format=FMT_INT,
                min_width=15,
                max_width=18,
            ),
            FormulaColumn(
                "Delisted / Acquired",
                lambda _r, row_idx: (
                    f'=COUNTIFS({ind_range}, $A{row_idx}, {listing_range}, '
                    f'"{LISTING_DELISTED_LABEL}")'
                ),
                role=CellRole.CROSS_SHEET_FORMULA,
                number_format=FMT_INT,
                min_width=18,
                max_width=22,
            ),
        )

    def render(
        self,
        wb: Workbook,
        payload: WorkbookPayload,
        theme: InstitutionalTheme,
        *,
        include_financials: bool = False,
    ) -> Worksheet:
        ws = wb.create_sheet(title=self.sheet_title)
        configure_institutional_sheet(ws, freeze_cell="B5")

        sectors = self._distinct_sectors(payload.precedent_rows)
        sector_records = [{"industry": name} for name in sectors]
        row_count = max(1, len(sector_records))
        total_row = 5 + row_count
        columns = self._columns(payload.matrix_last_row, total_row)

        subtitle = (
            "Live cross-sheet Episode State, factual 8-K milestone, and delisting counts across "
            "distinct SIC industries represented in the Precedent Matrix"
        )
        write_sheet_banner(
            ws,
            theme,
            title="Cross-Sector Precedent Distribution by SIC Industry",
            subtitle=subtitle,
            span_cols=len(columns),
        )
        last_data_row = render_strategy_table(
            ws,
            theme,
            header_row=4,
            columns=columns,
            rows=sector_records,
            font_size=10,
            enable_autofilter=True,
        )
        update_banner_subtitle_height(ws, subtitle, len(columns))

        apply_rendered_cell(
            ws,
            theme,
            row=total_row,
            col=1,
            rendered=RenderedCell(value="Total Classified Sector Cases", bold=True),
            is_summary=True,
        )
        summary_specs: tuple[tuple[int, str, str], ...] = (
            (2, f"=SUM(B5:B{last_data_row})", FMT_INT),
            (3, f'=IF($B${total_row}>0,SUM(C5:C{last_data_row}),"")', FMT_PERCENT),
            (4, f"=SUM(D5:D{last_data_row})", FMT_INT),
            (5, f"=SUM(E5:E{last_data_row})", FMT_INT),
            (6, f"=SUM(F5:F{last_data_row})", FMT_INT),
            (7, f"=SUM(G5:G{last_data_row})", FMT_INT),
            (8, f"=SUM(H5:H{last_data_row})", FMT_INT),
            (9, f"=SUM(I5:I{last_data_row})", FMT_INT),
        )
        for col_idx, sum_formula, num_fmt in summary_specs:
            apply_rendered_cell(
                ws,
                theme,
                row=total_row,
                col=col_idx,
                rendered=RenderedCell(
                    value=sum_formula,
                    role=CellRole.SAME_SHEET_FORMULA,
                    number_format=num_fmt,
                    bold=True,
                ),
                horizontal="right",
                wrap_text=False,
                is_summary=True,
            )
        ws.row_dimensions[total_row].height = 22
        return ws


# ── Strategy Registry & Workbook Compiler ───────────────────────────────────

CONTEXT_STRATEGY_REGISTRY: tuple[ContextSheetStrategy, ...] = (
    DisclosureWireSheet(),
    ConditionScorecardSheet(),
    SectorBreakdownSheet(),
)


def select_context_strategy(payload: WorkbookPayload) -> ContextSheetStrategy:
    """Select the governing polymorphic ``ContextSheetStrategy`` from the registry."""
    return next(strategy for strategy in CONTEXT_STRATEGY_REGISTRY if strategy.matches(payload))


class PrecedentWorkbookCompiler:
    """Deterministic 4-sheet institutional Precedent Matrix ``.xlsx`` compiler."""

    def __init__(
        self,
        *,
        strategies: Sequence[ContextSheetStrategy] = CONTEXT_STRATEGY_REGISTRY,
        include_financials: bool = False,
    ) -> None:
        self._strategies = tuple(strategies)
        self._include_financials = include_financials

    def select_strategy(self, payload: WorkbookPayload) -> ContextSheetStrategy:
        return next(strategy for strategy in self._strategies if strategy.matches(payload))

    def compile(
        self,
        payload: WorkbookPayload,
        *,
        include_financials: bool | None = None,
    ) -> Workbook:
        render_financials = (
            self._include_financials if include_financials is None else include_financials
        )
        wb = Workbook()
        placeholder_sheet = wb.worksheets[0]

        theme = InstitutionalTheme()
        context_sheet = self.select_strategy(payload)
        ordered_sheets: list[WorkbookSheet] = [
            CohortSummarySheet(),
            PrecedentMatrixSheet(),
            FilingTrailSheet(),
        ]
        ordered_sheets.insert(context_sheet.sheet_position, context_sheet)

        for sheet_spec in ordered_sheets:
            sheet_spec.render(wb, payload, theme, include_financials=render_financials)

        wb.remove(placeholder_sheet)

        wb.properties.creator = "Slinky Precedent Compiler"
        wb.properties.lastModifiedBy = "Slinky Precedent Compiler"
        wb.properties.created = DETERMINISTIC_CREATED_AT
        wb.properties.modified = DETERMINISTIC_CREATED_AT
        return wb


# ── Deterministic Byte-Identical XLSX Serializer ────────────────────────────

_CREATED_TAG_RE = re.compile(r"(<(?:[\w]+:)?created\b[^>]*>).*?(</(?:[\w]+:)?created>)")
_MODIFIED_TAG_RE = re.compile(r"(<(?:[\w]+:)?modified\b[^>]*>).*?(</(?:[\w]+:)?modified>)")


def _canonicalize_core_xml(xml_bytes: bytes) -> bytes:
    text = xml_bytes.decode("utf-8")
    text = _CREATED_TAG_RE.sub(rf"\g<1>{_DETERMINISTIC_ISO_UTC}\g<2>", text)
    text = _MODIFIED_TAG_RE.sub(rf"\g<1>{_DETERMINISTIC_ISO_UTC}\g<2>", text)
    return text.encode("utf-8")


def serialize_deterministic_workbook(wb: Workbook) -> bytes:
    """Serialize ``wb`` into byte-identical ``.xlsx`` archive bytes across runs."""
    wb.properties.created = DETERMINISTIC_CREATED_AT
    wb.properties.modified = DETERMINISTIC_CREATED_AT

    raw_buffer = io.BytesIO()
    wb.save(raw_buffer)

    canonical_buffer = io.BytesIO()
    with (
        zipfile.ZipFile(io.BytesIO(raw_buffer.getvalue()), mode="r") as src_zip,
        zipfile.ZipFile(
            canonical_buffer,
            mode="w",
            compression=zipfile.ZIP_DEFLATED,
            compresslevel=6,
        ) as dst_zip,
    ):
        for filename in sorted(src_zip.namelist()):
            entry_bytes = src_zip.read(filename)
            if filename == "docProps/core.xml":
                entry_bytes = _canonicalize_core_xml(entry_bytes)
            info = zipfile.ZipInfo(filename=filename, date_time=_DETERMINISTIC_ZIP_TIMESTAMP)
            info.compress_type = zipfile.ZIP_DEFLATED
            info.external_attr = 0o600 << 16
            dst_zip.writestr(info, entry_bytes)

    return canonical_buffer.getvalue()


# ── Public Library Functions ─────────────────────────────────────────────────


def compile_precedent_workbook(
    payload: Mapping[str, Any],
    *,
    condition_rows: Sequence[Mapping[str, Any]] | Mapping[str, Any] | None = None,
    include_financials: bool = False,
    allow_multi_arc_per_issuer: bool = False,
) -> Workbook:
    """Compile an in-memory ``openpyxl.Workbook`` from a ``matrix_export`` payload."""
    normalized = normalize_workbook_payload(
        payload,
        condition_rows=condition_rows,
        allow_multi_arc_per_issuer=allow_multi_arc_per_issuer,
    )
    compiler = PrecedentWorkbookCompiler(include_financials=include_financials)
    return compiler.compile(normalized)


def compile_precedent_workbook_bytes(
    payload: Mapping[str, Any],
    *,
    condition_rows: Sequence[Mapping[str, Any]] | Mapping[str, Any] | None = None,
    include_financials: bool = False,
    allow_multi_arc_per_issuer: bool = False,
) -> bytes:
    """Compile deterministic byte-identical ``.xlsx`` bytes from ``payload``."""
    wb = compile_precedent_workbook(
        payload,
        condition_rows=condition_rows,
        include_financials=include_financials,
        allow_multi_arc_per_issuer=allow_multi_arc_per_issuer,
    )
    return serialize_deterministic_workbook(wb)


def build_precedent_workbook(
    payload: Mapping[str, Any],
    output_path: str | Path,
    *,
    condition_rows: Sequence[Mapping[str, Any]] | Mapping[str, Any] | None = None,
    include_financials: bool = False,
    allow_multi_arc_per_issuer: bool = False,
) -> dict[str, Any]:
    """Compile and write deterministic ``.xlsx`` workbook to ``output_path``."""
    normalized = normalize_workbook_payload(
        payload,
        condition_rows=condition_rows,
        allow_multi_arc_per_issuer=allow_multi_arc_per_issuer,
    )
    compiler = PrecedentWorkbookCompiler(include_financials=include_financials)
    strategy = compiler.select_strategy(normalized)
    wb = compiler.compile(normalized)
    xlsx_bytes = serialize_deterministic_workbook(wb)

    out = Path(output_path)
    out.parent.mkdir(parents=True, exist_ok=True)
    out.write_bytes(xlsx_bytes)

    return {
        "output": str(out),
        "mode": strategy.mode,
        "context_sheet": strategy.sheet_title,
        "sheets": list(wb.sheetnames),
        "include_financials": include_financials,
        "precedent_count": len(normalized.precedent_rows),
        "dropped_count": normalized.dropped_count,
        "dropped_arc_ids": list(normalized.dropped_arc_ids),
        "filing_trail_count": len(normalized.filing_trail_rows),
        "condition_count": len(normalized.condition_rows),
        "wire_count": len(normalized.wire_rows),
        "bytes_written": len(xlsx_bytes),
    }


# ── Standalone CLI Entrypoint ────────────────────────────────────────────────


def _read_json_input(path_or_dash: str) -> Any:
    if path_or_dash == "-":
        raw_stdin = sys.stdin.buffer.read().decode("utf-8-sig")
        return json.loads(raw_stdin)
    return json.loads(Path(path_or_dash).read_text(encoding="utf-8-sig"))


def build_arg_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="build_precedent_workbook",
        description=(
            "Compile a deterministic 4-sheet FactSet/Bloomberg/CapIQ-ready structural "
            "Precedent Matrix .xlsx workbook from Slinky KB matrix_export or wire_rows JSON."
        ),
    )
    parser.add_argument(
        "--input",
        required=True,
        help="Path to input JSON file (or '-' to read JSON from stdin).",
    )
    parser.add_argument(
        "--output",
        required=True,
        help="Destination .xlsx path to write.",
    )
    parser.add_argument(
        "--conditions-json",
        default=None,
        help="Optional path to JSON file containing condition_rows for Condition Scorecard.",
    )
    parser.add_argument(
        "--include-financials",
        action="store_true",
        default=False,
        help=(
            "Opt in to supplemental KB XBRL directional financial columns/sections "
            "(strictly unpooled FY vs. Standalone Q; disabled by default)."
        ),
    )
    parser.add_argument(
        "--allow-multi-arc-per-issuer",
        action="store_true",
        default=False,
        help=(
            "Deduplicate strictly by arc_id rather than collapsing multiple distinct "
            "episodes per company (enabled automatically for curated arcs/arc_details payloads)."
        ),
    )
    return parser


def main(argv: Sequence[str] | None = None) -> int:
    parser = build_arg_parser()
    args = parser.parse_args(argv)
    try:
        raw_payload = _read_json_input(args.input)
        extra_conditions = _read_json_input(args.conditions_json) if args.conditions_json else None
        summary = build_precedent_workbook(
            raw_payload,
            args.output,
            condition_rows=extra_conditions,
            include_financials=args.include_financials,
            allow_multi_arc_per_issuer=args.allow_multi_arc_per_issuer,
        )
    except Exception as exc:
        print(f"Error: {exc}", file=sys.stderr)
        return 1

    print(json.dumps(summary))
    return 0


__all__ = [
    "BADGE_ADVERSE",
    "BADGE_DELISTED",
    "BADGE_EXPANDED",
    "BADGE_NEUTRAL",
    "BADGE_OUTSIDE_DOMAIN",
    "BADGE_PIVOT",
    "COLOR_BORDER_SUBTLE",
    "COLOR_BORDER_SUMMARY",
    "COLOR_CROSS_SHEET_GREEN",
    "COLOR_FORMULA_BLACK",
    "COLOR_HEADER_TEXT",
    "COLOR_HYPERLINK_BLUE",
    "COLOR_INPUT_BLUE",
    "COLOR_NAVY_HEADER_BG",
    "COLOR_SUBSECTION_BG",
    "COLOR_SUBTITLE",
    "COLOR_TITLE",
    "COLOR_WHITE_BG",
    "COLOR_ZEBRA_BG",
    "CONTEXT_STRATEGY_REGISTRY",
    "DELISTED_TICKER_LABEL",
    "DETERMINISTIC_CREATED_AT",
    "DOMAIN_BADGES",
    "DOMAIN_CANONICAL_ROWS",
    "DOMAIN_DIRECT_PEER",
    "DOMAIN_OUTSIDE_INDUSTRY",
    "DOMAIN_SMALL_SCALE",
    "EPISODE_STATE_8K",
    "EPISODE_STATE_ACTIVE",
    "EPISODE_STATE_BADGES",
    "EPISODE_STATE_CANONICAL_ROWS",
    "EPISODE_STATE_DORMANT",
    "EPISODE_STATE_MERGED",
    "EPISODE_STATE_REVERSED",
    "EPISODE_STATE_WINDDOWN",
    "FMT_BPS_DELTA",
    "FMT_CURRENCY_M",
    "FMT_INT",
    "FMT_ISO_DATE",
    "FMT_PERCENT",
    "FMT_TEXT",
    "FONT_FAMILY",
    "LISTING_ACQUIRED_DELISTED_LABEL",
    "LISTING_ACTIVE_LABEL",
    "LISTING_ACTIVE_POST_CH11_LABEL",
    "LISTING_BANKRUPT_DELISTED_LABEL",
    "LISTING_DELISTED_LABEL",
    "LISTING_DELISTED_ONLY_LABEL",
    "LISTING_STATUS_BADGES",
    "LISTING_STATUS_CANONICAL_ROWS",
    "MATRIX_COLS",
    "STITCH_BADGES",
    "VERDICT_BADGES",
    "AnchorScorecardSheet",
    "BadgeColumn",
    "BadgePalette",
    "CellRole",
    "CohortSummarySheet",
    "ColumnStrategy",
    "ConditionScorecardSheet",
    "ContextSheetStrategy",
    "DateColumn",
    "DisclosureWireSheet",
    "FilingTrailSheet",
    "FormulaColumn",
    "HyperlinkColumn",
    "InstitutionalTheme",
    "NumericInputColumn",
    "PrecedentMatrixSheet",
    "PrecedentWorkbookCompiler",
    "RenderedCell",
    "SectorBreakdownSheet",
    "TextColumn",
    "TickerColumn",
    "WorkbookPayload",
    "WorkbookSheet",
    "build_arg_parser",
    "build_hyperlink_formula",
    "build_precedent_workbook",
    "clean_optional_str",
    "compile_precedent_workbook",
    "compile_precedent_workbook_bytes",
    "compress_trajectory_sequence",
    "effective_period_basis",
    "estimate_wrapped_line_count",
    "estimate_wrapped_row_height",
    "extract_cik_from_url",
    "format_case_label",
    "format_clean_ticker",
    "format_form_and_milestone",
    "format_operational_mechanics",
    "format_sic_industry",
    "format_ticker_display",
    "format_trajectory_and_milestones",
    "humanize_label",
    "main",
    "normalize_cik",
    "normalize_factual_milestones",
    "normalize_workbook_payload",
    "optional_int",
    "optional_number",
    "parse_excel_date",
    "resolve_domain_label",
    "resolve_episode_state",
    "resolve_listing_status",
    "resolve_row_cik",
    "select_context_strategy",
    "serialize_deterministic_workbook",
]


if __name__ == "__main__":
    raise SystemExit(main())
