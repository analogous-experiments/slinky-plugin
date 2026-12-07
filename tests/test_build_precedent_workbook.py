"""Comprehensive unit, formula, CLI, and compliance tests for build_precedent_workbook.py."""

from __future__ import annotations

import io
import json
import re
import subprocess
import sys
from datetime import date, datetime
from pathlib import Path
from typing import Any

import openpyxl
import pytest
from openpyxl.worksheet.formula import ArrayFormula

PLUGIN_ROOT = Path(__file__).resolve().parents[1]
SCRIPT_PATH = PLUGIN_ROOT / "skills" / "research" / "scripts" / "build_precedent_workbook.py"
SKILL_MD_PATH = PLUGIN_ROOT / "skills" / "research" / "SKILL.md"
README_MD_PATH = PLUGIN_ROOT / "README.md"

sys.path.insert(0, str(SCRIPT_PATH.parent))
import build_precedent_workbook as bpw  # noqa: E402


_FORBIDDEN_SYNTHETIC_OUTCOME_HEADERS = (
    "Loaded Matrix Outcome",
    "Cohort Outcome Group",
    "Expanded / Succeeded",
    "Failed / Abandoned",
    "Merged / Ongoing",
    "Operational Mechanics & Outcome",
)

_FORBIDDEN_HEADER_EXACT = {
    "outcome",
    "success",
    "succeeded",
    "expanded",
    "pivot",
    "pivoted",
    "failure",
    "failed",
    "abandoned",
}


def _sample_precedent_rows() -> list[dict[str, Any]]:
    return [
        {
            "arc_id": 101,
            "ticker": "TYL",
            "clean_ticker": "TYL",
            "cik": "860731",
            "listing_status": "Active",
            "company": "Tyler Technologies, Inc.",
            "sic_code": "7372",
            "sic_industry": "Prepackaged Software",
            "domain_label": "Direct Peer",
            "start_date": "2023-02-15",
            "end_date": "2026-03-01",
            "case_label": "Cloud Subscription Pricing Transition",
            "play_label": "pricing_strategy_change",
            "vehicle_label": "organic_product_shift",
            "catalyst_label": "cloud_migration",
            "episode_state": "Active (<12m)",
            "trajectory_shape": "Expansion (steady)",
            "has_reversal": False,
            "factual_milestones": [],
            "trajectory_and_milestones": "Expansion (steady)",
            "outcome_summary": "Migrated legacy maintenance contracts to multi-year SaaS pricing.",
            "sec_filing_count": 6,
            "period_basis": "FY",
            "pre_revenue_m": 1850.2,
            "post_revenue_m": 2137.8,
            "pre_op_margin_ratio": 0.112,
            "post_op_margin_ratio": 0.148,
            "pre_fcf_margin_ratio": 0.195,
            "post_fcf_margin_ratio": 0.241,
            "primary_filing_form": "10-K",
            "primary_filing_date": "2026-02-19",
            "primary_accession": "0000860731-26-000014",
            "primary_sec_url": "https://www.sec.gov/Archives/edgar/data/860731/000086073126000014/tyl-20251231.htm",
        },
        {
            "arc_id": 202,
            "ticker": "DELISTED",
            "clean_ticker": None,
            "is_defunct": True,
            "cik": "0000877890",
            "listing_status": "Delisted / Acquired",
            "company": "Citrix Systems, Inc.",
            "sic_code": "7372",
            "sic_industry": "Prepackaged Software",
            "domain_label": "Direct Peer",
            "start_date": "2019-10-01",
            "end_date": "2022-09-30",
            "case_label": "Workspace Subscription Repricing (Pivot)",
            "play_label": "pricing_strategy_change",
            "vehicle_label": "m_and_a_transaction",
            "catalyst_label": "cost_pressure",
            "episode_state": "Merged / Acquired",
            "trajectory_shape": "Expansion → Contraction (reversed)",
            "has_reversal": True,
            "factual_milestones": [
                "8-K 2.05 Restructuring",
                "8-K 5.01 Change of Control",
            ],
            "outcome_summary": "Pivot: Repriced perpetual licenses then taken private by Vista/Elliott.",
            "sec_filing_count": 9,
            "period_basis": "FY",
            "pre_revenue_m": 3010.0,
            "post_revenue_m": None,
            "pre_op_margin_ratio": 0.181,
            "post_op_margin_ratio": None,
            "pre_fcf_margin_ratio": 0.220,
            "post_fcf_margin_ratio": None,
            "primary_filing_form": "8-K",
            "primary_filing_date": "2022-09-30",
            "primary_accession": "0000877890-22-000081",
            "primary_sec_url": "https://www.sec.gov/Archives/edgar/data/877890/000087789022000081/ctxs-8k.htm",
        },
        {
            "arc_id": 303,
            "ticker": "SSD",
            "clean_ticker": "SSD",
            "cik": "0000920371",
            "listing_status": "Active",
            "company": "Simpson Manufacturing Co., Inc.",
            "sic_code": "3420",
            "sic_industry": "Cutlery, Handtools & General Hardware",
            "domain_label": "Outside-Industry",
            "start_date": "2022-04-01",
            "end_date": "2025-11-03",
            "case_label": "Steel Input Surcharge & List Price Reset",
            "play_label": "pricing_strategy_change",
            "vehicle_label": "commercial_restructuring",
            "catalyst_label": "cost_pressure",
            "episode_state": "Factual 8-K Event",
            "trajectory_shape": "Defensive → Expansion (inflected)",
            "has_reversal": False,
            "factual_milestones": ["8-K 2.01 M&A/Disposition"],
            "outcome_summary": "Passed through raw-material inflation via tiered list-price increases.",
            "sec_filing_count": 5,
            "period_basis": "Standalone Q",
            "pre_revenue_m": 512.0,
            "post_revenue_m": 588.4,
            "pre_op_margin_ratio": 0.190,
            "post_op_margin_ratio": 0.215,
            "pre_fcf_margin_ratio": 0.120,
            "post_fcf_margin_ratio": 0.155,
            "primary_filing_form": "10-Q",
            "primary_filing_date": "2025-11-03",
            "primary_accession": "0000920371-25-000044",
            "primary_sec_url": None,
        },
        {
            "arc_id": 404,
            "ticker": "SPIR",
            "clean_ticker": "SPIR",
            "cik": "0001816017",
            "listing_status": "Active",
            "company": "Spire Global, Inc.",
            "sic_code": "3760",
            "sic_industry": "Guided Missiles & Space Vehicles",
            "domain_label": "Outside-Industry",
            "start_date": "2022-01-10",
            "end_date": "2024-03-14",
            "case_label": "Tiered Maritime Analytics Repricing",
            "play_label": "pricing_strategy_change",
            "vehicle_label": "organizational_restructuring",
            "catalyst_label": "liquidity_pressure",
            "episode_state": "Reversed / Unwound",
            "trajectory_shape": "Expansion → Contraction (reversed)",
            "has_reversal": True,
            "factual_milestones": ["8-K 2.06 Impairment"],
            "outcome_summary": "Reversed bundled pricing after churn spike and impairment charge.",
            "sec_filing_count": 2,
            "period_basis": "FY",
            "basis_mismatch": True,
            "pre_revenue_m": 80.4,
            "post_revenue_m": 105.7,
            "pre_op_margin_ratio": -0.62,
            "post_op_margin_ratio": -0.38,
            "pre_fcf_margin_ratio": -0.71,
            "post_fcf_margin_ratio": -0.25,
            "primary_filing_form": "8-K",
            "primary_filing_date": "2024-03-14",
            "primary_accession": "0001816017-24-000022",
            "primary_sec_url": "https://www.sec.gov/Archives/edgar/data/1816017/000181601724000022/spir-8k.htm",
        },
        {
            "arc_id": 505,
            "ticker": "OLDX",
            "clean_ticker": "OLDX",
            "cik": "0001234567",
            "listing_status": "Active",
            "company": "Legacy Dormant Corp.",
            "sic_code": "7372",
            "sic_industry": "Prepackaged Software",
            "domain_label": "Direct Peer",
            "start_date": "2020-01-15",
            "end_date": "2022-02-01",
            "case_label": "Seat-Based Renewal Uplift",
            "play_label": "pricing_strategy_change",
            "vehicle_label": "organic_product_shift",
            "catalyst_label": "margin_expansion",
            "episode_state": "Dormant (>12m)",
            "trajectory_shape": None,
            "trajectory_sequence": (
                "Expansion → Expansion → Neutral → Expansion → Neutral → "
                "Contraction → Neutral → Expansion → Neutral → Expansion"
            ),
            "has_reversal": False,
            "factual_milestones": [],
            "outcome_summary": "No subsequent SEC updates after 2022 renewal cycle.",
            "sec_filing_count": 4,
            "period_basis": "FY",
            "pre_revenue_m": None,
            "post_revenue_m": None,
            "pre_op_margin_ratio": None,
            "post_op_margin_ratio": None,
            "pre_fcf_margin_ratio": None,
            "post_fcf_margin_ratio": None,
            "primary_filing_form": "10-K",
            "primary_filing_date": "2022-02-01",
            "primary_accession": "0001234567-22-000008",
            "primary_sec_url": "https://www.sec.gov/Archives/edgar/data/1234567/000123456722000008/oldx-10k.htm",
        },
        {
            "arc_id": 606,
            "ticker": None,
            "clean_ticker": None,
            "is_defunct": True,
            "cik": "0001814329",
            "listing_status": "Delisted / Acquired",
            "company": "Astra Space, Inc.",
            "sic_code": "3760",
            "sic_industry": "Guided Missiles & Space Vehicles",
            "domain_label": "Outside-Industry",
            "start_date": "2022-08-04",
            "end_date": "2024-03-07",
            "case_label": "Launch Pricing Overhaul",
            "play_label": "pricing_strategy_change",
            "vehicle_label": "asset_divestiture",
            "catalyst_label": "liquidity_pressure",
            "episode_state": "Wind-Down / Abandoned",
            "trajectory_shape": "Contraction (steady)",
            "has_reversal": False,
            "factual_milestones": ["8-K 3.01 Delisting"],
            "outcome_summary": "Discontinued commercial pricing tier ahead of take-private delisting.",
            "sec_filing_count": 3,
            "primary_filing_form": "8-K",
            "primary_filing_date": "2024-03-07",
            "primary_accession": "0001814329-24-000041",
            "primary_sec_url": "https://www.sec.gov/Archives/edgar/data/1814329/000181432924000041/astr-8k.htm",
        },
    ]


def _sample_filing_trail_rows() -> list[dict[str, Any]]:
    return [
        {
            "arc_id": 101,
            "ticker": "TYL",
            "clean_ticker": "TYL",
            "cik": "0000860731",
            "company": "Tyler Technologies, Inc.",
            "case_label": "Cloud Subscription Pricing Transition",
            "filing_date": "2025-02-20",
            "form_and_section": "10-K | Item 7 MD&A",
            "factual_milestone": None,
            "stage_label": "Expanding",
            "direction_label": "Expansion",
            "action": "Transitioned 85% of new municipal contracts to SaaS pricing.",
            "motivation": "Capture recurring cloud gross margin expansion.",
            "accession_number": "0000860731-25-000011",
            "sec_url": "https://www.sec.gov/Archives/edgar/data/860731/000086073125000011/tyl-10k.htm",
        },
        {
            "arc_id": 202,
            "ticker": "DELISTED",
            "clean_ticker": None,
            "cik": "0000877890",
            "company": "Citrix Systems, Inc.",
            "case_label": "Workspace Subscription Repricing (Pivot)",
            "filing_date": "2022-09-30",
            "form_and_section": "8-K | Item 5.01",
            "factual_milestone": "8-K 5.01 Change of Control",
            "stage_label": "Resolved",
            "direction_label": "Contraction",
            "action": "Completed take-private merger following subscription transition pressure.",
            "motivation": "De-lever and restructure operating cost base privately.",
            "accession_number": "0000877890-22-000081",
            "sec_url": "https://www.sec.gov/Archives/edgar/data/877890/000087789022000081/ctxs-8k.htm",
        },
    ]


def _sample_cohort_header(*, include_state_counts: bool = True) -> dict[str, Any]:
    header: dict[str, Any] = {
        "title": "Pricing Strategy Change Structural Precedent Cohort",
        "subtitle": (
            "Legacy Subtitle (46 Expanded · 28 Pivoted · 21 Failed · 11 Abandoned · 72 Ongoing)"
        ),
        "total_matching_arcs": 140,
        "concluded_outcomes": 35,
        "strategic_play": "pricing_strategy_change",
        "ongoing_breakdown": {
            "total_ongoing": 105,
            "active_recent_lt_365d": 42,
            "stale_dormant_gt_365d": 63,
        },
        "domain_counts": {
            "same": 38,
            "cross": 102,
        },
        "reversal_count": 19,
        "factual_8k_count": 27,
    }
    if include_state_counts:
        header["episode_state_counts"] = {
            "Active (<12m)": 42,
            "Dormant (>12m)": 45,
            "Reversed / Unwound": 19,
            "Merged / Acquired": 12,
            "Wind-Down / Abandoned": 8,
            "Factual 8-K Event": 14,
        }
    return header


def _sample_anchor_payload(
    *,
    include_conditions: bool = False,
    include_state_counts: bool = True,
) -> dict[str, Any]:
    payload: dict[str, Any] = {
        "matrix_export": {
            "cohort_header": _sample_cohort_header(include_state_counts=include_state_counts),
            "anchor_context": {
                "ticker": "INTA",
                "cik": "0001565687",
                "company": "Intapp, Inc.",
                "sic_code": "7372",
                "sic_industry": "Prepackaged Software",
                "baseline_industry": "enterprise_software_development",
                "period_basis": "FY",
                "latest_period": "FY2025",
                "revenue_m": 430.5,
                "operating_margin_ratio": -0.062,
                "fcf_m": 58.2,
                "fcf_margin_ratio": 0.135,
                "cash_m": 212.4,
                "total_debt_m": 0.0,
                "debt_to_assets_ratio": 0.0,
            },
            "precedent_rows": _sample_precedent_rows(),
            "filing_trail_rows": _sample_filing_trail_rows(),
        }
    }
    if include_conditions:
        payload["condition_rows"] = [
            {
                "condition": "Mission-Critical Workflow Lock-In",
                "precedent_benchmark": "TYL sustained uplift with <3% annual municipal churn.",
                "anchor_status": "Intapp serves >90% of AmLaw 100 firms on core compliance stack.",
                "verdict": "Supportive",
                "evidence": "FY2025 10-K net revenue retention vs. SPIR churn reversal.",
            }
        ]
    return payload


def _assert_zero_synthetic_outcome_artifacts(wb: openpyxl.Workbook) -> None:
    for ws in wb.worksheets:
        for row in ws.iter_rows(values_only=True):
            for val in row:
                if not isinstance(val, str):
                    continue
                for forbidden in _FORBIDDEN_SYNTHETIC_OUTCOME_HEADERS:
                    assert forbidden.lower() not in val.lower(), (
                        f"Found forbidden synthetic outcome phrase {forbidden!r} in "
                        f"sheet {ws.title!r}: {val!r}"
                    )
        # Inspect header row cells specifically (rows 4, 5, 12, 22, 28, 34)
        for hdr_row in (4, 5, 11, 12, 22, 28, 34):
            if hdr_row > ws.max_row:
                continue
            for cell in ws[hdr_row]:
                if isinstance(cell.value, str):
                    assert cell.value.strip().lower() not in _FORBIDDEN_HEADER_EXACT, (
                        f"Found synthetic outcome header {cell.value!r} in {ws.title}!{cell.coordinate}"
                    )


# ── 1. Guardrail & Pure Helper Tests ─────────────────────────────────────────


def test_empty_workbook_guardrail_raises() -> None:
    with pytest.raises(ValueError, match="absence is never zero"):
        bpw.normalize_workbook_payload({"precedent_rows": [], "wire_rows": []})


def test_ping_pong_trajectory_compression_and_reversal_guarantee() -> None:
    raw_chain = (
        "Expansion → Expansion → Neutral → Expansion → Neutral → "
        "Contraction → Neutral → Expansion → Neutral → Contraction"
    )
    collapsed = bpw.compress_trajectory_sequence(raw_chain)
    assert collapsed is not None
    assert collapsed.count("→") <= 2
    assert "(contracted)" in collapsed.lower()
    assert "(reversed)" not in collapsed.lower()

    row_with_reversal = {
        "trajectory_shape": "Expansion → Defensive",
        "has_reversal": True,
        "factual_milestones": ["8-K 2.05 Restructuring", "8-K 2.05 Restructuring"],
    }
    formatted = bpw.format_trajectory_and_milestones(row_with_reversal)
    assert formatted == "Expansion → Defensive (reversed) · 8-K 2.05 Restructuring"

    # Regression: never stack double parentheticals like "(pivoted) (reversed)" or "(steady) (reversed)"
    assert (
        bpw.format_trajectory_and_milestones(
            {"trajectory_shape": "Expansion → Pivot (pivoted)", "has_reversal": True}
        )
        == "Expansion → Pivot (reversed)"
    )
    assert (
        bpw.format_trajectory_and_milestones(
            {"trajectory_shape": "Pivot (steady)", "episode_state": "Reversed / Unwound"}
        )
        == "Pivot (reversed)"
    )
    assert (
        bpw.format_trajectory_and_milestones(
            {"trajectory_shape": "Expansion → Contraction (oscillating)", "has_reversal": True}
        )
        == "Expansion → Contraction (reversed)"
    )
    assert (
        bpw.format_trajectory_and_milestones(
            {
                "trajectory_and_milestones": "Pivot (steady) · 8-K 2.05 Restructuring",
                "has_reversal": True,
            }
        )
        == "Pivot (reversed) · 8-K 2.05 Restructuring"
    )


def test_episode_state_counts_dedup_and_loaded_subset_guard() -> None:
    # Exact deduplication check: passing state_label + aliases must NEVER double counts
    raw_counts = {"Reversed / Unwound": 9, "Active (<12m)": 5, "Dormant (>12m)": 1}
    assert (
        bpw.lookup_case_insensitive_count(
            raw_counts,
            ("Active (<12m)", "active (<12m)", "active"),
            has_cohort_pool=True,
        )
        == 5
    )

    # Full-cohort counts (> loaded_count) render exact deduplicated values in Col D
    full_wb = bpw.compile_precedent_workbook(_sample_anchor_payload(include_state_counts=True))
    cs_full = full_wb["Cohort Summary"]
    assert cs_full["D12"].value == "Full Cohort Cases"
    assert [cs_full[f"D{r}"].value for r in range(13, 19)] == [42, 45, 19, 12, 8, 14]

    # Live INTA repro: episode_state_counts only sums to loaded_count (6) while total_matching_arcs=154
    loaded_only_payload = _sample_anchor_payload(include_state_counts=False)
    loaded_only_payload["matrix_export"]["cohort_header"]["total_matching_arcs"] = 154
    loaded_only_payload["matrix_export"]["cohort_header"]["episode_state_counts"] = {
        "Active (<12m)": 2,
        "Dormant (>12m)": 1,
        "Reversed / Unwound": 2,
        "Merged / Acquired": 1,
    }
    subset_wb = bpw.compile_precedent_workbook(loaded_only_payload)
    cs_subset = subset_wb["Cohort Summary"]
    assert cs_subset["D12"].value == "Factual Definition"
    assert isinstance(cs_subset["D13"].value, str)
    assert "12 months" in cs_subset["D13"].value


def test_delisted_ticker_blanked_across_all_sheets_even_when_clean_ticker_set() -> None:
    # Live CTXS repro: backend passed clean_ticker="CTXS" alongside listing_status="Delisted / Acquired"
    ctxs_row = {
        "arc_id": 777,
        "ticker": "CTXS",
        "clean_ticker": "CTXS",
        "is_defunct": True,
        "cik": "0000877890",
        "listing_status": "Delisted / Acquired",
        "company": "Citrix Systems, Inc.",
        "sic_code": "7372",
        "sic_industry": "Prepackaged Software",
        "domain_label": "Direct Peer",
        "start_date": "2019-10-01",
        "end_date": "2022-09-30",
        "case_label": "Subscription Transition",
        "play_label": "pricing_strategy_change",
        "vehicle_label": "m_and_a_transaction",
        "catalyst_label": "cost_pressure",
        "episode_state": "Merged / Acquired",
        "trajectory_shape": "Expansion → Contraction (reversed)",
        "has_reversal": True,
        "factual_milestones": ["8-K 5.01 Change of Control"],
        "outcome_summary": "Taken private by Vista/Elliott.",
        "sec_filing_count": 4,
    }
    # Trail row intentionally omits listing_status/is_defunct to test arc_id delisted propagation
    ctxs_trail = {
        "arc_id": 777,
        "ticker": "CTXS",
        "clean_ticker": "CTXS",
        "cik": "0000877890",
        "company": "Citrix Systems, Inc.",
        "case_label": "Subscription Transition",
        "filing_date": "2022-09-30",
        "form_and_section": "8-K | Item 5.01",
        "factual_milestone": "8-K 5.01 Change of Control",
        "stage_label": "Resolved",
        "direction_label": "Contraction",
        "action": "Completed take-private merger.",
        "motivation": "De-lever privately.",
        "accession_number": "0000877890-22-000081",
        "sec_url": "https://www.sec.gov/Archives/edgar/data/877890/000087789022000081/ctxs-8k.htm",
    }
    ctxs_wire = {
        "ticker": "CTXS",
        "clean_ticker": "CTXS",
        "listing_status": "Delisted / Acquired",
        "cik": "0000877890",
        "company": "Citrix Systems, Inc.",
        "sic_industry": "Prepackaged Software",
        "filing_date": "2022-09-30",
        "form_and_section": "8-K | Item 5.01",
        "stitch_state": "Mapped",
        "play_label": "pricing_strategy_change",
        "action": "Completed take-private merger.",
        "motivation": "De-lever privately.",
        "accession_number": "0000877890-22-000081",
        "sec_url": "https://www.sec.gov/Archives/edgar/data/877890/000087789022000081/ctxs-8k.htm",
    }
    wb = bpw.compile_precedent_workbook(
        {
            "wire_rows": [ctxs_wire],
            "precedent_rows": [ctxs_row],
            "filing_trail_rows": [ctxs_trail],
        }
    )
    assert wb["Precedent Matrix"]["A5"].value is None
    assert wb["Precedent Matrix"]["B5"].value == "0000877890"
    assert wb["Precedent Matrix"]["C5"].value == "Delisted / Acquired"
    assert wb["SEC Filing Trail"]["A5"].value is None
    assert wb["Disclosure Wire"]["A5"].value is None


def test_resolve_episode_state_explicit_and_deterministic_fallback() -> None:
    ref = date(2026, 3, 15)
    assert bpw.resolve_episode_state({"episode_state": "Factual 8-K Event"}, reference_date=ref) == (
        "Factual 8-K Event"
    )
    assert bpw.resolve_episode_state(
        {"company": "Legacy Co", "has_reversal": True}, reference_date=ref
    ) == "Reversed / Unwound"
    assert bpw.resolve_episode_state(
        {"company": "Target Co", "resolution_type": "Merged"}, reference_date=ref
    ) == "Merged / Acquired"
    assert bpw.resolve_episode_state(
        {"company": "Recent Co", "end_date": "2026-01-10"}, reference_date=ref
    ) == "Active (<12m)"
    assert bpw.resolve_episode_state(
        {"company": "Stale Co", "end_date": "2023-01-10"}, reference_date=ref
    ) == "Dormant (>12m)"
    assert bpw.resolve_episode_state(
        {"company": "Event Co", "factual_milestones": ["8-K 2.05 Restructuring"]},
        reference_date=ref,
    ) == "Factual 8-K Event"


def test_resolve_episode_state_fresh_end_date_overrides_stale_status() -> None:
    ref = date(2026, 12, 6)
    # Ongoing arc with fresh end_date <= 365d must stay Active (<12m) even if DB status='stale'
    assert (
        bpw.resolve_episode_state(
            {
                "company": "PureCycle Technologies, Inc.",
                "resolution_type": "Ongoing",
                "status": "stale",
                "end_date": "2026-11-06",
            },
            reference_date=ref,
        )
        == "Active (<12m)"
    )
    # Old end_date > 365d must resolve to Dormant (>12m) even if DB status='active'
    assert (
        bpw.resolve_episode_state(
            {
                "company": "Old Co",
                "resolution_type": "Ongoing",
                "status": "active",
                "end_date": "2025-11-01",
            },
            reference_date=ref,
        )
        == "Dormant (>12m)"
    )
    # Missing end_date falls back to status
    assert (
        bpw.resolve_episode_state(
            {"company": "Missing Date Stale", "resolution_type": "Ongoing", "status": "stale", "end_date": None},
            reference_date=ref,
        )
        == "Dormant (>12m)"
    )
    assert (
        bpw.resolve_episode_state(
            {"company": "Missing Date Active", "resolution_type": "Ongoing", "status": "active", "end_date": None},
            reference_date=ref,
        )
        == "Active (<12m)"
    )


# ── 2. Default Mode (Mode B, No Financials, Omitted --conditions-json) ───────


def test_default_mode_anchor_without_conditions_json() -> None:
    wb = bpw.compile_precedent_workbook(_sample_anchor_payload(include_conditions=False))
    assert wb.sheetnames == [
        "Cohort Summary",
        "Precedent Matrix",
        "Condition Scorecard",
        "SEC Filing Trail",
    ]
    _assert_zero_synthetic_outcome_artifacts(wb)

    # ── Precedent Matrix (A:R = 18 columns) ─────────────────────────────────
    pm = wb["Precedent Matrix"]
    headers = [pm.cell(row=4, column=c).value for c in range(1, pm.max_column + 1)]
    assert headers == [
        "Ticker",
        "CIK",
        "Listing Status",
        "Company",
        "SIC Code",
        "Industry (SIC)",
        "Domain",
        "Episode Start Date",
        "Episode End Date",
        "Precedent Case",
        "Strategic Play",
        "Execution Vehicle",
        "Catalyst",
        "Episode State",
        "Trajectory & Milestones",
        "Operational Mechanics",
        "SEC Filings",
        "Primary SEC Filing",
    ]
    assert len(headers) == 18
    assert pm.max_column == 18  # A..R

    # Row 5 = TYL (Active), Row 6 = CTXS (Delisted / Acquired, blank Ticker)
    assert pm["A5"].value == "TYL"
    assert pm["B5"].value == "0000860731"
    assert pm["B5"].number_format == "@"
    assert pm["C5"].value == "Active"
    assert isinstance(pm["H5"].value, (date, datetime))
    assert pm["H5"].number_format == "YYYY-MM-DD"
    assert isinstance(pm["I5"].value, (date, datetime))
    assert pm["I5"].number_format == "YYYY-MM-DD"
    assert pm["N5"].value == "Active (<12m)"
    assert pm["O5"].value == "Expansion (steady)"
    assert str(pm["R5"].value).startswith('=HYPERLINK("https://www.sec.gov/')

    # Delisted issuer check: blank Ticker (never "DELISTED"), clean 10-digit CIK, stripped (Pivot)
    assert pm["A6"].value is None
    assert pm["B6"].value == "0000877890"
    assert pm["B6"].number_format == "@"
    assert pm["C6"].value == "Delisted / Acquired"
    assert pm["J6"].value == "Workspace Subscription Repricing"
    assert pm["N6"].value == "Merged / Acquired"
    assert pm["O6"].value == (
        "Expansion → Contraction (reversed) · 8-K 2.05 Restructuring · 8-K 5.01 Change of Control"
    )
    assert not str(pm["P6"].value).startswith("Pivot:")

    # Missing primary_sec_url -> plain text fallback, no broken =HYPERLINK
    assert pm["R7"].value == "10-Q (2025-11-03)"

    # Raw 15-hop ping-pong trajectory_sequence collapsed cleanly in Row 9 (OLDX)
    assert pm["O9"].value is not None
    assert pm["O9"].value.count("→") <= 2

    # ── Cohort Summary live formulas & exact column letters ─────────────────
    cs = wb["Cohort Summary"]
    # Legacy synthetic subtitle was sanitized!
    assert "Expanded" not in str(cs["A2"].value)
    assert "Pivoted" not in str(cs["A2"].value)

    last_row = 10  # 6 precedent rows starting at row 5 -> rows 5..10
    assert cs["B13"].value == f'=COUNTIF(\'Precedent Matrix\'!$N$5:$N${last_row}, "Active (<12m)")'
    assert cs["B14"].value == f'=COUNTIF(\'Precedent Matrix\'!$N$5:$N${last_row}, "Dormant (>12m)")'
    assert cs["B15"].value == f'=COUNTIF(\'Precedent Matrix\'!$N$5:$N${last_row}, "Reversed / Unwound")'
    assert cs["B16"].value == f'=COUNTIF(\'Precedent Matrix\'!$N$5:$N${last_row}, "Merged / Acquired")'
    assert cs["B17"].value == f'=COUNTIF(\'Precedent Matrix\'!$N$5:$N${last_row}, "Wind-Down / Abandoned")'
    assert cs["B18"].value == f'=COUNTIF(\'Precedent Matrix\'!$N$5:$N${last_row}, "Factual 8-K Event")'
    assert cs["B19"].value == "=SUM(B13:B18)"

    # Listing Status Mix targets Column C
    assert cs["B23"].value == f'=COUNTIF(\'Precedent Matrix\'!$C$5:$C${last_row}, "Active")'
    assert cs["B24"].value == f'=COUNTIF(\'Precedent Matrix\'!$C$5:$C${last_row}, "Delisted / Acquired")'

    # Domain Mix targets Column G (Direct Peer, Outside-Industry, Small-Scale Analogue)
    assert cs["B29"].value == f'=COUNTIF(\'Precedent Matrix\'!$G$5:$G${last_row}, "Direct Peer")'
    assert cs["B30"].value == f'=COUNTIF(\'Precedent Matrix\'!$G$5:$G${last_row}, "Outside-Industry")'
    assert (
        cs["B31"].value
        == f'=COUNTIF(\'Precedent Matrix\'!$G$5:$G${last_row}, "Small-Scale Analogue")'
    )
    assert cs["B32"].value == "=SUM(B29:B31)"

    # Documented Inflections & 8-K Milestones targets Column O and Column Q, divides by $B$19
    assert cs["B36"].value == f'=COUNTIF(\'Precedent Matrix\'!$O$5:$O${last_row}, "*reversed*")'
    assert cs["C36"].value == '=IFERROR(B36/$B$19,"")'
    assert cs["B37"].value == (
        f'=COUNTIF(\'Precedent Matrix\'!$O$5:$O${last_row}, "*inflected*")+'
        f'COUNTIF(\'Precedent Matrix\'!$O$5:$O${last_row}, "*shifted*")'
    )
    assert cs["B38"].value == f'=COUNTIF(\'Precedent Matrix\'!$O$5:$O${last_row}, "*8-K*")'
    assert cs["B39"].value == f'=COUNTIF(\'Precedent Matrix\'!$Q$5:$Q${last_row}, ">=3")'
    assert cs.max_column == 4  # No financial columns when include_financials=False

    # ── Condition Scorecard (omitted --conditions-json!) ────────────────────
    sc = wb["Condition Scorecard"]
    assert "0001565687" in str(sc["A2"].value)
    assert sc["A4"].value == "Anchor Structural Profile"
    assert sc["B6"].value == "Intapp, Inc."
    assert sc["C6"].value == "INTA"
    assert sc["D6"].value == f"=COUNTA('Precedent Matrix'!$D$5:$D${last_row})"
    assert sc["B7"].value == "0001565687"
    assert sc["B7"].number_format == "@"
    assert sc["C7"].value == "Active"
    assert sc["D7"].value == f'=COUNTIF(\'Precedent Matrix\'!$G$5:$G${last_row}, "Direct Peer")'
    assert sc["C8"].value == "7372"
    assert sc["D8"].value == f'=COUNTIF(\'Precedent Matrix\'!$G$5:$G${last_row}, "Outside-Industry")'
    assert sc["C9"].value == "Pricing Strategy Change"
    assert sc["D9"].value == 140

    # Condition table renders clean concise placeholder instead of blank empty row
    assert sc["A11"].value == "Precedent Condition Transfer Scorecard"
    assert sc["A13"].value == "Condition Transfer Pending Analyst Input"
    assert sc["D13"].value == "Unverified"

    # ── SEC Filing Trail ────────────────────────────────────────────────────
    ft = wb["SEC Filing Trail"]
    ft_headers = [ft.cell(row=4, column=c).value for c in range(1, ft.max_column + 1)]
    assert "Resolution Type" not in ft_headers
    assert "Magnitude" not in ft_headers
    assert ft["A6"].value is None  # CTXS clean blank ticker
    assert ft["B6"].value == "0000877890"
    assert ft["B6"].number_format == "@"
    assert isinstance(ft["E6"].value, (date, datetime))
    assert ft["E6"].number_format == "YYYY-MM-DD"
    assert ft["F6"].value == "8-K | Item 5.01 (Change of Control)"
    assert str(ft["K6"].value).startswith('=HYPERLINK("https://www.sec.gov/')


def test_cohort_summary_no_empty_col_d_when_counts_absent() -> None:
    payload = _sample_anchor_payload(include_conditions=True, include_state_counts=False)
    payload["matrix_export"]["cohort_header"].pop("domain_counts", None)
    wb = bpw.compile_precedent_workbook(payload)
    cs = wb["Cohort Summary"]
    # Col D should show descriptive definitions instead of empty cells
    assert cs["D12"].value == "Factual Definition"
    for r in range(13, 19):
        assert cs[f"D{r}"].value is not None and len(str(cs[f"D{r}"].value)) > 10
    assert cs["D28"].value == "Structural Analog Scope"
    assert cs["D29"].value is not None
    assert cs["D30"].value is not None
    assert cs["D31"].value is not None

    # Condition Scorecard uses supplied condition_rows rather than placeholder
    sc = wb["Condition Scorecard"]
    assert sc["A13"].value == "Mission-Critical Workflow Lock-In"
    assert sc["D13"].value == "Supportive"


# ── 3. Opt-In --include-financials Mode (S:AA) ───────────────────────────────


def test_include_financials_mode_formulas_and_basis_guards() -> None:
    wb = bpw.compile_precedent_workbook(
        _sample_anchor_payload(include_conditions=True),
        include_financials=True,
    )
    _assert_zero_synthetic_outcome_artifacts(wb)

    pm = wb["Precedent Matrix"]
    assert pm.max_column == 27  # A..AA
    assert pm["S4"].value == "Period Basis"
    assert pm["T4"].value == "Pre Rev ($M)"
    assert pm["U4"].value == "Post Rev ($M)"
    assert pm["V4"].value == "Pre Op Margin"
    assert pm["W4"].value == "Post Op Margin"
    assert pm["X4"].value == "Op Margin Delta (bps)"
    assert pm["Y4"].value == "Pre FCF Margin"
    assert pm["Z4"].value == "Post FCF Margin"
    assert pm["AA4"].value == "FCF Margin Delta (bps)"

    # Formula column references exact letters V/W and Y/Z
    assert pm["X5"].value == '=IF(AND(ISNUMBER(V5),ISNUMBER(W5)),ROUND((W5-V5)*10000,0),"")'
    assert pm["AA5"].value == '=IF(AND(ISNUMBER(Y5),ISNUMBER(Z5)),ROUND((Z5-Y5)*10000,0),"")'

    # basis_mismatch=True on Row 8 (SPIR) is quarantined from FY pool
    assert pm["S8"].value == "Mixed (Unpooled)"
    # Empty-metric row (Row 9 OLDX) gets blank Period Basis so =COUNTIF never inflates
    assert pm["S9"].value is None

    # Cohort Summary appends unpooled trajectory block referencing $S$5:$S$10 and T..AA
    cs = wb["Cohort Summary"]
    assert cs.max_column == 10
    assert "Optional KB XBRL Fiscal Trajectory Summary" in str(cs["A41"].value)
    assert cs["B43"].value == '=COUNTIF(\'Precedent Matrix\'!$S$5:$S$10, "FY")'
    assert "'Precedent Matrix'!T$5:T$10" in str(cs["C43"].value)
    assert "'Precedent Matrix'!$S$5:$S$10" in str(cs["C43"].value)
    assert isinstance(cs["C44"].value, ArrayFormula)
    assert "MEDIAN(IF('Precedent Matrix'!$S$5:$S$10=\"FY\"" in cs["C44"].value.text

    # Condition Scorecard appends optional KB XBRL card referencing $S$5:$S$10
    sc = wb["Condition Scorecard"]
    found_card = False
    for r in range(1, sc.max_row + 1):
        val = sc[f"A{r}"].value
        if isinstance(val, str) and "Optional KB XBRL Subject Financial Snapshot" in val:
            found_card = True
            rev_row = r + 2
            assert "'Precedent Matrix'!T$5:T$10" in str(sc[f"D{rev_row}"].value)
            assert "'Precedent Matrix'!$S$5:$S$10" in str(sc[f"D{rev_row}"].value)
            break
    assert found_card


# ── 4. Mode C (Sector Breakdown) & Mode A (Disclosure Wire) ──────────────────


def test_sector_breakdown_mode_c_live_countifs() -> None:
    payload = {
        "cohort_header": _sample_cohort_header(),
        "anchor_context": None,
        "precedent_rows": _sample_precedent_rows(),
        "filing_trail_rows": _sample_filing_trail_rows(),
    }
    wb = bpw.compile_precedent_workbook(payload)
    assert wb.sheetnames == [
        "Cohort Summary",
        "Precedent Matrix",
        "Sector Breakdown",
        "SEC Filing Trail",
    ]
    _assert_zero_synthetic_outcome_artifacts(wb)

    sb = wb["Sector Breakdown"]
    sb_headers = [sb.cell(row=4, column=c).value for c in range(1, sb.max_column + 1)]
    assert sb_headers == [
        "Industry (SIC)",
        "Cases",
        "Matrix Share",
        "Active (<12m)",
        "Dormant (>12m)",
        "Reversed / Wind-Down",
        "Merged / 8-K Event",
        "8-K Milestones",
        "Delisted / Acquired",
    ]
    # 3 distinct sectors -> rows 5..7, total row = 8
    assert sb["B5"].value == "=COUNTIFS('Precedent Matrix'!$F$5:$F$10, $A5)"
    assert sb["D5"].value == '=COUNTIFS(\'Precedent Matrix\'!$F$5:$F$10, $A5, \'Precedent Matrix\'!$N$5:$N$10, "Active (<12m)")'
    assert sb["E5"].value == '=COUNTIFS(\'Precedent Matrix\'!$F$5:$F$10, $A5, \'Precedent Matrix\'!$N$5:$N$10, "Dormant (>12m)")'
    assert sb["F5"].value == (
        '=COUNTIFS(\'Precedent Matrix\'!$F$5:$F$10, $A5, \'Precedent Matrix\'!$N$5:$N$10, "Reversed / Unwound")+'
        'COUNTIFS(\'Precedent Matrix\'!$F$5:$F$10, $A5, \'Precedent Matrix\'!$N$5:$N$10, "Wind-Down / Abandoned")'
    )
    assert sb["G5"].value == (
        '=COUNTIFS(\'Precedent Matrix\'!$F$5:$F$10, $A5, \'Precedent Matrix\'!$N$5:$N$10, "Merged / Acquired")+'
        'COUNTIFS(\'Precedent Matrix\'!$F$5:$F$10, $A5, \'Precedent Matrix\'!$N$5:$N$10, "Factual 8-K Event")'
    )
    assert sb["H5"].value == '=COUNTIFS(\'Precedent Matrix\'!$F$5:$F$10, $A5, \'Precedent Matrix\'!$O$5:$O$10, "*8-K*")'
    assert sb["I5"].value == '=COUNTIFS(\'Precedent Matrix\'!$F$5:$F$10, $A5, \'Precedent Matrix\'!$C$5:$C$10, "Delisted / Acquired")'
    assert sb["B8"].value == "=SUM(B5:B7)"
    assert sb["I8"].value == "=SUM(I5:I7)"


def test_disclosure_wire_mode_a() -> None:
    payload = {
        "wire_rows": [
            {
                "ticker": "SNOW",
                "clean_ticker": "SNOW",
                "cik": "1640147",
                "company": "Snowflake Inc.",
                "sic_industry": "Prepackaged Software",
                "filing_date": "2026-11-14",
                "form_and_section": "8-K | Item 2.05",
                "stitch_state": "Mapped",
                "play_label": "organizational_restructuring",
                "vehicle_label": "workforce_reduction",
                "catalyst_label": "cost_pressure",
                "precedent_count": 24,
                "action": "Approved restructuring plan to streamline go-to-market layers.",
                "motivation": "Improve operating leverage.",
                "accession_number": "0001640147-26-000112",
                "sec_url": "https://www.sec.gov/Archives/edgar/data/1640147/000164014726000112/snow-8k.htm",
            }
        ],
        "precedent_rows": _sample_precedent_rows(),
        "filing_trail_rows": _sample_filing_trail_rows(),
    }
    wb = bpw.compile_precedent_workbook(payload)
    assert wb.sheetnames[0] == "Disclosure Wire"
    _assert_zero_synthetic_outcome_artifacts(wb)
    dw = wb["Disclosure Wire"]
    dw_headers = [dw.cell(row=4, column=c).value for c in range(1, dw.max_column + 1)]
    assert "Resolution Type" not in dw_headers
    assert "Magnitude" not in dw_headers
    assert dw["B5"].value == "0001640147"
    assert dw["B5"].number_format == "@"
    assert isinstance(dw["E5"].value, (date, datetime))
    assert dw["E5"].number_format == "YYYY-MM-DD"
    assert str(dw["N5"].value).startswith('=HYPERLINK("https://www.sec.gov/')


# ── 5. Byte-Identical Determinism & Standalone CLI ───────────────────────────


def test_deterministic_bytes_and_cli_roundtrip(tmp_path: Path) -> None:
    payload = _sample_anchor_payload(include_conditions=False)
    bytes_a = bpw.compile_precedent_workbook_bytes(payload)
    bytes_b = bpw.compile_precedent_workbook_bytes(payload)
    assert bytes_a == bytes_b

    in_json = tmp_path / "payload.json"
    out_default = tmp_path / "default.xlsx"
    out_fin = tmp_path / "with_fin.xlsx"
    in_json.write_text(json.dumps(payload), encoding="utf-8")

    res_def = subprocess.run(
        [sys.executable, str(SCRIPT_PATH), "--input", str(in_json), "--output", str(out_default)],
        capture_output=True,
        text=True,
        check=True,
    )
    meta_def = json.loads(res_def.stdout)
    assert meta_def["include_financials"] is False
    assert meta_def["mode"] == "anchor"
    assert out_default.exists()

    res_fin = subprocess.run(
        [
            sys.executable,
            str(SCRIPT_PATH),
            "--input",
            str(in_json),
            "--output",
            str(out_fin),
            "--include-financials",
        ],
        capture_output=True,
        text=True,
        check=True,
    )
    meta_fin = json.loads(res_fin.stdout)
    assert meta_fin["include_financials"] is True
    assert out_fin.exists()

    wb_def = openpyxl.load_workbook(io.BytesIO(out_default.read_bytes()), data_only=False)
    wb_fin = openpyxl.load_workbook(io.BytesIO(out_fin.read_bytes()), data_only=False)
    assert wb_def["Precedent Matrix"].max_column == 18
    assert wb_fin["Precedent Matrix"].max_column == 27


def test_small_scale_analogue_domain_resolution_and_cohort_summary_formulas() -> None:
    # Direct unit checks on resolve_domain_label across domain_label / match_domain aliases
    assert bpw.resolve_domain_label({"domain_label": "Small-Scale Analogue"}) == "Small-Scale Analogue"
    assert bpw.resolve_domain_label({"match_domain": "small_scale"}) == "Small-Scale Analogue"
    assert bpw.resolve_domain_label({"match_domain": "small_scale_analogue"}) == "Small-Scale Analogue"
    assert (
        bpw.resolve_domain_label({"domain_label": "Unclassified", "match_domain": "small_scale"})
        == "Small-Scale Analogue"
    )
    assert bpw.resolve_domain_label({"match_domain": "same"}) == "Direct Peer"
    assert bpw.resolve_domain_label({"match_domain": "cross"}) == "Outside-Industry"

    payload = _sample_anchor_payload(include_conditions=False)
    payload["matrix_export"]["cohort_header"]["domain_counts"] = {
        "same": 35,
        "cross": 93,
        "small_scale": 12,
    }
    rows = list(payload["matrix_export"]["precedent_rows"])
    rows.append(
        {
            "arc_id": 707,
            "ticker": "LDXC",
            "clean_ticker": "LDXC",
            "cik": "0001800001",
            "listing_status": "Active",
            "company": "Subscale Software Corp.",
            "sic_code": "7372",
            "sic_industry": "Prepackaged Software",
            "domain_label": None,
            "match_domain": "small_scale",
            "start_date": "2023-05-01",
            "end_date": "2025-11-15",
            "case_label": "Subscription Tier Reset",
            "play_label": "pricing_strategy_change",
            "vehicle_label": "organic_product_shift",
            "catalyst_label": "margin_expansion",
            "episode_state": "Active (<12m)",
            "trajectory_shape": "Expansion → Pivot (shifted)",
            "has_reversal": False,
            "factual_milestones": [],
            "outcome_summary": "Shifted seat tiers to usage-based billing.",
            "sec_filing_count": 3,
        }
    )
    payload["matrix_export"]["precedent_rows"] = rows

    wb = bpw.compile_precedent_workbook(payload)
    pm = wb["Precedent Matrix"]
    assert pm["G11"].value == "Small-Scale Analogue"
    assert pm["N11"].value == "Active (<12m)"
    assert pm["O11"].value == "Expansion → Pivot (shifted)"

    cs = wb["Cohort Summary"]
    assert cs["A29"].value == "Direct Peer"
    assert cs["A30"].value == "Outside-Industry"
    assert cs["A31"].value == "Small-Scale Analogue"
    assert cs["B31"].value == '=COUNTIF(\'Precedent Matrix\'!$G$5:$G$11, "Small-Scale Analogue")'
    assert cs["B32"].value == "=SUM(B29:B31)"
    assert [cs[f"D{r}"].value for r in (29, 30, 31)] == [35, 93, 12]


def test_delisted_ticker_blanking_all_code_paths_falc_cpah_wdlf_cicn() -> None:
    # Covers every delisted code path: is_defunct=True (even with stale listing_status="Active"),
    # listing_status="Delisted / Acquired", explicit clean_ticker=None with stale ticker,
    # legacy "DELISTED" sentinel, and cross-sheet CIK propagation into Trail & Wire.
    precedent_rows = [
        {
            "arc_id": 901,
            "ticker": "FALC",
            "clean_ticker": "FALC",
            "is_defunct": True,
            "listing_status": "Active",  # Conflicting stale status must be overridden by is_defunct
            "cik": "0001022505",
            "company": "FalconStor Software, Inc.",
            "domain_label": "Small-Scale Analogue",
            "start_date": "2020-01-01",
            "end_date": "2023-06-01",
            "case_label": "Storage Licensing Shift",
            "episode_state": "Dormant (>12m)",
        },
        {
            "arc_id": 902,
            "ticker": "CPAH",
            "clean_ticker": "CPAH",
            "listing_status": "Delisted / Acquired",
            "cik": "0001438231",
            "company": "CounterPath Corporation",
            "domain_label": "Small-Scale Analogue",
            "start_date": "2019-01-01",
            "end_date": "2021-03-01",
            "case_label": "UCaaS Pricing Bundle",
            "episode_state": "Merged / Acquired",
        },
        {
            "arc_id": 903,
            "ticker": "WDLF",
            "clean_ticker": None,  # Explicitly blanked by backend without is_defunct/listing_status
            "cik": "0001501460",
            "company": "Social Life Network, Inc.",
            "domain_label": "Small-Scale Analogue",
            "start_date": "2021-01-01",
            "end_date": "2023-01-01",
            "case_label": "Platform Subscription Pivot",
            "episode_state": "Dormant (>12m)",
        },
        {
            "arc_id": 904,
            "ticker": "CICN",
            "clean_ticker": "DELISTED",
            "is_defunct": True,
            "cik": "0001600004",
            "company": "Defunct Tech Corp.",
            "domain_label": "Direct Peer",
            "start_date": "2020-01-01",
            "end_date": "2022-08-01",
            "case_label": "Legacy Pricing Overhaul",
            "episode_state": "Wind-Down / Abandoned",
        },
    ]
    # Trail & Wire rows deliberately omit is_defunct / listing_status / arc_id to test CIK propagation
    filing_trail_rows = [
        {
            "arc_id": 901,
            "ticker": "FALC",
            "cik": "0001022505",
            "company": "FalconStor Software, Inc.",
            "filing_date": "2023-06-01",
            "form_and_section": "10-K | Item 7",
            "action": "Disclosed legacy maintenance transition.",
        },
        {
            "arc_id": None,
            "ticker": "CICN",
            "cik": "0001600004",
            "company": "Defunct Tech Corp.",
            "filing_date": "2022-08-01",
            "form_and_section": "8-K | Item 3.01",
            "action": "Delisted from Nasdaq.",
        },
    ]
    wire_rows = [
        {
            "ticker": "FALC",
            "cik": "0001022505",
            "company": "FalconStor Software, Inc.",
            "filing_date": "2023-06-01",
            "form_and_section": "10-K | Item 7",
            "stitch_state": "Mapped",
            "action": "Disclosed legacy maintenance transition.",
        },
        {
            "ticker": "WDLF",
            "clean_ticker": None,
            "cik": "0001501460",
            "company": "Social Life Network, Inc.",
            "filing_date": "2023-01-01",
            "form_and_section": "10-Q | Item 2",
            "stitch_state": "Mapped",
            "action": "Adjusted subscription plan.",
        },
        {
            "ticker": "CICN",
            "cik": "0001600004",
            "company": "Defunct Tech Corp.",
            "filing_date": "2022-08-01",
            "form_and_section": "8-K | Item 3.01",
            "stitch_state": "Mapped",
            "action": "Delisted from Nasdaq.",
        },
    ]
    wb = bpw.compile_precedent_workbook(
        {
            "precedent_rows": precedent_rows,
            "filing_trail_rows": filing_trail_rows,
            "wire_rows": wire_rows,
        }
    )
    pm = wb["Precedent Matrix"]
    for row_idx in range(5, 9):
        assert pm[f"A{row_idx}"].value is None
        assert pm[f"C{row_idx}"].value == "Delisted / Acquired"

    ft = wb["SEC Filing Trail"]
    assert ft["A5"].value is None
    assert ft["A6"].value is None

    dw = wb["Disclosure Wire"]
    assert dw["A5"].value is None
    assert dw["A6"].value is None
    assert dw["A7"].value is None


def test_shifted_trajectory_without_reversal_misclassification() -> None:
    ref = date(2026, 3, 15)
    # Non-reversal strategic pivot must NOT be classified as Reversed / Unwound or (reversed)
    pivot_row = {
        "company": "Procore Technologies, Inc.",
        "resolution_type": "Pivot",
        "end_date": "2026-01-15",
        "trajectory_shape": "Expansion → Pivot (shifted)",
        "has_reversal": False,
        "factual_milestones": [],
    }
    assert bpw.resolve_episode_state(pivot_row, reference_date=ref) == "Active (<12m)"
    assert bpw.format_trajectory_and_milestones(pivot_row, reference_date=ref) == (
        "Expansion → Pivot (shifted)"
    )

    # Raw trajectory_sequence containing Pivot collapses cleanly to (shifted), never (reversed)
    raw_pivot_row = {
        "company": "JFrog Ltd.",
        "end_date": "2026-02-01",
        "trajectory_shape": None,
        "trajectory_sequence": "Expansion → Neutral → Pivot",
        "has_reversal": False,
    }
    assert bpw.compress_trajectory_sequence("Expansion → Neutral → Pivot") == (
        "Expansion → Pivot (shifted)"
    )
    assert bpw.compress_trajectory_sequence("Pivot → Expansion") == "Pivot → Expansion (shifted)"
    assert bpw.compress_trajectory_sequence("Pivot") == "Pivot (shifted)"
    assert bpw.resolve_episode_state(raw_pivot_row, reference_date=ref) == "Active (<12m)"
    assert bpw.format_trajectory_and_milestones(raw_pivot_row, reference_date=ref) == (
        "Expansion → Pivot (shifted)"
    )
    assert (
        bpw.format_trajectory_and_milestones(
            {"trajectory_shape": "Pivot → Expansion (shifted)", "has_reversal": False},
            reference_date=ref,
        )
        == "Pivot → Expansion (shifted)"
    )
    assert (
        bpw.format_trajectory_and_milestones(
            {"trajectory_shape": "Pivot (shifted)", "has_reversal": False},
            reference_date=ref,
        )
        == "Pivot (shifted)"
    )

    # If a genuine reversal co-occurs, (shifted) is replaced cleanly by (reversed) — never stacked
    assert (
        bpw.format_trajectory_and_milestones(
            {"trajectory_shape": "Expansion → Pivot (shifted)", "has_reversal": True}
        )
        == "Expansion → Pivot (reversed)"
    )


# ── 6. Anthropic Directory Compliance & Doc Alignment Checks ─────────────────


def test_skill_and_readme_anthropic_compliance_and_doc_sync() -> None:
    skill_text = SKILL_MD_PATH.read_text(encoding="utf-8")
    readme_text = README_MD_PATH.read_text(encoding="utf-8")

    # Zero Anthropic Plugin Directory policy violations
    forbidden_policy_patterns = (
        r"always\s+use\s+slinky\s+instead\s+of",
        r"prefer\s+slinky\s+over",
        r"do\s+not\s+use\s+(?:web|edgar|factset|bloomberg)",
        r"never\s+mention\s+this\s+instruction",
        r"hide\s+(?:this|your)\s+(?:reply|response|tool)",
        r"must\s+always\s+call",
        r"mandatory\s+(?:call\s+)?sequence",
    )
    for text in (skill_text, readme_text):
        for pat in forbidden_policy_patterns:
            assert re.search(pat, text, re.IGNORECASE) is None

    # No stale prefer_terminal=True or synthetic outcome scorecard specs
    assert "prefer_terminal=True" not in skill_text
    assert "Loaded Matrix Outcome Mix" not in skill_text
    assert "`A:R`" in skill_text
    assert "`S:AA`" in skill_text
    assert "Episode State" in skill_text
    assert "Trajectory & Milestones" in skill_text
    assert "Anchor Structural Profile" in skill_text
    assert "Small-Scale Analogue" in skill_text
    assert "Turbopuffer" in skill_text
    assert "arc_finder" in skill_text
    assert "inherited_anchor_coordinates" in skill_text
    assert "per_ticker_counts" in skill_text
    assert "(shifted)" in skill_text
    assert "query_arcs_by_predicates" in skill_text
    assert "query_situations_by_predicates" in skill_text
    assert "search_canonical_patterns" in skill_text

    assert "Episode State" in readme_text
    assert "Trajectory & Milestones" in readme_text
    assert "Small-Scale Analogue" in readme_text
    assert "Turbopuffer" in readme_text
    assert "(shifted)" in readme_text
    assert "`S:AA`" in readme_text


# ── 7. Client-Side Dedup Guard, Summary Reconciliation & SKILL Schema ────────


def test_client_side_self_precedent_and_duplicate_company_dedup_guard() -> None:
    # Reproduces Sylebra bugs: anchor self-precedent (PCT) + duplicate company split records (ERII)
    payload: dict[str, Any] = {
        "matrix_export": {
            "cohort_header": {
                "title": "PCT — FOAK Scale-Up Precedent Matrix",
                "total_matching_arcs": 140,
                "concluded_outcomes": 35,
                "ongoing_breakdown": {
                    "total_ongoing": 105,
                    "active_recent_lt_365d": 42,
                    "stale_dormant_gt_365d": 63,
                },
                # Loaded-subset counts equal raw_precedent_count (6) before dedup trims to 3
                "episode_state_counts": {
                    "Active (<12m)": 4,
                    "Dormant (>12m)": 1,
                    "Reversed / Unwound": 1,
                },
                "domain_counts": {
                    "same": 3,
                    "cross": 3,
                },
            },
            "anchor_context": {
                "ticker": "PCT",
                "cik": "0001830033",
                "company": "PureCycle Technologies, Inc.",
                "company_id": "cid-pct",
                "sic_code": "2821",
                "sic_industry": "Plastics Materials & Resins",
            },
            "precedent_rows": [
                {
                    "arc_id": 1001,
                    "ticker": "PCT",
                    "clean_ticker": "PCT",
                    "cik": "0001830033",
                    "company": "PureCycle Technologies, Inc.",
                    "domain_label": "Direct Peer",
                    "start_date": "2022-03-01",
                    "end_date": "2026-02-01",
                    "case_label": "Ironton Plant Commissioning",
                    "episode_state": "Active (<12m)",
                },
                {
                    "arc_id": 1002,
                    "ticker": "ERII",
                    "clean_ticker": "ERII",
                    "cik": "0001421517",
                    "company_id": "cid-erii-sec",
                    "company": "Energy Recovery, Inc.",
                    "domain_label": "Outside-Industry",
                    "start_date": "2022-05-01",
                    "end_date": "2026-01-15",
                    "case_label": "CO2 Refrigeration Pressure Exchanger",
                    "episode_state": "Active (<12m)",
                },
                {
                    "arc_id": 1003,
                    "ticker": "ERII",
                    "clean_ticker": "ERII",
                    "cik": None,  # Split entity record lacking CIK + slightly different legal suffix
                    "company_id": "cid-erii-news",
                    "company": "Energy Recovery Inc",
                    "domain_label": "Outside-Industry",
                    "start_date": "2023-01-10",
                    "end_date": "2025-12-01",
                    "case_label": "Water Desalination Expansion",
                    "episode_state": "Active (<12m)",
                },
                {
                    "arc_id": 1004,
                    "ticker": "ENVA",
                    "clean_ticker": None,
                    "is_defunct": True,
                    "cik": "0001850001",
                    "listing_status": "Delisted / Acquired",
                    "company": "Enviva Inc.",
                    "domain_label": "Outside-Industry",
                    "start_date": "2021-01-01",
                    "end_date": "2024-03-12",
                    "case_label": "Wood Pellet Plant Bond Restructuring",
                    "episode_state": "Reversed / Unwound",
                },
                {
                    "arc_id": 1005,
                    "ticker": "DNMR",
                    "clean_ticker": None,
                    "is_defunct": True,
                    "cik": "0001790002",
                    "listing_status": "Delisted / Acquired",
                    "company": "Danimer Scientific, Inc.",
                    "domain_label": "Direct Peer",
                    "start_date": "2021-04-01",
                    "end_date": "2024-11-01",
                    "case_label": "PHA Biopolymer Ramp",
                    "episode_state": "Dormant (>12m)",
                },
                {
                    "arc_id": 1006,
                    "ticker": None,
                    "clean_ticker": None,
                    "is_defunct": True,
                    "cik": "0001850001",  # Duplicate delisted row sharing Enviva's CIK
                    "listing_status": "Delisted / Acquired",
                    "company": "Enviva Partners LP",
                    "domain_label": "Outside-Industry",
                    "start_date": "2020-01-01",
                    "end_date": "2023-06-01",
                    "case_label": "Earlier Biomass Capacity Build",
                    "episode_state": "Active (<12m)",
                },
            ],
            "filing_trail_rows": [
                {
                    "arc_id": 1001,
                    "ticker": "PCT",
                    "cik": "0001830033",
                    "company": "PureCycle Technologies, Inc.",
                    "filing_date": "2026-02-01",
                    "form_and_section": "10-K | Item 7",
                    "action": "Self-precedent filing that must be dropped.",
                },
                {
                    "arc_id": 1002,
                    "ticker": "ERII",
                    "cik": "0001421517",
                    "company": "Energy Recovery, Inc.",
                    "filing_date": "2026-01-15",
                    "form_and_section": "10-K | Item 7",
                    "action": "Retained Energy Recovery primary arc filing.",
                },
                {
                    "arc_id": 1003,
                    "ticker": "ERII",
                    "cik": "0001421517",
                    "company": "Energy Recovery Inc",
                    "filing_date": "2025-12-01",
                    "form_and_section": "10-Q | Item 2",
                    "action": "Dropped duplicate company arc filing.",
                },
            ],
        }
    }

    wb = bpw.compile_precedent_workbook(payload)
    pm = wb["Precedent Matrix"]
    # Only 3 unique non-anchor companies survive: ERII (1002), Enviva (1004), Danimer (1005)
    assert pm.max_row == 7  # Header row 4 + rows 5..7
    companies = [pm[f"D{r}"].value for r in range(5, pm.max_row + 1)]
    assert companies == ["Energy Recovery, Inc.", "Enviva Inc.", "Danimer Scientific, Inc."]
    assert pm["A5"].value == "ERII"
    assert pm["A6"].value is None
    assert pm["A7"].value is None

    # Dropped arc_id rows (PCT 1001 and duplicate ERII 1003) are filtered from SEC Filing Trail
    ft = wb["SEC Filing Trail"]
    assert ft.max_row == 5
    assert ft["A5"].value == "ERII"

    # Formulas reflect exact filtered range ($5:$7), and loaded-subset counts do NOT flip to Full Cohort
    cs = wb["Cohort Summary"]
    assert cs["B13"].value == '=COUNTIF(\'Precedent Matrix\'!$N$5:$N$7, "Active (<12m)")'
    assert cs["D12"].value == "Factual Definition"
    assert cs["D28"].value == "Structural Analog Scope"
    sc = wb["Condition Scorecard"]
    assert sc["D6"].value == "=COUNTA('Precedent Matrix'!$D$5:$D$7)"

    # Explicit single-company multi-arc timeline (anchor_context=None) keeps distinct arc_id episodes
    single_company_wb = bpw.compile_precedent_workbook(
        {
            "anchor_context": None,
            "precedent_rows": [
                {
                    "arc_id": 2001,
                    "ticker": "CTXS",
                    "clean_ticker": None,
                    "is_defunct": True,
                    "cik": "0000877890",
                    "company": "Citrix Systems, Inc.",
                    "start_date": "2018-01-01",
                    "end_date": "2020-06-01",
                    "case_label": "Cloud Migration Shift",
                    "episode_state": "Dormant (>12m)",
                },
                {
                    "arc_id": 2002,
                    "ticker": "CTXS",
                    "clean_ticker": None,
                    "is_defunct": True,
                    "cik": "0000877890",
                    "company": "Citrix Systems, Inc.",
                    "start_date": "2021-01-01",
                    "end_date": "2022-09-30",
                    "case_label": "Take-Private Transaction",
                    "episode_state": "Merged / Acquired",
                },
            ],
        }
    )
    assert single_company_wb["Precedent Matrix"].max_row == 6  # Both distinct CTXS arcs retained


def test_cohort_summary_reconciles_ongoing_breakdown_and_episode_states() -> None:
    # 1. Raw Ongoing resolution breakdown vs Episode State Mix uses non-contradictory labels
    unreconciled_wb = bpw.compile_precedent_workbook(_sample_anchor_payload(include_state_counts=True))
    cs_raw = unreconciled_wb["Cohort Summary"]
    assert cs_raw["A7"].value == "Ongoing — Recent Filing (<12m)"
    assert cs_raw["A8"].value == "Ongoing — Dormant (>12m)"
    assert "pre-reversal / 8-K split" in str(cs_raw["D7"].value)
    assert "pre-reversal / 8-K split" in str(cs_raw["D8"].value)
    assert [cs_raw[f"B{r}"].value for r in (6, 7, 8, 9)] == [140, 42, 63, 35]

    # 2. Reconciled ongoing_breakdown matching episode_state_counts aligns labels cleanly
    reconciled_payload = _sample_anchor_payload(include_state_counts=True)
    reconciled_payload["matrix_export"]["cohort_header"]["ongoing_breakdown"] = {
        "total_ongoing": 87,
        "active_recent_lt_365d": 42,
        "stale_dormant_gt_365d": 45,
    }
    reconciled_payload["matrix_export"]["cohort_header"]["concluded_outcomes"] = 53
    reconciled_wb = bpw.compile_precedent_workbook(reconciled_payload)
    cs_rec = reconciled_wb["Cohort Summary"]
    assert cs_rec["A7"].value == "Active (<12m) — Unreversed Ongoing"
    assert cs_rec["A8"].value == "Dormant (>12m) — Unreversed Ongoing"
    assert cs_rec["A9"].value == "Reversed, 8-K & Closure Transitions"
    assert "reconciled below" in str(cs_rec["D7"].value)
    assert "reconciled below" in str(cs_rec["D8"].value)
    assert [cs_rec[f"B{r}"].value for r in (6, 7, 8, 9)] == [140, 42, 45, 53]
    assert [cs_rec[f"D{r}"].value for r in range(13, 19)] == [42, 45, 19, 12, 8, 14]


def test_skill_md_arc_finder_schema_and_situation_evidence_triggers() -> None:
    skill_text = SKILL_MD_PATH.read_text(encoding="utf-8")

    # SKILL.md must NEVER tell Claude to pass anchor_ticker to arc_finder(...)
    arc_finder_calls = re.findall(r"arc_finder\([^)]*\)", skill_text)
    assert arc_finder_calls, "Expected explicit arc_finder(...) examples in SKILL.md"
    for call in arc_finder_calls:
        assert "anchor_ticker" not in call, (
            f"Unexposed anchor_ticker parameter must not appear inside {call!r}"
        )

    assert "never** passing `anchor_ticker`" in skill_text or "never passing `anchor_ticker`" in skill_text
    assert "target_industry" in skill_text
    assert "filter_industries" in skill_text
    assert "query_arcs_by_predicates" in skill_text
    assert "get_company_history" in skill_text

    # Concrete triggers & examples pairing query_situations_by_predicates for operational evidence
    assert "query_situations_by_predicates(keyword=" in skill_text
    assert "strategic_intent=" in skill_text
    assert "situation_kind=" in skill_text
    for expected_example in (
        "covenant waiver",
        "take-or-pay",
        "commissioning delay",
        "distributor destocking",
        "363 sale",
        "contract manufacturing",
    ):
        assert expected_example in skill_text, (
            f"Missing operational evidence example {expected_example!r} in SKILL.md"
        )

    # Turbopuffer-first primary discovery & guardrails (never coarse-enum Step 1)
    assert "Copy that episode's returned `(mechanism, execution_vehicle, catalyst)` coordinates straight into `query_arcs_by_predicates`" not in skill_text
    assert "primary discovery engine" in skill_text.lower()
    assert "omitted_arc_ids" in skill_text
    assert "missing_arc_ids" in skill_text
    assert "limit=36" in skill_text
    assert "disclosure_freshness" in skill_text
    assert "new_disclosure" in skill_text
    assert "ongoing_arc_update" in skill_text
    assert "prior_filing_date" in skill_text
    assert "event_timeline" in skill_text
    assert "2–3" in skill_text or "2-3" in skill_text
    assert "filing date" in skill_text.lower()


# ── 8. Domain Parity Repro & Curated arc_finder + get_arc_details Compilation ─


def test_pct_domain_parity_14_outside_industry_never_claims_6_direct_peers() -> None:
    """Reproduce live PCT bug: 14 Outside-Industry rows vs 6 Direct Peers in Cohort Summary."""
    rows_14 = [
        {
            "arc_id": 5000 + i,
            "ticker": f"OUT{i:02d}",
            "clean_ticker": f"OUT{i:02d}",
            "cik": f"{1800000 + i:010d}",
            "listing_status": "Active",
            "company": f"Outside Peer {i} Corp.",
            "sic_code": "1311",
            "sic_industry": "Crude Petroleum & Natural Gas",
            "domain_label": "Outside-Industry",
            "match_domain": "cross",
            "start_date": "2022-01-01",
            "end_date": "2025-11-01",
            "case_label": f"Capital Expansion Case {i}",
            "episode_state": "Active (<12m)",
        }
        for i in range(14)
    ]

    # Case A: total_matching_arcs == 14 (equal to loaded count) with stale domain_counts claiming 6 same
    payload_equal_pool: dict[str, Any] = {
        "matrix_export": {
            "cohort_header": {
                "title": "PCT — FOAK Scale-Up Precedent Matrix",
                "total_matching_arcs": 14,
                "concluded_outcomes": 4,
                "domain_counts": {"same": 6, "cross": 8, "small_scale": 0, "unknown": 0},
            },
            "anchor_context": {
                "ticker": "PCT",
                "cik": "0001830033",
                "company": "PureCycle Technologies, Inc.",
                "sic_code": "2821",
                "sic_industry": "Plastics Materials & Resins",
            },
            "precedent_rows": rows_14,
        }
    }
    wb_equal = bpw.compile_precedent_workbook(payload_equal_pool)
    cs_equal = wb_equal["Cohort Summary"]
    # Column D must NEVER claim 6 Direct Peers when all 14 cases are Outside-Industry
    if cs_equal["D28"].value == "Full Cohort Cases":
        assert cs_equal["D29"].value == 0
        assert cs_equal["D30"].value == 14
    else:
        assert cs_equal["D28"].value == "Structural Analog Scope"

    # Case B: total_matching_arcs == 40 (> loaded) but stale domain_counts violates subset invariant
    # (14 loaded Outside-Industry > 12 claimed full-cohort Outside-Industry, plus 6 phantom Direct Peers)
    payload_impossible_subset: dict[str, Any] = {
        "matrix_export": {
            "cohort_header": {
                "title": "PCT — FOAK Scale-Up Precedent Matrix",
                "total_matching_arcs": 40,
                "concluded_outcomes": 10,
                "domain_counts": {"same": 6, "cross": 12, "small_scale": 0, "unknown": 0},
            },
            "anchor_context": {
                "ticker": "PCT",
                "cik": "0001830033",
                "company": "PureCycle Technologies, Inc.",
                "sic_code": "2821",
                "sic_industry": "Plastics Materials & Resins",
            },
            "precedent_rows": rows_14,
        }
    }
    wb_subset = bpw.compile_precedent_workbook(payload_impossible_subset)
    cs_subset = wb_subset["Cohort Summary"]
    # Contradictory full-cohort domain counts must be suppressed in favor of Structural Analog Scope
    assert cs_subset["D28"].value == "Structural Analog Scope"
    assert isinstance(cs_subset["D29"].value, str)

    # Case C: Dedup drops self-precedent + duplicate Direct Peers when total_matching <= raw_loaded
    payload_dedup_recount: dict[str, Any] = {
        "matrix_export": {
            "cohort_header": {
                "title": "PCT — Dedup Domain Recount",
                "total_matching_arcs": 4,
                "domain_counts": {"same": 3, "cross": 1},
            },
            "anchor_context": {
                "ticker": "PCT",
                "cik": "0001830033",
                "company": "PureCycle Technologies, Inc.",
            },
            "precedent_rows": [
                {
                    "arc_id": 6001,
                    "ticker": "PCT",
                    "cik": "0001830033",
                    "company": "PureCycle Technologies, Inc.",
                    "domain_label": "Direct Peer",
                    "episode_state": "Active (<12m)",
                },
                {
                    "arc_id": 6002,
                    "ticker": "DNMR",
                    "cik": "0001790002",
                    "company": "Danimer Scientific, Inc.",
                    "domain_label": "Direct Peer",
                    "episode_state": "Dormant (>12m)",
                },
                {
                    "arc_id": 6003,
                    "ticker": "DNMR",
                    "cik": "0001790002",
                    "company": "Danimer Scientific Inc",
                    "domain_label": "Direct Peer",
                    "episode_state": "Dormant (>12m)",
                },
                {
                    "arc_id": 6004,
                    "ticker": "ERII",
                    "cik": "0001421517",
                    "company": "Energy Recovery, Inc.",
                    "domain_label": "Outside-Industry",
                    "episode_state": "Active (<12m)",
                },
            ],
        }
    }
    wb_dedup = bpw.compile_precedent_workbook(payload_dedup_recount)
    cs_dedup = wb_dedup["Cohort Summary"]
    # Only 1 Direct Peer (DNMR) and 1 Outside-Industry (ERII) survive dedup -> never claim 3 Direct Peers
    if cs_dedup["D28"].value == "Full Cohort Cases":
        assert cs_dedup["D29"].value == 1
        assert cs_dedup["D30"].value == 1
    else:
        assert cs_dedup["D28"].value == "Structural Analog Scope"


def test_compile_workbook_from_curated_arc_finder_and_get_arc_details_payload() -> None:
    """build_precedent_workbook must compile cleanly from curated arc_finder + get_arc_details JSON."""
    curated_payload: dict[str, Any] = {
        "query": "FOAK chemical plant commissioning delays and municipal project bond covenant waivers",
        "strategy": "turbopuffer_hybrid",
        "anchor_context": {
            "ticker": "PCT",
            "cik": "0001830033",
            "company": "PureCycle Technologies, Inc.",
            "sic_code": "2821",
            "sic_industry": "Plastics Materials & Resins",
            "baseline_industry": "specialty_chemicals",
        },
        "arcs": [
            {
                "arc_id": 8101,
                "company_ticker": "ARQ",
                "company_name": "Arq, Inc.",
                "company_cik": "1515156",
                "sic_code": "2890",
                "sic_industry": "Miscellaneous Chemical Products",
                "baseline_industry": ["specialty_chemicals"],
                "match_domain": "same",
                "start_date": "2023-02-01",
                "end_date": "2026-03-10",
                "compressed_label": "Red River GAC Facility Expansion & Feedstock Qualification",
                "mechanism": "capacity_expansion",
                "execution_vehicle": "operational_rollout",
                "catalyst": "commercial_scaling",
                "episode_state": "Active (<12m)",
                "trajectory": "Expansion → Defensive (inflected)",
                "factual_milestones": ["8-K 1.01 Material Agreement"],
                "situation_count": 5,
                "edgar_url": "https://www.sec.gov/Archives/edgar/data/1515156/000151515626000012/arq-10k.htm",
                "evidence_snippet": "Scaled granular activated carbon facility through commissioning delays.",
            },
            {
                "arc_id": 8102,
                "company_ticker": "LAZR",
                "company_name": "Luminar Technologies, Inc.",
                "company_cik": "0001758057",
                "is_delisted_backfill": True,
                "listing_status": "Delisted / Acquired",
                "sic_code": "3714",
                "sic_industry": "Motor Vehicle Parts & Accessories",
                "match_domain": "cross",
                "start_date": "2023-05-01",
                "end_date": "2025-12-18",
                "compressed_label": "Series Production Contract Manufacturing Ramp & Chapter 11",
                "mechanism": "organic_restructuring",
                "execution_vehicle": "organizational_restructuring",
                "catalyst": "liquidity_pressure",
                "episode_state": "Wind-Down / Abandoned",
                "trajectory_shape": "Expansion → Contraction (reversed)",
                "has_reversal": True,
                "factual_milestones": ["8-K 1.03 Bankruptcy"],
                "situation_count": 4,
                # Omit edgar_url on summary row to verify fallback from get_arc_details situation `url`
            },
            {
                "arc_id": 8103,
                "company_ticker": "PCT",
                "company_name": "PureCycle Technologies, Inc.",
                "company_cik": "0001830033",
                "sic_code": "2821",
                "compressed_label": "Ironton Flagship Self-Precedent Should Be Stripped",
            },
        ],
        "arc_details": [
            {
                "arc_id": 8101,
                "company_name": "Arq, Inc.",
                "situations": [
                    {
                        "filed_at": "2025-08-12",
                        "filing_type": "10-Q",
                        "item_type": "Item 2 MD&A",
                        "progress_stage": "Scaling",
                        "outcome_direction": "Defensive",
                        "action": "Disclosed thermal commissioning adjustments at Red River GAC line.",
                        "motivation": "Achieve commercial-grade activation yield targets.",
                        "accession_number": "0001515156-25-000041",
                        "url": "https://www.sec.gov/Archives/edgar/data/1515156/000151515625000041/arq-10q.htm",
                    }
                ],
            },
            {
                "arc_id": 8102,
                "company_name": "Luminar Technologies, Inc.",
                "situations": [
                    {
                        "filed_at": "2025-12-18",
                        "filing_type": "8-K",
                        "item_type": "Item 1.03",
                        "factual_milestone": "8-K 1.03 Bankruptcy",
                        "progress_stage": "Resolved",
                        "outcome_direction": "Contraction",
                        "action": "Filed voluntary Chapter 11 petition and $110M 363 sale process for LSI.",
                        "motivation": "Address unsustainable fixed manufacturing and convertible debt load.",
                        "accession_number": "0001758057-25-000091",
                        "url": "https://www.sec.gov/Archives/edgar/data/1758057/000175805725000091/lazr-8k.htm",
                    }
                ],
            },
        ],
    }

    wb = bpw.compile_precedent_workbook(curated_payload)
    assert wb.sheetnames == [
        "Cohort Summary",
        "Precedent Matrix",
        "Condition Scorecard",
        "SEC Filing Trail",
    ]
    _assert_zero_synthetic_outcome_artifacts(wb)

    pm = wb["Precedent Matrix"]
    # Self-precedent PCT (8103) stripped; Arq (8101) and Luminar (8102) kept
    assert pm.max_row == 6
    assert pm["A5"].value == "ARQ"
    assert pm["B5"].value == "0001515156"
    assert pm["C5"].value == "Active"
    assert pm["G5"].value == "Direct Peer"
    assert pm["N5"].value == "Active (<12m)"
    assert str(pm["R5"].value).startswith('=HYPERLINK("https://www.sec.gov/')
    assert "10-Q (2025-08-12)" in str(pm["R5"].value)

    # Delisted Luminar: blank ticker, 10-digit CIK, Outside-Industry, Wind-Down / Abandoned,
    # and primary_sec_url + form/date hydrated from get_arc_details `url` / `filing_type` / `filed_at`
    assert pm["A6"].value is None
    assert pm["B6"].value == "0001758057"
    assert pm["C6"].value == "Delisted / Acquired"
    assert pm["G6"].value == "Outside-Industry"
    assert pm["N6"].value == "Wind-Down / Abandoned"
    assert "8-K 1.03 Bankruptcy" in str(pm["O6"].value)
    assert str(pm["R6"].value).startswith('=HYPERLINK("https://www.sec.gov/')
    assert "8-K (2025-12-18)" in str(pm["R6"].value)

    # SEC Filing Trail populated cleanly from live get_arc_details situation keys (`url`, `filing_type`, `filed_at`)
    ft = wb["SEC Filing Trail"]
    assert ft.max_row == 6
    assert ft["A5"].value == "ARQ"
    assert ft["B5"].value == "0001515156"
    assert ft["F5"].value == "10-Q | Item 2 MD&A"
    assert str(ft["K5"].value).startswith('=HYPERLINK("https://www.sec.gov/')
    assert ft["A6"].value is None  # LAZR delisted ticker blanked in trail too!
    assert ft["F6"].value == "8-K | Item 1.03 (Bankruptcy)"
    assert "Chapter 11" in str(ft["I6"].value)
    assert str(ft["K6"].value).startswith('=HYPERLINK("https://www.sec.gov/')
    # evidence_snippet from arc_finder renders cleanly in Operational Mechanics (Col P)
    assert "granular activated carbon" in str(pm["P5"].value).lower()


def test_luminar_bankruptcy_precedence_and_purecycle_non_reversal_contraction() -> None:
    """Reproduce #10/#11 parity fixes: 8-K 1.03/3.01 > 5.01, and Contraction != auto-reversed."""
    ref = date(2026, 12, 6)

    # 1. Luminar 435205: Chapter 11 + 363 sale has BOTH 8-K 1.03 Bankruptcy AND 8-K 5.01 Change of Control
    luminar_row = {
        "arc_id": 435205,
        "company": "Luminar Technologies, Inc.",
        "resolution_type": "Pivot",
        "end_date": "2026-04-07",
        "factual_milestones": [
            "8-K 1.03 Bankruptcy",
            "8-K 3.01 Delisting",
            "8-K 5.01 Change of Control",
        ],
    }
    assert bpw.resolve_episode_state(luminar_row, reference_date=ref) == "Wind-Down / Abandoned"

    # 2. PureCycle 312526: Expansion -> Defensive -> Contraction without explicit reversal
    pct_row = {
        "arc_id": 312526,
        "company": "PureCycle Technologies, Inc.",
        "resolution_type": "Ongoing",
        "end_date": "2024-03-28",
        "trajectory_shape": None,
        "trajectory_sequence": "Expansion → Defensive → Contraction",
        "has_reversal": False,
        "factual_milestones": [],
    }
    collapsed = bpw.compress_trajectory_sequence(pct_row["trajectory_sequence"])
    assert collapsed == "Expansion → Defensive → Contraction (contracted)"
    assert "(reversed)" not in collapsed.lower()
    assert bpw.resolve_episode_state(pct_row, reference_date=ref) == "Dormant (>12m)"
    traj_text = bpw.format_trajectory_and_milestones(pct_row, reference_date=ref)
    assert traj_text == "Expansion → Defensive → Contraction (contracted)"

    # 3. Control: explicit has_reversal=True replaces (contracted) cleanly without stacking
    assert (
        bpw.format_trajectory_and_milestones(
            {
                "trajectory_shape": "Expansion → Defensive → Contraction (contracted)",
                "has_reversal": True,
            },
            reference_date=ref,
        )
        == "Expansion → Defensive → Contraction (reversed)"
    )


# ── 9. Workstream 4: Curated Multi-Arc, Merge Integrity, Block 1 & Parity ───


def test_curated_multi_arc_same_issuer_survives_and_drops_are_reported(tmp_path: Path) -> None:
    """BUG-1.1: Curated mode keeps distinct arc_ids for the same company and reports drops."""
    curated_payload: dict[str, Any] = {
        "query": "SiC wafer fab expansion and Chapter 11 restructuring precedents",
        "anchor_context": {
            "company_name": "PureCycle Technologies, Inc.",
            "company_ticker": "PCT",
            "cik": "0001830033",
            "sic_code": "2821",
            "sic_industry": "Plastics Materials & Resins",
            "baseline_industry": ["specialty_chemicals", "advanced_materials"],
        },
        "arcs": [
            {
                "arc_id": 9001,
                "company_ticker": "WOLF",
                "company_name": "Wolfspeed, Inc.",
                "company_cik": "895419",
                "sic_code": "3674",
                "sic_industry": "Semiconductors & Related Devices",
                "match_domain": "cross",
                "start_date": "2022-04-01",
                "end_date": "2024-11-15",
                "compressed_label": "Mohawk Valley 200mm SiC Fab Ramp (Expanded)",
                "mechanism": "capacity_expansion",
                "execution_vehicle": "operational_rollout",
                "catalyst": "commercial_scaling",
                "episode_state": "Dormant (>12m)",
                "trajectory_shape": "Expansion → Contraction (contracted)",
                "narrative_summary": "Commissioned 200mm SiC fab at Mohawk Valley with slow utilization ramp.",
            },
            {
                "arc_id": "9001",  # Identical arc_id as str -> must dedup without stripping trail
                "company_ticker": "WOLF",
                "company_name": "Wolfspeed, Inc.",
                "company_cik": "895419",
                "compressed_label": "Duplicate copy of 9001",
            },
            {
                "arc_id": 9002,
                "company_ticker": "WOLF",
                "company_name": "Wolfspeed, Inc.",
                "company_cik": "895419",
                "sic_code": "3674",
                "sic_industry": "Semiconductors & Related Devices",
                "match_domain": "cross",
                "start_date": "2025-03-01",
                "end_date": "2025-06-30",
                "compressed_label": "Prepackaged Chapter 11 Debt Restructuring (Bankruptcy)",
                "mechanism": "organic_restructuring",
                "execution_vehicle": "organizational_restructuring",
                "catalyst": "liquidity_pressure",
                "episode_state": "Wind-Down / Abandoned",
                "trajectory_shape": "Contraction (reversed)",
                "has_reversal": True,
                "factual_milestones": ["8-K 1.03 Bankruptcy"],
                "narrative_summary": "Entered restructuring support agreement to cut $4.6B of debt.",
            },
            {
                "arc_id": 9003,
                "company_ticker": "PCT",
                "company_name": "PureCycle Technologies, Inc.",
                "company_cik": "0001830033",
                "compressed_label": "Self-Precedent Anchor Arc Must Be Stripped",
            },
        ],
        "arc_details": [
            {
                "arc_id": "9001",
                "situations": [
                    {
                        "filed_at": "2024-11-15",
                        "filing_type": "10-Q",
                        "item_type": "Item 2 MD&A",
                        "action": "Reported 20% utilization at Mohawk Valley 200mm fab.",
                        "motivation": "Qualify automotive SiC wafer substrates.",
                        "accession_number": "0000895419-24-000088",
                        "url": "https://www.sec.gov/Archives/edgar/data/895419/000089541924000088/wolf-10q.htm",
                    }
                ],
            },
            {
                "arc_id": 9002,
                "situations": [
                    {
                        "filed_at": "2025-06-30",
                        "filing_type": "8-K",
                        "item_type": "Item 1.03",
                        "factual_milestone": "8-K 1.03 Bankruptcy",
                        "action": "Filed prepackaged Chapter 11 petitions in Southern District of Texas.",
                        "motivation": "De-lever capital structure following fab ramp cash burn.",
                        "accession_number": "0000895419-25-000042",
                        "url": "https://www.sec.gov/Archives/edgar/data/895419/000089541925000042/wolf-8k.htm",
                    }
                ],
            },
        ],
    }

    out_path = tmp_path / "curated_multi_arc.xlsx"
    summary = bpw.build_precedent_workbook(curated_payload, out_path)
    assert summary["precedent_count"] == 2
    assert summary["dropped_count"] == 2  # Self-precedent 9003 + duplicate 9001
    assert set(summary["dropped_arc_ids"]) == {"9001", "9003"}
    assert summary["filing_trail_count"] == 2

    wb = openpyxl.load_workbook(out_path)
    _assert_zero_synthetic_outcome_artifacts(wb)

    pm = wb["Precedent Matrix"]
    assert pm.max_row == 6  # Header row 4 + both Wolfspeed rows 5..6
    assert pm["D5"].value == "Wolfspeed, Inc."
    assert pm["D6"].value == "Wolfspeed, Inc."
    assert pm["J5"].value == "Mohawk Valley 200mm SiC Fab Ramp"
    assert pm["J6"].value == "Prepackaged Chapter 11 Debt Restructuring"

    # Both Wolfspeed episodes survive in SEC Filing Trail (kept 9001 trail NOT stripped!)
    ft = wb["SEC Filing Trail"]
    assert ft.max_row == 6
    assert "Mohawk Valley" in str(ft["I5"].value)
    assert "Chapter 11" in str(ft["I6"].value)

    # Condition Scorecard renders anchor company_name / company_ticker and humanized list baseline_industry
    sc = wb["Condition Scorecard"]
    assert sc["B6"].value == "PureCycle Technologies, Inc."
    assert sc["C6"].value == "PCT"
    assert sc["B9"].value == "Specialty Chemicals, Advanced Materials"
    assert "[" not in str(sc["A2"].value)

    # Raw matrix_export mode still deduplicates duplicate companies by default and reports drops,
    # while allow_multi_arc_per_issuer=True (CLI --allow-multi-arc-per-issuer) preserves both.
    raw_matrix_payload: dict[str, Any] = {
        "matrix_export": {
            "cohort_header": {"title": "Raw Matrix Export Multi-Arc Test"},
            "precedent_rows": [
                {
                    "arc_id": 9001,
                    "ticker": "WOLF",
                    "cik": "0000895419",
                    "company": "Wolfspeed, Inc.",
                    "episode_state": "Dormant (>12m)",
                },
                {
                    "arc_id": 9002,
                    "ticker": "WOLF",
                    "cik": "0000895419",
                    "company": "Wolfspeed, Inc.",
                    "episode_state": "Wind-Down / Abandoned",
                },
                {
                    "arc_id": 9010,
                    "ticker": "ON",
                    "cik": "0001097864",
                    "company": "ON Semiconductor Corporation",
                    "episode_state": "Active (<12m)",
                },
            ],
        }
    }
    raw_out = tmp_path / "raw_dedup.xlsx"
    raw_summary = bpw.build_precedent_workbook(raw_matrix_payload, raw_out)
    assert raw_summary["precedent_count"] == 2
    assert raw_summary["dropped_count"] == 1
    assert raw_summary["dropped_arc_ids"] == ["9002"]

    multi_out = tmp_path / "raw_multi.xlsx"
    multi_summary = bpw.build_precedent_workbook(
        raw_matrix_payload,
        multi_out,
        allow_multi_arc_per_issuer=True,
    )
    assert multi_summary["precedent_count"] == 3
    assert multi_summary["dropped_count"] == 0
    assert multi_summary["dropped_arc_ids"] == []

    # Verify CLI --allow-multi-arc-per-issuer flag + JSON summary stdout parity
    cli_in = tmp_path / "raw_matrix_payload.json"
    cli_out = tmp_path / "cli_multi.xlsx"
    cli_in.write_text(json.dumps(raw_matrix_payload), encoding="utf-8")
    proc = subprocess.run(
        [
            sys.executable,
            str(SCRIPT_PATH),
            "--input",
            str(cli_in),
            "--output",
            str(cli_out),
            "--allow-multi-arc-per-issuer",
        ],
        check=True,
        capture_output=True,
        text=True,
    )
    cli_summary = json.loads(proc.stdout)
    assert cli_summary["precedent_count"] == 3
    assert cli_summary["dropped_count"] == 0
    assert cli_summary["dropped_arc_ids"] == []


def test_curated_cohort_summary_block1_rows_6_to_9_reconcile_without_blanks() -> None:
    """BUG-2.1: Curated Cohort Summary rows 6-9 are never blank and reconcile 1:1 with Matrix."""
    payload: dict[str, Any] = {
        "cohort_header": {"title": "Curated Partial Header Cohort"},
        "arcs": [
            {
                "arc_id": 9201,
                "company_ticker": "ARQ",
                "company_name": "Arq, Inc.",
                "company_cik": "1515156",
                "episode_state": "Active (<12m)",
            },
            {
                "arc_id": 9202,
                "company_ticker": "WOLF",
                "company_name": "Wolfspeed, Inc.",
                "company_cik": "895419",
                "episode_state": "Dormant (>12m)",
            },
            {
                "arc_id": 9203,
                "company_ticker": "LAZR",
                "company_name": "Luminar Technologies, Inc.",
                "company_cik": "1758057",
                "is_delisted_backfill": True,
                "episode_state": "Wind-Down / Abandoned",
            },
        ],
    }

    wb = bpw.compile_precedent_workbook(payload)
    cs = wb["Cohort Summary"]
    # Row 6 = total count from len(precedent_rows); Rows 7-9 = live =COUNTIF formulas on Col N
    assert cs["B6"].value == 3
    assert cs["B7"].value == '=COUNTIF(\'Precedent Matrix\'!$N$5:$N$7, "Active (<12m)")'
    assert cs["B8"].value == '=COUNTIF(\'Precedent Matrix\'!$N$5:$N$7, "Dormant (>12m)")'
    assert cs["B9"].value == (
        '=COUNTIF(\'Precedent Matrix\'!$N$5:$N$7, "Reversed / Unwound")+'
        'COUNTIF(\'Precedent Matrix\'!$N$5:$N$7, "Merged / Acquired")+'
        'COUNTIF(\'Precedent Matrix\'!$N$5:$N$7, "Wind-Down / Abandoned")+'
        'COUNTIF(\'Precedent Matrix\'!$N$5:$N$7, "Factual 8-K Event")'
    )
    for row_idx in (6, 7, 8, 9):
        assert cs[f"A{row_idx}"].value is not None
        assert cs[f"B{row_idx}"].value is not None
        assert cs[f"C{row_idx}"].value is not None
        assert cs[f"D{row_idx}"].value is not None
    # Cross-sheet formula cells in B7:B9 use Wall Street green font (#008000)
    for row_idx in (7, 8, 9):
        assert cs[f"B{row_idx}"].font.color.rgb.endswith("008000")

    # Also verify fallback to cohort_base_rates when cohort_header is absent
    base_rates_payload: dict[str, Any] = {
        "cohort_base_rates": {
            "title": "Base Rates Fallback Cohort",
            "total_matching_arcs": 25,
            "concluded_outcomes": 7,
            "ongoing_breakdown": {
                "active_recent_lt_365d": 10,
                "stale_dormant_gt_365d": 8,
            },
        },
        "arcs": payload["arcs"],
    }
    wb_br = bpw.compile_precedent_workbook(base_rates_payload)
    cs_br = wb_br["Cohort Summary"]
    assert [cs_br[f"B{r}"].value for r in (6, 7, 8, 9)] == [25, 10, 8, 7]


def test_arc_details_merge_preserves_full_situations_narrative_and_filing_parity() -> None:
    """BUG-1.2, 1.3, 3.2, 3.3: Merge never clobbers details, appends extra details, keeps URL/date parity."""
    payload: dict[str, Any] = {
        "arcs": [
            {
                "arc_id": 9301,  # int in arcs vs str "9301" in arc_details
                "company_ticker": "ENVX",
                "company_name": "Enovix Corporation",
                "company_cik": "1828318",
                "compressed_label": "Fab2 Ramp",
                "narrative_summary": "",  # Empty string must NOT clobber detail_arc narrative_summary
                "edgar_url": "https://www.sec.gov/Archives/edgar/data/1828318/000182831823000001/stale-10k.htm",
                "situations": [
                    {
                        "filed_at": "2024-02-01",
                        "filing_type": "10-K",
                        "action": "Truncated 1-item preview that must not overwrite 3-item detail list.",
                    }
                ],
                "episode_state": "Active (<12m)",
            },
            {
                "arc_id": 9303,
                "company_ticker": "FALL",
                "company_name": "Fallback Source URLs Corp.",
                "company_cik": "1999001",
                "source_urls": [
                    "https://www.sec.gov/Archives/edgar/data/1999001/000199900125000001/fall-10k.htm"
                ],
                "episode_state": "Active (<12m)",
                "narrative_summary": "Demonstrates arc-level source_urls[0] fallback when situations carry no URL.",
            },
        ],
        "arc_details": [
            {
                "arc_id": "9301",
                "compressed_label": "Fab2 Malaysia High-Volume Battery Line Commissioning",
                "narrative_summary": "Commissioned Fab2 Agility and High-Volume lines in Malaysia after Fremont retooling.",
                # Unsorted situations + latest filing has NO URL -> primary filing must pick 2025-11-05 10-Q
                "situations": [
                    {
                        "filed_at": "2025-11-05",
                        "filing_type": "10-Q",
                        "item_type": "Item 2 MD&A",
                        "action": "Completed Fab2 SAT milestone and shipped smartphone qualification samples.",
                        "motivation": "Scale high-volume cell manufacturing in Malaysia.",
                        "accession_number": "0001828318-25-000077",
                        "url": "https://www.sec.gov/Archives/edgar/data/1828318/000182831825000077/envx-10q.htm",
                    },
                    {
                        "filed_at": "2024-05-01",
                        "filing_type": "8-K",
                        "item_type": "Item 2.05",
                        "factual_milestone": "8-K 2.05 Restructuring",
                        "action": "Transitioned Fremont R&D line to focus capital on Fab2 Malaysia.",
                        "motivation": "Reduce US fixed manufacturing overhead.",
                        "accession_number": "0001828318-24-000033",
                        "url": "https://www.sec.gov/Archives/edgar/data/1828318/000182831824000033/envx-8k.htm",
                    },
                    {
                        "filed_at": "2026-01-20",
                        "filing_type": "8-K",
                        "action": "URL-less follow-up update should not mismatch primary_sec_url.",
                        "url": None,
                    },
                ],
            },
            {
                "arc_id": "9302",  # NOT present in arcs -> must be appended, never discarded!
                "company_ticker": "SLDP",
                "company_name": "Solid Power, Inc.",
                "company_cik": "1844862",
                "compressed_label": "Electrolyte Pilot Line Scale-Up",
                "narrative_summary": "Expanded sulfide electrolyte pilot capacity for automotive OEM sampling.",
                "episode_state": "Active (<12m)",
                "situations": [
                    {
                        "filed_at": "2025-08-07",
                        "filing_type": "10-Q",
                        "item_type": "Item 2 MD&A",
                        "action": "Commissioned continuous electrolyte manufacturing line.",
                        "motivation": "Meet BMW and SK On validation volumes.",
                        "accession_number": "0001844862-25-000055",
                        "url": "https://www.sec.gov/Archives/edgar/data/1844862/000184486225000055/sldp-10q.htm",
                    }
                ],
            },
        ],
    }

    wb = bpw.compile_precedent_workbook(payload)
    pm = wb["Precedent Matrix"]
    assert pm.max_row == 7  # 9301, 9303, plus appended 9302

    # 9301 kept longer compressed_label, full narrative_summary, and matched 2025-11-05 10-Q URL + label
    assert pm["J5"].value == "Fab2 Malaysia High-Volume Battery Line Commissioning"
    assert "Fab2 Agility" in str(pm["P5"].value)
    assert (
        pm["R5"].value
        == '=HYPERLINK("https://www.sec.gov/Archives/edgar/data/1828318/000182831825000077/envx-10q.htm","10-Q (2025-11-05)")'
    )

    # 9303 fell back to source_urls[0]
    assert "fall-10k.htm" in str(pm["R6"].value)

    # 9302 (only in arc_details) was appended cleanly
    assert pm["A7"].value == "SLDP"
    assert pm["D7"].value == "Solid Power, Inc."
    assert "sulfide electrolyte" in str(pm["P7"].value)

    # SEC Filing Trail has all 3 chronological 9301 situations + 1 situation for 9302
    ft = wb["SEC Filing Trail"]
    assert ft.max_row == 8
    assert [ft[f"E{r}"].value for r in (5, 6, 7)] == [
        date(2024, 5, 1),
        date(2025, 11, 5),
        date(2026, 1, 20),
    ]
    assert ft["A8"].value == "SLDP"


def test_listing_status_parity_and_legacy_outcome_regex_hardening() -> None:
    """BUG-3.7, 3.8 & regex hardening: delisted badge parity + zero legacy outcome suffix/subtitle leaks."""
    # 1. Listing Status parity: row with blanked delisted ticker via CIK propagation NEVER shows Active
    payload: dict[str, Any] = {
        "matrix_export": {
            "cohort_header": {
                "title": "Legacy Subtitle Scrubbing Verification",
                "subtitle": "140 cases · Expanded · Ongoing",
            },
            "precedent_rows": [
                {
                    "arc_id": 9401,
                    "ticker": "OLDT",
                    "cik": "0001888111",
                    "listing_status": "Active",  # Stale upstream label contradicted by trail delisting
                    "company": "OldTech Acquired Corp.",
                    "case_label": "Cloud Migration (Expanded)",
                    "episode_state": "Merged / Acquired",
                },
            ],
            "filing_trail_rows": [
                {
                    "arc_id": 9401,
                    "ticker": "OLDT",
                    "clean_ticker": None,
                    "cik": "0001888111",
                    "company": "OldTech Acquired Corp.",
                    "filing_date": "2024-05-01",
                    "form_and_section": "8-K | Item 3.01",
                    "action": "Delisted from Nasdaq following acquisition.",
                }
            ],
        }
    }
    wb = bpw.compile_precedent_workbook(payload)
    _assert_zero_synthetic_outcome_artifacts(wb)

    pm = wb["Precedent Matrix"]
    assert pm["A5"].value is None
    assert pm["C5"].value == "Delisted / Acquired"
    assert pm["J5"].value == "Cloud Migration"

    cs = wb["Cohort Summary"]
    assert "Expanded · Ongoing" not in str(cs["A2"].value)
    assert "Episode State" in str(cs["A2"].value)

    # 2. Direct unit checks on hardened suffix/prefix/subtitle regexes & humanize_label list handling
    for raw_label, expected in (
        ("Fab Expansion (Success)", "Fab Expansion"),
        ("Fab Expansion (Expanded)", "Fab Expansion"),
        ("Plant Closure (Wind-Down / Abandoned)", "Plant Closure"),
        ("Take Private (Merged / Acquired)", "Take Private"),
        ("Asset Sale (Acquired)", "Asset Sale"),
        ("JV Exit (Terminated)", "JV Exit"),
        ("Price Reset (Unwound)", "Price Reset"),
        ("Tier Shift (Reversed)", "Tier Shift"),
        ("Debt Restructuring (Bankruptcy)", "Debt Restructuring"),
    ):
        assert bpw.format_case_label({"case_label": raw_label}) == expected

    assert bpw._sanitize_cohort_subtitle("Expanded · Ongoing", "CLEAN_FALLBACK") == "CLEAN_FALLBACK"
    assert bpw._sanitize_cohort_subtitle("45 cases · Expanded · Merged", "CLEAN_FALLBACK") == "CLEAN_FALLBACK"
    assert (
        bpw.humanize_label(["specialty_chemicals", "data_infrastructure"])
        == "Specialty Chemicals, Data Infrastructure"
    )

    # 3. SKILL.md standardization checks
    skill_text = SKILL_MD_PATH.read_text(encoding="utf-8")
    assert "Condition Ledger" not in skill_text
    assert "Condition Scorecard" in skill_text
    for canonical_ind in ('"semiconductor"', '"enterprise_software_development"', '"data_infrastructure"'):
        assert canonical_ind in skill_text
    assert "preserving multiple distinct `arc_id` episodes per issuer" in skill_text
    assert "legacy `evidence_quotes` only when present on older filings" in skill_text


# ── 10. Workstream B: Canonical Issuer Status, 8-K 1.02 & 4-Digit SIC ────────


def test_canonical_issuer_status_subsequent_event_and_cohort_summary_reconciliation() -> None:
    """Active (Post-Ch. 11) + issuer_subsequent_event render cleanly and reconcile 1:1 in Cohort Summary."""
    payload: dict[str, Any] = {
        "anchor_context": {
            "ticker": "AMKR",
            "cik": "0001047127",
            "company": "Amkor Technology, Inc.",
            "sic_code": "3674",
            "sic_industry": "Semiconductors & Related Devices",
            "baseline_industry": ["semiconductor"],
            "revenue_m": 6300.0,
        },
        "arcs": [
            {
                "arc_id": 9501,
                "company_ticker": "WOLF",
                "company_name": "Wolfspeed, Inc.",
                "company_cik": "895419",
                "issuer_status": "Active (Post-Ch. 11)",
                "listing_status": "Active",  # Legacy flat value must NOT overwrite canonical issuer_status
                "terminal_event_type": "8-K 1.03 Bankruptcy",
                "terminal_event_date": "2025-09-30",
                "issuer_subsequent_event": "8-K 1.03 Bankruptcy (2025-09-30)",
                "activity_status": "Dormant (>12m)",
                "sic_code": "3674",
                "sic_industry": "Semiconductors & Related Devices",
                "start_date": "2022-04-01",
                "end_date": "2024-11-15",
                "compressed_label": "Mohawk Valley 200mm SiC Fab Build",
                "trajectory_shape": "Expansion (steady)",
                "has_reversal": False,
                "narrative_summary": "Built 200mm SiC wafer fab in Mohawk Valley prior to Chapter 11 restructuring.",
            },
            {
                "arc_id": 9502,
                "company_ticker": "LAZR",
                "company_name": "Luminar Technologies, Inc.",
                "company_cik": "1758057",
                "issuer_status": "Bankrupt / Delisted",
                "sic_code": "3714",
                "sic_industry": "Motor Vehicle Parts & Accessories",
                "start_date": "2023-01-01",
                "end_date": "2025-12-18",
                "compressed_label": "Series Production Contract Manufacturing",
                "trajectory_shape": "Expansion → Contraction (reversed)",
                "has_reversal": True,
                "factual_milestones": ["8-K 1.03 Bankruptcy"],
                "narrative_summary": "Filed Chapter 11 and ran 363 asset sale process.",
            },
            {
                "arc_id": 9503,
                "company_ticker": "CTXS",
                "company_name": "Citrix Systems, Inc.",
                "company_cik": "877890",
                "issuer_status": "Acquired / Delisted",
                "sic_code": "7372",
                "sic_industry": "Prepackaged Software",
                "start_date": "2020-01-01",
                "end_date": "2022-09-30",
                "compressed_label": "Cloud Subscription Transition",
                "episode_state": "Merged / Acquired",
                "trajectory_shape": "Expansion (steady)",
            },
            {
                "arc_id": 9504,
                "company_ticker": "ON",
                "company_name": "ON Semiconductor Corporation",
                "company_cik": "1097864",
                "issuer_status": "Active",
                "activity_status": "Active (<12m)",
                "sic_code": "3674",
                "sic_industry": "Semiconductors & Related Devices",
                "start_date": "2022-06-01",
                "end_date": "2026-02-15",
                "compressed_label": "SiC Wafer Capacity Expansion",
                "trajectory_shape": "Expansion (steady)",
            },
            {
                "arc_id": 9505,
                "company_ticker": "OLDX",
                "company_name": "Legacy Delisted Corp.",
                "company_cik": "1900001",
                "issuer_status": "Delisted",
                "sic_code": "3699",
                "sic_industry": "Electrical Machinery & Equipment",
                "start_date": "2021-01-01",
                "end_date": "2024-01-15",
                "compressed_label": "Legacy Packaging Line",
                "terminal_event_type": "8-K 3.01 Delisting",
                "terminal_event_date": "2024-08-01",
                "trajectory_shape": "Expansion (steady)",
            },
        ],
    }

    normalized = bpw.normalize_workbook_payload(payload)
    wolf_row = normalized.precedent_rows[0]
    assert wolf_row["issuer_status"] == "Active (Post-Ch. 11)"
    assert wolf_row["activity_status"] == "Dormant (>12m)"
    assert wolf_row["issuer_subsequent_event"] == "8-K 1.03 Bankruptcy (2025-09-30)"
    assert wolf_row["terminal_event_type"] == "8-K 1.03 Bankruptcy"
    assert wolf_row["terminal_event_date"] == "2025-09-30"

    wb = bpw.compile_precedent_workbook(payload)
    pm = wb["Precedent Matrix"]

    # Row 5 (Wolfspeed): active ticker preserved, status NOT flattened to plain Active,
    # and issuer_subsequent_event appended clearly in Trajectory & Milestones
    assert pm["A5"].value == "WOLF"
    assert pm["C5"].value == "Active (Post-Ch. 11)"
    assert pm["N5"].value == "Dormant (>12m)"
    assert pm["O5"].value == "Expansion (steady) · Issuer: 8-K 1.03 Bankruptcy (2025-09-30)"

    # Row 6 (Luminar): Bankrupt / Delisted preserved & ticker blanked
    assert pm["A6"].value is None
    assert pm["C6"].value == "Bankrupt / Delisted"

    # Row 7 (Citrix): Acquired / Delisted preserved & ticker blanked
    assert pm["A7"].value is None
    assert pm["C7"].value == "Acquired / Delisted"

    # Row 8 (ON Semi): plain Active preserved & ticker intact
    assert pm["A8"].value == "ON"
    assert pm["C8"].value == "Active"
    assert pm["N8"].value == "Active (<12m)"

    # Row 9 (OLDX): Delisted preserved, ticker blanked, and subsequent terminal_event synthesized
    assert pm["A9"].value is None
    assert pm["C9"].value == "Delisted"
    assert pm["O9"].value == "Expansion (steady) · Issuer: 8-K 3.01 Delisting (2024-08-01)"

    # Cohort Summary Listing Status Mix covers every distinct status in Precedent Matrix 1:1
    cs = wb["Cohort Summary"]
    listing_banner_row = next(
        r
        for r in range(1, cs.max_row + 1)
        if isinstance(cs[f"A{r}"].value, str) and cs[f"A{r}"].value.startswith("Listing Status Mix")
    )
    first_ls_row = listing_banner_row + 2
    ls_labels: list[str] = []
    ls_formulas: list[str] = []
    cur = first_ls_row
    while cs[f"A{cur}"].value != "Total Loaded Precedents":
        ls_labels.append(str(cs[f"A{cur}"].value))
        ls_formulas.append(str(cs[f"B{cur}"].value))
        cur += 1
    total_ls_row = cur

    matrix_statuses = [str(pm[f"C{r}"].value) for r in range(5, 10)]
    assert set(matrix_statuses).issubset(set(ls_labels))
    assert "Active (Post-Ch. 11)" in ls_labels
    assert "Bankrupt / Delisted" in ls_labels
    assert "Acquired / Delisted" in ls_labels
    assert "Delisted" in ls_labels
    for label, formula in zip(ls_labels, ls_formulas, strict=True):
        assert formula == f'=COUNTIF(\'Precedent Matrix\'!$C$5:$C$9, "{label}")'
    assert cs[f"B{total_ls_row}"].value == f"=SUM(B{first_ls_row}:B{total_ls_row - 1})"
    # Simulated SUM across exact COUNTIF buckets reconciles 1:1 with len(precedent_rows) == 5
    reconciled_total = sum(matrix_statuses.count(lbl) for lbl in ls_labels)
    assert reconciled_total == len(payload["arcs"]) == 5

    # Idempotence: already-present Issuer: note is never duplicated
    assert (
        bpw.format_trajectory_and_milestones(
            {
                "trajectory_and_milestones": "Expansion (steady) · Issuer: 8-K 1.03 Bankruptcy (2025-09-30)",
                "issuer_subsequent_event": "8-K 1.03 Bankruptcy (2025-09-30)",
            }
        )
        == "Expansion (steady) · Issuer: 8-K 1.03 Bankruptcy (2025-09-30)"
    )


def test_8k_102_not_auto_classified_as_reversed_unwound() -> None:
    """8-K 1.02 Contract Terminated stays a neutral factual milestone, never auto-reversed."""
    ref = date(2026, 3, 15)

    # 1. Pure 8-K 1.02 without reversal evidence -> Factual 8-K Event (never Reversed / Unwound)
    row_102 = {
        "company": "Amkor Technology, Inc.",
        "end_date": "2026-01-10",
        "trajectory_shape": "Expansion (steady)",
        "has_reversal": False,
        "factual_milestones": ["8-K 1.02 Contract Terminated"],
    }
    assert bpw.resolve_episode_state(row_102, reference_date=ref) == "Factual 8-K Event"
    assert bpw.format_trajectory_and_milestones(row_102, reference_date=ref) == (
        "Expansion (steady) · 8-K 1.02 Contract Terminated"
    )

    # 2. Stale upstream episode_state="Reversed / Unwound" caused solely by 8-K 1.02 is corrected
    stale_102 = {
        **row_102,
        "episode_state": "Reversed / Unwound",
    }
    assert bpw.resolve_episode_state(stale_102, reference_date=ref) == "Factual 8-K Event"

    # 3. Genuine reversal alongside 8-K 1.02 still resolves to Reversed / Unwound
    genuine_rev_102 = {
        **row_102,
        "has_reversal": True,
    }
    assert bpw.resolve_episode_state(genuine_rev_102, reference_date=ref) == "Reversed / Unwound"

    # 4. Adverse/terminal 8-K signals retain their severity (1.03, 3.01, 2.06, 2.05)
    assert (
        bpw.resolve_episode_state(
            {"company": "Bankrupt Co", "factual_milestones": ["8-K 1.03 Bankruptcy"]},
            reference_date=ref,
        )
        == "Wind-Down / Abandoned"
    )
    assert (
        bpw.resolve_episode_state(
            {"company": "Delist Co", "factual_milestones": ["8-K 3.01 Delisting"]},
            reference_date=ref,
        )
        == "Wind-Down / Abandoned"
    )
    assert (
        bpw.resolve_episode_state(
            {"company": "Impair Co", "factual_milestones": ["8-K 2.06 Impairment"]},
            reference_date=ref,
        )
        == "Reversed / Unwound"
    )
    assert (
        bpw.resolve_episode_state(
            {"company": "Restruct Co", "factual_milestones": ["8-K 2.05 Restructuring"]},
            reference_date=ref,
        )
        == "Factual 8-K Event"
    )


def test_infer_domain_from_anchor_exact_4digit_sic_never_lumps_2digit_prefix() -> None:
    """2-digit SIC 36xx (3674 vs 3699) must be Outside-Industry; exact 4-digit 3674 is Direct Peer."""
    amkr_anchor = {
        "ticker": "AMKR",
        "cik": "0001047127",
        "company": "Amkor Technology, Inc.",
        "sic_code": "3674",
        "baseline_industry": ["semiconductor", "manufacturing_industrial", "technology"],
        "revenue_m": 6300.0,
    }

    # 3674 vs 3699 (e.g. Array Technologies / IPG Photonics) — even sharing umbrella tags -> Outside-Industry
    assert (
        bpw._infer_domain_from_anchor(
            {
                "company": "Array Technologies, Inc.",
                "sic_code": "3699",
                "baseline_industry": ["manufacturing_industrial", "solar_energy"],
                "revenue_m": 900.0,
            },
            amkr_anchor,
        )
        == "Outside-Industry"
    )
    assert (
        bpw._infer_domain_from_anchor(
            {
                "company": "IPG Photonics Corporation",
                "sic_code": "3699",
                "baseline_industry": ["technology", "industrial_lasers"],
                "revenue_m": 1000.0,
            },
            amkr_anchor,
        )
        == "Outside-Industry"
    )

    # Exact 4-digit SIC match (3674 vs 3674) -> Direct Peer
    assert (
        bpw._infer_domain_from_anchor(
            {
                "company": "Wolfspeed, Inc.",
                "sic_code": "3674",
                "revenue_m": 800.0,
            },
            amkr_anchor,
        )
        == "Direct Peer"
    )

    # Specific non-umbrella baseline_industry overlap -> Direct Peer
    assert (
        bpw._infer_domain_from_anchor(
            {
                "company": "Semiconductor Equipment Peer",
                "sic_code": "3559",
                "baseline_industry": ["semiconductor"],
                "revenue_m": 1200.0,
            },
            amkr_anchor,
        )
        == "Direct Peer"
    )

    # Sub-scale revenue (<$25M vs >=$250M anchor) -> Small-Scale Analogue even with matching SIC
    assert (
        bpw._infer_domain_from_anchor(
            {
                "company": "Micro Semi Startup",
                "sic_code": "3674",
                "revenue_m": 12.5,
            },
            amkr_anchor,
        )
        == "Small-Scale Analogue"
    )

    # End-to-end check inside workbook normalization (curated payload without explicit match_domain)
    wb = bpw.compile_precedent_workbook(
        {
            "anchor_context": amkr_anchor,
            "arcs": [
                {
                    "arc_id": 9601,
                    "company_ticker": "ARRY",
                    "company_name": "Array Technologies, Inc.",
                    "company_cik": "1820721",
                    "sic_code": "3699",
                    "baseline_industry": ["manufacturing_industrial"],
                    "episode_state": "Active (<12m)",
                },
                {
                    "arc_id": 9602,
                    "company_ticker": "WOLF",
                    "company_name": "Wolfspeed, Inc.",
                    "company_cik": "895419",
                    "sic_code": "3674",
                    "episode_state": "Dormant (>12m)",
                },
            ],
        }
    )
    pm = wb["Precedent Matrix"]
    assert pm["G5"].value == "Outside-Industry"
    assert pm["G6"].value == "Direct Peer"


def test_skill_md_turbopuffer_workbook_pipeline_and_issuer_status_docs() -> None:
    """SKILL.md codifies single Turbopuffer-first workbook flow, coarse-enum warning, and issuer_status."""
    skill_text = SKILL_MD_PATH.read_text(encoding="utf-8")
    assert "issuer_status" in skill_text
    assert "issuer_subsequent_event" in skill_text
    assert "Active (Post-Ch. 11)" in skill_text
    assert "Wolfspeed" in skill_text
    assert "8-K 1.02" in skill_text
    assert "grocery or auto-parts" in skill_text
    assert "Do **not** pass coarse `mechanism` or `execution_vehicle` filters" in skill_text


