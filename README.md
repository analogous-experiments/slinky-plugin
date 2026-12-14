# Slinky Precedent Research Plugin

Slinky is a structured knowledge base of 100,000+ multi-year corporate episodes across active, acquired, and delisted public companies. Instead of sifting through raw disclosures, search natively by **strategic precedent**—finding companies across industries that attempted similar strategic moves, capital-structure shifts, or M&A bets, inspecting directional pre/post XBRL financials (`FY` vs. `Standalone Q` strictly separated), and tracing every claim to source SEC EDGAR filings. Defaults to crisp chat synthesis (`depth="brief"`) with opt-in `depth="deep"` teardowns or 4-tab `.xlsx` Precedent Matrix workbooks (`depth="workbook"`), without emitting redundant `.docx` summaries.

## Installing

### Claude Code

```shell
# Direct 1-command install (Claude Code v2.1.292+)
claude plugin install slinky --marketplace analogous-experiments/slinky-plugin

# Universal shell install (all Claude Code versions with plugin support)
claude plugin marketplace add analogous-experiments/slinky-plugin && claude plugin install slinky@slinky
```

Or inside an active Claude Code session (v2.1.275+):

```text
/plugin install slinky --marketplace analogous-experiments/slinky-plugin
```

### Universal Agent Skills CLI (`skills`)

```shell
npx skills add analogous-experiments/slinky-plugin
```

### MCP Server Only (Any Streamable HTTP Client)

```shell
claude mcp add slinky-remote-kb --transport http https://mcp.slinky.so/mcp
```

After installing, run `/mcp` (or invoke `/slinky:research SNOW`) and your MCP client will prompt browser sign-in to your Slinky account via OAuth.

---

## Requirements & Data Handling

Connects to Slinky's hosted remote MCP server (`https://mcp.slinky.so/mcp`), an OAuth 2.1 Protected Resource Server (Official MCP Registry manifest: [`server.json`](server.json), identifier `so.slinky/mcp`).

- **Authentication & Free Tier:** Your MCP client prompts browser sign-in to your Slinky account via standard OAuth 2.1 with PKCE (`S256`). Free self-serve accounts include **`50` successful tool calls per UTC month with no credit card required** at [slinky.so/signup](https://slinky.so/signup) (higher-volume / team limits via `aly@anlgs.com`). No local scripts are bundled.
- **Data Sent:** Only structured search parameters (tickers, strategic filters, and research prompts) are sent to retrieve read-only public SEC filing records. No local files are read or transmitted.
- **Links & Policies:** [Docs & Setup](https://slinky.so/docs) · [Privacy Policy](https://slinky.so/privacy) · [Terms of Service](https://slinky.so/terms) · Maintained by [Analogous](https://slinky.so).

## What Slinky Covers

Query Slinky by **strategic precedent** across active, acquired, and delisted SEC filers (2015–present, `T+1` cadence across Forms `8-K`, `10-Q`, and `10-K`): clean tickers, 10-digit SEC CIKs, episode windows, operational mechanics, clickable EDGAR provenance trails, and directional pre/post XBRL financials (`FY` and `Standalone Q` reported separately). Slinky does not provide live market quotes, consensus estimates, or price targets.

---

## Components

### Remote MCP Server (4 Decoupled Read-Only KB Tools + 1 Resource)

Bundled via [`mcp.json`](mcp.json) / [`.mcp.json`](.mcp.json) (`https://mcp.slinky.so/mcp`). Every default tool exposes a human-readable `title` and read-only annotations (`readOnlyHint=True`, `destructiveHint=False`, `idempotentHint=True`, `openWorldHint=False`).

| Tool | Purpose |
|------|---------|
| `search_precedents` | Unified free-text, anchor-company, peer-basket, and structured precedent search (`mechanism`, `execution_vehicle`, `catalyst`, `strategic_intent`, `outcome`, `condition_only`, `pattern_id`, `subject_industries` vs. `restrict_to_industries`) with cohort outcome mix (`cohort_scope`: `full_cohort` \| `retrieved_sample`), automatic Direct Peer vs. Outside-Industry tagging, objective diverse top-K inline hydration (`depth`: `brief` / `deep` / `workbook`), and `matrix_export` in workbook mode |
| `get_company_profile` | Single-call strategic profile scoped to one issuer CIK (covering active, acquired, and delisted companies): historical cases with top-K inline details (`depth`: `brief` / `deep`), unpooled `FY` vs. `Standalone Q` financial snapshots, and recent non-procedural `T+1` SEC filings |
| `get_case_details` | Targeted deep-dive for a batch of 1–6 `case_ids`: chronological filing milestones, verbatim quotes, EDGAR links, resolution evidence, and raw unpooled `FY` vs. `Standalone Q` financial rows |
| `search_filings` | Recent `T+1` SEC filing catalyst feed and scoped disclosure search (`days_back`, `companies`, `industries`, `situation_kind`, `strategic_intent`, `keyword`) with procedural noise filtering enabled by default (`depth`: `brief` / `deep` / `workbook`; attaches `wire_rows` in workbook mode) |

**MCP Resource:** `slinky://taxonomy` — zero-cost reference resource serving active `v3` controlled filter vocabularies, industry/business-model taxonomies, and condition-episode guidance without consuming monthly tool quota.

### Built-in MCP Prompts

| Prompt | Arguments | Purpose |
|--------|-----------|---------|
| `stress_test_company` | `ticker_or_company`, `thesis_or_move=""`, `depth="brief"` | Stress-test a company's move, deal, or capital structure against cross-industry precedents |
| `precedent_cohort_sweep` | `strategic_pattern`, `depth="brief"` | Top-down cross-industry sweep comparing enabling vs. breakdown conditions |
| `watchlist_triage` | `tickers=""`, `days_back=14`, `depth="brief"` | Triage recent `T+1` filing catalysts across a watchlist ranked by precedent depth |

### `/slinky:research` Skill & Optional 4-Tab `.xlsx` Workbook

[`skills/research/SKILL.md`](skills/research/SKILL.md) unifies **Mode A (`T+1` watchlist triage)**, **Mode B (company/deal stress tests)**, and **Mode C (cross-industry pattern sweeps)**:

- **`depth="brief"` (default):** Fast inline prose and compact tables in 1–2 tool calls (no `.xlsx` or `.docx`).
- **`depth="deep"` (opt-in):** Inline-hydrates 4 contrasting precedents for a Condition Ledger, Negative Mappings, and Counterfactuals.
- **`depth="workbook"` (opt-in):** Attaches `matrix_export` (`search_precedents`, defaulting `detail_limit=0` since cases are hydrated inside `matrix_export`; pass `detail_limit` explicitly or follow up with `get_case_details` for cover-note quotes) or `wire_rows` (`search_filings`) so your host agent compiles a 4-tab `<slug>_precedent_comps.xlsx` workbook (`Cohort Summary`, `Precedent Matrix`, `Anchor Scorecard` / `Sector Breakdown` / `Disclosure Wire`, and `SEC Filing Trail`) using its built-in spreadsheet / `openpyxl` capability or natively inside `Claude in Excel`—refusing to emit blank dummy files when zero rows match.

---

## Quick-Start Examples

```text
/slinky:research this week
/slinky:research SNOW, CRWV, WYFI last 14 days
/slinky:research Stress-test CRWV funding GPU capex with long-term leases under high leverage
/slinky:research How have infrastructure operators fared externalizing internal compute capacity?
/slinky:research IC teardown and pre-mortem on CRWV
```

---

## License & Service Terms

The plugin manifests and skill definitions in this repository are licensed under the [MIT License](LICENSE). Access to the hosted Slinky Knowledge Base and remote MCP service at [slinky.so](https://slinky.so) is governed separately by Slinky's [Terms of Service](https://slinky.so/terms) and [Privacy Policy](https://slinky.so/privacy).
