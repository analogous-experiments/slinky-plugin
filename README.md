# Slinky Precedent Research Plugin

Slinky is a structured knowledge base of 100,000+ multi-year corporate episodes across active and delisted public companies. Instead of sifting through disclosures, you can natively search by strategic precedent—finding companies that adopted similar strategic moves, capital-structure shifts, or M&A bets across industries, tracing operational mechanics and exact episode windows to source SEC filings, and optionally inspecting directional pre/post XBRL financials. Defaults to crisp chat synthesis with optional **FactSet/Bloomberg/CapIQ-ready 4-tab `.xlsx` Structural Precedent Comps** workbooks in Claude (`claude.ai`, Claude Desktop, Claude in Excel, Claude Code).

## Requirements & Data Handling

Connects to Slinky's hosted remote MCP server (`https://mcp.slinky.so/mcp`), an OAuth 2.1 Protected Resource Server.

- **Authentication:** Requires an approved Slinky account. Contains no credentials or API keys. Claude discovers OAuth metadata via `/.well-known/oauth-protected-resource`, registers with PKCE (`S256`), and opens `https://slinky.so/oauth/consent`.
- **Data Sent:** Structured search parameters (tickers, strategic filters, research prompts) and OAuth bearer token only. No local files or environment variables are transmitted.
- **Links & Support:** [Privacy Policy](https://slinky.so/privacy) · [Terms of Service](https://slinky.so/terms) · [Setup & Docs](https://slinky.so/mcp/setup) · [aly@anlgs.com](mailto:aly@anlgs.com)

Maintained by Analogous ([slinky.so](https://slinky.so)).

## What Slinky Covers

Instead of sifting through raw filings, query Slinky by **strategic precedent**: build cross-industry rosters of active and delisted companies that attempted similar strategic moves, capital-structure shifts, or M&A bets—complete with clean tickers, 10-digit zero-padded SEC CIKs, native `YYYY-MM-DD` episode date windows, factual episode states, collapsed trajectory shapes, Form 8-K material milestones, operational mechanics, clickable EDGAR provenance trails ready for FactSet/Bloomberg/CapIQ add-in formulas, and optional directional pre/post XBRL financials (`FY` and standalone `Q` reported separately). Slinky does not provide live market quotes, consensus estimates, or price targets.

---

## Components

### Remote MCP Server (12 Read-Only Tools & 3 Built-in Prompts)

Bundled via `.mcp.json` (`type: "http"`, `https://mcp.slinky.so/mcp`). All 12 tools are read-only (`readOnlyHint=True`).

| Tool | Purpose |
|------|---------|
| `query_arcs_by_predicates` | Filter precedents by strategic mechanism, execution vehicle, catalyst, intent, or ticker (`output_mode`: `chat` / `workbook` / `deep`, anchor coordinate inheritance, and optional matrix export) |
| `query_situations_by_predicates` | Evidence-level SEC and news situations filtered by `keyword`, `strategic_intent`, `situation_kind`, and tickers to verify concrete operational/contractual mechanics |
| `query_canonicals_by_predicates` | Supporting cohort index of recurring structural patterns ranked by matching case count |
| `list_predicate_vocabulary` | Enumerate active `v3` controlled filter vocabularies and aliases |
| `arc_finder` | Natural-language search for raw strategic situations (`action` + `motivation`) with server-side query framing and relevance-ring ranking |
| `get_arc_details` | Full episode record for 1 ID or a batch of up to 6 `arc_ids`: chronological filings, quotes, EDGAR links, and unpooled `FY` vs. standalone `Q` financials |
| `search_canonical_patterns` | Natural-language search over recurring cross-industry strategic patterns (supporting cohort index alongside predicate queries) |
| `find_pattern_exemplars` | Exemplar companies and documented filing trajectories for a structural pattern |
| `get_situations_by_pattern` | Filing and news situations belonging to a pattern |
| `get_company_history` | Unified multi-year strategic history for a company name or ticker |
| `get_recent_news_situations` | Recent `T+1` SEC filing disclosures with procedural noise filtering, round-robin multi-ticker watchlist allocation, and optional wire export |
| `search_company_pages` | Semantic search over archived company foundational pages |

**Built-in MCP prompts:** `stress_test_company`, `precedent_cohort_sweep`, `watchlist_triage` (each supports `output_mode`: `chat` | `workbook` | `deep`).

### `/slinky:research` Skill

[`skills/research/SKILL.md`](skills/research/SKILL.md) routes three analyst workflows—**`T+1` watchlist triage** (with round-robin per-ticker allocation and explicit `truncated` / `per_ticker_counts` metadata), **company/deal stress tests** (via a 2-step Query-Entry Cascade: copying matching anchor episode coordinates into `query_arcs_by_predicates`, or routing un-stitched/`T+0`/hypothetical moves through `arc_finder`, paired with `query_situations_by_predicates` for concrete operational evidence), and **cross-industry pattern sweeps**—with depth routing:

- **`chat` (default):** Fast inline prose and compact tables (no `.xlsx` or `.docx`).
- **`deep` (opt-in):** Unpacks 2–4 contrasting precedents for a Condition Ledger, Negative Mappings, and Counterfactuals.
- **`workbook` (opt-in):** Pairs an executive cover note with a **FactSet/Bloomberg/CapIQ-ready 4-tab `<slug>_precedent_comps.xlsx` Structural Precedent Comps** workbook (`Cohort Summary`, `Precedent Matrix`, `Condition Scorecard` / `Sector Breakdown` / `Disclosure Wire`, and `SEC Filing Trail`) with clean tickers (blank when delisted/unmapped), 10-digit CIKs, listing status badges, `Domain` badges (`Direct Peer`, `Outside-Industry`, `Small-Scale Analogue`), native `YYYY-MM-DD` episode windows (`H:I`), factual `Episode State` (`N`, reserving `Reversed / Unwound` strictly for genuine contractions/unwinds/terminations rather than normal strategic shifts), `Trajectory & Milestones` (`O`: collapsed trajectory shape including `(shifted)` for non-reversal pivots + factual Form 8-K badges), `Operational Mechanics` (`P`), and clickable EDGAR links (`R`)—ready to layer terminal add-in formulas directly on top (pass `--include-financials` to `skills/research/scripts/build_precedent_workbook.py` for optional directional KB XBRL columns `S:AA`).

---

## Examples

```text
/slinky:research this week
/slinky:research SNOW, CRWV, WYFI last 14 days
/slinky:research Stress-test CRWV funding GPU capex with long-term leases under high leverage
/slinky:research How have infrastructure operators fared externalizing internal compute capacity?
```
