# SheetForge MCP

![SheetForge MCP](assets/banner.svg)

**Zero-dependency spreadsheet & data MCP server** — give any AI agent Excel/CSV/JSON
superpowers, with Bangladesh business tools built in: Bangla digits, BD phone
normalization, lakh/crore BDT formatting, kisti (installment) schedules, invoices,
COD-style sales summaries and inventory alerts.

[![CI](https://github.com/abusamet/sheetforge-mcp/actions/workflows/ci.yml/badge.svg)](https://github.com/abusamet/sheetforge-mcp/actions/workflows/ci.yml)
![Python](https://img.shields.io/badge/python-3.11%2B-blue)
![License](https://img.shields.io/badge/license-MIT-green)
![Dependencies](https://img.shields.io/badge/dependencies-zero-brightgreen)

## Why
Spreadsheet MCP is one of the most-demanding categories of Dec 2026 (leading Excel MCP:
~4.3k stars, ~46k downloads/week — see [docs/research.md](docs/research.md)), but existing
servers need openpyxl/pandas, a live Excel, or a Google account — and none understand
Bangla/BDT business data. SheetForge runs anywhere Python 3.11+ runs, fully offline,
and reads/writes **real .xlsx** using only the standard library (zip + XML).

## 35 tools
| Group | Tools |
|---|---|
| Load/profile | `load_table` (CSV/TSV/JSON/XLSX), `profile_table`, `data_quality_report`, `table_fingerprint` |
| Clean | `clean_table`, `dedupe_rows`, `validate_schema`, `redact_pii`, `normalize_bd_phones`, `parse_bangla_numbers`, `convert_dates` |
| Transform | `filter_rows`, `sort_rows`, `select_columns`, `rename_columns`, `add_column_formula` (AST-safe), `union_tables`, `join_tables`, `diff_tables` |
| Analyze | `aggregate`, `pivot_table`, `outlier_detect`, `correlation`, `query_sql` (SELECT-only sqlite) |
| Bangladesh business | `format_bdt_column`, `invoice_sheet`, `kisti_schedule`, `sales_summary`, `inventory_alerts` |
| Output | `chart_svg` (navy/gold), `report_markdown` (EN/BN), `report_html`, `export_csv`, `export_json`, `export_xlsx` |

## Quick start
Not on PyPI yet — install from git:
```bash
pip install git+https://github.com/abusamet/sheetforge-mcp.git
sheetforge-mcp demo
sheetforge-mcp tools
```

MCP client config (Claude Desktop / Cursor):
```json
{"mcpServers": {"sheetforge": {"command": "sheetforge-mcp", "args": ["serve"]}}}
```
Or without installing: `PYTHONPATH=src python -m sheetforge_mcp serve`

CLI example:
```bash
sheetforge-mcp call kisti_schedule --args '{"total":1200000,"booking":200000,"installments":10,"start":"2027-01-10","late_fee_pct":2}'
```

## Architecture
![Architecture](assets/architecture.svg)
`core.py` table engine → `tools.py` 35-tool registry → `server.py` MCP stdio JSON-RPC.
Safety: formula evaluator is AST-whitelisted, SQL is SELECT-only, no network, no keys.

## Limitations
XLSX support covers values (inline/shared strings, numbers, booleans) — not styling,
merged cells, or formula recalculation. Tables are passed as text/JSON in tool calls;
very large files should be chunked. BDT/kisti outputs are calculations, not financial advice.

## Prompts
See [prompts/system_agent.md](prompts/system_agent.md) and
[prompts/automation_workflow.md](prompts/automation_workflow.md).

## License
MIT © 2026 Abu Samet Ibna Haque
