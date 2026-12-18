# Research — Most-Demanding MCP Categories (Dec 2026)

## Sources
- Glama, "20 Best Spreadsheets MCP Servers" (Dec 2026): 1,126 spreadsheet servers; leading Excel MCP ~4,328 stars, ~46k PyPI downloads/week, 46 tools. https://glama.ai/mcp/best/spreadsheets
- MCP Harbor category counts (17 Dec 2026): PDF 678, web scraping 791, RAG 708, security 1,412, trading 1,148, Excel/spreadsheets 201 listings. https://mcpharbor.app/mcp-servers-for/
- SourceWeft category census (21 Nov 2026, 70,336 servers): Business & Commerce 17,975; Developer Tools 15,832; Web Search & Scraping 13,494; Data & Analytics 13,428; Finance 12,392. https://sourceweft.com/blog/mcp-servers-by-category
- VePrompts MCP landscape 2026: developer tooling 55% of catalogue, research/data 14%. https://veprompts.com/reports/mcp-server-landscape-2026/
- HardwareMCP Bambu Lab comparison (17 Dec 2026): 17 Bambu MCP servers, top ~450 stars. https://hardwaremcp.khanex.ai/guides/bambu-lab-mcp/
- Bambu AMS purge waste 100–150 mm³/swap, 1–2 g per colour change. https://pamfinds.com/3d-printing/bambu-lab-ams/
- Bambu Studio 2.9.2.62 filament-grouping bug reports (Nov 2026). https://forum.bambulab.com/t/bambu-studio-2-9-2-62-is-broken-do-not-update/263287

## Ranked MCP opportunities
| Rank | Category | Demand signal | Gap / saturation | Verdict |
|---|---|---|---|---|
| 1 | Spreadsheet / data | Excel MCP 4.3k stars, 46k dl/week | Generic Excel saturated; **zero-dependency + Bangladesh business** (Bangla digits, BD phone, BDT lakh grouping, kisti, COD sheets) unserved | **Chosen: sheetforge-mcp** |
| 2 | Business & commerce | Largest category (17,975) | Needs SaaS APIs/keys | Covered by owner's commerce repos |
| 3 | Data & analytics | 13,428 servers | Generic profilers exist | Merged into SheetForge (profile/quality/SQL) |
| 4 | PDF/documents | 678 listings | Saturated | Skip |
| 5 | Browser automation | Playwright-class leaders | Heavy deps, safety risk | Skip |
| 6 | Bambu Lab control | 17 servers, top 450 stars | **Saturated for printer control** (LAN MQTT/FTPS, cloud, Studio drivers) | Next candidate, different angle (below) |
| 7 | DevOps/cloud | 1,095 listings | Needs cloud credentials | Skip |

## Why SheetForge wins
Every Bangladeshi SME runs on Excel/CSV: lead lists, COD sheets, kisti ledgers, inventory.
Existing spreadsheet MCPs need openpyxl/pandas or a live Excel/Google account and know
nothing about Bangla digits, +880 phones, lakh/crore BDT formatting, or installment
schedules. SheetForge is stdlib-only (real XLSX read/write via zip+XML), offline, and
Bangladesh-first while staying globally useful.

## Bambu Lab ecosystem — next candidate (not chosen)
Demand is real (AMS multi-colour, MakerWorld, Bambu Studio), pain points documented:
purge waste economics, AMS feeding/spool sensitivity, Studio filament-grouping bugs,
humidity/drying, print-failure cost. But printer-*control* MCP is saturated (17 servers).
**Next candidate: `print-economics-mcp`** — offline, no printer control: G-code/3MF
analyzer, purge-waste + cost calculator (BDT/USD), AMS spool inventory/low alerts,
multi-colour waste estimator, print queue planner, maintenance tracker, failure-risk
checklist. Safe, original, and useful to print-farm sellers in Bangladesh.
