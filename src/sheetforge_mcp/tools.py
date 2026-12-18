# SPDX-License-Identifier: MIT
"""SheetForge MCP tool registry — 32 tools."""
from __future__ import annotations
import base64
from . import core as C

def _t(a):
    if "table" in a: return C.parse_json_table(a["table"])
    if a.get("format") == "json": return C.parse_json_table(a["text"])
    if a.get("format") == "xlsx_b64": return C.from_xlsx_bytes(base64.b64decode(a["text"]))
    return C.parse_csv(a["text"], a.get("delimiter"))

def _invoice(a):
    items = a["items"]; subtotal = sum(i["qty"] * i["unit_price"] for i in items)
    vat = round(subtotal * a.get("vat_pct", 0) / 100, 2); disc = round(subtotal * a.get("discount_pct", 0) / 100, 2)
    total = round(subtotal + vat - disc, 2)
    rows = [{**i, "line_total": round(i["qty"]*i["unit_price"],2)} for i in items]
    return {"customer": a.get("customer"), "items": C.table(["name","qty","unit_price","line_total"], rows),
            "subtotal": subtotal, "vat": vat, "discount": disc, "total": total, "total_bdt": C.format_bdt(total)}

def _quality(a):
    t = _t(a); p = C.profile(t); issues = []
    for c, info in p["profile"].items():
        if info["missing"]: issues.append({"column": c, "issue": "missing_values", "count": info["missing"]})
        if info["unique"] == 1 and p["rows"] > 1: issues.append({"column": c, "issue": "constant_column"})
    _, removed = C.dedupe(t)
    if removed: issues.append({"issue": "duplicate_rows", "count": removed})
    score = max(0, 100 - 5*len(issues) - (10 if removed else 0))
    return {"score": score, "rows": p["rows"], "issues": issues, "profile": p}

def _schema(a):
    t = _t(a); errors = []
    for col, rule in a["schema"].items():
        for i, r in enumerate(t["rows"]):
            v = r.get(col)
            if rule.get("required") and v is None: errors.append({"row": i, "column": col, "error": "required"})
            if v is not None and rule.get("type") == "number" and not isinstance(v, (int, float)):
                errors.append({"row": i, "column": col, "error": "not_number", "value": v})
            if v is not None and "min" in rule and isinstance(v,(int,float)) and v < rule["min"]:
                errors.append({"row": i, "column": col, "error": "below_min"})
            if v is not None and rule.get("enum") and v not in rule["enum"]:
                errors.append({"row": i, "column": col, "error": "not_in_enum", "value": v})
    return {"valid": not errors, "errors": errors[:100], "error_count": len(errors)}

TOOLS = {
 "load_table": ("Parse CSV/TSV/JSON/XLSX(base64) text into a table", lambda a: _t(a)),
 "profile_table": ("Column types, missing, unique, min/max/mean/median/sum, top values", lambda a: C.profile(_t(a))),
 "clean_table": ("Trim whitespace, drop empty rows, normalize headers", lambda a: C.clean(_t(a), normalize_headers=a.get("normalize_headers", False))),
 "dedupe_rows": ("Remove duplicate rows (optional key columns)", lambda a: dict(zip(("table","removed"), C.dedupe(_t(a), a.get("keys"))))),
 "filter_rows": ("Filter by column/op/value (==,!=,>,>=,<,<=,contains,in,not_null)", lambda a: C.filter_rows(_t(a), a["column"], a["op"], a.get("value"))),
 "sort_rows": ("Sort by column", lambda a: C.sort_rows(_t(a), a["column"], a.get("descending", False))),
 "select_columns": ("Keep only selected columns", lambda a: C.table(a["columns"], _t(a)["rows"])),
 "rename_columns": ("Rename columns via mapping", lambda a: C.table([a["mapping"].get(c,c) for c in _t(a)["columns"]],
    [{a["mapping"].get(k,k): v for k,v in r.items()} for r in _t(a)["rows"]])),
 "add_column_formula": ("Add computed column, safe formula e.g. qty*price", lambda a: C.table(_t(a)["columns"]+[a["name"]],
    [{**r, a["name"]: C.safe_formula(a["formula"], r)} for r in _t(a)["rows"]])),
 "aggregate": ("Group-by with sum/count/avg/min/max measures", lambda a: C.aggregate(_t(a), a["group_by"], a["measures"])),
 "pivot_table": ("Pivot index x columns with sum/count/avg", lambda a: C.pivot(_t(a), a["index"], a["columns"], a["values"], a.get("fn","sum"))),
 "join_tables": ("Inner/left join two tables on a key", lambda a: C.join(C.parse_json_table(a["left"]), C.parse_json_table(a["right"]), a["on"], a.get("how","inner"))),
 "union_tables": ("Stack two tables (union of columns)", lambda a: _union(a)),
 "diff_tables": ("Added/removed/changed rows by key", lambda a: C.diff(C.parse_json_table(a["before"]), C.parse_json_table(a["after"]), a["key"])),
 "validate_schema": ("Validate required/type/min/enum rules", _schema),
 "data_quality_report": ("Quality score + issues + profile", _quality),
 "redact_pii": ("Mask phone/email/NID/name columns", lambda a: dict(zip(("table","redacted_columns"), C.redact(_t(a), a.get("columns"))))),
 "normalize_bd_phones": ("Normalize BD mobiles to +8801XXXXXXXXX with validity", lambda a: _phones(a)),
 "parse_bangla_numbers": ("Convert Bangla digits/amounts in a column to numbers", lambda a: _bn(a)),
 "format_bdt_column": ("Add BDT-formatted column (lakh/crore grouping, optional Bangla digits)", lambda a: C.table(_t(a)["columns"]+[a.get("name","amount_bdt")],
    [{**r, a.get("name","amount_bdt"): C.format_bdt(r[a["column"]], a.get("bangla", False)) if isinstance(r.get(a["column"]),(int,float)) else None} for r in _t(a)["rows"]])),
 "convert_dates": ("Normalize a date column to ISO yyyy-mm-dd", lambda a: _dates(a)),
 "outlier_detect": ("IQR or z-score outliers in a numeric column", lambda a: C.outliers(_t(a), a["column"], a.get("method","iqr"))),
 "correlation": ("Pearson correlation between two numeric columns", lambda a: C.correlation(_t(a), a["a"], a["b"])),
 "chart_svg": ("Navy/gold SVG bar chart from label+value columns", lambda a: {"svg": C.chart_svg(_t(a), a["label"], a["value"], a.get("title","Chart"))}),
 "report_markdown": ("Markdown report (EN/BN)", lambda a: {"markdown": C.report_md(_t(a), a.get("title","Report"), a.get("lang","en"))}),
 "report_html": ("Standalone navy/gold HTML report", lambda a: {"html": C.report_html(_t(a), a.get("title","Report"))}),
 "export_csv": ("Export table as CSV text", lambda a: {"csv": C.to_csv(_t(a))}),
 "export_json": ("Export table as JSON rows", lambda a: {"rows": _t(a)["rows"]}),
 "export_xlsx": ("Export real .xlsx (base64) without Excel/openpyxl", lambda a: {"xlsx_b64": base64.b64encode(C.to_xlsx_bytes(_t(a), a.get("sheet","Sheet1"))).decode()}),
 "query_sql": ("Safe SELECT-only SQL over table named `data` (sqlite)", lambda a: C.sql_query(_t(a), a["query"])),
 "invoice_sheet": ("Invoice with VAT/discount/BDT total", _invoice),
 "kisti_schedule": ("Plot/flat installment (kisti) schedule with late-fee column", lambda a: C.kisti_schedule(a["total"], a["booking"], a["installments"], a["start"], a.get("late_fee_pct",0))),
 "sales_summary": ("Sales totals by group + grand total BDT", lambda a: _sales(a)),
 "inventory_alerts": ("Low-stock alerts with reorder quantity", lambda a: _inventory(a)),
 "table_fingerprint": ("Stable SHA-256 fingerprint for change detection", lambda a: {"fingerprint": C.fingerprint(_t(a)), "rows": len(_t(a)["rows"])}),
}

def _union(a):
    l, r = C.parse_json_table(a["left"]), C.parse_json_table(a["right"])
    cols = l["columns"] + [c for c in r["columns"] if c not in l["columns"]]
    return C.table(cols, l["rows"] + r["rows"])
def _phones(a):
    t = _t(a); col = a["column"]; rows = []
    for r in t["rows"]:
        norm, ok = C.normalize_bd_phone(r.get(col) or "")
        rows.append({**r, col: norm, f"{col}_valid": ok})
    return C.table(t["columns"] + [f"{col}_valid"], rows)
def _bn(a):
    t = _t(a); col = a["column"]
    return C.table(t["columns"], [{**r, col: C.infer(r.get(col))} for r in t["rows"]])
def _dates(a):
    t = _t(a); col = a["column"]
    return C.table(t["columns"], [{**r, col: C.parse_date(r[col]).isoformat() if r.get(col) else None} for r in t["rows"]])
def _sales(a):
    t = _t(a); agg = C.aggregate(t, [a["group_by"]], [{"column": a["amount"], "fn": "sum"}, {"column": a["amount"], "fn": "count"}])
    total = sum(C.nums(t, a["amount"]))
    return {"by_group": agg, "grand_total": total, "grand_total_bdt": C.format_bdt(total)}
def _inventory(a):
    t = _t(a); alerts = []
    for r in t["rows"]:
        stock, reorder = r.get(a.get("stock","stock")), r.get(a.get("reorder","reorder_level"))
        if isinstance(stock,(int,float)) and isinstance(reorder,(int,float)) and stock <= reorder:
            alerts.append({**r, "suggested_order_qty": max(reorder*2 - stock, 0)})
    return {"alerts": alerts, "alert_count": len(alerts)}

def tool_schemas():
    return [{"name": n, "description": d, "inputSchema": {"type": "object", "properties": {
        "text": {"type": "string"}, "table": {"type": "object"}, "format": {"type": "string"}}}}
        for n, (d, _) in TOOLS.items()]

def call(name, args):
    if name not in TOOLS: raise ValueError(f"Unknown tool: {name}")
    return TOOLS[name][1](args or {})
