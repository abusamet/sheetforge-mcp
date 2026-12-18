# SPDX-License-Identifier: MIT
"""SheetForge core: stdlib table engine (CSV/JSON/XLSX) + Bangladesh helpers."""
from __future__ import annotations
import ast, base64, csv, hashlib, html, io, json, math, re, sqlite3, statistics, zipfile
from collections import Counter, defaultdict
from datetime import date, datetime, timedelta
from xml.etree import ElementTree as ET
from xml.sax.saxutils import escape

BN_DIGITS = str.maketrans("০১২৩৪৫৬৭৮৯", "0123456789")
EN_TO_BN = str.maketrans("0123456789", "০১২৩৪৫৬৭৮৯")
Table = dict  # {"columns": [...], "rows": [ {col: val} ]}

def table(columns, rows):
    cols = list(columns)
    return {"columns": cols, "rows": [{c: r.get(c) for c in cols} for r in rows]}

def infer(v):
    if v is None or isinstance(v, (int, float, bool)): return v
    s = str(v).strip().translate(BN_DIGITS)
    if s == "": return None
    if s.lower() in ("true", "false"): return s.lower() == "true"
    if re.fullmatch(r"0\d+", s): return s  # keep BD phones / codes as text
    t = s.replace(",", "").replace("৳", "").replace("Tk", "").strip()
    try:
        return int(t) if re.fullmatch(r"-?\d+", t) else float(t)
    except ValueError:
        return str(v).strip()

def parse_csv(text, delimiter=None):
    if delimiter is None:
        try: delimiter = csv.Sniffer().sniff(text[:4096], delimiters=",\t;|").delimiter
        except csv.Error: delimiter = ","
    rows = list(csv.reader(io.StringIO(text), delimiter=delimiter))
    if not rows: return table([], [])
    cols = [c.strip() or f"col{i+1}" for i, c in enumerate(rows[0])]
    return table(cols, [dict(zip(cols, [infer(x) for x in r])) for r in rows[1:] if any(str(x).strip() for x in r)])

def parse_json_table(text):
    data = json.loads(text) if isinstance(text, str) else text
    if isinstance(data, dict) and "rows" in data: return table(data.get("columns") or list(data["rows"][0].keys() if data["rows"] else []), data["rows"])
    if isinstance(data, list) and data and isinstance(data[0], dict):
        cols = []
        for r in data:
            for k in r:
                if k not in cols: cols.append(k)
        return table(cols, data)
    if isinstance(data, list) and data and isinstance(data[0], list):
        cols = [str(c) for c in data[0]]
        return table(cols, [dict(zip(cols, r)) for r in data[1:]])
    raise ValueError("JSON must be list of objects, list of lists, or {columns, rows}")

def to_csv(t):
    out = io.StringIO(); w = csv.DictWriter(out, fieldnames=t["columns"]); w.writeheader(); w.writerows(t["rows"]); return out.getvalue()

def col_letter(i):
    s = ""
    i += 1
    while i: i, r = divmod(i - 1, 26); s = chr(65 + r) + s
    return s

def to_xlsx_bytes(t, sheet="Sheet1"):
    rows_xml = []
    allrows = [t["columns"]] + [[r.get(c) for c in t["columns"]] for r in t["rows"]]
    for ri, row in enumerate(allrows, 1):
        cells = []
        for ci, v in enumerate(row):
            ref = f"{col_letter(ci)}{ri}"
            if v is None: continue
            if isinstance(v, bool): cells.append(f'<c r="{ref}" t="b"><v>{1 if v else 0}</v></c>')
            elif isinstance(v, (int, float)): cells.append(f'<c r="{ref}"><v>{v}</v></c>')
            else: cells.append(f'<c r="{ref}" t="inlineStr"><is><t>{escape(str(v))}</t></is></c>')
        rows_xml.append(f'<row r="{ri}">{"".join(cells)}</row>')
    sheet_xml = f'<?xml version="1.0"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>{"".join(rows_xml)}</sheetData></worksheet>'
    wb = f'<?xml version="1.0"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="{escape(sheet)}" sheetId="1" r:id="rId1"/></sheets></workbook>'
    rels = '<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>'
    wbrels = '<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>'
    ct = '<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>'
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml", ct); z.writestr("_rels/.rels", rels)
        z.writestr("xl/workbook.xml", wb); z.writestr("xl/_rels/workbook.xml.rels", wbrels)
        z.writestr("xl/worksheets/sheet1.xml", sheet_xml)
    return buf.getvalue()

NS = {"m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
def from_xlsx_bytes(data):
    z = zipfile.ZipFile(io.BytesIO(data)); shared = []
    if "xl/sharedStrings.xml" in z.namelist():
        root = ET.fromstring(z.read("xl/sharedStrings.xml"))
        for si in root.findall("m:si", NS): shared.append("".join(n.text or "" for n in si.iter() if n.tag.endswith("}t")))
    name = [n for n in z.namelist() if re.match(r"xl/worksheets/sheet\d+\.xml", n)][0]
    root = ET.fromstring(z.read(name)); grid = []
    for row in root.iter("{http://schemas.openxmlformats.org/spreadsheetml/2006/main}row"):
        vals = {}
        for c in row:
            ref = c.get("r", "A1"); letters = re.match(r"[A-Z]+", ref).group()
            idx = 0
            for ch in letters: idx = idx * 26 + ord(ch) - 64
            v_el = c.find("m:v", NS); is_el = c.find("m:is/m:t", NS)
            raw = is_el.text if is_el is not None else (v_el.text if v_el is not None else None)
            if c.get("t") == "s" and raw is not None: raw = shared[int(raw)]
            vals[idx - 1] = infer(raw)
        if vals: grid.append([vals.get(i) for i in range(max(vals) + 1)])
    if not grid: return table([], [])
    cols = [str(c) if c is not None else f"col{i+1}" for i, c in enumerate(grid[0])]
    return table(cols, [dict(zip(cols, r + [None] * (len(cols) - len(r)))) for r in grid[1:]])

def nums(t, col): return [float(r[col]) for r in t["rows"] if isinstance(r.get(col), (int, float)) and not isinstance(r.get(col), bool)]

def profile(t):
    out = {}
    for c in t["columns"]:
        vals = [r.get(c) for r in t["rows"]]; nn = [v for v in vals if v is not None and v != ""]
        ns = nums(t, c); info = {"count": len(nn), "missing": len(vals) - len(nn), "unique": len(set(map(str, nn))),
            "type": "number" if nn and len(ns) == len(nn) else "text"}
        if ns: info.update(min=min(ns), max=max(ns), mean=round(statistics.fmean(ns), 4), median=statistics.median(ns), sum=sum(ns))
        else: info["top"] = Counter(map(str, nn)).most_common(5)
        out[c] = info
    return {"rows": len(t["rows"]), "columns": t["columns"], "profile": out}

def clean(t, trim=True, drop_empty=True, normalize_headers=False):
    cols = t["columns"]
    if normalize_headers:
        cols = [re.sub(r"\W+", "_", c.strip().lower()).strip("_") or f"col{i+1}" for i, c in enumerate(cols)]
    rows = []
    for r in t["rows"]:
        nr = {}
        for old, new in zip(t["columns"], cols):
            v = r.get(old)
            if trim and isinstance(v, str): v = re.sub(r"\s+", " ", v).strip() or None
            nr[new] = v
        if drop_empty and all(v is None for v in nr.values()): continue
        rows.append(nr)
    return table(cols, rows)

def dedupe(t, keys=None):
    seen, rows, removed = set(), [], 0
    for r in t["rows"]:
        k = tuple(str(r.get(c)) for c in (keys or t["columns"]))
        if k in seen: removed += 1; continue
        seen.add(k); rows.append(r)
    return table(t["columns"], rows), removed

OPS = {"==": lambda a,b: a==b, "!=": lambda a,b: a!=b, ">": lambda a,b: a>b, ">=": lambda a,b: a>=b,
       "<": lambda a,b: a<b, "<=": lambda a,b: a<=b, "contains": lambda a,b: str(b).lower() in str(a).lower(),
       "in": lambda a,b: a in b, "not_null": lambda a,b: a is not None}
def filter_rows(t, column, op, value=None):
    rows = [r for r in t["rows"] if r.get(column) is not None and OPS[op](r[column], value)]
    return table(t["columns"], rows)

def sort_rows(t, column, descending=False):
    return table(t["columns"], sorted(t["rows"], key=lambda r: (r.get(column) is None, r.get(column)), reverse=descending))

def aggregate(t, group_by, measures):
    groups = defaultdict(list)
    for r in t["rows"]: groups[tuple(r.get(c) for c in group_by)].append(r)
    cols = list(group_by) + [f"{m['column']}_{m['fn']}" for m in measures]; rows = []
    for key, rs in groups.items():
        row = dict(zip(group_by, key))
        for m in measures:
            ns = [float(r[m["column"]]) for r in rs if isinstance(r.get(m["column"]), (int,float))]
            fn = m["fn"]
            row[f"{m['column']}_{fn}"] = {"sum": sum(ns), "count": len(rs), "avg": round(statistics.fmean(ns),4) if ns else None,
                "min": min(ns) if ns else None, "max": max(ns) if ns else None}[fn]
        rows.append(row)
    return table(cols, rows)

def pivot(t, index, columns, values, fn="sum"):
    colvals = sorted({str(r.get(columns)) for r in t["rows"]}); cols = [index] + colvals; rows = []
    for idx in sorted({r.get(index) for r in t["rows"]}, key=str):
        row = {index: idx}
        for cv in colvals:
            ns = [float(r[values]) for r in t["rows"] if r.get(index)==idx and str(r.get(columns))==cv and isinstance(r.get(values),(int,float))]
            row[cv] = {"sum": sum(ns), "count": len(ns), "avg": round(statistics.fmean(ns),4) if ns else None}[fn]
        rows.append(row)
    return table(cols, rows)

def join(left, right, on, how="inner"):
    idx = defaultdict(list)
    for r in right["rows"]: idx[r.get(on)].append(r)
    cols = left["columns"] + [c for c in right["columns"] if c != on]; rows = []
    for l in left["rows"]:
        matches = idx.get(l.get(on), [])
        if matches:
            for m in matches: rows.append({**l, **{c: m.get(c) for c in cols if c not in l}})
        elif how == "left": rows.append({**l, **{c: None for c in cols if c not in l}})
    return table(cols, rows)

def diff(a, b, key):
    ai = {r[key]: r for r in a["rows"]}; bi = {r[key]: r for r in b["rows"]}
    changed = [{"key": k, "before": ai[k], "after": bi[k]} for k in ai.keys() & bi.keys() if ai[k] != bi[k]]
    return {"added": [bi[k] for k in bi.keys()-ai.keys()], "removed": [ai[k] for k in ai.keys()-bi.keys()], "changed": changed}

def safe_formula(expr, row):
    tree = ast.parse(expr, mode="eval")
    def ev(n):
        if isinstance(n, ast.Expression): return ev(n.body)
        if isinstance(n, ast.Constant): return n.value
        if isinstance(n, ast.Name): return row.get(n.id)
        if isinstance(n, ast.BinOp):
            a, b = ev(n.left), ev(n.right)
            return {ast.Add: a+b, ast.Sub: a-b, ast.Mult: a*b, ast.Div: a/b if b else None,
                    ast.Mod: a%b if b else None, ast.Pow: a**b}[type(n.op)]
        if isinstance(n, ast.UnaryOp) and isinstance(n.op, ast.USub): return -ev(n.operand)
        if isinstance(n, ast.Call) and isinstance(n.func, ast.Name) and n.func.id in ("abs","round","min","max"):
            return {"abs":abs,"round":round,"min":min,"max":max}[n.func.id](*[ev(a) for a in n.args])
        raise ValueError(f"Unsupported formula element: {type(n).__name__}")
    return ev(tree)

def redact(t, columns=None):
    cols = columns or [c for c in t["columns"] if re.search(r"phone|mobile|email|nid|passport|name", c, re.I)]
    rows = []
    for r in t["rows"]:
        nr = dict(r)
        for c in cols:
            if nr.get(c) is not None:
                s = str(nr[c]); nr[c] = (s[:2] + "***" + s[-2:]) if len(s) > 4 else "***"
        rows.append(nr)
    return table(t["columns"], rows), cols

def normalize_bd_phone(v):
    s = re.sub(r"\D", "", str(v).translate(BN_DIGITS))
    if s.startswith("880"): s = s[3:]
    if re.fullmatch(r"01[3-9]\d{8}", s): return "+880" + s[1:], True
    return str(v), False

def format_bdt(amount, bangla=False):
    neg = amount < 0; a = abs(float(amount)); whole, frac = f"{a:.2f}".split(".")
    if len(whole) > 3:
        head, tail = whole[:-3], whole[-3:]; parts = []
        while len(head) > 2: parts.insert(0, head[-2:]); head = head[:-2]
        if head: parts.insert(0, head)
        whole = ",".join(parts + [tail])
    s = f"{'-' if neg else ''}৳{whole}.{frac}"
    return s.translate(EN_TO_BN) if bangla else s

def parse_date(v):
    s = str(v).strip().translate(BN_DIGITS)
    for fmt in ("%Y-%m-%d", "%d/%m/%Y", "%d-%m-%Y", "%d %b %Y", "%d %B %Y", "%Y/%m/%d"):
        try: return datetime.strptime(s, fmt).date()
        except ValueError: pass
    raise ValueError(f"Unrecognized date: {v}")

def outliers(t, column, method="iqr"):
    ns = sorted(nums(t, column))
    if len(ns) < 4: return {"column": column, "outliers": []}
    if method == "zscore":
        mu, sd = statistics.fmean(ns), statistics.pstdev(ns) or 1
        bad = [r for r in t["rows"] if isinstance(r.get(column),(int,float)) and abs((r[column]-mu)/sd) > 3]
        return {"column": column, "mean": mu, "stdev": sd, "outliers": bad}
    q1, q3 = ns[len(ns)//4], ns[(3*len(ns))//4]; iqr = q3-q1
    lo, hi = q1-1.5*iqr, q3+1.5*iqr
    return {"column": column, "lower": lo, "upper": hi,
            "outliers": [r for r in t["rows"] if isinstance(r.get(column),(int,float)) and not lo <= r[column] <= hi]}

def correlation(t, a, b):
    pairs = [(float(r[a]), float(r[b])) for r in t["rows"] if isinstance(r.get(a),(int,float)) and isinstance(r.get(b),(int,float))]
    if len(pairs) < 2: raise ValueError("Need 2+ numeric pairs")
    ma, mb = statistics.fmean([p[0] for p in pairs]), statistics.fmean([p[1] for p in pairs])
    num = sum((x-ma)*(y-mb) for x,y in pairs)
    den = math.sqrt(sum((x-ma)**2 for x,y in pairs) * sum((y-mb)**2 for x,y in pairs))
    return {"a": a, "b": b, "n": len(pairs), "pearson_r": round(num/den, 4) if den else None}

def chart_svg(t, label_col, value_col, title="Chart", kind="bar"):
    data = [(str(r[label_col]), float(r[value_col])) for r in t["rows"] if isinstance(r.get(value_col),(int,float))][:20]
    mx = max([v for _, v in data] + [1]); W, H = 760, 420; bw = (W-80)/max(len(data),1)
    bars = ""
    for i, (lab, v) in enumerate(data):
        h = (H-110) * v / mx; x = 50 + i*bw; y = H-60-h
        bars += f'<rect x="{x:.0f}" y="{y:.0f}" width="{bw*0.62:.0f}" height="{h:.0f}" rx="5" fill="#0A1F44"/><rect x="{x:.0f}" y="{y:.0f}" width="{bw*0.62:.0f}" height="5" fill="#C9A227"/><text x="{x+bw*0.31:.0f}" y="{H-38}" font-size="11" text-anchor="middle" fill="#333">{escape(lab[:12])}</text><text x="{x+bw*0.31:.0f}" y="{y-6:.0f}" font-size="11" text-anchor="middle" fill="#0A1F44">{v:g}</text>'
    return f'<svg xmlns="http://www.w3.org/2000/svg" width="{W}" height="{H}" viewBox="0 0 {W} {H}"><rect width="100%" height="100%" fill="#fff"/><text x="50" y="36" font-size="20" font-weight="700" fill="#0A1F44">{escape(title)}</text>{bars}</svg>'

def report_md(t, title="Report", lang="en"):
    head = " | ".join(t["columns"]); sep = " | ".join("---" for _ in t["columns"])
    lines = [f"# {title}", "", f"{'সারি' if lang=='bn' else 'Rows'}: {len(t['rows'])}", "", f"| {head} |", f"| {sep} |"]
    lines += ["| " + " | ".join("" if r.get(c) is None else str(r[c]) for c in t["columns"]) + " |" for r in t["rows"][:200]]
    return "\n".join(lines)

def report_html(t, title="Report"):
    th = "".join(f"<th>{escape(c)}</th>" for c in t["columns"])
    trs = "".join("<tr>" + "".join(f"<td>{escape('' if r.get(c) is None else str(r[c]))}</td>" for c in t["columns"]) + "</tr>" for r in t["rows"][:500])
    return f'<!doctype html><html><head><meta charset="utf-8"><title>{escape(title)}</title><style>body{{font-family:system-ui;margin:32px;color:#0A1F44}}h1{{border-bottom:4px solid #C9A227;padding-bottom:8px}}table{{border-collapse:collapse;width:100%}}th{{background:#0A1F44;color:#fff;padding:9px;text-align:left}}td{{border-bottom:1px solid #ddd;padding:8px}}</style></head><body><h1>{escape(title)}</h1><p>{len(t["rows"])} rows</p><table><tr>{th}</tr>{trs}</table></body></html>'

def sql_query(t, query):
    if not re.match(r"(?is)^\s*select\b", query) or re.search(r"(?i)\b(insert|update|delete|drop|attach|pragma)\b", query):
        raise ValueError("Only SELECT queries allowed")
    con = sqlite3.connect(":memory:"); con.row_factory = sqlite3.Row
    cols = ", ".join(f'"{c}"' for c in t["columns"])
    con.execute(f"CREATE TABLE data ({cols})")
    con.executemany(f"INSERT INTO data VALUES ({','.join('?'*len(t['columns']))})", [[r.get(c) for c in t["columns"]] for r in t["rows"]])
    cur = con.execute(query); out_cols = [d[0] for d in cur.description]
    return table(out_cols, [dict(r) for r in cur.fetchall()])

def kisti_schedule(total, booking, installments, start, late_fee_pct=0):
    due = total - booking; each = round(due / installments, 2); rows = []; bal = due
    d0 = parse_date(start) if isinstance(start, str) else start
    for i in range(1, installments + 1):
        amt = each if i < installments else round(bal, 2); bal = round(bal - amt, 2)
        y, m = divmod(d0.month - 1 + i, 12)
        rows.append({"installment": i, "due_date": date(d0.year + y, m + 1, min(d0.day, 28)).isoformat(),
                     "amount": amt, "amount_bdt": format_bdt(amt), "balance_after": bal,
                     "late_fee_if_1_month": round(amt * late_fee_pct / 100, 2)})
    return table(["installment","due_date","amount","amount_bdt","balance_after","late_fee_if_1_month"], rows)

def fingerprint(t):
    return hashlib.sha256(to_csv(t).encode()).hexdigest()[:16]
