import base64, json, sys, unittest
sys.path.insert(0, "src")
from sheetforge_mcp import core as C
from sheetforge_mcp.tools import TOOLS, call
from sheetforge_mcp.server import handle

CSV = "name,phone,area,qty,price\nRahim,01712345678,Dhaka,2,500\nKarim,01812345678,Khulna,3,300\nRahim,01712345678,Dhaka,2,500\n"

class TestCore(unittest.TestCase):
    def setUp(self): self.t = C.parse_csv(CSV)
    def test_parse(self): self.assertEqual(len(self.t["rows"]), 3)
    def test_infer_int(self): self.assertEqual(self.t["rows"][0]["qty"], 2)
    def test_bangla_digit_infer(self): self.assertEqual(C.infer("১৫০০"), 1500)
    def test_tsv(self): self.assertEqual(len(C.parse_csv("a\tb\n1\t2")["rows"]), 1)
    def test_json_objects(self): self.assertEqual(C.parse_json_table('[{"a":1}]')["rows"][0]["a"], 1)
    def test_json_lists(self): self.assertEqual(C.parse_json_table('[["a"],[5]]')["rows"][0]["a"], 5)
    def test_profile(self): self.assertEqual(C.profile(self.t)["profile"]["qty"]["sum"], 7)
    def test_clean_headers(self): self.assertIn("full_name", C.clean(C.parse_csv("Full Name\n x "), normalize_headers=True)["columns"])
    def test_dedupe(self): self.assertEqual(C.dedupe(self.t)[1], 1)
    def test_filter(self): self.assertEqual(len(C.filter_rows(self.t,"area","==","Dhaka")["rows"]), 2)
    def test_filter_contains(self): self.assertEqual(len(C.filter_rows(self.t,"name","contains","rah")["rows"]), 2)
    def test_sort(self): self.assertEqual(C.sort_rows(self.t,"price")["rows"][0]["price"], 300)
    def test_aggregate(self):
        a=C.aggregate(self.t,["area"],[{"column":"price","fn":"sum"}])
        self.assertEqual({r["area"]:r["price_sum"] for r in a["rows"]}["Dhaka"],1000)
    def test_pivot(self): self.assertIn("Dhaka", C.pivot(self.t,"name","area","price")["columns"])
    def test_join_inner(self):
        r=C.join(self.t, C.parse_csv("area,zone\nDhaka,Central"), "area")
        self.assertEqual(len(r["rows"]),2)
    def test_join_left(self):
        r=C.join(self.t, C.parse_csv("area,zone\nDhaka,Central"), "area","left")
        self.assertEqual(len(r["rows"]),3)
    def test_diff(self):
        d=C.diff(C.parse_csv("id,v\n1,a\n2,b"), C.parse_csv("id,v\n1,a\n3,c"), "id")
        self.assertEqual(len(d["added"]),1); self.assertEqual(len(d["removed"]),1)
    def test_formula(self): self.assertEqual(C.safe_formula("qty*price+10",{"qty":2,"price":500}),1010)
    def test_formula_blocks(self):
        with self.assertRaises(Exception): C.safe_formula("__import__('os')",{})
    def test_redact(self):
        t,cols=C.redact(self.t); self.assertIn("phone",cols); self.assertIn("***",t["rows"][0]["phone"])
    def test_phone_ok(self): self.assertEqual(C.normalize_bd_phone("01712345678"),("+8801712345678",True))
    def test_phone_bad(self): self.assertFalse(C.normalize_bd_phone("123")[1])
    def test_bdt_lakh(self): self.assertEqual(C.format_bdt(1234567.5),"৳12,34,567.50")
    def test_bdt_bangla(self): self.assertIn("১", C.format_bdt(1000,bangla=True))
    def test_parse_date(self): self.assertEqual(C.parse_date("10/01/2027").isoformat(),"2027-01-10")
    def test_outliers(self):
        t=C.parse_csv("v\n"+"\n".join(str(x) for x in [10,11,10,12,11,10,999]))
        self.assertTrue(C.outliers(t,"v")["outliers"])
    def test_correlation(self):
        t=C.parse_csv("a,b\n1,2\n2,4\n3,6"); self.assertEqual(C.correlation(t,"a","b")["pearson_r"],1.0)
    def test_chart(self): self.assertIn("<svg", C.chart_svg(self.t,"area","price"))
    def test_report_md(self): self.assertIn("| name |", C.report_md(self.t))
    def test_report_html(self): self.assertIn("#0A1F44", C.report_html(self.t))
    def test_sql(self): self.assertEqual(C.sql_query(self.t,"SELECT area, SUM(price) s FROM data GROUP BY area")["rows"][0]["s"] in (900,1000), True)
    def test_sql_blocks_write(self):
        with self.assertRaises(ValueError): C.sql_query(self.t,"DELETE FROM data")
    def test_xlsx_roundtrip(self):
        t2=C.from_xlsx_bytes(C.to_xlsx_bytes(self.t))
        self.assertEqual(t2["rows"][0]["name"],"Rahim"); self.assertEqual(t2["rows"][0]["qty"],2)
    def test_kisti(self):
        k=C.kisti_schedule(1200000,200000,10,"2027-01-10",2)
        self.assertEqual(k["rows"][-1]["balance_after"],0); self.assertEqual(k["rows"][0]["amount"],100000)
    def test_fingerprint_stable(self): self.assertEqual(C.fingerprint(self.t),C.fingerprint(C.parse_csv(CSV)))

class TestTools(unittest.TestCase):
    def test_tool_count(self): self.assertGreaterEqual(len(TOOLS),25)
    def test_load(self): self.assertEqual(len(call("load_table",{"text":CSV})["rows"]),3)
    def test_quality(self): self.assertIn("score", call("data_quality_report",{"text":CSV}))
    def test_schema_valid(self):
        r=call("validate_schema",{"text":CSV,"schema":{"qty":{"required":True,"type":"number","min":1}}})
        self.assertTrue(r["valid"])
    def test_schema_invalid(self):
        r=call("validate_schema",{"text":"qty\nx","schema":{"qty":{"type":"number"}}})
        self.assertFalse(r["valid"])
    def test_invoice(self):
        r=call("invoice_sheet",{"customer":"Demo","items":[{"name":"Saree","qty":2,"unit_price":1500}],"vat_pct":5})
        self.assertEqual(r["total"],3150)
    def test_sales(self): self.assertEqual(call("sales_summary",{"text":CSV,"group_by":"area","amount":"price"})["grand_total"],1300)
    def test_inventory(self):
        r=call("inventory_alerts",{"text":"item,stock,reorder_level\nA,2,5\nB,20,5"})
        self.assertEqual(r["alert_count"],1)
    def test_export_xlsx(self):
        b=base64.b64decode(call("export_xlsx",{"text":CSV})["xlsx_b64"]); self.assertTrue(b.startswith(b"PK"))
    def test_phones_tool(self):
        r=call("normalize_bd_phones",{"text":CSV,"column":"phone"})
        self.assertTrue(r["rows"][0]["phone_valid"])
    def test_bangla_numbers_tool(self):
        r=call("parse_bangla_numbers",{"text":"amount\n১৫০০","column":"amount"})
        self.assertEqual(r["rows"][0]["amount"],1500)
    def test_dates_tool(self):
        r=call("convert_dates",{"text":"d\n10/01/2027","column":"d"})
        self.assertEqual(r["rows"][0]["d"],"2027-01-10")
    def test_union(self):
        r=call("union_tables",{"left":[{"a":1}],"right":[{"a":2,"b":3}]})
        self.assertEqual(len(r["rows"]),2); self.assertIn("b",r["columns"])
    def test_unknown_tool(self):
        with self.assertRaises(ValueError): call("nope",{})

class TestServer(unittest.TestCase):
    def test_initialize(self): self.assertEqual(handle({"method":"initialize","id":1})["result"]["serverInfo"]["name"],"sheetforge-mcp")
    def test_tools_list(self): self.assertGreaterEqual(len(handle({"method":"tools/list","id":2})["result"]["tools"]),25)
    def test_tools_call(self):
        r=handle({"method":"tools/call","id":3,"params":{"name":"load_table","arguments":{"text":CSV}}})
        self.assertIn("structuredContent",r["result"])
    def test_tools_call_error(self):
        r=handle({"method":"tools/call","id":4,"params":{"name":"nope","arguments":{}}})
        self.assertTrue(r["result"]["isError"])
    def test_unknown_method(self): self.assertIn("error",handle({"method":"x/y","id":5}))

if __name__=="__main__": unittest.main()
