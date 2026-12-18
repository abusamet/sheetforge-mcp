# SPDX-License-Identifier: MIT
import argparse, json, sys
from .server import serve
from .tools import TOOLS, call
def main(argv=None):
    p=argparse.ArgumentParser(prog="sheetforge-mcp",description="SheetForge MCP server + CLI")
    p.add_argument("--version",action="store_true"); sub=p.add_subparsers(dest="cmd")
    sub.add_parser("serve"); sub.add_parser("tools"); sub.add_parser("demo")
    c=sub.add_parser("call"); c.add_argument("name"); c.add_argument("--args",default="{}")
    a=p.parse_args(argv)
    if a.version: print("sheetforge-mcp 0.1.0"); return
    if a.cmd=="tools":
        for n,(d,_) in TOOLS.items(): print(f"{n}: {d}")
    elif a.cmd=="call": print(json.dumps(call(a.name,json.loads(a.args)),ensure_ascii=False,indent=2))
    elif a.cmd=="demo":
        csv="name,phone,amount\nRahim,01712345678,1500\nKarim,01812345678,2500\nRahim,01712345678,1500\n"
        print(json.dumps(call("data_quality_report",{"text":csv}),ensure_ascii=False,indent=2))
        print(json.dumps(call("kisti_schedule",{"total":1200000,"booking":200000,"installments":10,"start":"2027-01-10","late_fee_pct":2}),ensure_ascii=False,indent=2))
    else: serve()
if __name__=="__main__": main()
