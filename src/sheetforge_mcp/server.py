# SPDX-License-Identifier: MIT
"""MCP stdio server (JSON-RPC 2.0, newline-delimited)."""
import json, sys
from .tools import tool_schemas, call
def handle(msg):
    method, mid = msg.get("method"), msg.get("id")
    if method == "initialize":
        return {"jsonrpc":"2.0","id":mid,"result":{"protocolVersion":"2024-11-05","capabilities":{"tools":{}},"serverInfo":{"name":"sheetforge-mcp","version":"0.1.0"}}}
    if method in ("notifications/initialized","ping"):
        return {"jsonrpc":"2.0","id":mid,"result":{}} if mid is not None else None
    if method == "tools/list":
        return {"jsonrpc":"2.0","id":mid,"result":{"tools":tool_schemas()}}
    if method == "tools/call":
        p = msg.get("params",{})
        try:
            out = call(p.get("name"), p.get("arguments",{}))
            return {"jsonrpc":"2.0","id":mid,"result":{"content":[{"type":"text","text":json.dumps(out,ensure_ascii=False)}],"structuredContent":out}}
        except Exception as e:
            return {"jsonrpc":"2.0","id":mid,"result":{"isError":True,"content":[{"type":"text","text":str(e)}]}}
    return {"jsonrpc":"2.0","id":mid,"error":{"code":-32601,"message":f"Method not found: {method}"}}
def serve(stdin=None, stdout=None):
    stdin, stdout = stdin or sys.stdin, stdout or sys.stdout
    for line in stdin:
        line=line.strip()
        if not line: continue
        try: resp = handle(json.loads(line))
        except Exception as e: resp = {"jsonrpc":"2.0","id":None,"error":{"code":-32700,"message":str(e)}}
        if resp is not None: stdout.write(json.dumps(resp,ensure_ascii=False)+"\n"); stdout.flush()
