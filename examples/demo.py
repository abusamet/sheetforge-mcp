import sys; sys.path.insert(0,'src')
from sheetforge_mcp.tools import call
csv='area,sales\nDhaka,120000\nChattogram,80000\nDhaka,50000\n'
print(call('sales_summary',{'text':csv,'group_by':'area','amount':'sales'}))
print(call('chart_svg',{'text':csv,'label':'area','value':'sales','title':'Sales'})['svg'][:80])
