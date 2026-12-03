from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.chart import BarChart, PieChart, Reference
from openpyxl.utils import get_column_letter

def style(ws, header, widths):
    ws.freeze_panes = "B" + str(header+1)
    for c in ws[header]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="183B56")
    for i,w in enumerate(widths,1):
        ws.column_dimensions[get_column_letter(i)].width=w
    ws.sheet_view.showGridLines=False

def inputs(ws, rows, cols):
    for r in rows:
        for c in cols:
            ws.cell(r,c).font=Font(color="0070C0")

w=Workbook()
s=w.active
s.title="Financials"
s.append(["FINANCIAL STATEMENT ANALYSIS | Illustrative data"])
s.append(["Fictional company; INR crore; blue cells = editable inputs"])
s.append([])
s.append(["Metric (INR crore)","FY2024","FY2025","FY2026"])
for row in [
["Revenue",100,115,132],["Operating expenses",78,87,97],["Operating profit"],
["Interest expense",4,4.5,5],["Tax expense",4,5,7],["Net profit"],
["Current assets",35,41,49],["Current liabilities",20,22,25],
["Total debt",40,42,44],["Shareholders' equity",55,65,78],
["Operating margin"],["Net profit margin"],["Current ratio"],["Debt / equity"],
["Return on equity (closing equity)"],["Revenue growth"]]:
    s.append(row)
for c in "BCD":
    for r,f in {7:f"{c}5-{c}6",10:f"{c}7-{c}8-{c}9",15:f"IFERROR({c}7/{c}5,0)",16:f"IFERROR({c}10/{c}5,0)",17:f"IFERROR({c}11/{c}12,0)",18:f"IFERROR({c}13/{c}14,0)",19:f"IFERROR({c}10/{c}14,0)"}.items():
        s[f"{c}{r}"]="="+f
    for r in (15,16,19,20):
        s[f"{c}{r}"].number_format="0.0%"
s["B20"]="N/A"
s["C20"]="=IFERROR(C5/B5-1,0)"
s["D20"]="=IFERROR(D5/C5-1,0)"
style(s,4,[37,18,18,18])
inputs(s,[5,6,8,9,11,12,13,14],[2,3,4])
d=w.create_sheet("Dashboard")
d.append(["FINANCIAL PERFORMANCE DASHBOARD"])
d.append([])
d.append(["Year","Revenue","Operating profit","Net profit"])
for i,c in enumerate("BCD",2024):
    d.append([f"FY{i}",f"=Financials!{c}5",f"=Financials!{c}7",f"=Financials!{c}10"])
style(d,3,[20,20,20,20])
chart=BarChart()
chart.title="Financial performance (INR crore)"
chart.add_data(Reference(d,min_col=2,max_col=4,min_row=3,max_row=6),titles_from_data=True)
chart.set_categories(Reference(d,min_col=1,min_row=4,max_row=6))
d.add_chart(chart,"A9")
w.save("Financial_Statement_Analysis.xlsx")
