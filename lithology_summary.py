# lithology_summary.py
from openpyxl import load_workbook, Workbook
from openpyxl.styles import Font, PatternFill, Border, Side, Alignment
from openpyxl.worksheet.table import Table, TableStyleInfo
from collections import defaultdict

input_file = "input.xlsx"
output_file = "output_final1.xlsx"

month = input("Enter Month: ")
rig_no = input("Enter Rig No.: ")
status = input("Enter Status: ")

wb = load_workbook(input_file, data_only=True)
ws = wb.active

headers = {}
for c in range(1, ws.max_column + 1):
    v = ws.cell(1, c).value
    if v:
        headers[str(v).strip()] = c

required = ["BH ID","RF","TO","LTH","LREC","LTYP","SEAM"]
for r in required:
    if r not in headers:
        raise Exception(f"Missing column: {r}")

groups = defaultdict(lambda:{
    "BH ID":"",
    "RF":[],
    "TO":[],
    "LTH":0.0,
    "LREC":0.0,
    "LTYP":set()
})

last_to = 0
bid = ""
total_lth = 0
total_lrec = 0

for i in range(2, ws.max_row+1):
    seam = ws.cell(i, headers["SEAM"]).value
    if seam in (None,""):
        continue

    bh = ws.cell(i, headers["BH ID"]).value
    rf = float(ws.cell(i, headers["RF"]).value or 0)
    to = float(ws.cell(i, headers["TO"]).value or 0)
    lth = float(ws.cell(i, headers["LTH"]).value or 0)
    lrec = float(ws.cell(i, headers["LREC"]).value or 0)
    ltyp = ws.cell(i, headers["LTYP"]).value

    g = groups[seam]
    if not g["BH ID"]:
        g["BH ID"] = bh
    g["RF"].append(rf)
    g["TO"].append(to)
    g["LTH"] += lth
    g["LREC"] += lrec
    if ltyp:
        g["LTYP"].add(str(ltyp))

    if to > last_to:
        last_to = to
    bid = bh

out = Workbook()
sh = out.active
sh.title = "Lithology Summary"

thin = Side(style="thin")
border = Border(left=thin,right=thin,top=thin,bottom=thin)

sh.merge_cells("A1:K1")
c = sh["A1"]
c.value = "LITHOLOGY SUMMARY REPORT"
c.font = Font(size=16,bold=True,color="FFFFFF")
c.fill = PatternFill("solid", fgColor="1F4E78")
c.alignment = Alignment(horizontal="center")

heads = ["MONTH","RIG NO.","BH ID","RF","TO","LTH","REC.%","LREC","LTYP","SEAM","REMARKS"]
for col,h in enumerate(heads,1):
    cell=sh.cell(3,col)
    cell.value=h
    cell.font=Font(bold=True,color="FFFFFF")
    cell.fill=PatternFill("solid",fgColor="4F81BD")
    cell.alignment=Alignment(horizontal="center")
    cell.border=border

row=4
for seam,data in groups.items():
    rf=min(data["RF"])
    to=max(data["TO"])
    lth=round(data["LTH"],2)
    lrec=round(data["LREC"],2)
    total_lth += lth
    total_lrec += lrec
    rec=round((lrec/lth)*100,2) if lth else 0

    vals=[month,rig_no,data["BH ID"],round(rf,2),round(to,2),lth,rec,lrec,
          ", ".join(sorted(data["LTYP"])),seam,""]

    for col,val in enumerate(vals,1):
        cell=sh.cell(row,col)
        cell.value=val
        cell.border=border
        if col in [4,5,6,7,8]:
            cell.number_format="0.00"
        if col==9:
            cell.alignment=Alignment(wrap_text=True)
    row+=1

tbl=Table(displayName="SummaryTable", ref=f"A3:K{row-1}")
tbl.tableStyleInfo=TableStyleInfo(name="TableStyleMedium2",
                                  showFirstColumn=False,
                                  showLastColumn=False,
                                  showRowStripes=True,
                                  showColumnStripes=False)
sh.add_table(tbl)

overall=round((total_lrec/total_lth)*100,2) if total_lth else 0

sh.merge_cells(start_row=row,start_column=1,end_row=row,end_column=5)
t=sh.cell(row,1)
t.value="TOTAL"
t.font=Font(bold=True,color="FFFFFF")
t.fill=PatternFill("solid",fgColor="C0504D")
t.border=border
t.alignment=Alignment(horizontal="center")

for col,val in [(6,total_lth),(7,overall),(8,total_lrec)]:
    c=sh.cell(row,col)
    c.value=round(val,2)
    c.number_format="0.00"
    c.font=Font(bold=True)
    c.fill=PatternFill("solid",fgColor="FFF2CC")
    c.border=border

for col in [9,10,11]:
    c=sh.cell(row,col)
    c.fill=PatternFill("solid",fgColor="FFF2CC")
    c.border=border

row+=2

label_fill=PatternFill("solid",fgColor="1F4E78")
value_fill=PatternFill("solid",fgColor="D9EAD3")

for label,value in [
    ("BID :",bid),
    ("STATUS :",status),
    ("AT A DEPTH OF :",f"{last_to:.2f} m")
]:
    lc=sh.cell(row,1)
    lc.value=label
    lc.font=Font(bold=True,color="FFFFFF")
    lc.fill=label_fill
    lc.border=border
    lc.alignment=Alignment(horizontal="center")

    sh.merge_cells(start_row=row,start_column=2,end_row=row,end_column=5)
    vc=sh.cell(row,2)
    vc.value=value
    vc.font=Font(bold=True)
    vc.fill=value_fill
    vc.border=border
    row+=1

widths={"A":14,"B":12,"C":15,"D":10,"E":10,"F":10,"G":10,"H":10,"I":35,"J":15,"K":25}
for col,w in widths.items():
    sh.column_dimensions[col].width=w

sh.freeze_panes="A4"
sh.auto_filter.ref=f"A3:K{row-4}"
sh.page_setup.orientation="landscape"
sh.page_setup.fitToWidth=1
sh.page_setup.fitToHeight=0
sh.print_title_rows="1:3"

out.save(output_file)
print("Report generated:", output_file)
