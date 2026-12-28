"""Builds the Excel templates. Run: python3 tools/build.py (needs openpyxl)."""
from pathlib import Path
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.worksheet.datavalidation import DataValidation
OUT = Path(__file__).resolve().parent.parent / "templates"
DARK, INPUT, CALC = (PatternFill("solid", fgColor=c) for c in ("1D232B", "FFF6E8", "EEF1F4"))
LINE = Border(*[Side(style="thin", color="C9CED4")] * 4)
FOOT = "Free template by OSKATON, https://oskaton.com/en/ (CC BY 4.0)"

def sheet(title, note, widths):
    wb = Workbook(); wb._fonts[0].name = "Calibri"; ws = wb.active; ws.title = title.replace(":", "")[:31]
    for i, w in enumerate(widths): ws.column_dimensions[chr(65 + i)].width = w
    last = chr(64 + len(widths))
    ws.merge_cells(f"A1:{last}1"); ws["A1"] = title
    ws["A1"].font = Font(name="Calibri", bold=True, size=16, color="FFFFFF"); ws["A1"].fill = DARK
    ws["A1"].alignment = Alignment(vertical="center", indent=1); ws.row_dimensions[1].height = 34
    ws.merge_cells(f"A2:{last}2"); ws["A2"] = note
    ws["A2"].alignment = Alignment(wrap_text=True, vertical="center"); ws.row_dimensions[2].height = 34
    ws.page_setup.paperSize = 9; ws.page_setup.fitToWidth = 1; ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    if len(widths) > 5: ws.page_setup.orientation = "landscape"
    ws.oddFooter.center.text = FOOT
    return wb, ws

def head(ws, r, names):
    for i, n in enumerate(names, 1):
        c = ws.cell(r, i, n); c.font = Font(name="Calibri", bold=True, color="FFFFFF"); c.fill = DARK; c.border = LINE
        c.alignment = Alignment(wrap_text=True, vertical="center")

def put(ws, ref, v=None, calc=False, fmt=None, bold=False):
    c = ws[ref]; c.value = v; c.fill = CALC if calc else INPUT; c.border = LINE
    c.alignment = Alignment(wrap_text=True, vertical="top"); c.font = Font(name="Calibri", bold=bold)
    if fmt: c.number_format = fmt

def fields(ws, r, names, value_col="B", to=None):
    for n in names:
        if to: ws.merge_cells(f"{value_col}{r}:{to}{r}")
        ws[f"A{r}"] = n; ws[f"A{r}"].font = Font(name="Calibri", bold=True); put(ws, f"{value_col}{r}"); r += 1
    return r

def daily():
    wb, ws = sheet("Daily site report", "One sheet per day. Fill in the shaded cells. Hours add up by themselves.", [26, 24, 14, 14, 40])
    r = fields(ws, 4, ["Project", "Date", "Weather and temperature", "Filled in by"], to="D") + 1
    head(ws, r, ["Crew or company", "Trade", "People", "Hours each", "Work done and location"]); a = r + 1
    for i in range(a, a + 8):
        for c in "ABCDE": put(ws, f"{c}{i}")
    r = a + 8; ws[f"A{r}"] = "Total people and hours"; ws[f"A{r}"].font = Font(name="Calibri", bold=True)
    put(ws, f"C{r}", f"=SUM(C{a}:C{r-1})", True, bold=True); put(ws, f"D{r}", f"=SUMPRODUCT(C{a}:C{r-1},D{a}:D{r-1})", True, bold=True)
    r += 2
    for h, n in (("Deliveries (what, quantity, delivery note no.)", 3), ("Delays and their cause", 3), ("Work that will be covered up (photo taken yes or no)", 3), ("Incidents, visitors, instructions received", 3)):
        ws.merge_cells(f"A{r}:E{r}"); head(ws, r, [h]); r += 1
        for _ in range(n): ws.merge_cells(f"A{r}:E{r}"); put(ws, f"A{r}"); ws.row_dimensions[r].height = 20; r += 1
    r += 1; fields(ws, r, ["Signature, contractor", "Signature, client side"], to="D")
    wb.save(OUT / "daily-site-report.xlsx")

def variation():
    wb, ws = sheet("Variation order", "Agree the change, price and time impact in writing before the work starts.", [44, 12, 12, 16, 18])
    r = fields(ws, 4, ["Project", "Variation no.", "Date", "Requested by", "What changes and why", "Drawing or photo reference"], to="E") + 1
    head(ws, r, ["Item", "Quantity", "Unit", "Unit price", "Amount"]); a = r + 1
    for i in range(a, a + 10):
        for c in "ABCD": put(ws, f"{c}{i}", fmt="#,##0.00" if c in "BD" else None)
        put(ws, f"E{i}", f'=IF(OR(B{i}="",D{i}=""),"",ROUND(B{i}*D{i},2))', True, "#,##0.00")
    r = a + 10
    ws[f"A{r}"] = "Subtotal"; put(ws, f"E{r}", f"=SUM(E{a}:E{r-1})", True, "#,##0.00")
    ws[f"A{r+1}"] = "Tax rate"; put(ws, f"D{r+1}", 0, fmt="0.0%"); put(ws, f"E{r+1}", f"=ROUND(E{r}*D{r+1},2)", True, "#,##0.00")
    ws[f"A{r+2}"] = "Total"; ws[f"A{r+2}"].font = Font(name="Calibri", bold=True); put(ws, f"E{r+2}", f"=E{r}+E{r+1}", True, "#,##0.00", True)
    fields(ws, r + 4, ["Extra days on the programme", "New completion date", "Approved by client (name, date, signature)", "Accepted by contractor (name, date, signature)"], to="E")
    wb.save(OUT / "variation-order.xlsx")

def handover():
    wb, ws = sheet("Handover and snag list", "Walk room by room, always in the same direction. One line per defect.", [6, 22, 40, 16, 20, 16, 14])
    r = 4
    for n in ("Project", "Date of handover", "Present"):
        ws.merge_cells(f"A{r}:B{r}"); ws[f"A{r}"] = n; ws[f"A{r}"].font = Font(name="Calibri", bold=True); put(ws, f"C{r}"); r += 1
    s = r; r += 5; head(ws, r, ["No.", "Room or place", "Defect", "Photo no.", "Who fixes it", "Fix by", "Status"]); a, z = r + 1, r + 40
    dv = DataValidation(type="list", formula1='"Open,Fixed,Checked"', allow_blank=True); ws.add_data_validation(dv); dv.add(f"G{a}:G{z}")
    for i in range(a, z + 1):
        put(ws, f"A{i}", f'=IF(C{i}="","",ROW()-{r})', True)
        for c in "BCDEFG": put(ws, f"{c}{i}", fmt="yyyy-mm-dd" if c == "F" else None)
    for k, (n, f) in enumerate((("Defects recorded", f'=COUNTIF(C{a}:C{z},"?*")'), ("Not yet checked", f'=COUNTIF(C{a}:C{z},"?*")-COUNTIFS(C{a}:C{z},"?*",G{a}:G{z},"Checked")'), ("Overdue today", f'=COUNTIFS(C{a}:C{z},"?*",F{a}:F{z},"<"&TODAY(),F{a}:F{z},">0",G{a}:G{z},"<>Fixed",G{a}:G{z},"<>Checked")'))):
        ws.merge_cells(f"A{s+k}:B{s+k}"); ws[f"A{s+k}"] = n; ws[f"A{s+k}"].font = Font(name="Calibri", bold=True); put(ws, f"C{s+k}", f, True, bold=True)
    ws.freeze_panes = f"A{a}"; wb.save(OUT / "handover-snag-list.xlsx")

def timesheet():
    wb, ws = sheet("Weekly crew timesheet by job", "One line per person and job. Two jobs in a week means two lines.", [24, 24] + [9] * 7 + [11, 12, 14])
    ws["A4"] = "Week starting"; ws["A4"].font = Font(name="Calibri", bold=True); put(ws, "B4", fmt="yyyy-mm-dd")
    head(ws, 6, ["Name", "Job", "Mon", "Tue", "Wed", "Thu", "Fri", "Sat", "Sun", "Hours", "Hourly cost", "Labour cost"])
    for i in range(7, 32):
        for c in "ABCDEFGHI": put(ws, f"{c}{i}")
        put(ws, f"J{i}", f'=IF(A{i}="","",SUM(C{i}:I{i}))', True, "0.0"); put(ws, f"K{i}", fmt="#,##0.00"); put(ws, f"L{i}", f'=IF(A{i}="","",J{i}*K{i})', True, "#,##0.00")
    ws["A32"] = "Total"; ws["A32"].font = Font(name="Calibri", bold=True)
    for c in "CDEFGHIJL": put(ws, f"{c}32", f"=SUM({c}7:{c}31)", True, "#,##0.0", True)
    head(ws, 34, ["Job", "Hours", ]); ws["C34"] = "Labour cost"; ws["C34"].font = Font(name="Calibri", bold=True)
    for i in range(35, 43):
        put(ws, f"A{i}"); put(ws, f"B{i}", f'=IF(A{i}="","",SUMIF($B$7:$B$31,A{i},$J$7:$J$31))', True, "0.0")
        ws.merge_cells(f"C{i}:D{i}"); put(ws, f"C{i}", f'=IF(A{i}="","",SUMIF($B$7:$B$31,A{i},$L$7:$L$31))', True, "#,##0.00")
    ws.freeze_panes = "C7"; wb.save(OUT / "weekly-crew-timesheet.xlsx")

def jobcost():
    wb, ws = sheet("Job cost tracker", "Update once a week. Shows the expected result while the job is still running.", [28, 16, 16, 16, 16])
    ws["A4"] = "Contract price"; put(ws, "B4", fmt="#,##0"); ws["A5"] = "Approved variations"; put(ws, "B5", fmt="#,##0")
    ws["A6"] = "Expected income"; put(ws, "B6", "=B4+B5", True, "#,##0", True)
    head(ws, 8, ["Cost group", "Budget", "Spent to date", "Still to spend", "Over budget"])
    for i, n in enumerate(("Own labour", "Material", "Subcontractors", "Machinery and transport", "Site overheads", "Other"), 9):
        ws[f"A{i}"] = n
        for c in "BCD": put(ws, f"{c}{i}", fmt="#,##0")
        put(ws, f"E{i}", f"=MAX(0,C{i}+D{i}-B{i})", True, "#,##0")
    ws["A15"] = "Total"; ws["A15"].font = Font(name="Calibri", bold=True)
    for c in "BCDE": put(ws, f"{c}15", f"=SUM({c}9:{c}14)", True, "#,##0", True)
    for r, n, f, m in ((17, "Expected final cost", "=C15+D15", "#,##0"), (18, "Expected profit", "=B6-B17", "#,##0"), (19, "Expected margin", '=IF(B6=0,"",B18/B6)', "0.0%"), (20, "Planned profit", "=B6-B15", "#,##0")):
        ws[f"A{r}"] = n; ws[f"A{r}"].font = Font(name="Calibri", bold=True); put(ws, f"B{r}", f, True, m, True)
    wb.save(OUT / "job-cost-tracker.xlsx")

def camera():
    wb, ws = sheet("Off-grid site camera: panel and battery", "Planning estimate for a camera on a site without mains power. Always size for the darkest month.", [46, 14, 60])
    head(ws, 4, ["Input", "Value", "How to choose it"])
    rows = (("Average power draw, camera and router (W)", 10, "0.0", "Measure it, or add up the datasheet values. Night infrared raises it."), ("Hours per day in use", 24, "0", "24 for continuous recording"),
            ("Days without sun to survive", 4, "0", "3 to 5 is a common planning choice in central Europe"), ("Sun in the darkest month (peak sun hours per day)", 0.8, "0.00", "Example value only. Read yours from PVGIS or NASA POWER for your panel tilt."),
            ("Losses: wiring, controller, dirt (usable share)", 0.75, "0%", "Assumption, lower it for snow or shading"), ("Usable share of the battery", 0.8, "0%", "About 0.5 for lead-acid, 0.8 for LiFePO4"),
            ("Battery capacity left in the cold", 0.8, "0%", "Check the datasheet. Most lithium cells must not be charged below 0 °C."), ("Battery voltage (V)", 12, "0", ""), ("Panel reserve to refill the battery", 0.3, "0%", "Without a reserve an empty battery never refills in the darkest month"))
    for i, (n, v, f, h) in enumerate(rows, 5):
        ws[f"A{i}"] = n; put(ws, f"B{i}", v, fmt=f); ws[f"C{i}"] = h; ws[f"C{i}"].alignment = Alignment(wrap_text=True)
    head(ws, 15, ["Result", "Value", "Formula"])
    for i, (n, f, m, h) in enumerate((("Energy per day (Wh)", "=B5*B6", "0", "power x hours"),
            ("Panel (Wp), reserve included", "=ROUNDUP(B16*(1+B13)/(B8*B9),0)", "0", "energy per day x (1 + reserve) / (sun hours x usable share)"),
            ("Smallest battery (Wh)", "=ROUNDUP(B16*B7/(B10*B11),0)", "0", "energy per day x days / (usable share x cold share)"), ("Smallest battery (Ah)", "=ROUNDUP(B18/B12,0)", "0", "Wh / voltage"),
            ("Average days to refill an empty battery", '=IF(B13<=0,"never",ROUNDUP(B7/B13,0))', "0", "days without sun / reserve, camera running all the time")), 16):
        ws[f"A{i}"] = n; put(ws, f"B{i}", f, True, m, True); ws[f"C{i}"] = h; ws[f"C{i}"].alignment = Alignment(wrap_text=True)
    wb.save(OUT / "off-grid-camera-power.xlsx")

if __name__ == "__main__":
    OUT.mkdir(exist_ok=True)
    for f in (daily, variation, handover, timesheet, jobcost, camera): f()
