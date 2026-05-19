import openpyxl
from openpyxl.styles import (Font, PatternFill, Alignment, Border, Side,
                               GradientFill)
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
import os

OUT = "/mnt/user-data/outputs/pm-templates/templates"

# ── COLORS ──
NAVY   = "1C3557"
BLUE   = "2563EB"
LTBLUE = "EFF6FF"
GREEN  = "059669"
LTGRN  = "ECFDF5"
AMBER  = "D97706"
LTAMB  = "FFFBEB"
RED    = "DC2626"
LTRED  = "FEF2F2"
GRAY   = "374151"
LGRAY  = "F9FAFB"
MID    = "9CA3AF"
WHITE  = "FFFFFF"
BORDER = "E5E7EB"

def side(color=BORDER, style="thin"):
    return Side(style=style, color=color)

def border(color=BORDER):
    s = side(color)
    return Border(left=s, right=s, top=s, bottom=s)

def fill(hex_color):
    return PatternFill("solid", fgColor=hex_color)

def font(bold=False, size=10, color=GRAY, name="Calibri"):
    return Font(name=name, size=size, bold=bold, color=color)

def align(h="left", v="center", wrap=False):
    return Alignment(horizontal=h, vertical=v, wrap_text=wrap)

def set_col(ws, col, width):
    ws.column_dimensions[get_column_letter(col)].width = width

def header_row(ws, row, cols, bg=NAVY, fg=WHITE, size=10):
    for col, (text, width) in enumerate(cols, 1):
        c = ws.cell(row=row, column=col, value=text)
        c.font = font(bold=True, size=size, color=fg)
        c.fill = fill(bg)
        c.alignment = align("center")
        c.border = border(NAVY)
        set_col(ws, col, width)

def title_block(ws, title, subtitle, row=1):
    ws.row_dimensions[row].height = 32
    ws.row_dimensions[row+1].height = 18
    t = ws.cell(row=row, column=1, value=title)
    t.font = Font(name="Calibri", size=16, bold=True, color=NAVY)
    t.alignment = align("left", "center")
    s = ws.cell(row=row+1, column=1, value=subtitle)
    s.font = font(size=9, color=MID)
    s.alignment = align("left", "center")
    ws.cell(row=row+2, column=1, value="")  # spacer
    return row+3

def data_row(ws, row, values, bg=WHITE, bold_first=False):
    alt = row % 2 == 0
    row_bg = LGRAY if alt else WHITE
    if bg != WHITE:
        row_bg = bg
    for col, val in enumerate(values, 1):
        c = ws.cell(row=row, column=col, value=val)
        c.font = font(bold=(bold_first and col == 1), size=10, color=GRAY)
        c.fill = fill(row_bg)
        c.alignment = align("left", "center", wrap=True)
        c.border = border()
    ws.row_dimensions[row].height = 20

# ═══════════════════════════════════════════════════════════
# 1. PROJECT CHARTER
# ═══════════════════════════════════════════════════════════
def make_charter():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Project Charter"
    ws.sheet_view.showGridLines = False
    ws.column_dimensions['A'].width = 26
    ws.column_dimensions['B'].width = 50

    def label(r, text):
        c = ws.cell(row=r, column=1, value=text)
        c.font = font(bold=True, size=10, color=NAVY)
        c.fill = fill(LTBLUE)
        c.alignment = align("left", "center")
        c.border = border(BLUE)
        ws.row_dimensions[r].height = 20

    def field(r, example=""):
        c = ws.cell(row=r, column=2, value=example)
        c.font = font(size=10, color=MID)
        c.fill = fill(WHITE)
        c.alignment = align("left", "center", wrap=True)
        c.border = border()
        ws.row_dimensions[r].height = 20

    def section(r, text):
        ws.merge_cells(f"A{r}:B{r}")
        c = ws.cell(row=r, column=1, value=text)
        c.font = font(bold=True, size=11, color=WHITE)
        c.fill = fill(NAVY)
        c.alignment = align("center", "center")
        c.border = border(NAVY)
        ws.row_dimensions[r].height = 22

    # Title
    ws.merge_cells("A1:B1")
    t = ws.cell(row=1, column=1, value="PROJECT CHARTER")
    t.font = Font(name="Calibri", size=18, bold=True, color=WHITE)
    t.fill = fill(NAVY)
    t.alignment = align("center", "center")
    ws.row_dimensions[1].height = 36

    ws.merge_cells("A2:B2")
    s = ws.cell(row=2, column=1, value="Healthcare Operations & Program Management  ·  Kaylee Gassen")
    s.font = font(size=10, color=MID)
    s.alignment = align("center", "center")
    ws.row_dimensions[2].height = 18

    ws.merge_cells("A3:B3")
    ws.row_dimensions[3].height = 8

    section(4, "PROJECT OVERVIEW")
    label(5, "Project Name"); field(5, "Enter project name")
    label(6, "Project Manager"); field(6, "Kaylee Gassen")
    label(7, "Sponsor / Executive"); field(7, "Enter sponsor name")
    label(8, "Department / Program"); field(8, "Healthcare Operations / Behavioral Health")
    label(9, "Start Date"); field(9, "MM/DD/YYYY")
    label(10, "Target End Date"); field(10, "MM/DD/YYYY")
    label(11, "Estimated Budget"); field(11, "$0.00")
    label(12, "Priority Level"); field(12, "High / Medium / Low")

    ws.merge_cells("A13:B13"); ws.row_dimensions[13].height = 8

    section(14, "PROBLEM STATEMENT & OBJECTIVES")
    label(15, "Problem Statement"); field(15, "Describe the current-state problem this project addresses")
    ws.row_dimensions[15].height = 44
    ws.cell(row=15, column=2).alignment = align("left", "top", wrap=True)

    label(16, "Project Objective"); field(16, "Describe the measurable outcome this project will achieve")
    ws.row_dimensions[16].height = 44
    ws.cell(row=16, column=2).alignment = align("left", "top", wrap=True)

    label(17, "Success Metrics / KPIs"); field(17, "List 3–5 measurable KPIs that define project success")
    ws.row_dimensions[17].height = 44
    ws.cell(row=17, column=2).alignment = align("left", "top", wrap=True)

    ws.merge_cells("A18:B18"); ws.row_dimensions[18].height = 8

    section(19, "SCOPE")
    label(20, "In Scope"); field(20, "List what IS included in this project")
    ws.row_dimensions[20].height = 44
    ws.cell(row=20, column=2).alignment = align("left", "top", wrap=True)

    label(21, "Out of Scope"); field(21, "List what is explicitly NOT included")
    ws.row_dimensions[21].height = 44
    ws.cell(row=21, column=2).alignment = align("left", "top", wrap=True)

    label(22, "Key Assumptions"); field(22, "List assumptions the project plan depends on")
    ws.row_dimensions[22].height = 44
    ws.cell(row=22, column=2).alignment = align("left", "top", wrap=True)

    label(23, "Key Constraints"); field(23, "Budget, timeline, resource, regulatory constraints")
    ws.row_dimensions[23].height = 44
    ws.cell(row=23, column=2).alignment = align("left", "top", wrap=True)

    ws.merge_cells("A24:B24"); ws.row_dimensions[24].height = 8

    section(25, "STAKEHOLDERS & APPROVAL")
    label(26, "Key Stakeholders"); field(26, "Clinical Lead, Operations Director, Compliance Officer, HR")
    ws.row_dimensions[26].height = 30

    label(27, "Approved By"); field(27, "Name / Title")
    label(28, "Approval Date"); field(28, "MM/DD/YYYY")
    label(29, "Version"); field(29, "v1.0")

    wb.save(f"{OUT}/01_Project_Charter.xlsx")
    print("Charter done")

# ═══════════════════════════════════════════════════════════
# 2. RISK REGISTER
# ═══════════════════════════════════════════════════════════
def make_risk():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Risk Register"
    ws.sheet_view.showGridLines = False

    ws.merge_cells("A1:I1")
    t = ws.cell(row=1, column=1, value="RISK REGISTER — Healthcare Program Management")
    t.font = Font(name="Calibri", size=14, bold=True, color=WHITE)
    t.fill = fill(NAVY)
    t.alignment = align("center", "center")
    ws.row_dimensions[1].height = 30

    ws.merge_cells("A2:I2")
    s = ws.cell(row=2, column=1, value="Kaylee Gassen, Program Manager  ·  Track, assess, and mitigate project risks")
    s.font = font(size=9, color=MID)
    s.alignment = align("center", "center")
    ws.row_dimensions[2].height = 16

    ws.row_dimensions[3].height = 6

    cols = [
        ("Risk ID", 8), ("Risk Description", 38), ("Category", 16),
        ("Likelihood\n(1–5)", 12), ("Impact\n(1–5)", 12), ("Risk Score\n(L×I)", 12),
        ("Risk Level", 12), ("Mitigation Strategy", 38), ("Owner", 18)
    ]
    header_row(ws, 4, cols, NAVY, WHITE, 9)

    # Sample rows
    samples = [
        ("R-001","Staff turnover disrupts program continuity and scheduling","HR / People",3,4,"=D5*E5","HIGH","Cross-train 2+ staff per role; maintain documented SOPs","Program Manager"),
        ("R-002","Regulatory changes impact documentation requirements","Compliance",2,5,"=D6*E6","HIGH","Monitor ASAM/state updates monthly; review compliance calendar","Compliance Officer"),
        ("R-003","Budget variance exceeds 10% of program allocation","Financial",2,4,"=D7*E7","MEDIUM","Monthly budget reviews; escalate at 5% variance","Operations Director"),
        ("R-004","EMR system downtime disrupts case documentation","Technology",2,3,"=D8*E8","MEDIUM","Maintain paper backup protocol; IT escalation path documented","IT Lead"),
        ("R-005","Client-to-staff ratio exceeds safe threshold","Operations",2,4,"=D9*E9","MEDIUM","Trigger alert at 90% capacity; pre-approved temp staff roster","Program Manager"),
        ("R-006","External provider delays affect service delivery","Vendor",3,3,"=D10*E10","MEDIUM","Dual-vendor agreements; 30-day notice contract clause","Operations Director"),
        ("R-007","Accreditation audit finds documentation gaps","Compliance",1,5,"=D11*E11","LOW-MED","Quarterly internal audits; real-time EMR compliance tracking","Compliance Officer"),
        ("R-008","Stakeholder misalignment delays program decisions","Governance",2,3,"=D12*E12","MEDIUM","Weekly stakeholder updates; RACI matrix enforced","Program Manager"),
    ]

    risk_colors = {
        "HIGH": (LTRED, RED),
        "MEDIUM": (LTAMB, AMBER),
        "LOW-MED": (LTGRN, GREEN),
        "LOW": (LTGRN, GREEN),
    }

    for i, row in enumerate(samples, 5):
        alt = i % 2 == 0
        row_bg = "F3F4F6" if alt else WHITE
        for col, val in enumerate(row, 1):
            c = ws.cell(row=i, column=col, value=val)
            if col == 7:  # Risk level cell
                level = val
                bg, fg = risk_colors.get(level, (WHITE, GRAY))
                c.fill = fill(bg)
                c.font = font(bold=True, size=9, color=fg)
                c.alignment = align("center", "center")
            elif col in (4, 5, 6):
                c.font = font(size=10, color=GRAY, bold=(col==6))
                c.fill = fill(row_bg)
                c.alignment = align("center", "center")
            elif col == 1:
                c.font = font(bold=True, size=9, color=NAVY)
                c.fill = fill(LTBLUE)
                c.alignment = align("center", "center")
            else:
                c.font = font(size=9, color=GRAY)
                c.fill = fill(row_bg)
                c.alignment = align("left", "center", wrap=True)
            c.border = border()
        ws.row_dimensions[i].height = 28

    # Legend
    r = len(samples) + 6
    ws.merge_cells(f"A{r}:B{r}")
    l = ws.cell(row=r, column=1, value="RISK SCORE LEGEND")
    l.font = font(bold=True, size=9, color=NAVY)
    l.alignment = align("left", "center")

    legend = [("1–4","LOW",LTGRN,GREEN),("5–9","MEDIUM",LTAMB,AMBER),("10–25","HIGH",LTRED,RED)]
    for j,(score,label,bg,fg) in enumerate(legend):
        c1 = ws.cell(row=r+1+j, column=1, value=score)
        c2 = ws.cell(row=r+1+j, column=2, value=label)
        for c in [c1,c2]:
            c.fill = fill(bg); c.font = font(bold=True, size=9, color=fg)
            c.alignment = align("center","center"); c.border = border()

    wb.save(f"{OUT}/02_Risk_Register.xlsx")
    print("Risk Register done")

# ═══════════════════════════════════════════════════════════
# 3. RACI MATRIX
# ═══════════════════════════════════════════════════════════
def make_raci():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "RACI Matrix"
    ws.sheet_view.showGridLines = False

    ws.merge_cells("A1:J1")
    t = ws.cell(row=1, column=1, value="RACI MATRIX — Roles & Responsibilities")
    t.font = Font(name="Calibri", size=14, bold=True, color=WHITE)
    t.fill = fill(NAVY)
    t.alignment = align("center", "center")
    ws.row_dimensions[1].height = 30

    ws.merge_cells("A2:J2")
    s = ws.cell(row=2, column=1, value="R = Responsible  ·  A = Accountable  ·  C = Consulted  ·  I = Informed")
    s.font = font(size=9, color=MID)
    s.alignment = align("center", "center")
    ws.row_dimensions[2].height = 16

    ws.row_dimensions[3].height = 6

    roles = ["Program Manager\n(Kaylee Gassen)","Clinical Lead","Operations Director","Compliance Officer","HR / Training","External Providers","Executive Sponsor"]
    role_cols = [("Task / Activity", 36)] + [(r, 14) for r in roles]
    header_row(ws, 4, role_cols, NAVY, WHITE, 9)
    ws.row_dimensions[4].height = 36

    tasks = [
        ("Program Design & Launch",           "R/A","C","C","I","I","I","I"),
        ("Budget Planning & Tracking",         "R","I","A","I","I","I","C"),
        ("Staff Scheduling & Coordination",    "R/A","C","C","I","I","I","I"),
        ("KPI Dashboard Development",          "R/A","C","C","I","I","I","I"),
        ("Weekly Multidisciplinary Meetings",  "R/A","R","C","I","I","C","I"),
        ("EMR Documentation Compliance",       "R","R","C","A","I","I","I"),
        ("Regulatory Audit Preparation",       "R","C","C","A","I","I","I"),
        ("Staff Onboarding & Training",        "R/A","C","C","I","R","I","I"),
        ("Stakeholder Communication",          "R/A","C","C","I","I","C","I"),
        ("Risk Identification & Mitigation",   "R/A","C","C","C","I","I","I"),
        ("Process Improvement (DMAIC)",        "R/A","C","C","I","I","I","C"),
        ("External Provider Coordination",     "R/A","C","C","I","I","R","I"),
        ("Performance Reporting to Leadership","R","I","C","I","I","I","A"),
        ("Change Management Implementation",   "R/A","C","C","I","C","I","C"),
        ("Program Evaluation & Close-out",     "R/A","C","C","I","I","I","A"),
    ]

    raci_colors = {
        "R":   (LTBLUE, BLUE),
        "R/A": ("EDE9FE", "7C3AED"),
        "A":   ("FEF3C7", AMBER),
        "C":   (LTGRN,   GREEN),
        "I":   (LGRAY,   MID),
        "":    (WHITE,   GRAY),
    }

    for i, (task, *vals) in enumerate(tasks, 5):
        alt = i % 2 == 0
        tc = ws.cell(row=i, column=1, value=task)
        tc.font = font(size=9, color=GRAY, bold=True)
        tc.fill = fill("F3F4F6" if alt else WHITE)
        tc.alignment = align("left", "center", wrap=True)
        tc.border = border()

        for col, val in enumerate(vals, 2):
            c = ws.cell(row=i, column=col, value=val)
            bg, fg = raci_colors.get(val, (WHITE, GRAY))
            c.fill = fill(bg)
            c.font = font(bold=True, size=10, color=fg)
            c.alignment = align("center", "center")
            c.border = border()
        ws.row_dimensions[i].height = 22

    ws.column_dimensions['A'].width = 36

    wb.save(f"{OUT}/03_RACI_Matrix.xlsx")
    print("RACI done")

# ═══════════════════════════════════════════════════════════
# 4. WEEKLY KPI TRACKER
# ═══════════════════════════════════════════════════════════
def make_kpi():
    wb = openpyxl.Workbook()

    # ── KPI DASHBOARD SHEET ──
    ws = wb.active
    ws.title = "Weekly KPI Dashboard"
    ws.sheet_view.showGridLines = False

    ws.merge_cells("A1:G1")
    t = ws.cell(row=1, column=1, value="WEEKLY KPI TRACKER — Healthcare Program Operations")
    t.font = Font(name="Calibri", size=14, bold=True, color=WHITE)
    t.fill = fill(NAVY)
    t.alignment = align("center", "center")
    ws.row_dimensions[1].height = 30

    ws.merge_cells("A2:G2")
    s = ws.cell(row=2, column=1, value="Program Manager: Kaylee Gassen  ·  Update weekly every Monday")
    s.font = font(size=9, color=MID); s.alignment = align("center", "center")
    ws.row_dimensions[2].height = 16
    ws.row_dimensions[3].height = 6

    kpi_groups = [
        ("CLIENT & PROGRAM METRICS", [
            ("Active Clients","# clients currently enrolled","40","","Higher is better"),
            ("Admissions This Week","New client intakes","6","","Track weekly volume"),
            ("Discharges This Week","Clients completing program","5","","Monitor flow"),
            ("Client Retention Rate","% remaining from prior month","95%","≥90%","Target: ≥90%"),
            ("Avg Length of Stay","Average days enrolled","62","","Benchmark: 30+ day improvement"),
        ]),
        ("COMPLIANCE & DOCUMENTATION", [
            ("EMR Documentation Rate","% cases with complete notes","100%","100%","Must maintain 100%"),
            ("Audit Findings (YTD)","Total compliance findings","0","0","Target: 0"),
            ("Documentation Backlog","Cases with outstanding notes","0","0","Must clear weekly"),
            ("Incident Reports Filed","Safety/clinical incidents","0","0","Track all incidents"),
        ]),
        ("SCHEDULING & OPERATIONS", [
            ("Meetings Coordinated","Weekly multidisciplinary sessions","15","15+","Meet or exceed target"),
            ("Scheduling Conflicts","Conflicts identified this week","0","<3","Minimize conflicts"),
            ("Scheduling Efficiency","% meetings starting on time","88%","≥85%","Target: ≥85%"),
            ("Staff Utilization Rate","Avg staff hours used vs available","87%","≥80%","Target: ≥80%"),
        ]),
        ("REPORTING & STAKEHOLDERS", [
            ("Reports Submitted on Time","Weekly/monthly reports delivered","2/2","All","100% on-time delivery"),
            ("Stakeholder Updates Sent","Communications distributed","3","≥3","Families + providers + leadership"),
            ("Open Action Items","Outstanding tasks from meetings","4","<10","Review weekly"),
            ("KPI Dashboard Updated","Dashboard refresh completed","Yes","Yes","Update every Monday"),
        ]),
    ]

    row = 4
    for group, kpis in kpi_groups:
        ws.merge_cells(f"A{row}:G{row}")
        g = ws.cell(row=row, column=1, value=group)
        g.font = font(bold=True, size=10, color=WHITE)
        g.fill = fill(NAVY)
        g.alignment = align("left", "center")
        ws.row_dimensions[row].height = 22
        row += 1

        hdrs = [("KPI", 32),("Description", 32),("This Week", 13),("Target", 13),("Notes", 32)]
        header_row(ws, row, hdrs, "1e4db7", WHITE, 9)
        ws.row_dimensions[row].height = 18
        row += 1

        for i, (kpi, desc, val, target, note) in enumerate(kpis):
            alt = i % 2 == 0
            bg = LGRAY if alt else WHITE
            vals = [kpi, desc, val, target, note]
            for col, v in enumerate(vals, 1):
                c = ws.cell(row=row, column=col, value=v)
                c.font = font(bold=(col==1), size=9, color=NAVY if col==1 else GRAY)
                c.fill = fill(LTBLUE if col==1 else bg)
                c.alignment = align("left" if col != 3 else "center", "center", wrap=True)
                c.border = border()
            ws.row_dimensions[row].height = 20
            row += 1
        row += 1

    for col, w in enumerate([32,32,13,13,32], 1):
        ws.column_dimensions[get_column_letter(col)].width = w

    # ── LOG SHEET ──
    ws2 = wb.create_sheet("Weekly Log")
    ws2.sheet_view.showGridLines = False

    ws2.merge_cells("A1:H1")
    t2 = ws2.cell(row=1, column=1, value="WEEKLY KPI LOG — Historical Tracking")
    t2.font = Font(name="Calibri", size=14, bold=True, color=WHITE)
    t2.fill = fill(NAVY); t2.alignment = align("center", "center")
    ws2.row_dimensions[1].height = 30

    log_cols = [("Week Of",14),("Active Clients",14),("Admissions",12),("Discharges",12),("Compliance %",14),("Scheduling Eff %",16),("Staff Util %",13),("Notes",36)]
    header_row(ws2, 2, log_cols, NAVY, WHITE, 9)

    # Sample data (12 weeks)
    import datetime
    from datetime import timedelta
    base = datetime.date(2023,10,2)
    log_data = [
        (40,6,5,100,88,87,"On track. Zero compliance issues."),
        (39,5,6,100,88,86,"One scheduling conflict resolved same day."),
        (40,6,5,100,89,87,"KPI report submitted Monday. All targets met."),
        (41,6,5,100,89,87,"New client intake above forecast."),
        (40,5,6,100,90,88,"Staff utilization at 88% — strong week."),
        (40,5,5,100,90,88,"Quarterly compliance review passed. 0 findings."),
    ]
    for i, row_data in enumerate(log_data):
        row = i + 3
        d = base - timedelta(weeks=len(log_data)-1-i)
        ws2.cell(row=row, column=1, value=str(d))
        for col, val in enumerate(row_data, 2):
            c = ws2.cell(row=row, column=col, value=val)
            c.font = font(size=9, color=GRAY)
            c.fill = fill(LGRAY if i%2==0 else WHITE)
            c.alignment = align("center" if col < 8 else "left", "center")
            c.border = border()
        ws2.row_dimensions[row].height = 20

    wb.save(f"{OUT}/04_Weekly_KPI_Tracker.xlsx")
    print("KPI Tracker done")

# ═══════════════════════════════════════════════════════════
# 5. DMAIC PROJECT TEMPLATE
# ═══════════════════════════════════════════════════════════
def make_dmaic():
    wb = openpyxl.Workbook()

    phases = [
        ("Define",    NAVY,   "D — DEFINE",   "Clearly define the problem, scope, goals, and team."),
        ("Measure",   BLUE,   "M — MEASURE",  "Quantify the current state with baseline data."),
        ("Analyze",   "7C3AED","A — ANALYZE", "Identify root causes of the problem."),
        ("Improve",   GREEN,  "I — IMPROVE",  "Develop, test, and implement solutions."),
        ("Control",   "D97706","C — CONTROL", "Sustain improvements and monitor ongoing performance."),
    ]

    for phase_name, color, header, description in phases:
        ws = wb.create_sheet(phase_name)
        ws.sheet_view.showGridLines = False
        ws.column_dimensions['A'].width = 28
        ws.column_dimensions['B'].width = 52

        ws.merge_cells("A1:B1")
        t = ws.cell(row=1, column=1, value=header)
        t.font = Font(name="Calibri", size=16, bold=True, color=WHITE)
        t.fill = fill(color); t.alignment = align("center","center")
        ws.row_dimensions[1].height = 34

        ws.merge_cells("A2:B2")
        d = ws.cell(row=2, column=1, value=description)
        d.font = font(size=10, color=MID); d.alignment = align("center","center")
        ws.row_dimensions[2].height = 18
        ws.row_dimensions[3].height = 8

        def lbl(r, text, fieldtext=""):
            l = ws.cell(row=r, column=1, value=text)
            l.font = font(bold=True, size=10, color=color)
            l.fill = fill(LGRAY); l.alignment = align("left","top")
            l.border = border()
            f = ws.cell(row=r, column=2, value=fieldtext)
            f.font = font(size=9, color=MID)
            f.fill = fill(WHITE); f.alignment = align("left","top",wrap=True)
            f.border = border()
            ws.row_dimensions[r].height = 40

        if phase_name == "Define":
            lbl(4,"Problem Statement","What is the specific problem? Use data where possible. What does it cost the organization?")
            lbl(5,"Project Scope","What is in scope? What is explicitly out of scope?")
            lbl(6,"Goal Statement","What measurable improvement is targeted? By how much? By when?")
            lbl(7,"Business Case","Why does this matter to the organization? What is the cost of inaction?")
            lbl(8,"Project Team","List team members and their roles")
            lbl(9,"Key Stakeholders","Identify all affected parties")
            lbl(10,"Project Timeline","Define major milestones and target dates")
            lbl(11,"SIPOC Summary","Suppliers → Inputs → Process → Outputs → Customers")
            ws.row_dimensions[11].height = 60

        elif phase_name == "Measure":
            lbl(4,"Current State Baseline","What is the current performance level? Include specific metrics.")
            lbl(5,"Data Collection Plan","What data will be collected? How? How often? By whom?")
            lbl(6,"Key Process Metrics","List 3–5 metrics that measure process performance")
            lbl(7,"Measurement System","How was data accuracy validated? What tools were used?")
            lbl(8,"Process Map (Current)","Document the current-state process flow step by step")
            ws.row_dimensions[8].height = 80
            lbl(9,"Baseline Data Summary","Summarize baseline measurements with dates and sources")
            lbl(10,"Target Performance","What improvement target is set based on baseline data?")

        elif phase_name == "Analyze":
            lbl(4,"Root Cause Analysis","List potential root causes of the problem")
            lbl(5,"Fishbone Categories","People / Process / Equipment / Environment / Measurement / Materials")
            ws.row_dimensions[5].height = 60
            lbl(6,"Data Analysis Summary","What does the data reveal about root causes?")
            lbl(7,"Validated Root Causes","Which root causes are confirmed by data?")
            lbl(8,"Key Findings","Summarize analysis findings in 3–5 bullets")
            lbl(9,"Prioritized Root Causes","Rank root causes by impact and ease of resolution")

        elif phase_name == "Improve":
            lbl(4,"Solution Options","List all potential solutions generated (brainstorm)")
            ws.row_dimensions[4].height = 60
            lbl(5,"Solution Selected","Which solution was selected? Why?")
            lbl(6,"Implementation Plan","Step-by-step plan: who, what, when, resources needed")
            ws.row_dimensions[6].height = 80
            lbl(7,"Pilot Test Plan","How was the solution tested before full rollout?")
            lbl(8,"Pilot Results","What were the pilot results? Did performance improve?")
            lbl(9,"Final Implementation","Describe the full rollout plan and timeline")
            lbl(10,"Post-Implementation Results","Measured improvement vs. baseline. Include specific metrics.")

        elif phase_name == "Control":
            lbl(4,"Control Plan","How will improvements be sustained long-term?")
            lbl(5,"New Process Documentation","List all updated SOPs, training materials, and work instructions")
            lbl(6,"Monitoring Plan","What KPIs will be tracked? How often? By whom?")
            lbl(7,"Response Plan","What happens if performance degrades? Escalation path?")
            lbl(8,"Training Plan","Who needs training on the new process? By when?")
            lbl(9,"Results Summary","Final before vs. after metrics. Quantify the improvement.")
            lbl(10,"Project Close","Lessons learned, recognition, handoff to process owner")

    # Remove default sheet
    if "Sheet" in wb.sheetnames:
        del wb["Sheet"]

    # Summary sheet
    ws0 = wb.create_sheet("DMAIC Summary", 0)
    ws0.sheet_view.showGridLines = False
    ws0.column_dimensions['A'].width = 22
    ws0.column_dimensions['B'].width = 48

    ws0.merge_cells("A1:B1")
    t = ws0.cell(row=1, column=1, value="DMAIC PROJECT TEMPLATE — Six Sigma Black Belt")
    t.font = Font(name="Calibri", size=14, bold=True, color=WHITE)
    t.fill = fill(NAVY); t.alignment = align("center","center")
    ws0.row_dimensions[1].height = 30

    ws0.merge_cells("A2:B2")
    s = ws0.cell(row=2, column=1, value="Kaylee Gassen  ·  Six Sigma Black Belt (AIGPE)  ·  Healthcare Operations & Program Management")
    s.font = font(size=9, color=MID); s.alignment = align("center","center")
    ws0.row_dimensions[2].height = 16
    ws0.row_dimensions[3].height = 6

    summary_rows = [
        ("Project Name",""),("Program / Department","Healthcare Operations"),
        ("Project Lead","Kaylee Gassen"),("Sponsor",""),
        ("Start Date",""),("Target End Date",""),
        ("Problem Statement",""),("Goal Statement",""),
        ("Baseline Metric",""),("Target Metric",""),
        ("Actual Result",""),("% Improvement",""),
    ]

    for i,(lbl_text,val) in enumerate(summary_rows,4):
        l = ws0.cell(row=i,column=1,value=lbl_text)
        l.font = font(bold=True,size=10,color=NAVY)
        l.fill = fill(LTBLUE); l.alignment = align("left","center")
        l.border = border()
        v = ws0.cell(row=i,column=2,value=val)
        v.font = font(size=10,color=MID if not val else GRAY)
        v.fill = fill(WHITE); v.alignment = align("left","center",wrap=True)
        v.border = border()
        ws0.row_dimensions[i].height = 24

    phase_colors = [NAVY,BLUE,"7C3AED",GREEN,"D97706"]
    phase_names_full = [("D","Define","Define the problem and project scope"),
                        ("M","Measure","Establish baseline metrics and data"),
                        ("A","Analyze","Identify and validate root causes"),
                        ("I","Improve","Develop and implement solutions"),
                        ("C","Control","Sustain gains and monitor performance")]
    r = 17
    ws0.row_dimensions[r].height = 8
    r += 1
    for (letter,name,desc),color in zip(phase_names_full,phase_colors):
        ws0.merge_cells(f"A{r}:B{r}")
        c = ws0.cell(row=r,column=1,value=f"{letter} — {name.upper()}:  {desc}")
        c.font = Font(name="Calibri",size=10,bold=True,color=WHITE)
        c.fill = fill(color); c.alignment = align("left","center")
        c.border = border(color)
        ws0.row_dimensions[r].height = 22
        r += 1

    wb.save(f"{OUT}/05_DMAIC_Template.xlsx")
    print("DMAIC done")

# ─── RUN ALL ───
make_charter()
make_risk()
make_raci()
make_kpi()
make_dmaic()
print("\nAll 5 templates created.")
