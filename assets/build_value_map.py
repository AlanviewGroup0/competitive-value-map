from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

HEADERS = ["Customer Problem", "Root Causes", "Capabilities", "Value Statements", "Proof Statements"]
ROWS = 20  # data rows

thin = Side(style="thin", color="666666")
thick = Side(style="medium", color="000000")
allthin = Border(left=thin, right=thin, top=thin, bottom=thin)
hdr_font = Font(name="Arial", bold=True, underline="single", size=11)
body_font = Font(name="Arial", size=10)
note_font = Font(name="Arial", size=10, italic=True, color="555555")
hdr_fill = PatternFill("solid", fgColor="D9E1F2")
wrap_top = Alignment(horizontal="left", vertical="top", wrap_text=True)
wrap_ctr = Alignment(horizontal="left", vertical="center", wrap_text=True)

def style_table(ws, start_row, headers, rows, merge_first=True):
    for c, h in enumerate(headers, 1):
        cell = ws.cell(row=start_row, column=c, value=h)
        cell.font = hdr_font; cell.fill = hdr_fill; cell.alignment = wrap_ctr; cell.border = allthin
    first = start_row + 1
    last = start_row + rows
    for r in range(first, last + 1):
        ws.row_dimensions[r].height = 26
        for c in range(1, len(headers) + 1):
            cell = ws.cell(row=r, column=c)
            cell.border = allthin; cell.font = body_font; cell.alignment = wrap_top
    if merge_first:
        ws.merge_cells(start_row=first, start_column=1, end_row=last, end_column=1)
        ws.cell(row=first, column=1).alignment = wrap_top
    # outer medium border
    for r in range(start_row, last + 1):
        for c in range(1, len(headers) + 1):
            cell = ws.cell(row=r, column=c)
            b = cell.border
            cell.border = Border(
                left=thick if c == 1 else b.left,
                right=thick if c == len(headers) else b.right,
                top=thick if r == start_row else b.top,
                bottom=thick if r == last else b.bottom,
            )
    widths = [34, 30, 30, 32, 30]
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    return first, last

wb = Workbook()

# ---- Sheet 1: blank template ----
ws = wb.active
ws.title = "Value Map"
ws.sheet_view.showGridLines = False
ws.cell(row=1, column=1, value="VALUE MAP").font = Font(name="Arial", bold=True, size=14)
ws.cell(row=2, column=1,
    value="One Customer Problem spans the map. Each row is a root cause and how you address it. "
          "Mark the capability only YOU can deliver (the wedge). Fill every column left to right — "
          "each one earns the next.").font = note_font
ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=5)
ws.cell(row=2, column=1).alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
ws.row_dimensions[2].height = 30
style_table(ws, 4, HEADERS, ROWS)

# ---- Sheet 2: worked example ----
ex = wb.create_sheet("Example")
ex.sheet_view.showGridLines = False
ex.cell(row=1, column=1, value="EXAMPLE — mid-market analytics platform vs a cheaper competitor").font = Font(name="Arial", bold=True, size=12)
ex.cell(row=2, column=1, value="Customer Problem (top-left) ladders up everything below. Row 3 is the wedge: a capability only you deliver.").font = note_font
ex.merge_cells(start_row=2, start_column=1, end_row=2, end_column=5)
ex.cell(row=2, column=1).alignment = wrap_ctr
f, l = style_table(ex, 4, HEADERS, 4)
problem = ("Leadership can't get trustworthy answers from data fast enough to make decisions, "
           "and the analytics team is the bottleneck.")
ex.cell(row=f, column=1, value=problem)
rows = [
 ("Business users can't self-serve; everything routes through analysts",
  "Self-serve dashboards — you + competitor",
  "Analysts reclaim ~1 day/week for higher-value work",
  "Reference: Acme cut ad-hoc requests 40% in 60 days"),
 ("Dashboards are slow and clunky to build and maintain",
  "Faster dashboard builder — you + competitor",
  "Time-to-first-dashboard drops from weeks to days",
  "Live demo on their data during pilot"),
 ("Conflicting multi-source data + no governed metric definitions",
  "Governed semantic/metrics layer — YOU ONLY (the wedge)",
  "One trusted number org-wide; leadership stops second-guessing reports",
  "Case study: BetaCorp eliminated 'whose number is right' disputes"),
 ("Reporting doesn't scale as data/users grow",
  "Scalable architecture — you + competitor",
  "No slowdowns as the company grows",
  "Benchmark: 5x data volume, same query speed"),
]
for i, (rc, cap, val, prf) in enumerate(rows):
    r = f + i
    ex.cell(row=r, column=2, value=rc)
    ex.cell(row=r, column=3, value=cap)
    ex.cell(row=r, column=4, value=val)
    ex.cell(row=r, column=5, value=prf)
# bold the wedge row capability
ex.cell(row=f + 2, column=3).font = Font(name="Arial", size=10, bold=True)

# ---- Sheet 3: how to use ----
hw = wb.create_sheet("How to use")
hw.sheet_view.showGridLines = False
hw.column_dimensions["A"].width = 22
hw.column_dimensions["B"].width = 95
lines = [
 ("Column", "What goes in it"),
 ("Customer Problem", "The ONE higher-order, measurable business problem the buyer wants solved. Everything ladders up to this."),
 ("Root Causes", "The underlying reasons the problem exists — one per row, usually 3 to 7."),
 ("Capabilities", "For each root cause, the capability that solves it. Mark which the competitor can match and which are YOU ONLY — that's the wedge."),
 ("Value Statements", "What solving that root cause is WORTH to this buyer, tied back to the Customer Problem and quantified where possible."),
 ("Proof Statements", "The evidence you can actually show — a case study, reference, metric, or live demo. A capability with no proof is just a claim; flag the gap."),
 ("", ""),
 ("The wedge", "A root cause whose capability is YOU ONLY, with a Value Statement that makes the buyer care and a Proof Statement that makes them believe you. If every row is matchable by both vendors, dig harder — the difference usually hides in implementation, data, depth, or an awkward workflow, not a headline feature."),
 ("If you lack proof", "An empty Proof column is a finding: it's the list of evidence to go collect (win/loss interviews, references, a pilot metric) before the deal reaches a decision."),
]
for r, (a, b) in enumerate(lines, 1):
    ca = hw.cell(row=r, column=a if False else 1, value=a)
    cb = hw.cell(row=r, column=2, value=b)
    ca.alignment = wrap_top; cb.alignment = wrap_top
    ca.font = Font(name="Arial", bold=(r == 1 or a in ("The wedge", "If you lack proof")), size=10)
    cb.font = Font(name="Arial", bold=(r == 1), size=10)
    hw.row_dimensions[r].height = 46 if len(b) > 90 else 30

import os
out = os.path.expanduser("~/Downloads/Value-Map-Template.xlsx")
wb.save(out)
wb.save(os.path.expanduser("~/.claude/skills/competitive-value-map/assets/value-map-template.xlsx"))
print("saved:", out)
