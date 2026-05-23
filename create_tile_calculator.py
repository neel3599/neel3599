import openpyxl
from openpyxl import Workbook
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

wb = Workbook()

# ─────────────────────────────────────────────
# COLOUR PALETTE
# ─────────────────────────────────────────────
C_HEADER_BG   = "1F4E79"
C_HEADER_FG   = "FFFFFF"
C_SECTION_BG  = "2E75B6"
C_SECTION_FG  = "FFFFFF"
C_INPUT_BG    = "EBF3FB"
C_INPUT_LABEL = "1F4E79"
C_OUTPUT_BG   = "E2EFDA"
C_OUTPUT_LABEL= "375623"
C_RESULT_BG   = "375623"
C_RESULT_FG   = "FFFFFF"
C_ALT_ROW     = "F2F7FB"
C_BORDER      = "2E75B6"
C_WARN_BG     = "FFF2CC"
C_WARN_FG     = "7F6000"
C_ACCENT      = "ED7D31"
C_WHITE       = "FFFFFF"
C_LIGHT_GRAY  = "F5F5F5"
C_DARK_GRAY   = "595959"

def fill(hex_color):
    return PatternFill("solid", fgColor=hex_color)

def font(bold=False, size=11, color="000000", italic=False, name="Calibri"):
    return Font(bold=bold, size=size, color=color, italic=italic, name=name)

def align(h="left", v="center", wrap=False):
    return Alignment(horizontal=h, vertical=v, wrap_text=wrap)

def thin_side(color="D9D9D9"):
    return Side(style="thin", color=color)

def med_side(color=C_BORDER):
    return Side(style="medium", color=color)

def no_side():
    return Side(style=None)

def border(style="thin", color=C_BORDER):
    s = Side(style=style, color=color)
    return Border(left=s, right=s, top=s, bottom=s)

def bottom_border(color=C_BORDER):
    return Border(bottom=Side(style="thin", color=color))

def add_dv(ws, sqref, formula1):
    dv = DataValidation(type="list", formula1=formula1, allow_blank=False, showDropDown=False)
    dv.sqref = sqref
    ws.add_data_validation(dv)

# ═══════════════════════════════════════════════════════════════════
# SHEET 1 – TILE CALCULATOR
# Layout:
#   Col A      = left margin (width 2)
#   Col B      = input labels (width 30)
#   Col C      = input values (width 16)
#   Col D      = unit dropdowns (width 14)
#   Col E      = spacer (width 3)
#   Col F      = result labels (width 28)
#   Col G      = result values (width 18)
#   Col H      = right margin (width 2)
#
# The LEFT panel (inputs) uses cols A-D only.
# The RIGHT panel (results) uses cols F-G only.
# Section headers on the left span B:D only.
# ═══════════════════════════════════════════════════════════════════
ws = wb.active
ws.title = "Tile Calculator"
ws.sheet_view.showGridLines = False
ws.sheet_properties.tabColor = "2E75B6"

col_widths = {"A":2,"B":30,"C":16,"D":14,"E":3,"F":28,"G":18,"H":2}
for col, w in col_widths.items():
    ws.column_dimensions[col].width = w

for r in range(1, 90):
    ws.row_dimensions[r].height = 20

# ── TITLE BANNER (full width A:H) ─────────────
ws.merge_cells("A1:H2")
tc = ws["A1"]
tc.value = "🧱  TILE CALCULATOR"
tc.fill = fill(C_HEADER_BG)
tc.font = Font(bold=True, size=24, color=C_HEADER_FG, name="Calibri")
tc.alignment = align("center","center")
ws.row_dimensions[1].height = 32
ws.row_dimensions[2].height = 32

ws.merge_cells("A3:H3")
sc = ws["A3"]
sc.value = "Estimate tiles, boxes & cost for any floor, wall or roof project  |  Blue = Input  •  Green = Output"
sc.fill = fill(C_SECTION_BG)
sc.font = font(italic=True, size=10, color=C_HEADER_FG)
sc.alignment = align("center","center")
ws.row_dimensions[3].height = 18

# ── COLUMN HEADERS row 4 ──────────────────────
ws.row_dimensions[4].height = 18
for col in range(1, 9):
    ws.cell(row=4, column=col).fill = fill(C_HEADER_BG)

# Left panel column labels
for col, lbl in [(2,"INPUT FIELD"),(3,"VALUE"),(4,"UNIT")]:
    c = ws.cell(row=4, column=col, value=lbl)
    c.fill = fill(C_HEADER_BG)
    c.font = font(bold=True, size=9, color="A9C4E4")
    c.alignment = align("center","center")

# Right panel column labels
for col, lbl in [(6,"RESULT"),(7,"VALUE")]:
    c = ws.cell(row=4, column=col, value=lbl)
    c.fill = fill(C_HEADER_BG)
    c.font = font(bold=True, size=9, color="A9D18E")
    c.alignment = align("center","center")

# ── HELPER FUNCTIONS ──────────────────────────
def left_section(row, text):
    """Section header spanning B:D only"""
    ws.merge_cells(f"B{row}:D{row}")
    c = ws.cell(row=row, column=2, value=text)
    c.fill = fill(C_SECTION_BG)
    c.font = font(bold=True, size=10, color=C_SECTION_FG)
    c.alignment = align("left","center")
    ws.row_dimensions[row].height = 22
    # Fill E with same colour for visual continuity
    ws.cell(row=row, column=5).fill = fill("D6E4F0")

def right_section(row, text):
    """Section header spanning F:G only"""
    ws.merge_cells(f"F{row}:G{row}")
    c = ws.cell(row=row, column=6, value=text)
    c.fill = fill(C_RESULT_BG)
    c.font = font(bold=True, size=10, color=C_RESULT_FG)
    c.alignment = align("left","center")
    ws.row_dimensions[row].height = 22

def inp_label(row, text):
    c = ws.cell(row=row, column=2, value=text)
    c.fill = fill(C_INPUT_BG)
    c.font = font(size=10, color=C_INPUT_LABEL)
    c.alignment = align("left","center")
    c.border = Border(bottom=thin_side(), left=thin_side(), right=thin_side(), top=thin_side())
    return c

def inp_val(row, value=None, fmt="0.00"):
    c = ws.cell(row=row, column=3, value=value)
    c.fill = fill(C_INPUT_BG)
    c.font = font(bold=True, size=11, color="1F4E79")
    c.alignment = align("center","center")
    c.border = Border(left=med_side(), right=med_side(), top=med_side(), bottom=med_side())
    c.number_format = fmt
    return c

def inp_unit(row, value=None):
    c = ws.cell(row=row, column=4, value=value)
    c.fill = fill("D6E4F0")
    c.font = font(size=10, color=C_DARK_GRAY)
    c.alignment = align("center","center")
    c.border = Border(left=thin_side("B0C4DE"), right=thin_side("B0C4DE"),
                      top=thin_side("B0C4DE"), bottom=thin_side("B0C4DE"))
    return c

def res_label(row, text):
    c = ws.cell(row=row, column=6, value=text)
    c.fill = fill(C_OUTPUT_BG)
    c.font = font(size=10, color=C_OUTPUT_LABEL)
    c.alignment = align("left","center")
    c.border = Border(left=thin_side("A9D18E"), right=thin_side("A9D18E"),
                      top=thin_side("A9D18E"), bottom=thin_side("A9D18E"))
    return c

def res_val(row, formula, fmt="#,##0.00", bold=False, bg=C_OUTPUT_BG, fg=C_OUTPUT_LABEL):
    c = ws.cell(row=row, column=7, value=formula)
    c.fill = fill(bg)
    c.font = font(bold=bold, size=11, color=fg)
    c.alignment = align("center","center")
    c.border = Border(left=med_side("70AD47"), right=med_side("70AD47"),
                      top=med_side("70AD47"), bottom=med_side("70AD47"))
    c.number_format = fmt
    return c

def spacer_row(row, height=8):
    ws.row_dimensions[row].height = height
    for col in range(1, 9):
        ws.cell(row=row, column=col).fill = fill(C_LIGHT_GRAY)

# ── UNIT CONVERSION HELPER ────────────────────
def to_in(cell_ref):
    """Formula snippet: convert value in cell_ref using unit in col D same row"""
    row = cell_ref[1:]
    return (f'({cell_ref}*IF(D{row}="inches",1,'
            f'IF(D{row}="feet",12,'
            f'IF(D{row}="yards",36,'
            f'IF(D{row}="cm",0.393701,'
            f'IF(D{row}="mm",0.0393701,'
            f'IF(D{row}="meters",39.3701,1)))))))')

def sqin_to_sqft(sqin_expr):
    return f'({sqin_expr}/144)'

# ── INPUT ROWS ────────────────────────────────
# Section 1: Tile Dimensions
left_section(5, "  📐  SECTION 1 — TILE DIMENSIONS")
inp_label(6, "Tile Length")
inp_val(6, 12)
inp_unit(6, "inches")
TL = 6  # tile length row

inp_label(7, "Tile Width")
inp_val(7, 12)
inp_unit(7, "inches")
TW = 7

inp_label(8, "Gap / Grout Size  (negative = overlap)")
inp_val(8, 0.125)
inp_unit(8, "inches")
GR = 8

inp_label(9, "Waste / Breakage Allowance (%)")
inp_val(9, 10, "0.00")
inp_unit(9, "%")
WS_R = 9

spacer_row(10)

# Section 2: Area
left_section(11, "  📏  SECTION 2 — AREA TO COVER")

# Note
ws.merge_cells("B12:D12")
note = ws.cell(row=12, column=2,
    value="ℹ️  Enter Room Length + Width  OR  Total Area (leave other as 0)")
note.fill = fill(C_WARN_BG)
note.font = font(italic=True, size=9, color=C_WARN_FG)
note.alignment = align("left","center")
ws.row_dimensions[12].height = 16

inp_label(13, "Room / Area Length")
inp_val(13, 10)
inp_unit(13, "feet")
AL = 13

inp_label(14, "Room / Area Width")
inp_val(14, 12)
inp_unit(14, "feet")
AW = 14

# OR divider
ws.merge_cells("B15:D15")
or_c = ws.cell(row=15, column=2, value="— OR —")
or_c.fill = fill(C_LIGHT_GRAY)
or_c.font = font(bold=True, size=9, color=C_DARK_GRAY)
or_c.alignment = align("center","center")
ws.row_dimensions[15].height = 14

inp_label(16, "Total Area (overrides L×W if > 0)")
inp_val(16, 0, "0.00")
inp_unit(16, "sq ft")
TA = 16

spacer_row(17)

# Section 3: Pricing
left_section(18, "  💰  SECTION 3 — PRICING & BOX SIZE  (Optional)")
inp_label(19, "Tiles per Box")
inp_val(19, 20, "0")
inp_unit(19, "tiles/box")
BS = 19

inp_label(20, "Price per Tile")
inp_val(20, 2.50, '"$"#,##0.00')
inp_unit(20, "per tile")
PR = 20

spacer_row(21)

# ── RESULTS PANEL (right side, independent rows) ──
# Results start at row 5 (same as first section header)
right_section(5, "  📊  RESULTS")

# Formulas
eff_len_in = f'(C{TL}*IF(D{TL}="inches",1,IF(D{TL}="feet",12,IF(D{TL}="yards",36,IF(D{TL}="cm",0.393701,IF(D{TL}="mm",0.0393701,IF(D{TL}="meters",39.3701,1))))))+C{GR}*IF(D{GR}="inches",1,IF(D{GR}="feet",12,IF(D{GR}="yards",36,IF(D{GR}="cm",0.393701,IF(D{GR}="mm",0.0393701,IF(D{GR}="meters",39.3701,1)))))))'
eff_wid_in = f'(C{TW}*IF(D{TW}="inches",1,IF(D{TW}="feet",12,IF(D{TW}="yards",36,IF(D{TW}="cm",0.393701,IF(D{TW}="mm",0.0393701,IF(D{TW}="meters",39.3701,1))))))+C{GR}*IF(D{GR}="inches",1,IF(D{GR}="feet",12,IF(D{GR}="yards",36,IF(D{GR}="cm",0.393701,IF(D{GR}="mm",0.0393701,IF(D{GR}="meters",39.3701,1)))))))'
tile_sqin   = f'({eff_len_in}*{eff_wid_in})'

# Room area in sq inches
room_sqin = (f'IF(C{TA}>0,'
             f'C{TA}*IF(D{TA}="sq ft",144,IF(D{TA}="sq meters",1550.0031,IF(D{TA}="sq yards",1296,IF(D{TA}="sq inches",1,IF(D{TA}="sq cm",6.4516,144))))),'
             f'(C{AL}*IF(D{AL}="inches",1,IF(D{AL}="feet",12,IF(D{AL}="yards",36,IF(D{AL}="cm",0.393701,IF(D{AL}="mm",0.0393701,IF(D{AL}="meters",39.3701,1)))))))'
             f'*(C{AW}*IF(D{AW}="inches",1,IF(D{AW}="feet",12,IF(D{AW}="yards",36,IF(D{AW}="cm",0.393701,IF(D{AW}="mm",0.0393701,IF(D{AW}="meters",39.3701,1))))))))'
             f')')

tiles_raw   = f'({room_sqin}/{tile_sqin})'
tiles_waste = f'({tiles_raw}*(1+C{WS_R}/100))'
tiles_ceil  = f'CEILING({tiles_waste},1)'

rr = 6  # result row counter

def add_res(label, formula, fmt, bold=False, bg=C_OUTPUT_BG, fg=C_OUTPUT_LABEL):
    global rr
    res_label(rr, label)
    res_val(rr, formula, fmt, bold, bg, fg)
    rr += 1

def res_spacer():
    global rr
    ws.cell(row=rr, column=6).fill = fill("D5E8D4")
    ws.cell(row=rr, column=7).fill = fill("D5E8D4")
    ws.row_dimensions[rr].height = 6
    rr += 1

# Tile info
add_res("Effective Tile Length (in)", f'={eff_len_in}', '0.000 "in"')
add_res("Effective Tile Width (in)",  f'={eff_wid_in}', '0.000 "in"')
add_res("Tile Area",                  f'={tile_sqin}',  '0.00 "sq in"')
res_spacer()

# Room area
add_res("Room Area (sq ft)",
        f'=IF(C{TA}>0,C{TA},{room_sqin}/144)',
        '#,##0.00 "sq ft"')
add_res("Room Area (sq m)",
        f'=IF(C{TA}>0,C{TA}/10.7639,{room_sqin}/1550.0031)',
        '#,##0.00 "sq m"')
res_spacer()

# Tiles
add_res("Tiles (no waste)",  f'=CEILING({tiles_raw},1)',  '#,##0')
add_res("Tiles + Waste ✔",   f'={tiles_ceil}',            '#,##0', bold=True,
        bg="C6EFCE", fg="375623")
res_spacer()

# Boxes
add_res("Boxes Needed",
        f'=IF(C{BS}>0,CEILING({tiles_ceil}/C{BS},1),"—")',
        '#,##0', bold=True, bg="C6EFCE", fg="375623")
res_spacer()

# Cost
add_res("Cost per Tile",
        f'=IF(C{PR}>0,C{PR},"—")',
        '"$"#,##0.00')
add_res("Total Cost (by tile)",
        f'=IF(C{PR}>0,{tiles_ceil}*C{PR},"—")',
        '"$"#,##0.00', bold=True, bg=C_RESULT_BG, fg=C_RESULT_FG)
add_res("Total Cost (by box)",
        f'=IF(AND(C{BS}>0,C{PR}>0),CEILING({tiles_ceil}/C{BS},1)*C{BS}*C{PR},"—")',
        '"$"#,##0.00', bold=True, bg=C_RESULT_BG, fg=C_RESULT_FG)

# ── DATA VALIDATIONS ──────────────────────────
len_units  = '"inches,feet,yards,cm,mm,meters"'
area_units = '"sq ft,sq meters,sq yards,sq inches,sq cm"'
add_dv(ws, f"D{TL}", len_units)
add_dv(ws, f"D{TW}", len_units)
add_dv(ws, f"D{GR}", len_units)
add_dv(ws, f"D{AL}", len_units)
add_dv(ws, f"D{AW}", len_units)
add_dv(ws, f"D{TA}", area_units)

# ── INSTRUCTIONS (below inputs) ───────────────
spacer_row(22)
ws.merge_cells("B23:D23")
ih = ws.cell(row=23, column=2, value="  📋  HOW TO USE")
ih.fill = fill(C_ACCENT)
ih.font = font(bold=True, size=10, color=C_WHITE)
ih.alignment = align("left","center")
ws.row_dimensions[23].height = 22

steps = [
    ("1", "Enter TILE Length & Width, select units from the dropdown."),
    ("2", "Enter GAP/GROUT size (negative for overlapping tiles like shingles)."),
    ("3", "Enter WASTE % — 10% straight lay, 15–20% diagonal/herringbone."),
    ("4", "Enter ROOM Length × Width  OR  Total Area directly (set other to 0)."),
    ("5", "Optionally enter TILES PER BOX and PRICE for box count & cost."),
    ("6", "All RESULTS update automatically in the green panel →"),
]
for i, (num, desc) in enumerate(steps):
    row = 24 + i
    nc = ws.cell(row=row, column=2, value=f"Step {num}")
    nc.fill = fill(C_ACCENT)
    nc.font = font(bold=True, size=9, color=C_WHITE)
    nc.alignment = align("center","center")
    nc.border = border("thin", C_ACCENT)

    ws.merge_cells(f"C{row}:D{row}")
    dc = ws.cell(row=row, column=3, value=desc)
    dc.fill = fill(C_LIGHT_GRAY)
    dc.font = font(size=9, color=C_DARK_GRAY)
    dc.alignment = align("left","center")
    dc.border = border("thin","D9D9D9")
    ws.row_dimensions[row].height = 18

spacer_row(30)

# Tips
ws.merge_cells("B31:D31")
th = ws.cell(row=31, column=2, value="  💡  TIPS")
th.fill = fill(C_WARN_BG)
th.font = font(bold=True, size=10, color=C_WARN_FG)
th.alignment = align("left","center")
ws.row_dimensions[31].height = 20

tips = [
    "Standard grout joint: 1/16\" (mosaic) to 3/8\" (large format).",
    "Add 15–20% waste for diagonal or herringbone patterns.",
    "Negative gap = overlapping tiles (e.g., roof shingles).",
    "'Box cost' accounts for buying whole boxes — always ≥ tile cost.",
]
for i, tip in enumerate(tips):
    row = 32 + i
    ws.merge_cells(f"B{row}:D{row}")
    tc = ws.cell(row=row, column=2, value=f"• {tip}")
    tc.fill = fill(C_WARN_BG)
    tc.font = font(size=9, color=C_WARN_FG, italic=True)
    tc.alignment = align("left","center")
    tc.border = bottom_border("FFE699")
    ws.row_dimensions[row].height = 16

# ── FOOTER ────────────────────────────────────
ws.merge_cells("A37:H37")
fc = ws["A37"]
fc.value = "Tile Calculator  •  Blue cells = Input  •  Green cells = Output  •  All results update automatically"
fc.fill = fill(C_HEADER_BG)
fc.font = font(size=9, color="A9C4E4", italic=True)
fc.alignment = align("center","center")
ws.row_dimensions[37].height = 18

ws.freeze_panes = "B5"
ws.page_setup.orientation = "landscape"
ws.page_setup.fitToPage = True
ws.page_setup.fitToWidth = 1

# ═══════════════════════════════════════════════════════════════════
# SHEET 2 – MULTI-ROOM CALCULATOR
# ═══════════════════════════════════════════════════════════════════
ws2 = wb.create_sheet("Multi-Room Calculator")
ws2.sheet_view.showGridLines = False
ws2.sheet_properties.tabColor = "375623"

mrc_cols = {"A":3,"B":22,"C":14,"D":14,"E":14,"F":14,"G":14,"H":14,"I":14,"J":3}
for col, w in mrc_cols.items():
    ws2.column_dimensions[col].width = w

ws2.merge_cells("A1:J2")
t = ws2["A1"]
t.value = "🏠  MULTI-ROOM TILE CALCULATOR"
t.fill = fill("375623")
t.font = Font(bold=True, size=20, color="FFFFFF", name="Calibri")
t.alignment = align("center","center")
ws2.row_dimensions[1].height = 30
ws2.row_dimensions[2].height = 30

ws2.merge_cells("A3:J3")
s = ws2["A3"]
s.value = "Calculate tiles for multiple rooms — set tile size once, add as many rooms as needed"
s.fill = fill("52BE80")
s.font = font(italic=True, size=10, color="FFFFFF")
s.alignment = align("center","center")
ws2.row_dimensions[3].height = 18

# Global settings header
ws2.merge_cells("B5:I5")
ws2.cell(row=5, column=2, value="  🔧  GLOBAL TILE SETTINGS  (applies to all rooms)").fill = fill("2E75B6")
ws2.cell(row=5, column=2).font = font(bold=True, size=11, color="FFFFFF")
ws2.cell(row=5, column=2).alignment = align("left","center")
ws2.row_dimensions[5].height = 22

g_headers = ["Tile Length (in)", "Tile Width (in)", "Gap (in)", "Waste %", "Tiles/Box", "Price/Tile ($)"]
g_vals    = [12, 12, 0.125, 10, 20, 2.50]
for i, (h, v) in enumerate(zip(g_headers, g_vals)):
    col = 3 + i
    hc = ws2.cell(row=6, column=col, value=h)
    hc.fill = fill("D6E4F0")
    hc.font = font(bold=True, size=9, color="1F4E79")
    hc.alignment = align("center","center")
    hc.border = border("thin","B0C4DE")

    vc = ws2.cell(row=7, column=col, value=v)
    vc.fill = fill("EBF3FB")
    vc.font = font(bold=True, size=11, color="1F4E79")
    vc.alignment = align("center","center")
    vc.border = border("medium","2E75B6")
    vc.number_format = "0.00"

ws2.row_dimensions[6].height = 20
ws2.row_dimensions[7].height = 22

G_TL="C7"; G_TW="D7"; G_GAP="E7"; G_WASTE="F7"; G_BOX="G7"; G_PRICE="H7"

# Room table
ws2.merge_cells("B9:I9")
ws2.cell(row=9, column=2, value="  📋  ROOM LIST").fill = fill("375623")
ws2.cell(row=9, column=2).font = font(bold=True, size=11, color="FFFFFF")
ws2.cell(row=9, column=2).alignment = align("left","center")
ws2.row_dimensions[9].height = 22

room_hdrs = ["Room Name","Length (ft)","Width (ft)","Area (sq ft)","Tiles Needed","Boxes Needed","Tile Cost ($)","Box Cost ($)"]
for i, h in enumerate(room_hdrs):
    c = ws2.cell(row=10, column=2+i, value=h)
    c.fill = fill("1F4E79")
    c.font = font(bold=True, size=9, color="FFFFFF")
    c.alignment = align("center","center")
    c.border = border("thin","FFFFFF")
ws2.row_dimensions[10].height = 20

sample_rooms = [("Living Room",15,18),("Kitchen",10,12),("Bathroom",8,9),
                ("Bedroom 1",12,14),("Bedroom 2",11,13)]

for i in range(15):
    row = 11 + i
    bg = C_INPUT_BG if i % 2 == 0 else C_ALT_ROW
    name = sample_rooms[i][0] if i < len(sample_rooms) else ""
    lval = sample_rooms[i][1] if i < len(sample_rooms) else None
    wval = sample_rooms[i][2] if i < len(sample_rooms) else None

    nc = ws2.cell(row=row, column=2, value=name)
    nc.fill = fill(bg); nc.font = font(size=10, color="1F4E79")
    nc.alignment = align("left","center"); nc.border = border("thin","D9D9D9")

    lc = ws2.cell(row=row, column=3, value=lval)
    lc.fill = fill(bg); lc.font = font(bold=True, size=10, color="1F4E79")
    lc.alignment = align("center","center"); lc.border = border("medium","2E75B6")
    lc.number_format = "0.00"

    wc = ws2.cell(row=row, column=4, value=wval)
    wc.fill = fill(bg); wc.font = font(bold=True, size=10, color="1F4E79")
    wc.alignment = align("center","center"); wc.border = border("medium","2E75B6")
    wc.number_format = "0.00"

    # Area
    eff_sqin = f'(({G_TL}*12+{G_GAP}*12)*({G_TW}*12+{G_GAP}*12))'
    area_f = f'=IF(AND(C{row}<>"",D{row}<>""),C{row}*D{row},"")'
    ac = ws2.cell(row=row, column=5, value=area_f)
    ac.fill = fill(C_OUTPUT_BG); ac.font = font(size=10, color=C_OUTPUT_LABEL)
    ac.alignment = align("center","center"); ac.border = border("thin","A9D18E")
    ac.number_format = "#,##0.00"

    tiles_f = (f'=IF(AND(C{row}<>"",D{row}<>""),'
               f'CEILING(C{row}*D{row}*144/{eff_sqin}*(1+{G_WASTE}/100),1),"")')
    tc2 = ws2.cell(row=row, column=6, value=tiles_f)
    tc2.fill = fill(C_OUTPUT_BG); tc2.font = font(bold=True, size=10, color=C_OUTPUT_LABEL)
    tc2.alignment = align("center","center"); tc2.border = border("thin","A9D18E")
    tc2.number_format = "#,##0"

    boxes_f = f'=IF(F{row}<>"",CEILING(F{row}/{G_BOX},1),"")'
    bc = ws2.cell(row=row, column=7, value=boxes_f)
    bc.fill = fill(C_OUTPUT_BG); bc.font = font(bold=True, size=10, color=C_OUTPUT_LABEL)
    bc.alignment = align("center","center"); bc.border = border("thin","A9D18E")
    bc.number_format = "#,##0"

    tcost_f = f'=IF(F{row}<>"",F{row}*{G_PRICE},"")'
    tcc = ws2.cell(row=row, column=8, value=tcost_f)
    tcc.fill = fill(C_OUTPUT_BG); tcc.font = font(size=10, color=C_OUTPUT_LABEL)
    tcc.alignment = align("center","center"); tcc.border = border("thin","A9D18E")
    tcc.number_format = '"$"#,##0.00'

    bcost_f = f'=IF(G{row}<>"",G{row}*{G_BOX}*{G_PRICE},"")'
    bcc = ws2.cell(row=row, column=9, value=bcost_f)
    bcc.fill = fill(C_OUTPUT_BG); bcc.font = font(size=10, color=C_OUTPUT_LABEL)
    bcc.alignment = align("center","center"); bcc.border = border("thin","A9D18E")
    bcc.number_format = '"$"#,##0.00'

    ws2.row_dimensions[row].height = 20

# Totals
TR = 11 + 15
ws2.merge_cells(f"B{TR}:D{TR}")
tl = ws2.cell(row=TR, column=2, value="TOTALS")
tl.fill = fill("1F4E79"); tl.font = font(bold=True, size=11, color="FFFFFF")
tl.alignment = align("center","center"); tl.border = border("medium","FFFFFF")

for ci, cl in enumerate(["E","F","G","H","I"], start=5):
    c = ws2.cell(row=TR, column=ci, value=f'=SUM({cl}11:{cl}{TR-1})')
    c.fill = fill("375623"); c.font = font(bold=True, size=11, color="FFFFFF")
    c.alignment = align("center","center"); c.border = border("medium","FFFFFF")
    c.number_format = "#,##0" if ci <= 7 else '"$"#,##0.00'

ws2.row_dimensions[TR].height = 24
ws2.freeze_panes = "B11"

# ═══════════════════════════════════════════════════════════════════
# SHEET 3 – UNIT REFERENCE
# ═══════════════════════════════════════════════════════════════════
ws3 = wb.create_sheet("Unit Reference")
ws3.sheet_view.showGridLines = False
ws3.sheet_properties.tabColor = "ED7D31"

for col, w in {"A":3,"B":22,"C":16,"D":16,"E":16,"F":3}.items():
    ws3.column_dimensions[col].width = w

ws3.merge_cells("A1:F2")
t3 = ws3["A1"]
t3.value = "📐  UNIT CONVERSION REFERENCE"
t3.fill = fill(C_ACCENT)
t3.font = Font(bold=True, size=18, color="FFFFFF", name="Calibri")
t3.alignment = align("center","center")
ws3.row_dimensions[1].height = 30
ws3.row_dimensions[2].height = 30

def ws3_section(row, text, bg):
    ws3.merge_cells(f"B{row}:E{row}")
    c = ws3.cell(row=row, column=2, value=text)
    c.fill = fill(bg); c.font = font(bold=True, size=10, color="FFFFFF")
    c.alignment = align("left","center")
    ws3.row_dimensions[row].height = 20

ws3_section(4, "  LENGTH CONVERSIONS", "1F4E79")
for i, h in enumerate(["Unit","Inches","Feet","Centimeters"]):
    c = ws3.cell(row=5, column=2+i, value=h)
    c.fill = fill("2E75B6"); c.font = font(bold=True, size=9, color="FFFFFF")
    c.alignment = align("center","center"); c.border = border("thin","FFFFFF")

len_data = [("1 inch",1,0.0833,2.54),("1 foot",12,1,30.48),("1 yard",36,3,91.44),
            ("1 cm",0.3937,0.0328,1),("1 mm",0.03937,0.00328,0.1),("1 meter",39.3701,3.2808,100)]
for i, rd in enumerate(len_data):
    bg = C_INPUT_BG if i%2==0 else C_ALT_ROW
    for j, v in enumerate(rd):
        c = ws3.cell(row=6+i, column=2+j, value=v)
        c.fill = fill(bg)
        c.font = font(size=10, color="1F4E79" if j>0 else C_DARK_GRAY, bold=(j==0))
        c.alignment = align("center" if j>0 else "left","center")
        c.border = border("thin","D9D9D9")
        if j>0: c.number_format = "0.0000"
    ws3.row_dimensions[6+i].height = 18

ws3_section(14, "  AREA CONVERSIONS", "375623")
for i, h in enumerate(["Unit","Sq Inches","Sq Feet","Sq Meters"]):
    c = ws3.cell(row=15, column=2+i, value=h)
    c.fill = fill("52BE80"); c.font = font(bold=True, size=9, color="FFFFFF")
    c.alignment = align("center","center"); c.border = border("thin","FFFFFF")

area_data = [("1 sq inch",1,0.00694,0.000645),("1 sq foot",144,1,0.0929),
             ("1 sq yard",1296,9,0.8361),("1 sq cm",0.155,0.001076,0.0001),
             ("1 sq meter",1550.003,10.7639,1)]
for i, rd in enumerate(area_data):
    bg = C_OUTPUT_BG if i%2==0 else "F0FFF0"
    for j, v in enumerate(rd):
        c = ws3.cell(row=16+i, column=2+j, value=v)
        c.fill = fill(bg)
        c.font = font(size=10, color=C_OUTPUT_LABEL if j>0 else C_DARK_GRAY, bold=(j==0))
        c.alignment = align("center" if j>0 else "left","center")
        c.border = border("thin","A9D18E")
        if j>0: c.number_format = "0.000000"
    ws3.row_dimensions[16+i].height = 18

ws3_section(23, "  COMMON TILE SIZES", C_ACCENT)
for i, h in enumerate(["Tile Size","Length (in)","Width (in)","Area (sq in)"]):
    c = ws3.cell(row=24, column=2+i, value=h)
    c.fill = fill("F4B942"); c.font = font(bold=True, size=9, color="FFFFFF")
    c.alignment = align("center","center"); c.border = border("thin","FFFFFF")

tile_sizes = [('4"×4"',4,4,16),('6"×6"',6,6,36),('12"×12"',12,12,144),
              ('18"×18"',18,18,324),('24"×24"',24,24,576),('12"×24"',12,24,288),
              ('3"×6" subway',3,6,18),('2"×2" mosaic',2,2,4)]
for i, (nm,l,w,a) in enumerate(tile_sizes):
    bg = C_WARN_BG if i%2==0 else "FFFDE7"
    for j, v in enumerate([nm,l,w,a]):
        c = ws3.cell(row=25+i, column=2+j, value=v)
        c.fill = fill(bg)
        c.font = font(size=10, color=C_WARN_FG if j==0 else C_DARK_GRAY)
        c.alignment = align("left" if j==0 else "center","center")
        c.border = border("thin","FFE699")
        if j>0: c.number_format = "0.00"
    ws3.row_dimensions[25+i].height = 18

# ═══════════════════════════════════════════════════════════════════
# SHEET 4 – PATTERN & WASTE GUIDE
# ═══════════════════════════════════════════════════════════════════
ws4 = wb.create_sheet("Pattern & Waste Guide")
ws4.sheet_view.showGridLines = False
ws4.sheet_properties.tabColor = "7030A0"

for col, w in {"A":3,"B":28,"C":14,"D":38,"E":3}.items():
    ws4.column_dimensions[col].width = w

ws4.merge_cells("A1:E2")
t4 = ws4["A1"]
t4.value = "🎨  PATTERN & WASTE GUIDE"
t4.fill = fill("7030A0")
t4.font = Font(bold=True, size=20, color="FFFFFF", name="Calibri")
t4.alignment = align("center","center")
ws4.row_dimensions[1].height = 30
ws4.row_dimensions[2].height = 30

ws4.merge_cells("B4:D4")
ph = ws4.cell(row=4, column=2, value="  RECOMMENDED WASTE % BY PATTERN")
ph.fill = fill("7030A0"); ph.font = font(bold=True, size=10, color="FFFFFF")
ph.alignment = align("left","center"); ws4.row_dimensions[4].height = 22

for i, h in enumerate(["Pattern","Waste %","Notes"]):
    c = ws4.cell(row=5, column=2+i, value=h)
    c.fill = fill("9B59B6"); c.font = font(bold=True, size=9, color="FFFFFF")
    c.alignment = align("center","center"); c.border = border("thin","FFFFFF")
ws4.row_dimensions[5].height = 20

patterns = [
    ("Straight / Grid",         "5–10%",  "Simplest layout; minimal cuts needed"),
    ("Brick / Offset (1/3)",    "10%",    "Staggered joints; moderate cuts at edges"),
    ("Diagonal (45°)",          "15–20%", "More cuts at corners and edges"),
    ("Herringbone",             "15–20%", "Complex; many angled cuts"),
    ("Chevron",                 "20–25%", "Precise angles; high cut waste"),
    ("Basketweave",             "10–15%", "Alternating pairs; moderate waste"),
    ("Pinwheel",                "10–15%", "Rotating square pattern"),
    ("Versailles / French",     "15–20%", "Multi-size pattern; complex layout"),
    ("Roof Shingles (overlap)", "0–5%",   "Use negative gap; overlap reduces waste"),
    ("Mosaic Sheet",            "5–10%",  "Pre-mounted; cuts at sheet edges only"),
    ("Large Format (>24\")",    "10–15%", "Fewer tiles but costly mistakes"),
]
for i, (pat, waste, note) in enumerate(patterns):
    bg = "F3E5F5" if i%2==0 else "EDE7F6"
    row = 6 + i
    for j, v in enumerate([pat, waste, note]):
        c = ws4.cell(row=row, column=2+j, value=v)
        c.fill = fill(bg)
        c.font = font(size=10, color="4A235A" if j<2 else C_DARK_GRAY, bold=(j==0))
        c.alignment = align("left","center")
        c.border = border("thin","CE93D8")
    ws4.row_dimensions[row].height = 18

ws4.merge_cells("B18:D18")
ah = ws4.cell(row=18, column=2, value="  ADDITIONAL TIPS")
ah.fill = fill("1F4E79"); ah.font = font(bold=True, size=10, color="FFFFFF")
ah.alignment = align("left","center"); ws4.row_dimensions[18].height = 22

add_tips = [
    "Always buy 10–15% extra and store spares — dye lots change between batches.",
    "Measure twice; account for alcoves, closets, and irregular shapes separately.",
    "For rooms with many obstacles (toilets, cabinets), add an extra 5% waste.",
    "Diagonal patterns require 45° cuts — factor in saw blade kerf (~1/8\").",
    "Order all tiles from the same batch/lot number to ensure colour consistency.",
    "For outdoor tiles, use frost-resistant tiles and allow for thermal expansion gaps.",
]
for i, tip in enumerate(add_tips):
    row = 19 + i
    ws4.merge_cells(f"B{row}:D{row}")
    c = ws4.cell(row=row, column=2, value=f"• {tip}")
    c.fill = fill(C_INPUT_BG if i%2==0 else C_ALT_ROW)
    c.font = font(size=9, color="1F4E79", italic=True)
    c.alignment = align("left","center", wrap=True)
    c.border = bottom_border("B0C4DE")
    ws4.row_dimensions[row].height = 20

# ═══════════════════════════════════════════════════════════════════
# SAVE
# ═══════════════════════════════════════════════════════════════════
output_path = "/vercel/sandbox/Tile_Calculator.xlsx"
wb.save(output_path)
print(f"✅  Saved: {output_path}")
